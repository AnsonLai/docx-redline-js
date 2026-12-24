/**
 * OOXML Reconciliation Pipeline - Table Reconciliation
 * 
 * Logic for reconciling tables using a Virtual Grid to handle merged cells.
 */

import { computeWordLevelDiffOps } from '../pipeline/diff-engine.js';
import { splitRunsAtDiffBoundaries, applyPatches } from '../pipeline/patching.js';
import { serializeToOoxml } from '../pipeline/serialization.js';
import { createRevisionMetadata, escapeXml, RunKind } from '../core/types.js';
import { preprocessMarkdown } from '../pipeline/markdown-processor.js';

// A caller's structuredContent: false (options.plainTextContent) keeps cell text literal: no inline Markdown.
const cellMarkdown = (text, options) => (options?.plainTextContent === true
    ? { cleanText: String(text ?? ''), formatHints: [] }
    : preprocessMarkdown(text));
import { paragraphMarkPPrXml } from '../engine/paragraph-mark-revisions.js';

/**
 * Generates a new w:tbl OOXML structure from Markdown table data.
 * This enables pure OOXML table creation without Word JS API.
 * 
 * @param {Object} tableData - Parsed Markdown table { headers, rows, hasHeader }
 * @param {Object} options - { generateRedlines, author }
 * @returns {string} Complete w:tbl OOXML
 */
export function generateTableOoxml(tableData, options = {}) {
    const {
        generateRedlines = false,
        author = 'AI',
        revisionIdAllocator = null,
        trackAsBlock = false
    } = options;
    // trackAsBlock: Word-native inserted table = tracked-inserted rows (trPr/ins), inserted cell runs and
    // tracked-inserted cell paragraph marks. (w:ins around w:tbl is not a table insertion to Word.)
    const trackRows = generateRedlines && trackAsBlock;

    // Determine number of columns
    const numCols = tableData.headers?.length || (tableData.rows?.[0]?.length || 1);

    // Build default table properties (100% width, single borders)
    const tblPr = `
        <w:tblPr>
            <w:tblW w:w="5000" w:type="pct"/>
            <w:tblBorders>
                <w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>
                <w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>
                <w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>
                <w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>
                <w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>
                <w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>
            </w:tblBorders>
            <w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>
        </w:tblPr>
    `.trim();

    // Build grid columns (equal width)
    const gridCols = Array(numCols).fill('<w:gridCol/>').join('');
    const tblGrid = `<w:tblGrid>${gridCols}</w:tblGrid>`;

    // Build all rows
    const allRows = tableData.hasHeader ? [tableData.headers, ...tableData.rows] : tableData.rows;
    let rowsXml = '';

    for (let r = 0; r < allRows.length; r++) {
        const isHeaderRow = tableData.hasHeader && r === 0;
        const row = allRows[r] || [];
        let cellsXml = '';

        for (let c = 0; c < numCols; c++) {
            const cellText = row[c] || '';
            const { cleanText, formatHints } = cellMarkdown(cellText, options);

            // Build run model for the cell
            const runModel = [{
                kind: generateRedlines ? RunKind.INSERTION : RunKind.TEXT,
                text: cleanText,
                rPrXml: isHeaderRow ? '<w:rPr><w:b/></w:rPr>' : '',
                author,
                startOffset: 0,
                endOffset: cleanText.length
            }];

            const cellPPr = trackRows ? paragraphMarkPPrXml('ins', { author, revisionIdAllocator }) : null;
            const runsOoxml = serializeToOoxml(runModel, cellPPr, formatHints, {
                author,
                generateRedlines,
                revisionIdAllocator
            });

            // Cell properties
            const tcPr = '<w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>';
            // serializeToOoxml already returns one or more w:p blocks.
            cellsXml += `<w:tc>${tcPr}${runsOoxml}</w:tc>`;
        }

        // Keep each logical record intact across page boundaries. When a
        // Markdown header is present, also mark it as a repeating Word table
        // header so continuation pages retain their column labels.
        const trPr = isHeaderRow
            ? '<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>'
            : '<w:trPr><w:cantSplit/></w:trPr>';
        const rowMeta = trackRows ? createRevisionMetadata(author, revisionIdAllocator) : null;
        const trackedTrPr = rowMeta
            ? trPr.replace('</w:trPr>', `<w:ins w:id="${rowMeta.id}" w:author="${escapeXml(rowMeta.author)}" w:date="${rowMeta.date}"/></w:trPr>`)
            : trPr;
        rowsXml += `<w:tr>${trackedTrPr}${cellsXml}</w:tr>`;
    }

    return `<w:tbl>${tblPr}${tblGrid}${rowsXml}</w:tbl>`;
}

/**
 * Computes operations to reconcile two tables.
 * 
 * @param {Object} oldGrid - Original Virtual Grid model
 * @param {Object} newTableData - Parsed markdown table data
 * @returns {Array} List of operations
 */

export function diffTablesWithVirtualGrid(oldGrid, newTableData) {
    const operations = [];
    const { headers, rows: newRowsData, hasHeader } = newTableData;
    const allNewRows = hasHeader ? [headers, ...newRowsData] : newRowsData;

    const maxRows = Math.max(oldGrid.rowCount, allNewRows.length);

    for (let row = 0; row < maxRows; row++) {
        // Row insertion
        if (row >= oldGrid.rowCount && allNewRows[row]) {
            operations.push({
                type: 'row_insert',
                gridRow: row,
                cells: allNewRows[row]
            });
            continue;
        }

        // Row deletion
        if (row < oldGrid.rowCount && !allNewRows[row]) {
            operations.push({
                type: 'row_delete',
                gridRow: row
            });
            continue;
        }

        const newRow = allNewRows[row];

        for (let col = 0; col < oldGrid.colCount; col++) {
            const oldCell = oldGrid.grid[row]?.[col];
            const newCellText = newRow?.[col];

            if (!oldCell) continue;
            if (oldCell.isMergeContinuation) continue;
            if (col > oldCell.gridCol) continue;

            if (newCellText !== undefined) {
                // Markdown cannot represent a cell's trailing empty paragraphs, so they do not count as a change.
                const oldText = trimTrailingNewlines(oldCell.getText());
                if (oldText !== trimTrailingNewlines(newCellText)) {
                    operations.push({
                        type: 'cell_modify',
                        gridRow: row,
                        gridCol: col,
                        originalCell: oldCell,
                        newText: newCellText
                    });
                }
            }
        }
    }

    return operations;
}

/**
 * Serializes the virtual grid back to OOXML after applying operations.
 * 
 * @param {Object} grid - The Virtual Grid
 * @param {Array} operations - Diff operations
 * @param {Object} options - Options (generateRedlines, author)
 * @returns {string} Reconciled w:tbl OOXML
 */
export function serializeVirtualGridToOoxml(grid, operations, options) {
    const { generateRedlines, author, revisionIdAllocator = null } = options;
    const opIndex = buildTableOperationIndex(operations);

    let rowsXml = '';

    for (let row = 0; row < grid.rowCount; row++) {
        const rowDeleteOp = opIndex.rowDeleteByRow.get(row) || null;

        if (rowDeleteOp && !generateRedlines) continue;

        let cellsXml = '';
        let col = 0;

        while (col < grid.colCount) {
            const cell = grid.grid[row][col];

            if (!cell) {
                col++;
                continue;
            }

            if (cell.isMergeContinuation) {
                col++;
                continue;
            }

            const modOp = opIndex.cellModifyByCoordinate.get(`${row}:${col}`) || null;

            let cellContent;
            if (modOp) {
                cellContent = reconcileCellContent(cell, modOp.newText, options);
            } else {
                cellContent = serializeCellBlocks(cell.blocks);
            }

            cellsXml += buildTcXml(cell, cellContent, options);
            col += cell.colSpan;
        }

        let trPr = grid.trPrList[row] || '<w:trPr/>';

        if (rowDeleteOp && generateRedlines) {
            const metadata = createRevisionMetadata(author, revisionIdAllocator);
            const delMark = `<w:del w:id="${metadata.id}" w:author="${escapeXml(metadata.author)}" w:date="${metadata.date}"/>`;
            if (trPr.includes('<w:trPrChange')) {
                // A pending row property change comes last in w:trPr and nests a w:trPr of its own.
                trPr = trPr.replace('<w:trPrChange', `${delMark}<w:trPrChange`);
            } else if (trPr.includes('</w:trPr>')) {
                trPr = trPr.replace('</w:trPr>', `${delMark}</w:trPr>`);
            } else {
                trPr = `<w:trPr>${delMark}</w:trPr>`;
            }
        }

        rowsXml += `<w:tr>${trPr}${cellsXml}</w:tr>`;
    }

    // Handle row insertions
    const insertOps = opIndex.rowInsertOperations;
    for (const op of insertOps) {
        let cellsXml = '';
        const rowInsertMeta = generateRedlines ? createRevisionMetadata(author, revisionIdAllocator) : null;

        for (const cellText of op.cells) {
            const { cleanText, formatHints } = cellMarkdown(cellText, options);
            // Simple run model for new cell
            const runModel = [{
                kind: generateRedlines ? RunKind.INSERTION : RunKind.TEXT,
                text: cleanText,
                rPrXml: '',
                author,
                startOffset: 0,
                endOffset: cleanText.length
            }];

            const runsOoxml = serializeToOoxml(runModel, null, formatHints, {
                author,
                generateRedlines,
                revisionIdAllocator
            });
            // serializeToOoxml already returns one or more w:p blocks.
            cellsXml += `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>${runsOoxml}</w:tc>`;
        }

        let trPr = '<w:trPr/>';
        if (generateRedlines) {
            trPr = `<w:trPr><w:ins w:id="${rowInsertMeta.id}" w:author="${escapeXml(rowInsertMeta.author)}" w:date="${rowInsertMeta.date}"/></w:trPr>`;
        }

        rowsXml += `<w:tr>${trPr}${cellsXml}</w:tr>`;
    }

    return `
        <w:tbl>
            ${grid.tblPrXml}
            ${grid.tblGridXml}
            ${rowsXml}
        </w:tbl>
    `;
}

/**
 * Builds indexed table operation lookups for row/cell hot paths.
 *
 * @param {Array} operations - Table diff operations
 * @returns {{
 *   rowDeleteByRow: Map<number, Object>,
 *   cellModifyByCoordinate: Map<string, Object>,
 *   rowInsertOperations: Object[]
 * }}
 */
function buildTableOperationIndex(operations) {
    const rowDeleteByRow = new Map();
    const cellModifyByCoordinate = new Map();
    const rowInsertOperations = [];

    for (const operation of operations) {
        if (operation.type === 'row_delete') {
            rowDeleteByRow.set(operation.gridRow, operation);
        } else if (operation.type === 'cell_modify') {
            cellModifyByCoordinate.set(`${operation.gridRow}:${operation.gridCol}`, operation);
        } else if (operation.type === 'row_insert') {
            rowInsertOperations.push(operation);
        }
    }

    rowInsertOperations.sort((a, b) => a.gridRow - b.gridRow);

    return {
        rowDeleteByRow,
        cellModifyByCoordinate,
        rowInsertOperations
    };
}

function trimTrailingNewlines(text) {
    return typeof text === 'string' ? text.replace(/\n+$/, '') : text;
}

/**
 * Reconciles a multi-paragraph cell paragraph by paragraph so unchanged paragraphs (including
 * empty ones the Markdown cell text cannot express) are preserved exactly.
 */
function reconcileMultiBlockCellContent(cell, newText, options) {
    const { generateRedlines, author, revisionIdAllocator = null } = options;
    const lines = String(newText ?? '').split('\n');
    // Trailing blank lines carry no content; never create inserted paragraphs from them.
    while (lines.length > cell.blocks.length && lines[lines.length - 1] === '') lines.pop();
    let out = '';

    cell.blocks.forEach((block, index) => {
        const line = lines[index];
        if (line === undefined || line === block.acceptedText) {
            if (line === undefined && block.acceptedText !== '') {
                // Markdown dropped this paragraph's text: track the text deletion.
                const diffOps = computeWordLevelDiffOps(block.acceptedText, '');
                const model = applyPatches(splitRunsAtDiffBoundaries(block.runModel, diffOps), diffOps, {
                    generateRedlines, author, formatHints: []
                });
                out += serializeToOoxml(model, block.pPr, [], { author, generateRedlines, revisionIdAllocator });
            } else {
                out += serializeToOoxml(block.runModel, block.pPr, [], {});
            }
            return;
        }
        const { cleanText, formatHints } = cellMarkdown(line, options);
        const diffOps = computeWordLevelDiffOps(block.acceptedText, cleanText);
        const model = applyPatches(splitRunsAtDiffBoundaries(block.runModel, diffOps), diffOps, {
            generateRedlines, author, formatHints
        });
        out += serializeToOoxml(model, block.pPr, formatHints, { author, generateRedlines, revisionIdAllocator });
    });

    for (let i = cell.blocks.length; i < lines.length; i++) {
        const { cleanText, formatHints } = cellMarkdown(lines[i], options);
        const runModel = [{
            kind: generateRedlines ? RunKind.INSERTION : RunKind.TEXT,
            text: cleanText, rPrXml: '', author, startOffset: 0, endOffset: cleanText.length
        }];
        const pPr = generateRedlines ? paragraphMarkPPrXml('ins', { author, revisionIdAllocator }) : null;
        out += serializeToOoxml(runModel, pPr, formatHints, { author, generateRedlines, revisionIdAllocator });
    }
    return out;
}

function reconcileCellContent(cell, newText, options) {
    if (cell.blocks.length > 1) {
        return reconcileMultiBlockCellContent(cell, newText, options);
    }
    const { generateRedlines, author, revisionIdAllocator = null } = options;
    const { cleanText, formatHints } = cellMarkdown(newText, options);

    // For now, satisfy with single block or join blocks
    // In a full implementation, we'd diff paragraphs within the cell
    const oldText = cell.getText();
    const diffOps = computeWordLevelDiffOps(oldText, cleanText);

    // Use the first block as reference for formatting if available
    const baseBlock = cell.blocks[0] || { runModel: [], pPr: null };
    const splitModel = splitRunsAtDiffBoundaries(baseBlock.runModel, diffOps);
    const patchedModel = applyPatches(splitModel, diffOps, {
        generateRedlines,
        author,
        formatHints
    });

    const runsOoxml = serializeToOoxml(patchedModel, baseBlock.pPr, formatHints, {
        author,
        generateRedlines,
        revisionIdAllocator
    });
    return runsOoxml;
}

function serializeCellBlocks(blocks) {
    return blocks.map(b => {
        const runsOoxml = serializeToOoxml(b.runModel, b.pPr, [], {});
        // serializeToOoxml already returns one or more w:p blocks.
        return runsOoxml;
    }).join('');
}

function buildTcXml(cell, content, _options) {
    let tcPr = cell.tcPrXml;

    // Ensure gridSpan is preserved
    if (cell.colSpan > 1 && !tcPr.includes('gridSpan')) {
        tcPr = tcPr.replace('</w:tcPr>', `<w:gridSpan w:val="${cell.colSpan}"/></w:tcPr>`);
    } else if (cell.colSpan > 1 && tcPr === '<w:tcPr/>') {
        tcPr = `<w:tcPr><w:gridSpan w:val="${cell.colSpan}"/></w:tcPr>`;
    }

    // Ensure vMerge is preserved for origin cells
    if (cell.rowSpan > 1 && cell.isMergeOrigin && !tcPr.includes('vMerge')) {
        tcPr = tcPr.replace('</w:tcPr>', '<w:vMerge w:val="restart"/></w:tcPr>');
    } else if (cell.rowSpan > 1 && cell.isMergeOrigin && tcPr === '<w:tcPr/>') {
        tcPr = '<w:tcPr><w:vMerge w:val="restart"/></w:tcPr>';
    }

    return `<w:tc>${tcPr}${content}</w:tc>`;
}
