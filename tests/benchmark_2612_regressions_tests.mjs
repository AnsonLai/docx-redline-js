/**
 * Regressions from the neurotic_docx_bench 2026-12 triage (docs/plans/BENCHMARK_2026-12_TRIAGE.md).
 *
 * A. A multi-paragraph edit that inserts a marker-like fragment mid-sentence ("11 ", "a. ") must not turn the
 *    paragraph into a list item (it did, with a numId whose definition was never emitted).
 * B. A UTF-8 byte order mark at the start of an XML part must not break parsing or plain-text ingestion.
 * C. ISO Strict documents are refused on open with UNSUPPORTED_STRICT_OOXML instead of opening with no paragraphs.
 * D. A list fragment rebuilt from paragraphs whose properties use w14:, mc: or custom prefixes declares them, so the
 *    output parses (it declared only w and r, and the edit silently did nothing).
 */
import assert from 'node:assert/strict';
import { applyRedlineToOxml, ingestWordOoxmlToPlainText } from '../index.js';
import { parseOoxmlSafe } from '../adapters/xml-adapter.js';
import { extractReplacementNodesFromOoxml } from '../services/standalone-docx-plumbing.js';
import { openDocx } from '../node/index.js';
import { buildZip } from '../scripts/lib/minimal-zip.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const STRICT_W = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
const documentXml = (paragraphs, ns = W) => '<?xml version="1.0" encoding="UTF-8"?>'
    + `<w:document xmlns:w="${ns}"><w:body>`
    + paragraphs.map(text => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`).join('')
    + '<w:sectPr/></w:body></w:document>';
const plainText = xml => {
    const result = ingestWordOoxmlToPlainText(xml);
    return typeof result === 'string' ? result : (result?.text ?? '');
};

// The pipeline logs its route choices; this suite only reports its own result line.
const reportResult = console.log.bind(console);
console.log = () => {};
console.warn = () => {};
const quiet = fn => fn();

// A. Mid-sentence marker-like insertions stay inline text.
for (const inserted of ['11', '1.', 'a.', '(b)', '-']) {
    const original = ['Title', 'Next meeting scheduled.'];
    const modified = `Title\n\nNext meeting ${inserted} scheduled.`;
    const result = await quiet(() => applyRedlineToOxml(documentXml(original), original.join('\n\n'), modified, {
        generateRedlines: true,
        author: 'Bench'
    }));
    assert.equal(result.status, 'ok', `A "${inserted}": ${result.error?.message}`);
    assert.doesNotMatch(result.oxml, /<w:numPr/, `A "${inserted}": mid-sentence insertion became a list item`);
    assert.match(result.oxml, new RegExp(`<w:ins [^>]*>(?:(?!</w:ins>).)*${inserted.replace(/[.()]/g, '\\$&')}`), `A "${inserted}": inserted text missing`);
}

// A. Marker text at a paragraph start is still a list item, and its numbering ships with it.
{
    const original = ['Title', 'Body text.'];
    const result = await quiet(() => applyRedlineToOxml(documentXml(original), original.join('\n\n'),
        'Title\n\n1. First item\n2. Second item\n\nBody text.', { generateRedlines: true, author: 'Bench' }));
    assert.equal(result.status, 'ok', result.error?.message);
    assert.match(result.oxml, /<w:numPr>/, 'A: inserted list lost its numbering');
    assert.match(result.oxml, /numbering\.xml/, 'A: inserted list shipped without numbering definitions');
}

// A. A number glued to a word at a paragraph start ("14th", "2024") is text, not a list marker.
for (const inserted of ['14th, the committee met.', '2024-25 budget was approved.']) {
    const original = ['Title', 'March staff day.'];
    const result = await quiet(() => applyRedlineToOxml(documentXml(original), original.join('\n\n'),
        `Title\n\n${inserted}`, { generateRedlines: true, author: 'Bench' }));
    assert.equal(result.status, 'ok', `A "${inserted}": ${result.error?.message}`);
    assert.doesNotMatch(result.oxml, /<w:numPr/, `A "${inserted}": glued number became a list marker`);
}

// A. Run-aware patching of an already-marked list ships the numbering definitions for list lines it adds.
{
    const original = ['Agreement', '1. Scope', 'Signed'];
    const result = await quiet(() => applyRedlineToOxml(documentXml(original), original.join('\n\n'),
        'Agreement\n\n1. Scope\n\n2. Definitions\n\nSigned', { generateRedlines: true, author: 'Bench' }));
    assert.equal(result.status, 'ok', result.error?.message);
    assert.match(result.oxml, /<w:numPr>/, 'A: added list line is not a list item');
    assert.match(result.oxml, /numbering\.xml/, 'A: run-aware list patch shipped without numbering definitions');
}

// B. A leading BOM is accepted.
{
    const bom = '\uFEFF';
    const xml = documentXml(['Hello world.']);
    assert.equal(parseOoxmlSafe(bom + xml).error, null, 'B: BOM-prefixed document.xml did not parse');
    assert.equal(parseOoxmlSafe(`${bom}<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`).error, null,
        'B: BOM-prefixed [Content_Types].xml did not parse');
    assert.equal(plainText(bom + xml), 'Hello world.', 'B: BOM-prefixed document read as empty');
    const result = await quiet(() => applyRedlineToOxml(bom + xml, 'Hello world.', 'Hello there world.', {
        generateRedlines: true,
        author: 'Bench'
    }));
    assert.equal(result.status, 'ok', result.error?.message);
    assert.match(result.oxml, /<w:ins [^>]*>/, 'B: no insertion produced');
}

// C. Strict documents are refused on open; Transitional ones still open.
{
    const pkg = ns => buildZip([
        { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>' },
        { name: 'word/document.xml', data: documentXml(['Strict paragraph.'], ns) }
    ]);
    assert.throws(() => openDocx(pkg(STRICT_W)), error => {
        assert.equal(error.code, 'UNSUPPORTED_STRICT_OOXML');
        assert.match(error.message, /Strict Open XML/);
        return true;
    });
    assert.equal(openDocx(pkg(W)).inspect().paragraphs.length, 1, 'C: Transitional document no longer opens');
}

// D. Copied paragraph properties keep their namespaces in a rebuilt list fragment.
{
    const W14_2008 = 'http://schemas.microsoft.com/office/word/2008/9/12/wordml';
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const CUSTOM = 'urn:example:custom';
    const pPr = '<w:pPr w14:myattr="x" x:flag="1" mc:PreserveAttributes="w14:myattr"><w:spacing w:before="156" w14:other="y"/></w:pPr>';
    const xml = '<?xml version="1.0" encoding="UTF-8"?>'
        + `<w:document xmlns:w="${W}" xmlns:w14="${W14_2008}" xmlns:mc="${MC}" xmlns:x="${CUSTOM}" mc:Ignorable="w14 x"><w:body>`
        + ['hello', 'hello'].map(text => `<w:p>${pPr}<w:r><w:t>${text}</w:t></w:r></w:p>`).join('')
        + '<w:sectPr/></w:body></w:document>';
    const result = await quiet(() => applyRedlineToOxml(xml, 'hello\n\nhello', '1. Agenda\n2. Minutes\n3. Actions', {
        generateRedlines: true,
        author: 'Bench'
    }));
    assert.equal(result.status, 'ok', `D: ${result.error?.message}`);
    const extracted = extractReplacementNodesFromOoxml(result.oxml);
    assert.equal(extracted.error, undefined, `D: output does not parse: ${extracted.error?.message}`);
    assert.ok(extracted.replacementNodes.length > 0, 'D: no replacement nodes');
    const root = result.oxml.match(/<w:document\b[^>]*>/)[0];
    assert.match(root, new RegExp(`xmlns:w14="${W14_2008}"`), 'D: w14 not declared with the source URI');
    assert.match(root, new RegExp(`xmlns:x="${CUSTOM}"`), 'D: custom prefix not declared');
    assert.match(root, /mc:Ignorable="w14 x"/, 'D: mc:Ignorable not kept for the declared prefixes');
}

reportResult('benchmark_2612_regressions_tests: ok');
