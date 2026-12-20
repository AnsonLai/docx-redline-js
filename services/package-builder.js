/**
 * Shared OOXML package builders.
 *
 * Centralizes `pkg:package` construction used by pipeline/engine/services.
 */

const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

const REL_OFFICE_DOCUMENT = '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>';
const REL_NUMBERING = '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>';
const REL_COMMENTS = '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>';

const DEFAULT_NUMBERING_XML = `
<w:numbering xmlns:w="${NS_W}">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#8226;"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`.trim();

function stripXmlDeclaration(xml) {
    if (!xml) return '';
    return xml.replace(/<\?xml[^>]*\?>/g, '');
}

/** Namespaces Word documents commonly use, by their conventional prefix (Transitional). */
const KNOWN_WORD_NAMESPACES = Object.freeze({
    wpc: 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
    mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    o: 'urn:schemas-microsoft-com:office:office',
    m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    v: 'urn:schemas-microsoft-com:vml',
    wp14: 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
    wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    w10: 'urn:schemas-microsoft-com:office:word',
    w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
    w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
    w16se: 'http://schemas.microsoft.com/office/word/2015/wordml/symex',
    w16cid: 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
    w16: 'http://schemas.microsoft.com/office/word/2018/wordml',
    w16cex: 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
    w16sdtdh: 'http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash',
    w16sdtfl: 'http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock',
    w16du: 'http://schemas.microsoft.com/office/word/2023/wordml/word16du',
    wpg: 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
    wpi: 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
    wne: 'http://schemas.microsoft.com/office/word/2006/wordml',
    wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    a14: 'http://schemas.microsoft.com/office/drawing/2010/main'
});

const PREFIX_USE_REGEX = /<\/?([A-Za-z_][\w.-]*):|\s([A-Za-z_][\w.-]*):[A-Za-z_][\w.-]*\s*=/g;

/**
 * Prefixes used by element or attribute names in an XML fragment, other than `w`, `r`, `xml` and `xmlns`.
 *
 * @param {string} xml
 * @returns {Set<string>}
 */
function usedNamespacePrefixes(xml) {
    const prefixes = new Set();
    for (const match of String(xml || '').matchAll(PREFIX_USE_REGEX)) {
        const prefix = match[1] || match[2];
        if (prefix && prefix !== 'w' && prefix !== 'r' && prefix !== 'xml' && prefix !== 'xmlns') prefixes.add(prefix);
    }
    return prefixes;
}

/**
 * Builds the generated `w:document` root. Content copied from a source document (paragraph and run properties are
 * serialized without their namespace declarations) can carry prefixes such as `w14` or `mc`. Each one the body uses is
 * declared, from the caller's source declarations first and Word's conventional prefixes second, and the source's
 * `mc:Ignorable` list is kept for those prefixes, so the package parses.
 *
 * @param {string} bodyXml
 * @param {boolean} [includeRelationshipsNamespace=true]
 * @param {{ namespaceDeclarations?: Record<string, string>|null, ignorablePrefixes?: string[]|null }} [sourceNamespaces={}]
 * @returns {string}
 */
function buildWordDocument(bodyXml, includeRelationshipsNamespace = true, sourceNamespaces = {}) {
    const rNs = includeRelationshipsNamespace ? ` xmlns:r="${NS_R}"` : '';
    const sourceDeclarations = sourceNamespaces?.namespaceDeclarations || {};
    const declared = new Map();
    for (const prefix of usedNamespacePrefixes(bodyXml)) {
        const uri = sourceDeclarations[prefix] || KNOWN_WORD_NAMESPACES[prefix];
        if (uri) declared.set(prefix, uri);
    }
    const ignorable = (sourceNamespaces?.ignorablePrefixes || []).filter(prefix => declared.has(prefix));
    if (ignorable.length > 0 && !declared.has('mc')) declared.set('mc', sourceDeclarations.mc || KNOWN_WORD_NAMESPACES.mc);
    const extraNs = Array.from(declared, ([prefix, uri]) => ` xmlns:${prefix}="${uri}"`).join('');
    const ignorableAttr = ignorable.length > 0 ? ` mc:Ignorable="${ignorable.join(' ')}"` : '';
    return `<w:document xmlns:w="${NS_W}"${rNs}${extraNs}${ignorableAttr}><w:body>${bodyXml}</w:body></w:document>`;
}

function buildCommentsPart(commentsXml) {
    return `
  <pkg:part pkg:name="/word/comments.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml">
    <pkg:xmlData>
      ${commentsXml}
    </pkg:xmlData>
  </pkg:part>`;
}

function buildNumberingPart(numberingXml) {
    return `
  <pkg:part pkg:name="/word/numbering.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml">
    <pkg:xmlData>
      ${stripXmlDeclaration(numberingXml)}
    </pkg:xmlData>
  </pkg:part>`;
}

function buildPackage(documentXml, documentRelationshipsXml = '', extraPartsXml = '') {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="${NS_PKG}">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="${NS_REL}">
        ${REL_OFFICE_DOCUMENT}
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="${NS_REL}">
        ${documentRelationshipsXml}
      </Relationships>
    </pkg:xmlData>
  </pkg:part>${extraPartsXml}
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      ${documentXml}
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
}

/**
 * Builds a package for paragraph/document-fragment insertion.
 *
 * @param {string} paragraphXml - Paragraph OOXML content
 * @param {import('../core/types.js').DocumentFragmentOptions} [options={}] - Packaging options
 * @returns {string}
 */
export function buildDocumentFragmentPackage(paragraphXml, options = {}) {
    const {
        includeNumbering = false,
        numberingXml = null,
        appendTrailingParagraph = true,
        namespaceDeclarations = null,
        ignorablePrefixes = null
    } = options;

    const bodyXml = appendTrailingParagraph
        ? `${paragraphXml}<w:p><w:pPr></w:pPr></w:p>`
        : paragraphXml;

    const documentXml = buildWordDocument(bodyXml, true, { namespaceDeclarations, ignorablePrefixes });

    let relationshipsXml = '';
    let extraPartsXml = '';

    if (numberingXml) {
        relationshipsXml = REL_NUMBERING;
        extraPartsXml += buildNumberingPart(numberingXml);
    } else if (includeNumbering) {
        relationshipsXml = REL_NUMBERING;
        extraPartsXml += buildNumberingPart(DEFAULT_NUMBERING_XML);
    }

    return buildPackage(documentXml, relationshipsXml, extraPartsXml);
}

/**
 * Builds a minimal package containing only paragraph XML in `word/document.xml`.
 *
 * @param {string} paragraphXml - Paragraph OOXML content
 * @returns {string}
 */
export function buildParagraphOnlyPackage(paragraphXml) {
    const documentXml = buildWordDocument(paragraphXml, true);
    return buildPackage(documentXml);
}

/**
 * Builds a minimal paragraph package with comments relationship + part.
 *
 * @param {string} paragraphXml - Paragraph OOXML content
 * @param {string} commentsXml - Comments part content
 * @returns {string}
 */
export function buildParagraphCommentsPackage(paragraphXml, commentsXml) {
    const documentXml = buildWordDocument(paragraphXml, false);
    return buildPackage(documentXml, REL_COMMENTS, buildCommentsPart(commentsXml));
}

/**
 * Builds a package around caller-provided document XML, adding comments part/relationship.
 *
 * @param {string} documentXml - Document XML payload for `word/document.xml`
 * @param {string} commentsXml - Comments part content
 * @returns {string}
 */
export function buildDocumentCommentsPackage(documentXml, commentsXml) {
    return buildPackage(documentXml, REL_COMMENTS, buildCommentsPart(commentsXml));
}
