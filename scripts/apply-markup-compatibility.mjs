#!/usr/bin/env node
// Applies ECMA-376 Part 3 (Markup Compatibility) "ignorable" processing to OOXML parts before they are
// validated against the ECMA-376 transitional XSDs. Word writes Office extension markup such as
// w14:paraId / w14:textId and declares its namespace in mc:Ignorable; a conforming consumer that does
// not understand that namespace drops it. xmllint knows nothing about MCE, so without this step every
// real-world paragraph fails the schema check for markup the standard says to ignore.
//
// Only namespaces a document itself lists in mc:Ignorable are removed. Undeclared extension markup is
// left in place and still fails validation, so a generator that emits it without declaring it is caught.
//
// Usage: node scripts/apply-markup-compatibility.mjs <output-dir> <file.xml>...
import { mkdirSync, readFileSync, writeFileSync } from 'fs';
import { basename, join } from 'path';

const { DOMParser, XMLSerializer } = await import('@xmldom/xmldom');

const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

function ignorableNamespaces(element, inherited) {
    const value = element.getAttributeNS(NS_MC, 'Ignorable');
    if (!value) return inherited;
    const next = new Set(inherited);
    for (const prefix of value.trim().split(/\s+/)) {
        const uri = element.lookupNamespaceURI(prefix);
        if (uri) next.add(uri);
    }
    return next;
}

function strip(element, inherited) {
    const ignorable = ignorableNamespaces(element, inherited);
    for (const attr of Array.from(element.attributes)) {
        if (attr.namespaceURI === NS_MC || (attr.namespaceURI && ignorable.has(attr.namespaceURI))) {
            element.removeAttributeNode(attr);
        }
    }
    for (const child of Array.from(element.childNodes)) {
        if (child.nodeType !== 1) continue;
        if (child.namespaceURI && ignorable.has(child.namespaceURI)) {
            element.removeChild(child);
        } else {
            strip(child, ignorable);
        }
    }
}

const [outputDir, ...files] = process.argv.slice(2);
if (!outputDir || files.length === 0) {
    console.error('Usage: node scripts/apply-markup-compatibility.mjs <output-dir> <file.xml>...');
    process.exit(2);
}
mkdirSync(outputDir, { recursive: true });
for (const file of files) {
    const doc = new DOMParser().parseFromString(readFileSync(file, 'utf8'), 'application/xml');
    strip(doc.documentElement, new Set());
    writeFileSync(join(outputDir, basename(file)), new XMLSerializer().serializeToString(doc));
}
