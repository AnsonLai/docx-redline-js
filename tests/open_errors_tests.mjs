/**
 * Errors thrown while opening a package: a stable code, the original message, and the same recovery envelope as errors
 * in operation results, from every entry point (openDocx, unzipDocx, the package revision token and the CLI).
 */
import './setup-xml-provider.mjs';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { openDocx } from '../index.js';
import { computePackageRevisionToken, openDocx as openDocxNode } from '../node/index.js';
import { executeCli } from '../node/cli.js';
import { unzipDocx } from '../document/zip-archive.js';
import { normalizeErrorWithRecovery } from '../services/error-recovery.js';
import { buildZip } from '../scripts/lib/minimal-zip.mjs';

const source = new Uint8Array(await readFile(new URL('./fixtures/paragraph-boundaries/split-middle-rejected.docx', import.meta.url)));
const thrown = fn => {
    try { fn(); } catch (error) { return error; }
    return assert.fail('expected an error');
};
const assertEnvelope = (error, code, label) => {
    assert.ok(error instanceof Error, label);
    assert.equal(error.code, code, label);
    assert.equal(error.stage, 'open', label);
    assert.equal(error.category, 'manual_document_resolution', label);
    assert.deepEqual(error.recovery, {
        action: 'manual_resolution',
        sameArgumentsSafe: false,
        requiresReinspection: false,
        requiresUserAuthorization: false
    }, label);
    // Hosts that already normalize thrown errors get the same envelope.
    const normalized = normalizeErrorWithRecovery(error);
    assert.equal(normalized.code, code, label);
    assert.equal(normalized.message, error.message, label);
    assert.deepEqual(normalized.recovery, error.recovery, label);
};

const missingEnd = /^Invalid DOCX: ZIP end record not found\.$/;
const corrupt = {
    'non-zip': [new TextEncoder().encode('This is a plain text file, not a Word document.'), missingEnd],
    empty: [new Uint8Array(), missingEnd],
    'truncated in the middle': [source.subarray(0, source.length >> 1), missingEnd],
    'missing the last bytes': [source.subarray(0, source.length - 5), missingEnd],
    // The end record survives, but the bytes it points to are gone.
    'missing the start': [source.subarray(200), /^Invalid DOCX: /]
};
for (const [label, [bytes, message]] of Object.entries(corrupt)) {
    for (const [entry, open] of Object.entries({ openDocx, openDocxNode, unzipDocx, computePackageRevisionToken })) {
        const error = thrown(() => open(bytes));
        assertEnvelope(error, 'INVALID_DOCX_PACKAGE', `${entry}: ${label}`);
        assert.match(error.message, message, `${entry}: ${label}`);
    }
}

// A decompression failure reports the library code, not the inflater's own numeric one, and keeps its message.
{
    const bytes = new Uint8Array(buildZip([{ name: 'a.xml', data: 'A' }]));
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const central = view.getUint32(bytes.length - 22 + 16, true);
    const payload = 30 + view.getUint16(26, true) + view.getUint16(28, true);
    view.setUint16(central + 10, 8, true); // claim DEFLATE
    bytes[payload] = 0x07; // reserved block type
    const error = thrown(() => openDocx(bytes));
    assertEnvelope(error, 'INVALID_DOCX_PACKAGE', 'inflate');
    assert.match(error.message, /"a\.xml" could not be decompressed \(.+\)/);
    assert.ok(error.cause);
}

// Strict documents carry the envelope too.
{
    const strict = buildZip([{
        name: 'word/document.xml',
        data: '<w:document xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"><w:body/></w:document>'
    }]);
    assertEnvelope(thrown(() => openDocx(strict)), 'UNSUPPORTED_STRICT_OOXML', 'strict');
}

// Wrong argument types stay a plain TypeError: that is a caller bug, not a bad document.
assert.ok(thrown(() => openDocx(null)) instanceof TypeError);
assert.equal(openDocx(source).inspect().paragraphs.length, 1);

// The CLI reports the code instead of CLI_FAILED.
{
    const directory = await mkdtemp(path.join(tmpdir(), 'docx-open-errors-'));
    try {
        const file = path.join(directory, 'broken.docx');
        await writeFile(file, 'not a zip');
        const result = await executeCli(['inspect', file]);
        assert.equal(result.exitCode, 2);
        assert.equal(result.error.code, 'INVALID_DOCX_PACKAGE');
        assert.equal(result.error.recovery.action, 'manual_resolution');
    } finally {
        await rm(directory, { recursive: true, force: true });
    }
}

console.log('PASS: open errors');
