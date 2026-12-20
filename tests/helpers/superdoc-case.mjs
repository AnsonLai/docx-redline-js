import { readFileSync } from 'node:fs';
import { unzipEntries } from '../../scripts/lib/zip-reader.mjs';

// The corpus is opt-in. Only an absent file can skip a case. Read errors,
// corrupt archives, missing parts and assertion failures still fail the suite.
export async function runSuperdocCase(id, testCase) {
    let bytes;
    try {
        bytes = readFileSync(`tmp/superdoc-corpus/${id}.docx`);
    } catch (error) {
        if (error.code !== 'ENOENT') throw error;
        console.log(`SKIP: ${testCase.name} needs npm run corpus:fetch:superdoc -- --id ${id}`);
        return;
    }
    await testCase(unzipEntries(bytes).get('word/document.xml').toString('utf8'));
}
