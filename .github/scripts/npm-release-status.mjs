#!/usr/bin/env node
// Checks whether this checkout's package.json version is on the npm registry.
// Used by .github/workflows/publish.yml; not part of the published package.
//
//   node .github/scripts/npm-release-status.mjs check              one look; sets output published=true|false
//   node .github/scripts/npm-release-status.mjs wait [--minutes N]   poll until the version appears, else fail
//   node .github/scripts/npm-release-status.mjs verify [--minutes N] poll, then require every bin entry
//
// The registry is read directly (no npm cache). A fresh publish can take several minutes to appear.
import { appendFileSync, readFileSync } from 'node:fs';

const [mode = 'check', ...args] = process.argv.slice(2);
if (!['check', 'wait', 'verify'].includes(mode)) {
    console.error(`Unknown mode "${mode}". Use check, wait or verify.`);
    process.exit(2); // Nothing is fetched yet, so exiting here is safe.
}
const minutesFlag = args.indexOf('--minutes');
const minutes = minutesFlag >= 0 ? Number(args[minutesFlag + 1]) : (mode === 'check' ? 0 : 20);
const intervalMs = Number(process.env.NPM_STATUS_INTERVAL_MS) || 30_000;

const pkg = JSON.parse(readFileSync('package.json', 'utf8'));
const spec = `${pkg.name}@${pkg.version}`;
const registry = (process.env.NPM_REGISTRY_URL || 'https://registry.npmjs.org').replace(/\/+$/, '');
const packageUrl = `${registry}/${pkg.name.replace('/', '%2f')}`;
const expectedBins = typeof pkg.bin === 'string'
    ? [pkg.name.split('/').pop()]
    : Object.keys(pkg.bin || {});

const setOutput = (name, value) => {
    if (process.env.GITHUB_OUTPUT) appendFileSync(process.env.GITHUB_OUTPUT, `${name}=${value}\n`);
};
const summary = line => {
    console.log(line);
    if (process.env.GITHUB_STEP_SUMMARY) appendFileSync(process.env.GITHUB_STEP_SUMMARY, `${line}\n`);
};
const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));

/** @returns {Promise<{ manifest: any, latest: string | undefined } | null>} null when the version is not listed. */
async function lookUp() {
    const response = await fetch(packageUrl, { headers: { accept: 'application/json', 'cache-control': 'no-cache' } });
    if (response.status === 404) return null;
    if (!response.ok) throw new Error(`registry answered HTTP ${response.status}`);
    const document = await response.json();
    const manifest = document.versions?.[pkg.version];
    return manifest ? { manifest, latest: document['dist-tags']?.latest } : null;
}

async function poll() {
    const deadline = Date.now() + minutes * 60_000;
    for (;;) {
        try {
            const found = await lookUp();
            if (found) return found;
            console.log(`${spec} is not on the registry yet.`);
        } catch (error) {
            console.log(`Registry lookup failed (${error.message}); retrying.`);
        }
        if (Date.now() + intervalMs > deadline) return null;
        await sleep(intervalMs);
    }
}

// Exit codes go through process.exitCode: process.exit() while fetch keeps sockets open can abort Node on Windows.
function report(found) {
    setOutput('published', found ? 'true' : 'false');
    if (!found) {
        if (mode === 'check') {
            console.log(`${spec} is not published; this run will publish it.`);
            return 0;
        }
        const hint = mode === 'wait'
            ? 'This repository publishes by hand: run `npm publish --access public` from the tagged commit, then re-run this job. '
                + 'To let the workflow publish instead, register publish.yml as the package\'s trusted publisher on npmjs.com '
                + 'and set the repository variable NPM_TRUSTED_PUBLISHING to true (see .github/RELEASING.md).'
            : 'The publish step reported success, but the registry does not list the version.';
        console.log(`::error title=${spec} not on npm::${spec} did not appear on ${registry} within ${minutes} minutes. ${hint}`);
        return 1;
    }
    summary(`${spec} is on the registry (dist-tag latest: ${found.latest ?? 'none'}).`);
    if (mode !== 'verify') return 0;

    const publishedBins = Object.keys(found.manifest.bin || {});
    const missingBins = expectedBins.filter(name => !publishedBins.includes(name));
    if (missingBins.length > 0) {
        console.log(`::error title=Missing CLI entry::${spec} was published without bin entries: ${missingBins.join(', ')}.`);
        return 1;
    }
    summary(`Bin entries present: ${publishedBins.join(', ') || 'none expected'}.`);
    if (found.latest !== pkg.version) {
        console.log(`::warning title=Not latest::The latest dist-tag points to ${found.latest}, not ${pkg.version}.`);
    }
    return 0;
}

process.exitCode = report(await poll());
