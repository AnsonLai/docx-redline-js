# Releasing @ansonlai/docx-redline-js

Releases are published to npm by hand. GitHub Actions then checks what reached the registry.

## Workflows

- `.github/workflows/ci.yml`
  - Runs on pull requests and on pushes to `master` (and `main`), on Node 20, 22 and 24.
  - Executes `npm ci`, `npm run test:isolation`, `npm test` and `npm run build`.
- `.github/workflows/publish.yml`
  - Runs when a `v*` tag is pushed, when a GitHub Release is published (not a prerelease), or by hand with a tag.
  - Checks that the tag matches the `package.json` version (`vX.Y.Z`).
  - By default it does not publish. It waits up to 20 minutes for the version to appear on npm, then verifies it:
    the version is listed, every `bin` entry (the `docx-redline` CLI) is present, and `latest` points to it (a
    warning otherwise). If the version never appears, the run fails with instructions.
  - With trusted publishing enabled (below), a version that is not on npm yet is built, tested and published by the
    workflow, then verified the same way.
  - A tag push and the Release made from it start two runs. They are serialized; the second finds the version and
    only verifies it.
- `.github/workflows/validation.yml`: nightly and manual schema, LibreOffice and corpus checks. It does not publish.

## Release steps (example: 0.11.4)

1. Check npm auth: `npm whoami`. If unauthorized: `npm logout`, `npm login --auth-type=web`, `npm whoami`.
2. Preflight on the release commit: `npm ci`, `npm run test:isolation`, `npm test`, `npm run build`,
   `npm pack --dry-run`.
3. Bump the version without a tag: `npm version patch --no-git-tag-version` (or `minor` / `major`).
4. Commit and tag: `git add package.json package-lock.json`, `git commit -m "release: v0.11.4"`, `git tag v0.11.4`.
5. Publish: `npm publish --access public`. npm can take a few minutes to list the new version.
6. Push: `git push`, then `git push --tags`. The Publish workflow starts and waits for the version.
7. Optionally create the GitHub Release from the tag.
8. Check: `npm view @ansonlai/docx-redline-js version`, or the Publish run's summary.

If the Publish run fails because the version never appeared, publish it (step 5) and re-run the failed job.

## Optional: let the workflow publish (npm trusted publishing)

1. On npmjs.com, open the package settings, then Trusted Publisher, and add GitHub Actions with repository
   `AnsonLai/docx-redline-js` and workflow filename `publish.yml` (no environment).
2. In the GitHub repository settings, add the Actions variable `NPM_TRUSTED_PUBLISHING` with the value `true`.
3. Release as above but skip step 5: pushing the tag publishes, with provenance.

No `NPM_TOKEN` secret is used. Without step 1, a workflow publish fails with `E404` from the registry, as the
v0.11.4 tag run did.

## Safeguards

- CI never publishes.
- The Publish workflow publishes only when `NPM_TRUSTED_PUBLISHING` is `true`, and only a version that is not on npm.
- A tag/version mismatch fails the run before anything is installed.
- The release job restores no dependency cache.
