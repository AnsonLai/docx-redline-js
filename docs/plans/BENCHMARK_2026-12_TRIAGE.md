# neurotic_docx_bench 2026-12: generate-failure triage (0.11.3)

Triaged 2026-12-17 against the working tree (after the numbering-ID fix), from the bench's
[failure log](https://github.com/jandira-tech/neurotic_docx_bench/blob/667795f86b4dccd1585c5ad598a183638146e5db/results/redlines_0929_full/docx-redline-js-0.11.3/generate_failures.json)
(136 failures on `redline_1000`) and its adapter, `results/edition_2612/docx_redline_js.mjs` at the same commit. Every
failing pair was re-run locally on the public fixtures (Hugging Face `arthrod/neurotic_docx_bench-fixtures`).

## How the bench drives the library

The adapter does not use `openDocx` or the CLI. For each pair of **unrelated** documents (A `__vs__` B) it:

1. flattens both `document.xml` bodies to plain text (`ingestWordOoxmlToPlainText`);
2. calls `applyRedlineToOxml(baseXml, textA, textB, { generateRedlines: true })` on the **whole body**;
3. splices the returned nodes into A's body (keeping A's `sectPr`) and keeps every other part of A unchanged
   (comments, numbering, rels);
4. merges any returned numbering and calls `validateDocxPackage` on the result, which fails on **any** problem in the
   package, including problems A already had.

`openDocx().applyOperations` validates differently: it validates the input first and fails only on problems the edit
**introduced** (`subtractValidationIssueMultiset`, `document/docx-document.js`). The adapter does not.

## Results

| Bench bucket | Count | Cause | Owner |
|---|---:|---|---|
| Numbering ID collision | 31 | Fixed before this triage, by the PR named in the bench report; not part of 0.11.4 | Done |
| `comment definition has no document reference` | 32 | 31: plain-text whole-body path drops comment anchors. 1: input already has an unbalanced comment range | Adapter (see below) |
| `comments rel missing` | 24 | Input already fails: `word/comments.xml` exists with no relationship (9 distinct base files) | Input / adapter |
| `commentsExtended part exists but comments part is missing` | 16 | Input already fails: orphan `commentsExtended.xml` | Input / adapter |
| `numbering used but part missing` | 21 | 13: **library bug A** (false list item). 7: input already has `w:numPr` with no numbering part. 1: BOM | Library (13) / input (8) |
| `numbering rel missing` | 6 | Input is **ISO Strict** OOXML (`purl.oclc.org` relationship types) | Scope decision |
| Empty replacement result | 4 | 2: base `document.xml` starts with a UTF-8 BOM (library bug B, then the adapter's own parser). 2: **library bug C** (namespace loss; first blamed on a BOM) | Library (4) / adapter (BOM parse) |
| `[Content_Types].xml` parse error | 2 | Part starts with a UTF-8 BOM | Library bug B (low-level) |

**61 of the 105** non-collision failures come from base documents that fail `validateDocxPackage` before any edit.

### After the fixes (working tree, 2026-12-17)

The adapter was re-run on every failing pair against this checkout:

| Bucket | Before | Now passing | Still failing, and why |
|---|---:|---:|---|
| `numbering used but part missing` | 21 | 14 | 7: input already has `numPr` with no numbering part (adapter's absolute validation) |
| `[Content_Types].xml` parse error | 2 | 2 | none |
| Empty replacement result | 4 | 1 | 3: the base `document.xml` has a BOM and the adapter parses it itself with xmldom (one of them was also bug C, now fixed) |
| `numbering rel missing` (Strict) | 6 | 0 | The adapter uses the string API. `openDocx` now refuses these with `UNSUPPORTED_STRICT_OOXML` |
| Comment buckets | 72 | 0 | Unchanged: adapter / input (see below) |

That makes 17 of the 105 fixed by the library. Fixing the remaining 88 means changing the adapter or the input, not
the library.

### The supported path on the same inputs

Each of the 75 distinct base documents was opened with `openDocx` and given a one-paragraph edit (append " Added."):

- **60 applied** cleanly, including every base with an orphan comments part, orphan `commentsExtended`, dangling
  `numPr` and BOM-prefixed parts. The facade decodes with `TextDecoder`, which drops the BOM.
- **7 correct refusals**: 5 `AMBIGUOUS_TARGET` (the probe targeted duplicate text) and 2 `EXISTING_REVISIONS` (another
  author's tracked changes under the default policy).
- **2 safe refusals** (`REVISION_FIDELITY_VIOLATION`, document unchanged): a paragraph with a content control (SDT) and
  a comment (`52dab5bc1c_super_editor__sdt_node_comment`), and the bench's "Word tolerated orphan comment" file. See
  "Smaller gaps" below.
- **6 with nothing to edit**: 5 ISO Strict files, where `inspect()` finds **0 paragraphs** without saying why, and 1
  body that is entirely math.

For the 31 commented bases, an `openDocx` rewrite of the whole commented paragraph into unrelated text kept every comment
anchor (`commentReference` count unchanged in each case). **So comment-anchor loss happens only on the whole-body
plain-text path.**

## Library bugs found

### A. Inserted fragments that start with a number become list items (13 failures). Fixed

**Status: fixed in 0.11.4**, with tests in `tests/benchmark_2612_regressions_tests.mjs`. There were three
causes, all in the compatibility pipeline:

1. Line 0 of an inserted fragment was parsed for a marker even when visible text came before it in the paragraph.
   `processInsertionOperation` (`pipeline/patching.js`) now checks `hasVisibleContentSinceParagraphStart` first.
   Deleted text does not count.
2. The loose marker match accepted a bare number, letter or bullet glued to the following text (`"14th"`,
   `"2024-25"`). `parseInsertionLine` now accepts a zero-space marker only when it ends in `.` or `)`, so `"1.Item"`
   still works.
3. Run-aware patching of an existing list (`ReconciliationPipeline.execute`, `pipeline/pipeline.js`) bound new list lines
   to numbering-service ids but never returned the definitions. It now returns `includeNumbering` and `numberingXml`
   when the output introduces a `numId` the source did not have, as direct list generation does.

Unchanged on purpose: at a line start, a bare number followed by a space (`"2024 was …"`) is still a list marker under
the existing loose list rules. Changing that affects every plain-text list path, so it needs its own decision.

The original analysis follows.

`pipeline/patching.js` runs `parseInsertionLine` on each inserted diff fragment. When a multi-paragraph edit inserts
text **mid-sentence** that starts with a marker-like token (`"11 "`, `"1. "`, `"a. "`), line 0 of that fragment is
treated as a list marker. The paragraph is then converted to a list item ("Converted current paragraph to list item")
with a `numId` whose definition is never emitted (`includeNumbering=false`). The result is a dangling `w:numPr`, and in
Word a stray list item.

Minimal reproduction (`applyRedlineToOxml`, two paragraphs, `generateRedlines: true`):

| Original | Modified | `w:numPr` in output |
|---|---|---|
| `Title\n\nNext meeting scheduled.` | `…Next meeting 11 scheduled.` | yes (wrong) |
| same | `…Next meeting a. scheduled.` | yes (wrong) |
| same | `…Next meeting Lisa scheduled.` | no |
| one paragraph | `Next meeting 11 f, …` | no (single-paragraph text skips list detection) |

Two `openDocx` probes that split one paragraph into two (with a mid-sentence "30") did **not** reproduce it, so the
supported path is not confirmed affected. `applyRedlineToOxml` is still a public export, and the output is invalid.

**Proposed fix (small):** in the insertion loop, treat line 0 as a list line only when the insertion starts at a
paragraph start (`insertOp.startOffset` at a `PARAGRAPH_START` boundary). Lines after a `\n` keep today's behaviour.
Separately, a list conversion that allocates a `numId` must always return its numbering definitions.
Test: `tests/` reconciliation suite with the four rows above.

### B. A UTF-8 BOM breaks the string-level helpers (5 failures). Fixed

**Status: fixed in 0.11.4.** `parseOoxmlSafe` (`adapters/xml-adapter.js`) drops one leading `\uFEFF` before
parsing. Every string helper goes through it. Tests are in `tests/benchmark_2612_regressions_tests.mjs`.

`parseXmlStrictStandalone` (`services/standalone-docx-plumbing.js`) and the string ingestion helpers reject or silently
empty XML that starts with `\uFEFF`. A BOM is legal and Word writes files with one. `openDocx` is not affected because
`TextDecoder` drops the BOM. Callers who read parts with JSZip's `async('string')` (as the bench does) are.

**Proposed fix (trivial):** strip one leading `\uFEFF` in the shared parse entry point (`parseOoxmlSafe`). Test with a
BOM-prefixed `document.xml`, `[Content_Types].xml` and `document.xml.rels`.

### C. List fragments drop namespace declarations from copied paragraph properties (2 failures). Fixed

When the list route rebuilt a paragraph, it copied the source `w:pPr` as text (serialization strips `xmlns:*`) into a
package whose `w:document` declared only `w` and `r`. A source `w:pPr` with `w14:` or `mc:` attributes (the
`mcdoc` fixtures have `w14:myattr` and `mc:PreserveAttributes`) then produced unparseable output ("prefix is
non-null and namespace is null"). `extractReplacementNodesFromOoxml` returned no nodes and the operation did nothing.

**Status: fixed in 0.11.4.** `buildWordDocument` (`services/package-builder.js`) now declares every prefix
the body uses. It takes the URI from the source root's declarations, read by `sourceNamespacesFromOoxml` (`pipeline/serialization.js`)
and passed as `namespaceDeclarations` by the engine and both `index.js` list fallback wrappers, or else from Word's
conventional prefixes.
It keeps the source's `mc:Ignorable` for the prefixes it declares. Test D in
`tests/benchmark_2612_regressions_tests.mjs` covers a 2008-era `w14` URI, `mc` and a custom prefix.

The `index.js` fallback wrappers pass the source declarations too. In a probe the single-line fallback rebuilt the
paragraph properties without the custom attributes, so that route did not fail before either.

## Not library bugs (under the current contract)

- **Pre-existing package defects (48):** an orphan comments part, an orphan `commentsExtended`, `numPr` with no
  numbering part, an unbalanced comment range. Word opens these. `openDocx` already tolerates them and fails only on
  problems an edit introduces. The bench calls the absolute validator directly. **Fix in the adapter:** use `openDocx`,
  or validate the base first and compare.
- **Comment anchors lost on whole-body plain-text reconciliation (31):** the adapter turns the whole body into plain text
  and rebuilds it, which has no place to carry comment markers, then keeps A's `comments.xml`. `openDocx` keeps the
  anchors. A tool that cannot compare two documents is being used for a whole-document compare, and this is a result of
  that.

## Scope decisions

- **ISO Strict OOXML (6 failures, 5 files):** not supported. `openDocx` used to find 0 paragraphs **silently**. **Done:**
  `openDocx` (and therefore the CLI) now refuses a Strict main document with `UNSUPPORTED_STRICT_OOXML` and tells the
  user to save it in Word as a regular .docx. Strict support itself is not planned. The string-level helpers are not
  checked.
- **Document-to-document compare:** the bench measures whole-document compare, which this library does not offer
  (README: it reconciles text edits). Low compare scores and the adapter's failures above are not evidence about the
  targeted-edit workflow.

## Smaller gaps seen while triaging (safe refusals, no corruption)

- Editing a paragraph that holds a content control (SDT) and a comment duplicates text in the accepted view. The
  fidelity verifier refuses it (`REVISION_FIDELITY_VIOLATION`).
- A document with an unbalanced comment range (start with no end) is refused for a simple append (Reject All paragraph
  count check).

## Reproduction

The triage scripts are not in the repo. Re-run by fetching the failure log, `pairs.csv` and the adapter from the bench
commit above, downloading the listed `word/<path>.docx` fixtures from Hugging Face, and running the adapter's `redline()`
against `index.js` from this checkout.
