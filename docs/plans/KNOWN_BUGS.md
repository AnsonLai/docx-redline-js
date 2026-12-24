# Known Bugs, Limitations and Maintenance Plans

This file covers intentional refusals, open defects and fixes. Section 7 lists open revision and numbering issues.
Section 8 covers Markdown reconciliation. Some operations return success even when the accepted result differs
from the requested edit.

---

## 1. Comments on Pending Deletions (`<w:del>`)

### The Scenario
Attempting to attach a comment to text that is currently marked as deleted by another reviewer (or the same reviewer), or deleting a paragraph that contains active comment anchors.

### OOXML Mechanics & Why It Is Refused
In WordprocessingML (ECMA-376 Part 1), comments are anchored to text runs via boundary markers:
```xml
<w:commentRangeStart w:id="42"/>
<w:r><w:t>commented text</w:t></w:r>
<w:commentRangeEnd w:id="42"/>
<w:r><w:commentReference w:id="42"/></w:r>
```

When text is inside a pending tracked deletion (`<w:del><w:r><w:delText>deleted text</w:delText></w:r></w:del>`), anchoring a comment to that deleted text creates severe lifecycle and schema paradoxes:

1. **Accept All Paradox (Orphaned / Dangling Definitions):**  
   If the pending deletion is accepted, all child runs and text inside `<w:del>` are removed from the document body. If comment markers were placed inside or around those deleted runs, the markers either disappear or collapse into a zero-width invalid range. Meanwhile, the corresponding comment entry in `word/comments.xml` remains defined. This produces dangling comment references or orphan definitions, which trigger Word recovery prompts and fail package validation.
2. **Reject All Ambiguity:**  
   If the deletion is rejected, the text is restored to the baseline document, but positioning and attribution of comments attached to historically rejected runs exhibit unstable or undefined behavior across different versions of Microsoft Word Desktop.

### Engine Behavior & Error Codes
- **Comment on pending deletion:** Guarded in [`services/comment-locator.js`](../../services/comment-locator.js). The locator inspects run ancestor tags; if an ancestor is `del`, it refuses with:
  ```json
  {
    "status": "error",
    "error": {
      "code": "UNSAFE_REVISION_NESTING",
      "message": "Refusing to attach comment to pending deletion."
    }
  }
  ```
- **Whole-paragraph deletion with comments:** Guarded in [`services/document-operation-mutations.js`](../../services/document-operation-mutations.js). Refuses with:
  ```json
  {
    "status": "error",
    "error": {
      "code": "COMMENTED_CONTENT_DELETE",
      "message": "Cannot delete paragraph containing active comments."
    }
  }
  ```

### Recommended Workflow for Callers
- Resolve or delete the existing comments first via `delete-comments` before deleting the containing paragraph.
- If commenting on clause removals, attach the comment to surrounding baseline text or the containing section heading rather than deleted characters.

---

## 2. Mutating or Commenting Inside Active Tracked Moves (`<w:moveFrom>` / `<w:moveTo>`)

### The Scenario
Attempting to edit, slice, format, or comment on content that is part of an unaccepted tracked move from another reviewer (e.g., text enclosed within `<w:moveFrom>` or `<w:moveTo>` blocks).

### OOXML Mechanics & Why It Is Refused
In ECMA-376, moving text is not a simple deletion followed by an insertion. Microsoft Word links moved text across two distant locations in the XML tree as a coordinated transaction:
- **Origin (Source):**
  ```xml
  <w:moveFromRangeStart w:id="10" w:name="move1"/>
  <w:moveFrom w:id="11" w:author="Reviewer" w:date="...">
    <w:r><w:t>relocated clause</w:t></w:r>
  </w:moveFrom>
  <w:moveFromRangeEnd w:id="10"/>
  ```
- **Destination (Target):**
  ```xml
  <w:moveToRangeStart w:id="12" w:name="move1"/>
  <w:moveTo w:id="13" w:author="Reviewer" w:date="...">
    <w:r><w:t>relocated clause</w:t></w:r>
  </w:moveTo>
  <w:moveToRangeEnd w:id="12"/>
  ```

The origin and destination share matching move names (`w:name`) and correlated tracking metadata.

1. **Dual-Location Parity Requirement:**  
   Microsoft Word's internal move reconciliation oracle requires the text content between `<w:moveFrom>` and `<w:moveTo>` to remain strictly identical. If a second reviewer alters text at the destination `<w:moveTo>` (e.g., editing a typo or deleting a phrase) without an identical paired mutation at the origin `<w:moveFrom>`, Word's move table corrupts: Word either unlinks the move, treats them as disconnected orphan changes, or prompts for document repair.
2. **Carrier Slicing Across Remote Trees:**  
   Applying cross-author revision slicing inside a move would require simultaneously splitting and synchronizing carriers across two completely separate subtrees in `word/document.xml`.

### Engine Behavior & Error Codes
- **Accepting / Rejecting Existing Moves (Fully Supported):**  
  The engine fully supports resolving existing moves via [`services/revision-comment-management.js`](../../services/revision-comment-management.js):
  - **Accept:** Removes `<w:moveFrom>` origin and unwraps `<w:moveTo>` destination into clean baseline text.
  - **Reject:** Unwraps `<w:moveFrom>` origin back into baseline text and removes `<w:moveTo>` destination.
- **Mutating Inside Pending Moves (Guarded & Refused):**  
  Attempting to edit or comment inside an active move fails closed in [`services/document-operation-mutations.js`](../../services/document-operation-mutations.js) and [`services/comment-locator.js`](../../services/comment-locator.js) with:
  ```json
  {
    "status": "error",
    "error": {
      "code": "UNSAFE_REVISION_NESTING",
      "message": "Refusing to mutate content with move revisions until move lifecycle is designed."
    }
  }
  ```

### Recommended Workflow for Callers
- Accept or reject prior move revisions in the document before applying new edits to the relocated sections.
- When restructuring clauses, prefer explicit insertions and deletions (or paragraph restorations via `type: 'restore'`), which provide predictable single-location lifecycles.

---

## 3. Prospective Evolution: Strict Target Resolution by Default

### Current Two-Tier Architecture (since 0.5.x, unchanged in 0.11.4)
Targeting paragraphs by plain text (e.g., `"target": "Notices"`) can be ambiguous when multiple paragraphs have identical content (repeated headers, boilerplate, empty lines, or identical table cells).

Currently, resolution behavior differs by API tier:
1. **High-Level Tier (CLI `docx-redline apply` & Node `openDocx` Facade):**  
   Defaults to **strict targeting** (`strictTargets: true`). Any duplicate target text immediately fails closed with `AMBIGUOUS_TARGET` and returns candidate diagnostics.
2. **Lower-Level Tier ([`applyOperationsToDocumentXml`](../../services/standalone-operation-runner.js)):**  
   For backwards-compatibility with earlier scripts, defaults to **permissive targeting** (`strictTargets: false`). When duplicate paragraphs match, it heuristically selects candidate #1 and emits a deprecation warning:
   ```text
   AMBIGUOUS_TARGET_HEURISTIC_USED: Target text matched <N> paragraphs; permissive resolution chose candidate 1.
   Migrate to strict targeting (e.g. strictTargets: true with paragraphId, index, occurrence, or fingerprint) before v1.0.0.
   ```

### Planned Future Direction
At an eventual major version boundary (prospective `v1.0.0`, without committing to a specific release timeline or date):
- `applyOperationsToDocumentXml` is planned to switch its default to `strictTargets: true`.
- Silent fallback to candidate #1 will be eliminated across all public APIs.
- Callers are encouraged to adopt strict target descriptors today:
  ```json
  {
    "type": "replace",
    "target": {
      "exactText": "Notices",
      "paragraphId": "1A2B3C4D",
      "occurrence": 2
    },
    "modified": "Updated Notices Clause"
  }
  ```

---

## 4. Headers and Footers

Operations edit a header or footer only when they carry `part` (see the
[knowledge base](../AGENT_KNOWLEDGE_BASE.md#headers-and-footers)). Everything below fails closed: the whole request is
refused before anything is written.

| Scenario | Why it is refused | Error code |
|---|---|---|
| A `comment`, `comment_reply` or `comment_resolve` with `part` | Word has no comments in headers or footers; an anchor there would be dropped or break the file. | `COMMENT_IN_HEADER_FOOTER` |
| An edit that would add a revision inside a field's instruction or cached result (`PAGE`, `NUMPAGES`, `DATE`, `w:fldSimple`) | Word recomputes fields. A tracked deletion inside the result leaves a stray literal after the field. | `FIELD_EDIT_REFUSED` |
| A selector that matches no part | Nothing to edit. | `PART_NOT_FOUND` |
| A selector that matches several distinct parts | Guessing would edit the wrong page. Add `section` or use the part path. | `PART_AMBIGUOUS` |

Behavior worth knowing:

- A part shared by several sections (Word's "link to previous") is one part. Editing it changes every section that uses
  it, and the result lists them in `partSections`.
- `exactText` is the whole paragraph text including field results, for example `Page 1`. Text around a field can be edited;
  the field runs are kept intact.
- Tables in headers and footers are edited like body tables.

Not supported yet:

- Creating a header or footer part that does not exist (it needs a new part, relationship, `sectPr` reference and content
  type), removing one, or changing `titlePg` / `evenAndOddHeaders`.
- Text boxes, images and drawings inside headers and footers are not inspected or edited; only their paragraph text is.
- The field guard applies only to header and footer operations. Body edits that touch a field's cached result are not
  refused the same way, so avoid targeting field text (cross-references, dates, page references) in the body.
  - **Reproduced on 0.11.3 source (2026-11-14), all returned `applied`:** changing a `REF` result ("Section 4.2" to "4.3")
    wraps the cached result in `w:del` and inserts the new text after the field's `end` mark; editing a `w:fldSimple PAGE`
    result duplicates the `w:fldSimple`, one copy holding the deletion and one the insertion; deleting a paragraph that
    holds a field deletes its text and result but leaves the `begin`, `instrText`, `separate` and `end` runs. Editing text
    around a field is fine. What Word shows after Accept All for these outputs has not been checked.
  - **Proposed fix (medium):** run the guard per operation in `services/document-operation-applier.js`, next to
    `verifyNonTextContent`, with a DOM version of `countRevisionsInsideFields` (`services/headers-footers.js`) comparing
    the savepoint with the result. Skip it when the source has no `w:fldChar` or `w:fldSimple`. Refuse with the existing
    `FIELD_EDIT_REFUSED`.
  - **Decide first:** this newly refuses edits of cross-reference, `DATE`, `PAGE`, `SEQ`, `MERGEFIELD` and field-form
    `HYPERLINK` results, any edit of a table-of-contents entry, and deleting a whole paragraph that contains a field. The
    last one would regress "delete this clause" unless deletion is made field-aware (wrap the whole field in `w:del`,
    `instrText` to `delInstrText`), which is a larger change. Real contracts are full of `REF` fields, so ship it with a
    `warn` mode like `verifyRevisionFidelity`, and consider a capability flag. `w:hyperlink` elements are not fields and
    are unaffected.

## 5. Comment Threads

| Scenario | Behavior | Error code |
|---|---|---|
| Reply to a comment whose parent has no anchor in the body | Word does not display a reply without its own markers next to the thread's, so it is refused. | `PARENT_ANCHOR_NOT_FOUND` |
| Resolve, or delete by id, a comment that does not exist | Refused; nothing is written. | `COMMENT_NOT_FOUND` |

- Resolved is thread-level (verified in Word): resolving any comment in a thread resolves the root and every reply, and a
  reply added to a resolved thread is written resolved.
- Word threads are flat. A reply to a reply joins the root thread.
- `commentsIds.xml` and `commentsExtensible.xml` are updated only when the document already has them; they are never
  created, because Word does not require them.
- A `commentsExtensible.xml` entry we add copies the comment's `w:date` as `dateUtc`. That is exact for comments written by
  this package (real UTC), but Word writes `w:date` as local time, so an entry added for a Word-authored comment that lacked
  one would carry local time labeled as UTC.
- When the last comment is deleted, `commentsExtended.xml`, `commentsIds.xml` and `commentsExtensible.xml` stay in the
  package as empty parts, with their content types and relationships. Word opens this without complaint, but the parts are
  not removed.

## 6. Package Repair

Files saved by versions before 0.8.1 can carry the wrong `commentsExtended.xml` content type
(`application/vnd.ms-word.commentsExtended+xml`), which makes Word offer to repair them.

- Every write (`apply`, `accept`, `reject`, `delete-comments`, resolving a thread) repairs it with
  `repairKnownContentTypes`. A request that changes nothing returns the original bytes, so it does not repair; there is no
  repair-only save.
- `docx-redline validate` reports the wrong type as an error and does not repair it.
- Files that were already sent on to others are unaffected until someone re-saves them with this package or with Word.

### Damaged packages

- `openDocx` refuses bytes that are not a readable ZIP archive with `INVALID_DOCX_PACKAGE` (after 0.11.4; before that the
  error had no code).
- **Still open: entry checksums are not verified.** `unzipDocx` (`document/zip-archive.js`) does not compare an entry's
  CRC-32 with the central directory. Damage that leaves the ZIP structure and the compressed stream readable opens
  without an error. Overwriting 340 bytes near the start of a fixture reproduced this on 2026-12-24. A check would also
  refuse files whose stored checksum is wrong but whose content is intact, so decide that policy first.
- A readable ZIP without `word/document.xml` opens; `inspect()` then returns `MISSING_PART`. This is intended.

## 7. Revision Fidelity Verification and Resolved Gap Bugs

### Post-apply verifier

Every tracked operation is checked after generation: Word's Reject All of the output must equal Word's Reject All of the
source (`services/revision-fidelity-verifier.js`). A violation fails closed with `REVISION_FIDELITY_VIOLATION` (disposition
`refused`, nothing written). Plans: `completed/2026-09-30-revision-fidelity-invariants.md`,
`completed/2026-10-11-pre-0.9.0-open-issues.md`. Current behavior and limits (0.11.4):

- The default mode is `enforce` (refuse). `verifyRevisionFidelity: 'warn'` applies and reports instead; `'off'` is for
  diagnosis only and the CLI agent profile rejects it (`--revision-fidelity`, capability `revision-fidelity-v1`).
- Untracked operations (`generateRedlines: false`) skip the Reject All invariants; instead `ACCEPT_NEIGHBORS` (single-target
  locality, `d045e7e`) and `UNTRACKED_CREATED_REVISION` (no new revision ids, `7cd74bd`) apply.
- Also enforced: `ACCEPT_INTENT` for plain-text `redline` with complete `modified` and the pre-commit localized-replacement
  intent check (`73d3d1b`, `7548a9e`); numbering-part existence for new `numId`s (`REJECT_NUMBERING_REFS`, `73d3d1b`); exact
  accept-first range scope (`73d3d1b`). Cost about +8-14% per operation (`427eb33`).
- `ACCEPT_NON_TEXT_CONTENT` (0.11.1, `851b03c`) applies to tracked and untracked operations: Accept All of the output must
  keep every footnote/endnote reference (by id), drawing (`w:drawing`, `w:pict`) and embedded object (`w:object`) of the
  source. Explicit deletions (empty `modified`, all-empty `modified` array, `delete`) are exempt. `w:sym` is not checked,
  because plain text carries it.

### Fixed gap bugs (do not re-report)

| Bug | Fixed in | Note |
|---|---|---|
| `1. Header` list conversion on a bare `document.xml` returned `RECEIPT_RECONCILIATION_FAILED` (still listed under 0.8.4 known issues in the released changelog) | `73c67e8` | Bare runner seeds numbering state; an aborted conversion records no receipt revisions. |
| Explicit-start / `1. Header` list conversion bound `numPr` without `w:pPrChange`, so Reject All left a numbered item | `f72f60a` | `orchestration/list-structural-fallback.js` |
| Text-to-table redline put tracked cell text in untracked rows, so Reject All kept the table | `c20f33c`, `4568ddc` | `engine/table-mode.js`; `ReconciliationPipeline.executeTableGeneration` (`pipeline/pipeline.js`) fixed in `4568ddc`. |
| Library Reject/Accept differed from Word for cell paragraph marks, deleted tables, and `pPrChange` paragraph marks | `cedc68a` | `tests/word_revision_semantics_tests.mjs` |
| Numbering helpers and inspection read `numPr`/`pStyle` from `w:pPrChange` snapshots as current | `1a3eeb6`..`1f89ae0` | `core/current-properties.js` plus usage lint |
| Lettered/roman whole-paragraph delete plus insert conversion lost `w14:paraId` and bookmarks | `1240842` | `list-format` `convert-plain` edits in place (tracked marker deletion plus `pPrChange`). |
| Literal underscore runs (`_____ (sign)`) were parsed as Markdown emphasis and shortened | 0.10.0 | CommonMark flanking rules in `pipeline/markdown-processor.js`; `structuredContent: false` is plain text. |
| Paragraphs added by a `structuredContent: false` redline still parsed inline Markdown and `#` headings | 0.11.0 | Also the table route and one-column `\| --- \|` separators. |
| A text edit dropped footnote/endnote references from Accept All while Reject All looked right (GitHub #6, #7, #8) | `851b03c` (0.11.1) | Semantic-diff placement in `engine/reconstruction-mapper.js`; bookmarks are zero-width; backstop `ACCEPT_NON_TEXT_CONTENT`. `tests/note_reference_preservation_tests.mjs` |
| Appending paragraphs after a target tracked the new last paragraph's mark, so Word's Reject All left an empty paragraph at the end of the body (add-in KB-9) | `e51bea6` (0.11.1) | The target's mark is the inserted break; the last new paragraph inherits the original mark. `tests/plain_text_paragraph_insertion_tests.mjs` |
| List regeneration of a container's last paragraph tracked the container's final mark (add-in KB-14) | `caeba20` (0.11.1) | `keepContainerFinalMarkUntracked`. `tests/container_final_mark_tests.mjs` |
| `convert-plain` turned `A. …<w:br/>B. …<w:br/>C. …` into one list item (add-in KB-11) | `851b03c` (0.11.1) | Now refused: `LIST_MARKER_UNSUPPORTED`, `reason: 'soft-break-markers'`. `tests/list_format_soft_break_tests.mjs` |
| A same-author delete or edit of a paragraph whose mark is that author's pending insertion (the original paragraph after "insert paragraphs after it") was refused with `REVISION_FIDELITY_VIOLATION` / `REJECT_PARAGRAPH_TEXT` (add-in KB-21) | 0.11.3 | The merge baseline keeps the paragraph's own text (`contentBaselineWithoutInsertedMark`, `engine/oxml-engine.js`). A deleted mark keeps its insertion (`w:ins` then `w:del`); the Reject/Accept projection removes it in both views. `tests/same_author_edit_after_inserted_mark_tests.mjs` |
| Deleting one of the author's own pending inserted paragraphs left an empty paragraph after Accept All | 0.11.3 | The emptied paragraph is removed; when it held the original paragraph's untracked mark, the previous inserted paragraph takes that mark (`removeEmptiedOwnInsertedParagraph`, `services/document-operation-mutations.js`). Same test file. |
| A text edit silently dropped pending same-author formatting (a bold `w:rPrChange`, an alignment `w:pPrChange`) from Accept All, alone or beside other pending revisions (add-in KB-19) | 0.11.3 | The same-author merge rejects text history only; `w:rPrChange` and `w:pPrChange` stay pending. Split runs get fresh revision ids. `tests/pending_same_author_run_formatting_tests.mjs` |
| Formatting a run whose formatting was already pending replaced the snapshot, so Reject All kept the first change; overlapping `format` operations in one batch failed with `RECEIPT_RECONCILIATION_FAILED` (add-in KB-18) | 0.11.3 | `snapshotAndAttachRPrChange` keeps a pending same-author snapshot and its id. `refreshRunPropertyChangeIds` no longer writes a second `w:id` attribute on a split run. Same test file. |
| Two text edits of one paragraph in one batch failed with `RECEIPT_RECONCILIATION_FAILED` | 0.11.3 | The second edit merges the first one's revisions; the first receipt stops listing the replaced ids and carries a warning (`supersedeReplacedRevisions`, `services/document-operation-applier.js`). |

The 0.11.3 rows were checked in Word 16 desktop on 2026-11-11 and 2026-11-14 (Accept All and Reject All text, paragraph
count, bold and italic; no repair prompt) with one-off scripts. They are not cases in the `test:word` lane.

### Fixed in 0.11.4

- **List fragments could silently change decimal items to bullets.** In 0.11.3, targeting First through Second
  in a decimal list with the two lines `- First\n- Second` allocated a new bullet definition even in atomic mode.
  Accept All split the numbering and Reject All restored it. Fragment edits now check the source definition.
  A warning keeps the source format and strict mode refuses the change. Use `list-format` with
  `mode: 'change-format'` for intentional conversions. See [list tests](../../tests/list_conversion_diagnostics_tests.mjs).
- **A no-op or refusal between edits left stale revision ids in earlier receipts.** Restoring a savepoint now
  updates committed receipt objects in place so a later edit removes superseded ids from both the batch and
  operation results. The [batch tests](../../tests/same_author_edit_after_inserted_mark_tests.mjs) check
  progressive execution and atomic rollback.
- **A target created by an earlier `replace` in the same batch was `TARGET_NOT_FOUND`.** The created-content rescue
  (`compileOperationBatch`, `services/operation-batch-compiler.js`) read only a caller-supplied `modified`, which a
  `replace` does not have. It now reads the compiled operation's text. A `replace` still cannot consume a capture by
  contract (`INVALID_OPERATION`); send that edit as a separate call. Test: `tests/batch_source_binding_tests.mjs`.
- **A cross-author edit that split a run with another reviewer's pending formatting failed with
  `GENERATED_OOXML_INVALID` (`DUPLICATE_REVISION_ID`).** Every piece of the split run kept the reviewer's
  `w:rPrChange` id, and the editing author's new text carried a copy of that change attributed to the reviewer. The
  slice branch of `applyRedlineToOxml` now gives each kept piece its own id and removes the reviewer's `w:rPrChange`
  from text the operation inserts (the effective formatting stays). Test: `tests/cross_author_slicing_synthetic_tests.mjs`.
- Benchmark fixes (false list items, missing list numbering, namespace loss, BOM, Strict refusal): see section 11.

### Still open

- **A superseded receipt does not say what replaced it.** When a later operation of a batch re-edits a paragraph, the
  earlier receipt keeps `finalDisposition: 'applied'`, loses the replaced ids from `revisionItems` and gets a warning.
  - **Proposed fix (small):** keep `revisionItems` as "ids live in the output" and add two optional fields to the earlier
    receipt: `supersededRevisionItems: [{ id, kind, partName }]` and `supersededBy: number[]` (later `operationIndex`
    values). Additive in `index.d.ts` and `services/standalone-operation-runner.d.ts` (`MutationReceipt`); the id
    renumbering in `document/docx-document.js` must map the new list too. `reconcileReceiptsAgainstOutput`, the CLI's
    `compactReceipt`, `services/error-recovery.js` and the example wrapper read only `revisionItems`, `committed` and
    `operationIndex`, so they need no change. A new `finalDisposition: 'superseded'` would be a breaking change; moving
    the ids to the later receipt would be wrong, because they are not in the output.
- **Another author's pending formatting blocks a text edit under `merge-same-author`.** A `w:rPrChange` or `w:pPrChange` by
  reviewer B in the target paragraph refuses author A's text edit with `EXISTING_REVISIONS`, although the two do not
  overlap. Today's way through is `existingRevisions: 'auto'` or `'slice-cross-author'`.
  - **Proposed fix (small to medium), a policy decision:** let a paragraph whose only foreign revisions are `w:rPrChange`
    and `w:pPrChange` through the default policy, leaving them untouched. Two gates raise the refusal, and both need the
    same exclusion: `services/document-operation-mutations.js` (before the engine runs) and the existing-revisions branch
    of `applyRedlineToOxml`; mirror it in `services/operation-preflight.js`. The cross-author run-split fix this depended on is done. Keep the predicate
    to run and paragraph formatting: `tests/merge_same_author_tests.mjs` pins a foreign `w:tcPrChange` as
    `EXISTING_REVISIONS`. An agent tried this on a copy of the repo: replace elsewhere, inside the run, the whole run, a
    delete, a redline and a foreign `w:pPrChange` all applied, with Reject All restoring the source and B's change
    untouched. Not applied here. `tests/pending_same_author_run_formatting_tests.mjs` ("Another author is still refused")
    would flip to success.
- **Deleting an own inserted paragraph keeps an empty paragraph when paragraph properties differ.** The emptied paragraph
  is removed when it carries the inserted mark, or when the previous inserted paragraph has identical paragraph
  properties (`removeEmptiedOwnInsertedParagraph`, `services/document-operation-mutations.js`). Otherwise the empty
  paragraph stays: Accept All shows it, Reject All is correct.
  - **When it happens:** the append route gives every new paragraph the target's properties, so they normally match. They
    differ when the target carried a pending `w:pPrChange` (the history moves to the last new paragraph only), and
    probably when it carried a `w:sectPr`. Reproduced on 0.11.3 source: a centred target with an own pending
    `w:pPrChange`, append two paragraphs, delete the last one.
  - **Proposed fix (small to medium):** on a mismatch, do what `keepContainerFinalMarkUntracked` does: attach a
    `w:pPrChange` to the previous paragraph whose snapshot is the emptied paragraph's rejected properties (its own
    `w:pPrChange` snapshot, or its properties when it has none, without `w:rPr` and `w:sectPr`), clear the previous
    paragraph's inserted mark, move any `w:sectPr` across, and remove the emptied paragraph. Keep today's behaviour when
    the previous paragraph already has its own `w:pPrChange`. Accept All then shows no empty paragraph and the previous
    paragraph keeps its own properties; Reject All restores the target's original properties. An agent hand-built that
    output and the library's Accept and Reject gave the expected result; the fix itself is not written.
- **Pending table property changes are merged to baseline by a same-author table edit.** A paragraph edit inside a cell
  never sees them (its scope is the paragraph). A Markdown-table `redline`, which passes the whole `w:tbl` to the engine,
  rejects that author's pending `w:tblPrChange`, `w:trPrChange` and `w:tcPrChange`, so Accept All loses the pending
  alignment, row or shading change. Reproduced on 0.11.3 source. No operation of this package writes these revisions;
  they come from Word.
  - **Proposed fix (small):** in `rejectTrackedChangesInOoxml` (`services/revision-comment-management.js`), make
    `_keepFormattingChanges` keep the three table kinds too, and accept them in the engine's check after the merge
    (`containsOnlyFormattingRevisions`, `core/word-xml.js`). Use a separate predicate for any cross-author gate (see
    the policy item above). Tried on a copy of the repo: the changes stayed pending and Reject All restored the source. Untested: a table
    rebuilt with rows or columns added or removed, where a kept `w:tcPrChange` could land on the wrong cell.
  - **Related:** with `existingRevisions: 'auto'`, a table edit over another author's table-level changes resolves the
    policy from the target paragraph only, so the engine refuses with `EXISTING_REVISIONS` and does not slice.
- Generated numbering ids can still collide across separate calls whose runtime context is not given the document's numbering
  (`completed/2026-10-01-consumer-reported-library-issues.md`, WP-3 residual). Since `4718c36` this is detected, not silent: merging the
  parts through `mergeNumberingParts` / `ensureNumberingArtifactsInZip` (the single merge, used by `openDocx`) throws
  `NUMBERING_ID_CONFLICT` when an incoming id exists with different content. Bare callers must pass `numberingXml` (or a shared
  `numberingIdState`) to every call; no automatic remap of already-written paragraphs is attempted (deferred as aspirational, owner decision 2026-10-11).
  - **Reproduced on 0.11.3 source (2026-11-14):** a bare `document.xml` whose paragraph already uses `numId` 1, with `{}` as
    runtime context, gets a generated list on `numId` 1, 2 and 3. Two chained bare calls both emit `<w:num>` 1 to 3 with
    different content.
  - **Proposed fix (small):** when no numbering part is supplied, derive the id floor from the document. In
    `services/batch-operation-orchestrator.js` (where `numberingIdState` is seeded), scan `w:numId/@w:val` in the document,
    including `w:pPrChange` snapshots, and pass `minId: max + 1` to `createDynamicNumberingIdState`. Pass it as `minId`, not
    as used ids: `checkNumberingBinding` treats used ids as valid bindings, which would weaken
    `PARAGRAPH_NUMBERING_NOT_FOUND`. This also covers chained calls that feed the output forward. Abstract ids have no
    source to read, so the same floor is a heuristic. Test: extend `tests/generated_bullet_numbering_collision_tests.mjs`.
    Callers that expect a generated `numId` of 1 in a document that already has lists would see a different id.

## 8. Consumer-Reported Markdown Reconciliation Hazards

The literal-underscore hazard reported here was fixed in 0.10.0 (see the fixed table in section 7).

### Copied Markdown in a multi-paragraph range

In 0.11.3, passing `**literal**\nOld tail` as the original text and changing only the tail could turn the first
paragraph into bold text and drop its literal asterisks. This affected both the fragment API and targeted document
operations spanning several paragraphs.

Since 0.11.4 the edit is refused with `UNCHANGED_PARAGRAPH_MARKDOWN` when inline preprocessing changes a line also
present in the original multi-paragraph range. It compares whole lines, including copied lines shifted by insertions.
An intentional repetition of the same Markdown can also trigger the guard. Narrow the edit to the changed paragraphs
or apply formatting separately. A single target inside a larger document remains supported.
See [range safety tests](../../tests/range_markdown_safety_tests.mjs).

## 9. Repeat-edit coverage and suggested test work

[The portable matrix](../../tests/repeat_edit_matrix_tests.mjs) covers 168 cases, including body and final
paragraphs, same and different authors, revision policies, overlapping formatting, appends, edits and deletions.
[The desktop Word check](../../scripts/word-com-repeat-edits.ps1) runs 12 staged cases. Word 16 passed both
Accept All and Reject All on 2026-12-12, including text, bold, italic, alignment and zero remaining revisions.
See [Testing](../TESTING.md) for commands.

Further coverage could combine comment anchors, list formatting and mixed pending revisions in the same paragraph.

### Body field cases

Before deciding on the body field guard (section 4), pin today's behaviour and learn what Word does with it:

- Library suite: the three reproduced shapes (edit a `REF` result, edit a `w:fldSimple PAGE` result, delete a paragraph
  that holds a field) plus an edit next to a field, asserting the current output shape, so a later guard changes the
  assertions on purpose.
- Word lane: the same four as fixtures, recording the text after Accept All and Reject All and after updating fields
  (`Fields.Update`). That shows whether today's output leaves a stray literal or a broken field, which is the evidence
  the guard decision needs.

## 10. GitHub workflow maintenance

The November 2026 nightly Validation runs failed on missing corpus files, transitional schema errors and incomplete PDF
conversion. Fixed by PR #10 (merged 2026-12-18); nightly Validation and CI have passed since.

- CI fetches the four pinned SuperDoc corpus documents that `bullet_mix_transform_tests` and
  `multilevel_bullet_tests` read.
- Schema validation first applies Markup Compatibility processing (`scripts/apply-markup-compatibility.mjs`): markup in
  namespaces a part lists in `mc:Ignorable` is dropped, as a conforming consumer does. Undeclared extension markup still
  fails. The paragraph mark revision now precedes the mark's formatting, and the content control fixture uses schema order.
- LibreOffice converts in batches of 50; one call silently stops after about 248 files.
- A parallel local version of the same fix (batches of 32, `scripts/prepare-transitional-xsd.mjs`) was dropped in
  favour of PR #10 on 2026-12-20; only its extra `setParagraphPropertiesMarkRevision` ordering test was kept. Its
  per-file "missing PDF" reporting could still be ported; it is cosmetic.

## 11. Benchmark triage, neurotic_docx_bench 2026-12

Full write-up: [BENCHMARK_2026-12_TRIAGE.md](BENCHMARK_2026-12_TRIAGE.md). Most of the 105 remaining failures come from the
bench's adapter (whole-body plain-text compare of unrelated documents, then absolute package validation) or from input
packages that were already invalid. `openDocx` handles those inputs.

Fixed in 0.11.4 (17 of the 105): false list items from marker-like inserted text, missing numbering
definitions from run-aware list patching, undeclared namespace prefixes in rebuilt list fragments, UTF-8 BOM handling
in the string helpers, and a named
`UNSUPPORTED_STRICT_OOXML` refusal for ISO Strict documents (Strict support itself is not planned).

Still open (a decision, not a defect):

- **At a line start, a bare number followed by a space (`"2024 was …"`) is a list marker** under the loose list rules.
  This is existing behaviour and was left alone. Changing it affects every plain-text list path.
