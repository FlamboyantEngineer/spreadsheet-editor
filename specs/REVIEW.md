# Comments and suggestions

## SE-REVIEW-1 - Workbook comments

### SE-REVIEW-1.1 - Workbook comments

Version-1 workbooks may carry comment threads. Their records take the document editor's comment shape, so a host that embeds both editors stores and lists comments the same way:

- A thread has a stable `id`, a range anchor (`sheetId`, `range`) or `scope: 'workbook'`, a `state` of `'open'` or `'resolved'`, and its `entries`, the opening comment first and replies after it, oldest first.
- An entry has an `id`, an `author` that is a person id, a `createdAt` time, its plain `text`, an `editedAt` time once its text changed, and emoji `reactions` that map each emoji to the ids of the people who reacted.
- A resolved thread records `resolvedBy` (a person id) and `resolvedAt`; reopening clears both.
- A thread that discusses a suggestion names it in `suggestion`. Once the suggestion is decided, the thread is resolved and records `decision` as `{ decision: 'accept' | 'reject', suggestion, by, at }`.

Comments stay in the workbook JSON; there is no separate comment store. Records store person ids only. The editor names people through the host's `identity` adapter (`resolvePeople`), and an id the adapter does not know is shown as the id itself (SE-REVIEW-1.1). Person ids are opaque, including any embedded whitespace. The editor resolves names again when the host replaces its identity adapter. Suggestions keep their recorded author name, since they become cell provenance on acceptance.

The UI shall use shared CommentThread, CommentThreadReply, CommentComposer, Attribution and ReactionBar components. Threads support creation, replies, author-only edit/delete, reactions, resolve/reopen, open/resolved/all filtering, navigation and cell markers. Invalid imported ids, states, dates, decisions or reaction lists are rejected, and so are threads in the earlier `posts`/`resolved` shape.

The workbook and its annotations are immutable inputs; mutations return independent snapshots through `onChange`. Save/reload, JSON export and live insertion retain the data. Storage and server authorization belong to the host; no application comment API, fixed URL or browser storage is required.

Comment commands enforce the persisted limits on post text and thread entries before returning the edited workbook. Duplicate post IDs and invalid timestamps fail the originating command.

Implementation: `src/model/review.ts`, `src/editor/review-panels.tsx`, `src/editor/use-person-names.ts`, `src/engine/cell-renderer.ts`.

Verification: `src/model/review.test.ts`, `src/editor/host-integration.test.tsx`, `e2e/full-editor.spec.ts`.

## SE-REVIEW-2 - Proposals and decisions

### SE-REVIEW-2.1 - Proposals and decisions

Reviewing shall stage cell, paste, formula and formatting changes as suggestions, preserving canonical data and calculations until acceptance while privately calculating the local reviewer’s preview. Each proposal carries its author/time, original/proposed values or structural snapshots and a pending/accepted/rejected status. Decisions retain actor/time metadata. Rejection leaves data unchanged; acceptance verifies every affected baseline before applying, and reports a conflict without partial writes if data or formatting diverged. Equivalent JSON object key orderings leave the proposal and its baseline unchanged. Structural acceptance moves current comments, including comments added after the proposal, by the recorded structural operation.

Deleted anchors shall mark proposals outdated and disable acceptance. Already decided proposals cannot be applied again. The side pane shows before/after values or formatting/structure summaries, filters by decision state and navigates to affected cells. Pending proposals mark their cells. A merged cell counts each thread and each pending suggestion once, even when several covered cells belong to it. Unmerging returns each marker to its coordinate. Withdrawing a host tooltip restores the current review marker title. A structural proposal with a recorded operation marks A1 on the worksheet that operation names. Normal document tables project canonical calculated values; live spreadsheet insertions retain pending review state.

Structural proposals capture a detached command. Acceptance retains the worksheet dimensions and line identities recorded by the proposal, including lines first identified in the grid's initial viewport. Proposal creation and decisions validate the review record before returning it.

Implementation: `src/model/review.ts`, `src/model/structure.ts`, `src/editor/use-editor.ts`, `src/editor/review-panels.tsx`, `src/engine/workbook-grid.tsx`.

Verification: `src/model/review.test.ts`, `src/model/structure.test.ts`, `e2e/full-editor.spec.ts` (SE-REVIEW-2.1), `src/engine/cell-markers.test.ts`.

## SE-REVIEW-5 - Permissions and transport

### SE-REVIEW-5.1 - Permissions and transport

Reading and host read-only mode shall disable comment mutation, review decisions and canonical edits in the toolbar, formula field, context menu, panels and native grid paths. Host flags independently restrict edit/comment/suggest/decide controls; the host must enforce the same policy when persisting changes. Server calculation shall accept annotation-bearing workbooks and return exact results after accepted proposals without discarding annotations. Separate editor instances retain independent review state.

Implementation: `src/editor/contracts.ts`, `src/editor/use-editor.ts`, `src/engine/workbook-grid.tsx`, `src/model/workbook.ts`.

Verification: `e2e/full-editor.spec.ts` (SE-REVIEW-5.1, SE-REVIEW-7.1), existing independent-embedding browser test.

## SE-REVIEW-7 - Conversations and capabilities

### SE-REVIEW-7.1 - Conversations and capabilities

Ordinary comments support range or workbook scope; a new range thread must not duplicate an overlapping unresolved ordinary comment. The shared Popover renders cell discussions; the Comments pane provides compact newest-first comment/suggestion navigation with status and mine filters. `initialCommentId` and `getCommentLink` connect host deep links without fixed package URLs. Replies share drafts between views; cancel clears them. All cells in a comment range receive presentation markers. When a protected draft prevents navigation, opening another range thread keeps the current selection and discussion. Directory lookup failures fall back to the stored person ID. Suggestion discussions do not count as ordinary comment corners.

A proposal creates one linked discussion. A structural proposal opens its discussion at workbook scope. Deciding an older structural proposal still works if the discussion was never saved. Each worksheet cell can have one current pending proposal across all authors and edit types. A new proposal intersecting any reserved cell fails in full, including a proposal submitted from an older snapshot. Any reviewer, including its author, can reply in the existing discussion. The proposed values and formatting stay as submitted. Decided and outdated proposals release their cells. Separate worksheets and gaps between changed cells remain available. Earlier persisted overlapping proposals remain readable and can each be decided. The first authorized reply restores a missing discussion on a legacy pending suggestion. Deleting the final post retains the linked discussion ID for future replies. Authoring displays canonical cells; Reviewing displays only the current actor’s pending overlay. Acceptance/rejection resolves the linked thread with a decision and retains original-author provenance for accepted values. Structural proposal serialization remains readable for earlier version-1 workbooks, but the UI requires Authoring for structure, resize, merge, Save and decisions. Review-only host permissions clamp the mode accordingly. Local undo and redo follow the actor and capability of the original command. Only the posting reviewer can withdraw a pending cell proposal with Undo, and only while nobody else has replied and no author has acted. Their own replies leave withdrawal available. Undoing another person’s reply or reopening an author decision preserves the withdrawal lock. Trusted raw journal replay reproduces earlier withdrawals and amendments. A comment-only reader can undo and redo their own comment, including a range comment beyond the authored cells. A canonical edit requires Authoring. Server authorization remains the host’s responsibility.

Version-1 cell suggestions may persist `withdrawalLocked: true`. A reply from another reader or an acceptance or rejection sets it. Deleting that reply or undoing the decision retains the marker through live history and reloads. Older snapshots use their surviving discussion links, entries and decision metadata. Participation already erased from a legacy snapshot cannot be reconstructed from that snapshot.

Built-in comment entries are plain text. Host organizational mentions, group expansion, notifications, rich composers and centralized comment APIs remain integrations; hosts may replace the Comments pane.

Implementation: `src/model/review.ts`, `src/editor/review-panels.tsx`, `src/editor/use-comments.ts`.

Verification: `src/model/review.test.ts`, `src/model/proposal-withdrawal.test.ts`, `src/model/apply-operations.test.ts`, `src/editor/review-panels.test.tsx`, `src/editor/use-editor.test.ts`, `src/editor/editor-lifecycle.test.tsx`, `src/editor/history.test.ts`, `e2e/review-threads.spec.ts`, `e2e/full-editor.spec.ts`.

### SE-REVIEW-7.2 - Deleting a suggestion

The reviewer who made a pending suggestion shall be able to delete it from the "More actions" menu of its card in the Suggestions pane and of its discussion, whenever they may make suggestions and the editor is not in Reading or showing a saved version. Nobody else sees the action. Deleting removes the suggestion and its linked discussion, including other people's replies, and releases its cells. Undo brings both back. An accepted or rejected suggestion cannot be deleted. `deleteSuggestion(workbook, id, actorId)` refuses another person's or a decided suggestion. `applyWorkbookTransaction` applies a deletion recorded from an older snapshot over replies added since, and rejects it once the suggestion was decided or changed. Server authorization remains the host's responsibility.

Implementation: `src/model/suggestion-discussion.ts`, `src/model/proposal-undo.ts`, `src/model/pending-suggestions.ts`, `src/editor/use-comments.ts`, `src/editor/suggestions-panel.tsx`, `src/editor/suggestion-discussion.tsx`.

Verification: `src/model/proposal-deletion.test.ts`, `src/editor/review-panels.test.tsx`.

## SE-REVIEW-8 - Canonical input baselines

### SE-REVIEW-8.1 - Canonical input baselines

Suggested cells optionally record `beforeInputValue` and `afterInputValue`. These use the same bounded numeric metadata validation as canonical authored inputs and cannot override formulas. A canonical-only change is a cell proposal rather than a structural proposal. Local preview uses the original proposed override, and acceptance rejects a changed canonical baseline before applying any proposed cell. Replacement removes an override when the proposal contains none; formatting-only suggestions retain it. Structural changes move available suggestion anchors and canonical metadata with their cells, including decided discussions, while deleted anchors become unavailable.

Formats in authored cells and suggestion baselines share ingress validation, including supported locale/currency metadata. The caller's cell text limit also applies to proposed values. Proposed canonical inputs use the canonical-input digit budget, not the cell text limit. The same workbook limits apply to both structural snapshots. When present, the decision actor and timestamp must be valid.

Implementation: `src/model/review.ts`, `src/model/cell-format.ts`, `src/model/structure.ts`.

Verification: `src/model/host-model.test.ts` (SE-HOST-MODEL-3.1), existing `src/model/review.test.ts`.
