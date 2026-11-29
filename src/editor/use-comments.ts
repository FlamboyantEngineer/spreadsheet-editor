'use client';

import { type RefObject, useEffect, useEffectEvent, useState } from 'react';
import { type CellSelection, selectionAddress, selectionCells } from '../model/editing.js';
import type { WorkbookIdFactory } from '../model/extent.js';
import { findPendingSuggestion } from '../model/pending-suggestions.js';
import {
  addComment,
  addWorkbookComment,
  decideSuggestionWithOperations,
  deleteSuggestion as deletedSuggestion,
  findOpenComment,
  replyToSuggestion,
  type ReviewStamp,
  type SpreadsheetSuggestion,
} from '../model/review.js';
import { parseSpreadsheetRange } from '../model/spreadsheet-addressing.js';
import type { Workbook, Worksheet } from '../model/workbook.js';
import type { GridController } from './contracts.js';
import type { CommitOptions } from './editor-transactions.js';

interface CommentNavigation {
  workbook: Workbook;
  initialCommentId: string | undefined;
  grid: RefObject<GridController | null>;
  select: (range: CellSelection, targetSheetId?: string) => boolean;
}

/** The open thread and the composer: opening a thread selects its range (SE-REVIEW-1.1). */
function useOpenComment({ workbook, initialCommentId, grid, select }: CommentNavigation) {
  const [commentComposer, setCommentComposer] = useState(false);
  const [activeCommentId, setActiveCommentId] = useState<string | null>(null);
  function openComment(id: string) {
    const thread = workbook.comments?.find((thread) => thread.id === id);
    if (!thread) return;
    if (thread.scope === 'workbook' || thread.state === 'resolved' || thread.orphaned) {
      setActiveCommentId(thread.id);
      return;
    }
    const range = parseSpreadsheetRange(thread.range ?? '');
    if (
      range &&
      thread.sheetId &&
      !select(
        { x1: range.start.x, x2: range.end.x, y1: range.start.y, y2: range.end.y },
        thread.sheetId,
      )
    )
      return;
    setCommentComposer(false);
    setActiveCommentId(id);
    grid.current?.releaseKeyboard();
  }
  const openInitialComment = useEffectEvent((id: string) => openComment(id));
  useEffect(() => {
    // eslint-disable-next-line react-hooks/set-state-in-effect -- a host deep link opens its thread when it is given
    if (initialCommentId) openInitialComment(initialCommentId);
  }, [initialCommentId]);
  const closeVanishedComment = useEffectEvent((current: Workbook) => {
    const thread = current.comments?.find((thread) => thread.id === activeCommentId);
    if (activeCommentId !== 'draft' && (!thread || thread.state === 'resolved' || thread.orphaned))
      setActiveCommentId(null);
  });
  // A thread that leaves the workbook closes, and stays closed if an undo brings it back.
  useEffect(() => {
    // eslint-disable-next-line react-hooks/set-state-in-effect -- closes once per workbook change
    closeVanishedComment(workbook);
  }, [workbook]);
  return {
    commentComposer,
    setCommentComposer,
    activeCommentId,
    setActiveCommentId,
    openComment,
  };
}

interface CommentInputs extends CommentNavigation {
  sheet: Worksheet;
  selection: CellSelection;
  canComment: boolean;
  reviewing: boolean;
  canDecide: boolean;
  /** The reader may make suggestions, so may also delete their own pending ones. */
  canWithdraw: boolean;
  actorId: string;
  openPanel: (id: string) => void;
  focusSuggestion: (id: string) => void;
  commit: (next: Workbook, label?: string, options?: CommitOptions) => void;
  stamp: () => ReviewStamp;
  idFactory?: WorkbookIdFactory | undefined;
}

/** The workbook with a new range or workbook comment. */
function commentedWorkbook(
  workbook: Workbook,
  {
    scope,
    sheetId,
    selection,
    idFactory,
  }: {
    scope: 'range' | 'workbook';
    sheetId: string;
    selection: CellSelection;
    idFactory?: WorkbookIdFactory | undefined;
  },
  { text, meta }: { text: string; meta: ReviewStamp },
) {
  return scope === 'workbook'
    ? addWorkbookComment(workbook, text, meta)
    : addComment(workbook, { sheetId, range: selectionAddress(selection), text, idFactory }, meta);
}

function proposalAtSelection(workbook: Workbook, sheet: Worksheet, selection: CellSelection) {
  if (!workbook.suggestions?.length) return;
  const addresses = new Set(selectionCells(selection).map((cell) => cell.address));
  return findPendingSuggestion(workbook, new Map([[sheet.id, addresses]]))?.suggestion;
}

/** Comment threads and suggestion decisions: the composer, the open thread and reply drafts. */
export function useComments({
  workbook,
  sheet,
  selection,
  initialCommentId,
  canComment,
  reviewing,
  canDecide,
  canWithdraw,
  actorId,
  focusSuggestion,
  grid,
  select,
  openPanel,
  commit,
  stamp,
  idFactory,
}: CommentInputs) {
  const conversation = useOpenComment({ workbook, initialCommentId, grid, select });
  const { setCommentComposer, setActiveCommentId, openComment } = conversation;
  const [commentScope, setCommentScope] = useState<'range' | 'workbook'>('range');
  const [replyDrafts, setReplyDrafts] = useState<Record<string, string>>({});
  function beginComment() {
    if (!canComment) return;
    const proposal = reviewing && proposalAtSelection(workbook, sheet, selection);
    if (proposal) return focusSuggestion(proposal.id);
    const existing = findOpenComment(workbook, sheet.id, selectionAddress(selection));
    if (existing) {
      openComment(existing.id);
      return;
    }
    setCommentScope('range');
    setCommentComposer(true);
    setActiveCommentId('draft');
    grid.current?.releaseKeyboard();
  }
  function beginWorkbookComment() {
    if (!canComment) return;
    openPanel('comments');
    setCommentScope('workbook');
    setActiveCommentId(null);
    setCommentComposer(true);
  }
  function postComment(text: string) {
    if (!canComment) return;
    const meta = stamp();
    const target = { scope: commentScope, sheetId: sheet.id, selection, idFactory };
    const proposal =
      reviewing && commentScope === 'range' && proposalAtSelection(workbook, sheet, selection);
    const next = proposal
      ? replyToSuggestion(workbook, { id: proposal.id, text }, meta)
      : commentedWorkbook(workbook, target, { text, meta });
    commit(next, proposal ? 'Reply to suggestion' : 'Add comment', {
      historyPermission: 'comment',
    });
    setCommentComposer(false);
    if (proposal) focusSuggestion(proposal.id);
    else if (commentScope === 'range') setActiveCommentId(meta.id);
  }
  function decide(id: string, action: 'accepted' | 'rejected') {
    if (!canDecide) return;
    const options = { id, decision: action, idFactory };
    const result = decideSuggestionWithOperations(workbook, options, stamp());
    commit(result.workbook, `${action === 'accepted' ? 'Accept' : 'Reject'} suggestion`, {
      historyPermission: 'decide',
      operations: result.operations,
    });
  }
  return {
    ...conversation,
    commentScope,
    replyDrafts,
    setReplyDrafts,
    beginComment,
    beginWorkbookComment,
    postComment,
    decide,
    ...suggestionDeletion({ workbook, canWithdraw, actorId, commit }),
  };
}

/** The reader's own pending suggestions, which they may delete with their discussion (SE-REVIEW-7.2). */
function suggestionDeletion({
  workbook,
  canWithdraw,
  actorId,
  commit,
}: Pick<CommentInputs, 'workbook' | 'canWithdraw' | 'actorId' | 'commit'>) {
  const canDeleteSuggestion = (suggestion: SpreadsheetSuggestion) =>
    canWithdraw && suggestion.status === 'pending' && suggestion.author.id === actorId;
  return {
    canDeleteSuggestion,
    deleteSuggestion(id: string) {
      const suggestion = workbook.suggestions?.find((item) => item.id === id);
      if (!suggestion || !canDeleteSuggestion(suggestion)) return;
      commit(deletedSuggestion(workbook, id, actorId), 'Delete suggestion', {
        historyPermission: 'suggest',
        deletedSuggestion: id,
      });
    },
  };
}
