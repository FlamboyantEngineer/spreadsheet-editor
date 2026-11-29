'use client';

import { Button } from '@flamboyantengineer/ui-components/button';
import { CommentComposer } from '@flamboyantengineer/ui-components/comment-composer';
import { replyToSuggestion } from '../model/review.js';
import { linkedThread } from '../model/suggestion-discussion.js';
import { ThreadCard } from './comment-thread-card.js';
import { SuggestionCard, SuggestionsPanel } from './suggestions-panel.js';
import type { SpreadsheetEditorController } from './use-editor.js';

/** A conflicting cell edit opens its original discussion without navigating away from the draft. */
export function SuggestionWorkspace({ editor: e }: { editor: SpreadsheetEditorController }) {
  const suggestion = e.workbook.suggestions?.find((item) => item.id === e.suggestionDiscussion);
  if (!suggestion) return <SuggestionsPanel editor={e} />;
  const thread = linkedThread(e.workbook, suggestion);
  return (
    <div className="se-suggestions" aria-label="Suggestion discussion">
      <Button size="sm" onPress={() => e.setSuggestionDiscussion(null)}>
        All suggestions
      </Button>
      <SuggestionCard editor={e} suggestion={suggestion} showDiscussion={false} />
      {thread ? (
        <ThreadCard editor={e} thread={thread} threadId="" showProposal={false} />
      ) : (
        e.canComment &&
        suggestion.status === 'pending' &&
        !suggestion.outdated && (
          <CommentComposer
            label="Reply to suggestion"
            submitLabel="Post reply"
            onSubmit={(text) =>
              e.attempt(() =>
                e.commit(
                  replyToSuggestion(e.workbook, { id: suggestion.id, text }, e.stamp()),
                  'Reply to suggestion',
                  { historyPermission: 'comment' },
                ),
              )
            }
          />
        )
      )}
    </div>
  );
}
