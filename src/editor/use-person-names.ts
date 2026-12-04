'use client';

import { useCallback, useEffect, useMemo, useState } from 'react';
import type { EditorPerson, IdentityAdapter } from '../host/adapters.js';
import { isString } from '../model/decoding.js';
import type { ReviewActor, SpreadsheetComment } from '../model/review.js';

const NO_NAMES: ReadonlyMap<string, string> = new Map();
const NO_PEOPLE: readonly (string | null)[] = [];

/**
 * Names the people who wrote, resolved or reacted to the workbook's comments, and the `others`
 * the editor shows, such as the authors of saved versions. Comments and versions store person ids
 * only; the host's identity adapter resolves them, and an id it does not know stands for itself
 * (SE-REVIEW-1.1).
 */
export function usePersonNames(
  identity: IdentityAdapter | undefined,
  {
    comments,
    actor,
    others = NO_PEOPLE,
  }: {
    comments: readonly SpreadsheetComment[] | undefined;
    actor: ReviewActor;
    others?: readonly (string | null)[] | undefined;
  },
): (id: string) => string {
  const [cache, setCache] = useState<{
    identity: IdentityAdapter;
    names: ReadonlyMap<string, string>;
  } | null>(null);
  const names = cache && cache.identity === identity ? cache.names : NO_NAMES;
  const wanted = useMemo(() => {
    const ids = new Set<string>();
    for (const thread of comments ?? []) {
      for (const entry of thread.entries) {
        ids.add(entry.author);
        for (const people of Object.values(entry.reactions ?? {}))
          people.forEach((id) => ids.add(id));
      }
      if (thread.resolvedBy) ids.add(thread.resolvedBy);
    }
    for (const id of others) if (id) ids.add(id);
    ids.delete(actor.id);
    return [...ids].filter((id) => !names.has(id)).sort();
  }, [comments, others, actor.id, names]);
  const key = wanted.length ? JSON.stringify(wanted) : '';

  useEffect(() => {
    if (!identity || !key) return;
    let current = true;
    const parsed: unknown = JSON.parse(key);
    const ids = Array.isArray(parsed) ? parsed.filter(isString) : [];
    function accept(people: readonly EditorPerson[]) {
      if (!current || !identity) return;
      const resolved = new Map<string, string>();
      for (const { id, name } of people) if (!resolved.has(id)) resolved.set(id, name);
      const next = new Map(names);
      for (const id of ids) next.set(id, resolved.get(id) ?? id);
      setCache({ identity, names: next });
    }
    void Promise.resolve()
      .then(() => (current ? identity.resolvePeople(ids) : []))
      .then(accept, () => accept([]));
    return () => {
      current = false;
    };
  }, [identity, key, names]);

  return useCallback(
    (id: string) => (id === actor.id ? actor.name : (names.get(id) ?? id)),
    [actor, names],
  );
}
