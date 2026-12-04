'use client';

import { useCallback, useEffect, useRef, useState } from 'react';
import type { VersionStoreAdapter, WorkbookVersion } from '../host/adapters.js';

export interface WorkbookVersionList {
  /** The workbook's versions, newest first. Empty until the first list answers. */
  versions: readonly WorkbookVersion[];
  loading: boolean;
  error: string | null;
  refresh: () => void;
}

const NO_VERSIONS: readonly WorkbookVersion[] = [];

/**
 * Lists a workbook's saved versions through the host's version store while `active`, such as
 * while the history pane is open, and lists them again whenever the store reports a change
 * (SE-ADAPTERS-5.1). Only the latest list request is shown.
 */
export function useWorkbookVersions(
  store: VersionStoreAdapter | undefined,
  workbookId: string | undefined,
  active: boolean,
): WorkbookVersionList {
  const [listed, setListed] = useState<{
    store: VersionStoreAdapter;
    workbookId: string;
    versions: readonly WorkbookVersion[];
    error: string | null;
  } | null>(null);
  const [loading, setLoading] = useState(false);
  const reload = useRef<(() => void) | null>(null);
  const refresh = useCallback(() => reload.current?.(), []);

  useEffect(() => {
    if (!active || !store || workbookId === undefined) return;
    let request: AbortController | undefined;
    const load = () => {
      request?.abort();
      const controller = new AbortController();
      request = controller;
      setLoading(true);
      void Promise.resolve()
        .then(() => {
          controller.signal.throwIfAborted();
          return store.list(workbookId, controller.signal);
        })
        .catch((error: unknown) => ({
          ok: false as const,
          error: { message: error instanceof Error ? error.message : 'Could not list versions.' },
        }))
        .then((result) => {
          if (controller.signal.aborted) return;
          setLoading(false);
          setListed((previous) => ({
            store,
            workbookId,
            versions: result.ok
              ? result.value
              : previous?.store === store && previous.workbookId === workbookId
                ? previous.versions
                : NO_VERSIONS,
            error: result.ok ? null : (result.error.message ?? 'Could not list versions.'),
          }));
        });
    };
    reload.current = load;

    refresh();
    const stop = store.subscribe?.(workbookId, refresh);
    return () => {
      reload.current = null;
      request?.abort();
      stop?.();
      setLoading(false);
    };
  }, [active, store, workbookId, refresh]);

  const current = listed?.store === store && listed?.workbookId === workbookId ? listed : null;
  return {
    versions: current?.versions ?? NO_VERSIONS,
    loading,
    error: current?.error ?? null,
    refresh,
  };
}
