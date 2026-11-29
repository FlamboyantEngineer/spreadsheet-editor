'use client';

import { type RefObject, useRef } from 'react';
import type { HostResult, WorkbookVersion } from '../host/adapters.js';
import type { Workbook } from '../model/workbook.js';
import type { SpreadsheetEditorProps } from './contracts.js';
import type { ViewedVersion } from './editor-core.js';
import type { WorkbookVersionList } from './use-workbook-versions.js';

/** What version actions need from the editor. */
interface VersionContext {
  commitDraft: () => Workbook;
  capture: () => () => void;
  flush: () => Promise<void>;
  props: () => SpreadsheetEditorProps;
  alive: RefObject<boolean>;
  setNotice: (message: string | null) => void;
}

/**
 * Commits the active cell edit and saves every change made so far, so a version action never
 * leaves an edit behind. Throws when an edit stays unsaved.
 */
async function settleChanges({ capture, commitDraft, flush, props }: VersionContext) {
  const content = commitDraft();
  const assertCurrent = capture();
  const current = props().session;
  if (current?.status().dirty || current?.status().phase === 'saving') {
    await flush();
    if (current.status().dirty)
      throw new Error('Changes are not saved. Save or discard them first.');
  }
  return { content, assertCurrent };
}

/** Runs a version action, showing its failure as a notice. Resolves whether it succeeded. */
async function versionAction(
  { alive, setNotice }: VersionContext,
  action: () => Promise<void>,
  fallback: string,
) {
  try {
    await action();
    return true;
  } catch (error) {
    if (alive.current) setNotice(error instanceof Error ? error.message : fallback);
    return false;
  }
}

function versionStore(
  props: () => SpreadsheetEditorProps,
  capability: 'history' | 'saveVersion' | 'edit',
) {
  const { versions, workbookId, capabilities } = props();
  if (capabilities?.[capability] === false)
    throw new Error('The current permissions do not allow this version action.');
  if (!versions || workbookId === undefined) throw new Error('This workbook has no versions.');
  return { versions, workbookId };
}

function unwrap<T>(result: HostResult<T>, fallback: string): T {
  if (!result.ok) throw new Error(result.error.message ?? fallback);
  return result.value;
}

/** Saves pending changes unless a version is shown, then loads `version`'s content. */
async function loadVersion(context: VersionContext, version: WorkbookVersion, viewing: boolean) {
  if (!viewing) (await settleChanges(context)).assertCurrent();
  const { versions, workbookId } = versionStore(context.props, 'history');
  const assertCurrent = context.capture();
  const content = unwrap(
    await versions.load(workbookId, version.revision),
    'Could not open the version.',
  );
  assertCurrent();
  versionStore(context.props, 'history');
  return { version, content, store: versions, workbookId };
}

/** Saves pending changes, then saves the workbook as a new version named `label`. */
async function createVersion(context: VersionContext, label: string | null) {
  const { content, assertCurrent } = await settleChanges(context);
  assertCurrent();
  const { versions, workbookId } = versionStore(context.props, 'saveVersion');
  if (!versions.create) throw new Error('This workbook cannot save versions.');
  unwrap(await versions.create(workbookId, { content, label }), 'Could not save the version.');
}

async function renameStoredVersion(
  context: VersionContext,
  version: WorkbookVersion,
  label: string | null,
) {
  const { versions, workbookId } = versionStore(context.props, 'saveVersion');
  if (!versions.rename) throw new Error('This workbook cannot rename versions.');
  const renamed = unwrap(
    await versions.rename(workbookId, version.revision, label),
    'Could not rename the version.',
  );
  return { renamed, store: versions, workbookId };
}

/** Saves pending changes unless a version is shown, then restores `version` and reloads. */
async function restoreStoredVersion(
  context: VersionContext,
  version: WorkbookVersion,
  viewing: boolean,
) {
  if (!viewing) (await settleChanges(context)).assertCurrent();
  const { versions, workbookId } = versionStore(context.props, 'edit');
  if (!versions.restore) throw new Error('This workbook cannot restore versions.');
  const assertCurrent = context.capture();
  unwrap(await versions.restore(workbookId, version.revision), 'Could not restore the version.');
  assertCurrent();
  await context.props().session?.takeStored();
}

/** Opening, saving, renaming and restoring saved versions (SE-ADAPTERS-5). */
export function useVersionActions({
  viewedVersion,
  setViewedVersion,
  versionList,
  ...context
}: VersionContext & {
  viewedVersion: ViewedVersion;
  setViewedVersion: (next: ViewedVersion | ((viewed: ViewedVersion) => ViewedVersion)) => void;
  versionList: WorkbookVersionList;
}) {
  const { alive, setNotice } = context;
  const versionRequest = useRef(0);
  /** Saves pending changes, then shows `version` read-only in place of the workbook. */
  function openVersion(version: WorkbookVersion) {
    const request = ++versionRequest.current;
    return versionAction(
      {
        ...context,
        setNotice: (message) => {
          if (request === versionRequest.current) setNotice(message);
        },
      },
      async () => {
        const loaded = await loadVersion(context, version, !!viewedVersion);
        if (alive.current && request === versionRequest.current) {
          setNotice(null);
          setViewedVersion(loaded);
        }
      },
      'Could not open the version.',
    );
  }
  function returnToCurrent() {
    versionRequest.current++;
    setViewedVersion(null);
  }
  function saveVersion(label: string | null) {
    return versionAction(
      context,
      async () => {
        await createVersion(context, label);
        versionList.refresh();
      },
      'Could not save the version.',
    );
  }
  function renameVersion(version: WorkbookVersion, label: string | null) {
    return versionAction(
      context,
      async () => {
        const { renamed, store, workbookId } = await renameStoredVersion(context, version, label);
        if (alive.current)
          setViewedVersion((viewed) =>
            viewed?.store === store &&
            viewed.workbookId === workbookId &&
            viewed.version.revision === renamed.revision
              ? { ...viewed, version: renamed }
              : viewed,
          );
        versionList.refresh();
      },
      'Could not rename the version.',
    );
  }
  /** Makes `version` the workbook's current content and returns to it. */
  function restoreVersion(version: WorkbookVersion) {
    const request = ++versionRequest.current;
    return versionAction(
      context,
      async () => {
        await restoreStoredVersion(context, version, !!viewedVersion);
        if (alive.current && request === versionRequest.current) returnToCurrent();
        versionList.refresh();
      },
      'Could not restore the version.',
    );
  }
  return { openVersion, returnToCurrent, saveVersion, renameVersion, restoreVersion };
}
