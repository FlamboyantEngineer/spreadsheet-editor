import type { EditorCore } from './editor-core.js';

/** What a chrome command may return: whether it acted, or a promise of that. */
type ChromeResult = boolean | void | Promise<boolean | void>;
export type ChromeAction = () => ChromeResult;

/** Runs a chrome command, showing a thrown or rejected failure as a notice. */
export function attemptAction(core: EditorCore, action: ChromeAction) {
  try {
    void Promise.resolve(action()).catch((cause: unknown) =>
      core.setNotice(cause instanceof Error ? cause.message : 'The action failed.'),
    );
  } catch (error) {
    core.setNotice(error instanceof Error ? error.message : 'The action failed.');
  }
}
