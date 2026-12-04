import {
  assertExternalCalculationSnapshot,
  type ExternalCalculationSnapshot,
} from '../calculation/publication.js';
import { isString } from '../model/decoding.js';
import { equal } from '../model/operation-delta.js';
import type { Workbook } from '../model/workbook.js';
import type { InsertionOptions } from './insertion.js';
import { createDocumentTable, type DocumentTableInsertion } from './table-capture.js';

/** Opaque source identity and host-authoritative revision, independent of storage/transport. */
export interface SpreadsheetSourceReference {
  id: string;
  revision: string;
}
export interface LinkedSpreadsheetInsertion {
  kind: 'linked-spreadsheet';
  schemaVersion: 1;
  source: SpreadsheetSourceReference;
  sheetId: string;
  range: string;
  workbook: Workbook;
  publication: ExternalCalculationSnapshot;
  /** Deterministic read-only/print rendering captured with this exact source revision. */
  table: DocumentTableInsertion;
}

/** Never invokes a calculator. Missing/stale/non-ready authoritative values reject capture. */
export function createLinkedSpreadsheetInsertion(
  workbook: Workbook,
  publication: ExternalCalculationSnapshot,
  options: Omit<InsertionOptions, 'mode'> & { source: SpreadsheetSourceReference },
): LinkedSpreadsheetInsertion {
  const { id, revision } = options.source;
  if (!isString(id) || !id || !isString(revision) || !revision)
    throw new TypeError('A linked spreadsheet requires a source identity and revision.');
  assertExternalCalculationSnapshot(publication, workbook);
  if (
    publication.status !== 'ready' ||
    !publication.result ||
    Object.values(publication.cellStates ?? {}).some((state) => state !== 'ready')
  )
    throw new Error('A linked spreadsheet requires ready authoritative results.');
  const table = createDocumentTable(workbook, publication.result, options);
  return {
    kind: 'linked-spreadsheet',
    schemaVersion: 1,
    source: { ...structuredClone(options.source), id, revision },
    sheetId: table.sheetId,
    range: table.range,
    workbook: structuredClone(workbook),
    publication: structuredClone(publication),
    table,
  };
}

/** Newly resolved host data for an explicit refresh of a linked spreadsheet. */
export interface LinkedSpreadsheetUpdate {
  workbook: Workbook;
  publication: ExternalCalculationSnapshot;
  source: SpreadsheetSourceReference;
  /** The revision the current insertion captured; a different one rejects the refresh. */
  expectedRevision: string;
  display?: InsertionOptions['display'];
}

/** The host resolves the source and explicitly authorizes refresh of a current document. */
export function updateLinkedSpreadsheetInsertion(
  current: LinkedSpreadsheetInsertion,
  { workbook, publication, ...options }: LinkedSpreadsheetUpdate,
): LinkedSpreadsheetInsertion {
  if (
    options.source.id !== current.source.id ||
    options.expectedRevision !== current.source.revision
  )
    throw new Error('The linked spreadsheet source or captured revision changed.');
  if (
    options.source.revision === current.source.revision &&
    (!equal(workbook, current.workbook) || !equal(publication, current.publication))
  )
    throw new Error('A source revision cannot identify different captured data.');
  return createLinkedSpreadsheetInsertion(workbook, publication, {
    ...options,
    sheetId: current.sheetId,
    range: current.range,
  });
}
