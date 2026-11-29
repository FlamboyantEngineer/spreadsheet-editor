import { Button } from '@flamboyantengineer/ui-components/button';
import { SelectField } from '@flamboyantengineer/ui-components/select-field';
import { TextField } from '@flamboyantengineer/ui-components/text-field';
import { useEffect, useMemo, useRef, useState } from 'react';
import {
  calculateWorkbook,
  createClientCalculator,
  createHttpCalculator,
  formatCellValue,
} from '../../src/calculation/index.js';
import { createDocumentInsertion, type DocumentInsertion } from '../../src/document/index.js';
import {
  createMemoryHost,
  createMemoryPresenceRoom,
  FULL_CAPABILITIES,
  READ_ONLY_CAPABILITIES,
} from '../../src/host/index.js';
import {
  SpreadsheetEditor,
  type SpreadsheetEditorHandle,
  useWorkbookSession,
} from '../../src/index.js';
import { createWorkbookEntityId, type Workbook } from '../../src/model/index.js';
import { useExcelLab } from './excel-lab.js';
import { sample } from './sample.js';

function TablePreview({ insertion }: { insertion: Extract<DocumentInsertion, { kind: 'table' }> }) {
  return (
    <table className="lab-document-table">
      <caption>Inserted document table</caption>
      <tbody>
        {insertion.rows.map((row, y) => (
          <tr key={y}>
            {row.map((cell, x) => (
              <td key={x} colSpan={cell.colspan} rowSpan={cell.rowspan}>
                {cell.text}
              </td>
            ))}
          </tr>
        ))}
      </tbody>
    </table>
  );
}

const alex = { id: 'alex', name: 'Alex' };
const morgan = { id: 'morgan', name: 'Morgan' };
const LAB_WORKBOOK = 'lab-workbook';

export function FullLab() {
  const excel = useExcelLab();
  const [source, setSource] = useState<SpreadsheetEditorHandle | null>(null);
  const [reviewerOnly, setReviewerOnly] = useState(false);
  const [presence, setPresence] = useState(false);
  const [autosave, setAutosave] = useState(false);
  const [actorId, setActorId] = useState('alex');
  const [readOnly, setReadOnly] = useState(false);
  const room = useMemo(() => createMemoryPresenceRoom(), []);
  const hosts = useMemo(() => {
    return {
      alex: createMemoryHost({
        reader: alex,
        people: [morgan],
        presence: room,
        workbooks: { [LAB_WORKBOOK]: sample },
      }),
      morgan: createMemoryHost({ reader: morgan, people: [alex], presence: room }),
    };
  }, [room]);
  useEffect(() => {
    if (!presence) return;
    const collaborator = room.join(actorId === 'alex' ? morgan : alex);
    const place = { sheetId: 'calculations', range: 'B2' };
    collaborator.publish(LAB_WORKBOOK, { at: place, editLock: place, status: 'active' });
    return () => collaborator.publish(LAB_WORKBOOK, null);
  }, [presence, actorId, room]);
  // Both readers save to the first host's store, as two people would to one server.
  const store = hosts.alex;
  const session = useWorkbookSession({
    workbooks: store.workbooks,
    drafts: store.drafts,
    workbookId: LAB_WORKBOOK,
    autosaveDelay: autosave ? 1000 : Infinity,
  });
  /** Replaces the editor's workbook with `next` as an unsaved change, as an import would. */
  function replaceWorkbook(next: Workbook) {
    const baseline = session?.workbook();
    if (!session || !baseline) return;
    session.change(structuredClone(next), {
      transactionId: createWorkbookEntityId('transaction'),
      source: 'host-command',
      baseline,
      operations: [],
    });
  }
  const [mode, setMode] = useState<'client' | 'server'>('client');
  const [digits, setDigits] = useState('32');
  const [insertion, setInsertion] = useState<DocumentInsertion | null>(null);
  const [liveInsertionId, setLiveInsertionId] = useState(0);
  const embedded = useRef<SpreadsheetEditorHandle>(null);
  useEffect(() => {
    if (insertion?.kind === 'spreadsheet') embedded.current?.select(insertion);
  }, [insertion]);
  const payload = useMemo(() => insertion && JSON.stringify(insertion, null, 2), [insertion]);
  const [previewError, setPreviewError] = useState<string | null>(null);
  const [previewPending, setPreviewPending] = useState(false);
  const tableRequest = useRef<AbortController | null>(null);
  useEffect(() => () => tableRequest.current?.abort(), []);
  const server = useMemo(() => createHttpCalculator('/api/calculate'), []);
  const client = useMemo(() => createClientCalculator(), []);
  const display = useMemo(
    () => ({
      significantDigits: /^\d+$/.test(digits) ? Math.min(1000, Math.max(1, Number(digits))) : 32,
    }),
    [digits],
  );
  const examples = useMemo(() => calculateWorkbook(sample), []);
  const selectedMode = useMemo(
    () => (mode === 'server' ? ({ mode, provider: server } as const) : ({ mode } as const)),
    [mode, server],
  );
  function showInsertion(next: DocumentInsertion | null) {
    tableRequest.current?.abort();
    tableRequest.current = null;
    setPreviewPending(false);
    setPreviewError(null);
    if (next?.kind === 'spreadsheet') setLiveInsertionId((id) => id + 1);
    setInsertion(next);
  }
  async function previewTable() {
    if (!source) return;
    tableRequest.current?.abort();
    const controller = new AbortController();
    tableRequest.current = controller;
    setPreviewPending(true);
    setPreviewError(null);
    try {
      const workbook = source.getSnapshot();
      const result = await (mode === 'server' ? server : client).calculate(
        workbook,
        undefined,
        controller.signal,
      );
      if (!controller.signal.aborted)
        setInsertion(createDocumentInsertion(workbook, result, { mode: 'table', display }));
    } catch (error) {
      if (!controller.signal.aborted)
        setPreviewError(error instanceof Error ? error.message : 'Preview failed.');
    } finally {
      if (!controller.signal.aborted) {
        tableRequest.current = null;
        setPreviewPending(false);
      }
    }
  }
  return (
    <>
      {excel.download}
      {excel.dialog}
      <section className="lab-demo" aria-label="Full editor demo">
        <SpreadsheetEditor
          onImportXlsx={excel.requestImport}
          onExportXlsx={excel.exportWorkbook}
          session={session}
          versions={store.versions}
          capabilities={
            readOnly
              ? READ_ONLY_CAPABILITIES
              : reviewerOnly
                ? { ...FULL_CAPABILITIES, edit: false }
                : FULL_CAPABILITIES
          }
          workbookId={LAB_WORKBOOK}
          presence={hosts[actorId === 'alex' ? 'alex' : 'morgan'].presence}
          getCommentLink={(id) => new URL(`?comment=${encodeURIComponent(id)}`, location.href).href}
          initialCommentId={new URLSearchParams(location.search).get('comment') ?? undefined}
          editorRef={setSource}
          calculation={selectedMode}
          display={display}
          onInsert={showInsertion}
          identity={hosts[actorId === 'alex' ? 'alex' : 'morgan'].identity}
        />
      </section>
      <section className="lab-section" aria-labelledby="settings-title">
        <h2 id="settings-title">Lab settings</h2>
        <p>
          Switch the calculator, act as another reviewer, or reload a saved snapshot. Changes stay
          in this lab session.
        </p>
        <div className="lab-controls" role="group" aria-label="Lab settings">
          <Button isSelected={mode === 'client'} onPress={() => setMode('client')}>
            Calculate on client
          </Button>
          <Button isSelected={mode === 'server'} onPress={() => setMode('server')}>
            Calculate on server
          </Button>
          <TextField label="Display significant digits" value={digits} onChange={setDigits} />
          <SelectField
            label="Acting as"
            value={actorId}
            onChange={(value) => setActorId(String(value))}
            options={[
              { id: 'alex', label: 'Alex' },
              { id: 'morgan', label: 'Morgan' },
            ]}
          />
          <Button isSelected={reviewerOnly} onPress={() => setReviewerOnly(!reviewerOnly)}>
            Reviewer permissions
          </Button>
          <Button isSelected={presence} onPress={() => setPresence(!presence)}>
            Show collaborator lock
          </Button>
          <Button isSelected={autosave} onPress={() => setAutosave(!autosave)}>
            Autosave after one second
          </Button>
          <Button isSelected={readOnly} onPress={() => setReadOnly(!readOnly)}>
            Read-only host
          </Button>
          <Button isDisabled={!session} onPress={() => void session?.takeStored()}>
            Reload saved workbook
          </Button>
          <Button
            onPress={() => {
              replaceWorkbook(sample);
              showInsertion(null);
            }}
          >
            Reset workbook
          </Button>
        </div>
      </section>
      <section className="lab-section" aria-labelledby="precision-title">
        <h2 id="precision-title">Exact values</h2>
        <p>Display rounding never changes the values used in calculations.</p>
        <div aria-label="Precision examples" className="lab-examples">
          {[
            ['1E-25', 1],
            ['1 − 1E-25', 2],
            ['1 − (1 − 1E-25)', 3],
          ].map(([label, row]) => (
            <div key={label}>
              <span>{label}</span>
              <output>
                {formatCellValue(examples.worksheets[0].values[Number(row)][1], display)}
              </output>
            </div>
          ))}
        </div>
        <p className="lab-hint">
          Select cells in the grid, edit a value in the formula bar or by double-clicking a cell,
          then choose an insertion mode. Approximate results carry ≈.
        </p>
      </section>
      <section className="lab-section lab-document" aria-label="Document insertion preview">
        <h2>Document insertion</h2>
        <p>
          The live mode keeps the source workbook and its formulas. The normal table is a snapshot
          of calculated text.
        </p>
        <Button onPress={previewTable} isDisabled={!source || previewPending}>
          Preview full table
        </Button>
        <Button
          isDisabled={!source}
          onPress={() => {
            if (source)
              showInsertion(
                createDocumentInsertion(source.getSnapshot(), null, {
                  mode: 'spreadsheet',
                  range: 'A1:C7',
                }),
              );
          }}
        >
          Preview live spreadsheet
        </Button>
        {previewError && <p role="alert">{previewError}</p>}
        {insertion?.kind === 'table' && (
          <div className="lab-table-scroll">
            <TablePreview insertion={insertion} />
          </div>
        )}
        {insertion?.kind === 'spreadsheet' && (
          <SpreadsheetEditor
            chrome="embedded"
            key={liveInsertionId}
            editorRef={embedded}
            aria-label="Inserted live spreadsheet"
            defaultValue={insertion.workbook}
            initialSheetId={insertion.sheetId}
            calculation={selectedMode}
            display={display}
          />
        )}
        {payload && (
          <details>
            <summary>Insertion payload</summary>
            <pre>{payload}</pre>
          </details>
        )}
      </section>
    </>
  );
}
