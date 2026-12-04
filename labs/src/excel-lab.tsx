import { Dialog } from '@flamboyantengineer/ui-components/dialog';
import { FileField } from '@flamboyantengineer/ui-components/file-field';
import { useEffect, useMemo, useRef, useState } from 'react';
import { assertCalculationResult, type CalculationResult } from '../../src/calculation/index.js';
import type { XlsxImport, XlsxReport, XlsxWarning } from '../../src/excel/contracts.js';
import { isXlsxReport } from '../../src/excel/report.js';
import { READ_ONLY_CAPABILITIES } from '../../src/host/index.js';
import { SpreadsheetEditor } from '../../src/index.js';
import { isObject, isString } from '../../src/model/decoding.js';
import { assertWorkbook, type Workbook } from '../../src/model/index.js';
import { requireDefined } from '../../src/model/require-defined.js';

type Prepared = XlsxImport & { result: CalculationResult };
const outcome = {
  skipped: 'Skipped',
  'not-imported': 'Not imported',
  'stored-value': 'Stored value',
  'not-exported': 'Not exported',
} satisfies Record<XlsxWarning['disposition'], string>;

function Warnings({ warnings }: Pick<XlsxReport, 'warnings'>) {
  return warnings.length ? (
    <ul>
      {warnings.map((warning) => (
        <li key={`${warning.disposition}:${warning.code}`}>
          <strong>{outcome[warning.disposition]}:</strong> {warning.message} ({warning.count}){' '}
          {warning.locations.join(', ')}
          {warning.count > warning.locations.length ? ', …' : ''}
        </li>
      ))}
    </ul>
  ) : (
    <p>No conversion warnings.</p>
  );
}
/** The lab server's import answer: the workbook, its report and its calculation. */
async function readPrepared(response: Response): Promise<Prepared> {
  const body: unknown = await response.json();
  if (!isObject(body) || !('workbook' in body) || !('report' in body) || !('result' in body))
    throw new Error('Incomplete Excel import.');
  const { workbook, report, result } = body;
  assertWorkbook(workbook);
  assertCalculationResult(result, workbook);
  if (!isXlsxReport(report)) throw new Error('Invalid Excel import report.');
  return { workbook, report, result };
}

async function conversionError(response: Response, operation: 'import' | 'export') {
  const body: unknown = await response.json().catch(() => null);
  const message = isObject(body) && 'error' in body && isString(body.error) ? body.error : '';
  return new Error(message || `Excel ${operation} failed (HTTP ${response.status}).`);
}

async function requestExport(workbook: Workbook, result: CalculationResult, signal: AbortSignal) {
  const response = await fetch('/api/xlsx/export', {
    method: 'POST',
    headers: { 'content-type': 'application/json', accept: 'multipart/form-data' },
    body: JSON.stringify({ workbook, result }),
    signal,
  });
  if (!response.ok) throw await conversionError(response, 'export');
  const data = await response.formData();
  const file = data.get('workbook');
  const report = data.get('report');
  if (!(file instanceof Blob) || !isString(report)) throw new Error('Incomplete Excel export.');
  const parsed: unknown = JSON.parse(report);
  if (!isXlsxReport(parsed)) throw new Error('Invalid Excel export report.');
  return { file, report: parsed };
}

export function useExcelLab() {
  const [open, setOpen] = useState(false),
    [pending, setPending] = useState(false),
    [prepared, setPrepared] = useState<Prepared | null>(null),
    [error, setError] = useState<string | null>(null),
    [download, setDownload] = useState<{ url: string; report: XlsxReport } | null>(null);
  const request = useRef<((workbook: Workbook | null) => void) | null>(null),
    controller = useRef<AbortController | null>(null),
    exporting = useRef<AbortController | null>(null);
  useEffect(
    () => () => {
      controller.current?.abort();
      exporting.current?.abort();
      request.current?.(null);
    },
    [],
  );
  useEffect(
    () => () => {
      if (download) URL.revokeObjectURL(download.url);
    },
    [download],
  );
  const calculator = useMemo(
    () => ({ calculate: async () => requireDefined(prepared).result }),
    [prepared],
  );
  function close(workbook: Workbook | null = null) {
    controller.current?.abort();
    request.current?.(workbook);
    request.current = null;
    setOpen(false);
    setPending(false);
  }
  async function select(files: File[]) {
    const file = files[0];
    if (!file) return;
    controller.current?.abort();
    const current = new AbortController();
    controller.current = current;
    setPending(true);
    setError(null);
    setPrepared(null);
    try {
      const response = await fetch('/api/xlsx/import', {
        method: 'POST',
        body: file,
        signal: current.signal,
      });
      if (!response.ok) throw await conversionError(response, 'import');
      const prepared = await readPrepared(response);
      if (!current.signal.aborted) setPrepared(prepared);
    } catch (error) {
      if (!current.signal.aborted)
        setError(error instanceof Error ? error.message : 'Excel import failed.');
    } finally {
      if (!current.signal.aborted) setPending(false);
    }
  }
  return {
    requestImport: () =>
      new Promise<Workbook | null>((resolve) => {
        request.current?.(null);
        request.current = resolve;
        setOpen(true);
        setPrepared(null);
        setError(null);
      }),
    exportWorkbook: async (workbook: Workbook, result: CalculationResult) => {
      exporting.current?.abort();
      setDownload(null);
      const current = new AbortController();
      exporting.current = current;
      try {
        const { file, report } = await requestExport(workbook, result, current.signal);
        if (!current.signal.aborted) setDownload({ url: URL.createObjectURL(file), report });
      } catch (error) {
        if (!current.signal.aborted) throw error;
      } finally {
        if (exporting.current === current) exporting.current = null;
      }
    },
    download: download && (
      <section className="lab-download" aria-label="Excel export">
        <p role="status">
          Excel export is ready.{' '}
          <a href={download.url} download="workbook.xlsx">
            Download workbook.xlsx
          </a>
        </p>
        <Warnings warnings={download.report.warnings} />
      </section>
    ),
    dialog: (
      <Dialog
        title="Import Excel workbook"
        size="lg"
        isOpen={open}
        onOpenChange={(next) => {
          if (!next) close();
        }}
        primaryAction={{
          label: 'Replace workbook',
          isDisabled: !prepared || pending,
          onPress: () => close(prepared?.workbook ?? null),
        }}
        cancelAction={{}}
      >
        <p>
          Choose one .xlsx file, review the calculated preview and conversion report, then replace
          the lab workbook.
        </p>
        <FileField
          label="Excel workbook"
          acceptedFileTypes={['.xlsx']}
          maxSize={20 * 1024 * 1024}
          isDisabled={pending}
          onSelect={(files) => void select(files)}
        />
        {pending && <p role="status">Preparing workbook…</p>}
        {error && <p role="alert">{error}</p>}
        {prepared && (
          <>
            <p>
              {prepared.report.worksheets} worksheets · {prepared.report.cells} cells ·{' '}
              {prepared.report.formulas} formulas · {prepared.report.mergedRanges} merged ranges
            </p>
            <SpreadsheetEditor
              aria-label="Excel import preview"
              chrome="embedded"
              value={prepared.workbook}
              calculation={{ mode: 'server', provider: calculator }}
              capabilities={READ_ONLY_CAPABILITIES}
              features={{
                comments: false,
                suggestions: false,
                search: false,
                panels: false,
                modeControl: false,
              }}
            />
            <h3>Conversion report</h3>
            <Warnings warnings={prepared.report.warnings} />
          </>
        )}
      </Dialog>
    ),
  };
}
