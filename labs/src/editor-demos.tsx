import { useSyncExternalStore } from 'react';
import { createMemoryHost } from '../../src/host/index.js';
import { createWorkbook, SpreadsheetEditor, useWorkbookSession } from '../../src/index.js';
import { FullLab } from './full-lab.js';
import { HostLab } from './host-lab.js';
import { LargeLab } from './large-lab.js';
import { engineeringSample } from './sample.js';

const embeddedHost = createMemoryHost({
  reader: { id: 'alex', name: 'Alex' },
  workbooks: { embedded: engineeringSample },
});
const alex = embeddedHost.identity;

function MinimalLab() {
  return (
    <section className="lab-demo" aria-label="Minimal editor demo">
      <SpreadsheetEditor
        chrome="minimal"
        aria-label="Minimal spreadsheet"
        defaultValue={createWorkbook([
          ['Item', 'Quantity', 'Unit price', 'Total'],
          ['Apples', '4', '0.5', '=B2*C2'],
          ['Pears', '6', '0.75', '=B3*C3'],
          ['Total', '=SUM(B2:B3)', '', '=SUM(D2:D3)'],
        ])}
      />
    </section>
  );
}

function EmbeddedLab() {
  const session = useWorkbookSession({
    workbooks: embeddedHost.workbooks,
    workbookId: 'embedded',
    autosaveDelay: Infinity,
  });
  const saved = useSyncExternalStore(
    session?.subscribe ?? (() => () => {}),
    () => session?.status().phase === 'saved' && session.status().revision !== 'r1',
  );
  return (
    <section className="lab-app" aria-label="Example project workspace">
      <div className="lab-app__topbar">
        <strong>Engineering workspace</strong>
        <span>Example workspace</span>
        <span className="lab-app__user">AL</span>
      </div>
      <div className="lab-app__body">
        <aside className="lab-app__nav" aria-label="Project context">
          <span className="lab-app__eyebrow">PROJECT</span>
          <strong>Falcon X</strong>
          <span className="lab-app__branch">Engineering</span>
          <span className="lab-app__active">Mass budget</span>
          <div className="lab-app__nav-note">
            Spreadsheet lab
            <br />
            Local example data
          </div>
        </aside>
        <div className="lab-app__content">
          <p className="lab-app__breadcrumb">Falcon X / Engineering / Mass budget</p>
          <div className="lab-app__heading">
            <div>
              <span className="lab-app__eyebrow">ENGINEERING WORKBOOK</span>
              <h2>Payload mass budget</h2>
            </div>
            <span className="lab-app__revision">Revision A</span>
          </div>
          <p className="lab-app__description">
            Subsystem allocations, calculated totals and remaining margin.
          </p>
          <SpreadsheetEditor
            chrome="embedded"
            aria-label="Embedded spreadsheet"
            session={session}
            title="Mass budget"
            identity={alex}
          />
          <div className="lab-app__footnote" role="status">
            {saved
              ? 'Saved in this lab session.'
              : 'Edits stay in this lab session. Select Save to save through the host workbook store.'}
          </div>
        </div>
      </div>
    </section>
  );
}

export const demos = {
  minimal: MinimalLab,
  embedded: EmbeddedLab,
  full: FullLab,
  host: HostLab,
  large: LargeLab,
};
