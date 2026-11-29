import { describe, expect, it } from 'vitest';
import { collaboratorSheet, lockedChange, placePeers, selectionLock } from './presence.js';
import { createWorkbook } from './workbook.js';

describe('SE-ADAPTERS-4.3: peers placed on the workbook', () => {
  it('leaves out the reader and drops places the workbook does not have', () => {
    const workbook = createWorkbook();
    const peers = placePeers(
      workbook,
      [
        { id: 'self', name: 'Me', at: null, status: 'active' },
        {
          id: 'peer',
          name: 'Morgan',
          at: { sheetId: 'sheet-1', range: 'b1' },
          editLock: { sheetId: 'sheet-1', range: 'A1:B1' },
          status: 'idle',
        },
        { id: 'lost', name: 'Avery', at: { sheetId: 'gone', range: 'A1' }, status: 'active' },
        { id: 'bad', name: 'Blake', at: { sheetId: 'sheet-1', range: 'A0' }, status: 'away' },
        { id: '', name: 'Nobody', at: null, status: 'active' },
      ],
      'self',
    );
    expect(peers.map((peer) => peer.id)).toEqual(['lost', 'bad', 'peer']);
    const [lost, bad, peer] = peers;
    expect(lost.sheetId).toBeUndefined();
    expect(bad.selection).toBeUndefined();
    expect(peer).toMatchObject({
      status: 'idle',
      sheetId: 'sheet-1',
      selection: { x1: 1, x2: 1, y1: 0, y2: 0 },
      editLock: { x1: 0, x2: 1, y1: 0, y2: 0 },
    });
    expect(collaboratorSheet(workbook, peer)?.id).toBe('sheet-1');
    expect(
      selectionLock(
        workbook,
        { sheetId: 'sheet-1', selection: { x1: 1, x2: 1, y1: 0, y2: 0 } },
        peers,
      )?.name,
    ).toBe('Morgan');
    expect(
      selectionLock(
        workbook,
        { sheetId: 'sheet-1', selection: { x1: 2, x2: 2, y1: 0, y2: 0 } },
        peers,
      ),
    ).toBeUndefined();
  });
});

describe('SE-ADAPTERS-4.3: authored changes in peer edit locks', () => {
  const peer = {
    id: 'other',
    name: 'Other',
    status: 'active' as const,
    sheetId: 'sheet-1',
    editLock: { x1: 0, x2: 0, y1: 0, y2: 0 },
  };
  it('detects a canonical-only edit or clear with unchanged text', () => {
    const before = createWorkbook([['same']]);
    const after = structuredClone(before);
    after.worksheets[0].inputValues = {
      A1: { kind: 'number', numerator: '3', denominator: '2', approximate: false },
    };
    expect(lockedChange(before, after, [peer])).toBe(peer);
    expect(lockedChange(after, before, [peer])).toBe(peer);
  });
  it('blocks removal of the worksheet that contains the peer’s locked cells', () => {
    const before = createWorkbook([['locked']]);
    before.worksheets.push({ id: 'other', name: 'Other', data: [['keep']] });
    const after = structuredClone(before);
    after.worksheets.shift();
    expect(lockedChange(before, after, [peer])).toBe(peer);
  });

  it('drops places that parse as A1 addresses beyond the supported grid', () => {
    const workbook = createWorkbook();
    for (const range of ['XFE1', 'A1048577', 'A1:XFE2']) {
      const person = {
        id: 'guest',
        name: 'Guest',
        status: 'idle' as const,
        at: { sheetId: 'sheet-1', range },
      };
      const [placed] = placePeers(workbook, [person], 'self');
      expect(placed.selection).toBeUndefined();
      const [locked] = placePeers(workbook, [{ ...person, at: null, editLock: person.at }], 'self');
      expect(locked.editLock).toBeUndefined();
    }
  });

  it('ignores JSON key order and works for a selection dragged up and left', () => {
    const before = createWorkbook([['text']]);
    before.worksheets[0].formats = { A1: { kind: 'number', decimals: 1 } };
    const after = structuredClone(before);
    after.worksheets[0].formats = { A1: { decimals: 1, kind: 'number' } };
    expect(lockedChange(before, after, [peer])).toBeUndefined();
    expect(
      selectionLock(before, { sheetId: 'sheet-1', selection: { x1: 2, y1: 2, x2: 0, y2: 0 } }, [
        peer,
      ]),
    ).toBe(peer);
  });
});
