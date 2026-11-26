import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import type { EditOp, HostMessage } from '@office-workbench/core';
import { formatOf, saveTypes, viewOf } from '../src/common/files';
import { DocumentHost } from '../src/viewer/session';

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`../../../test-fixtures/${name}`, import.meta.url)));

const setA1 = (input: string): { type: 'edit'; op: EditOp } => ({
  type: 'edit',
  op: { type: 'setCells', sheet: 0, cells: [{ r: 0, c: 0, input }] },
});

async function a1(host: DocumentHost): Promise<string | undefined> {
  const [sheet] = await host.handle({ type: 'loadSheet', index: 0 });
  if (sheet.type !== 'sheet') throw new Error(sheet.type);
  return sheet.sheet.cells.find((cell) => cell.r === 0 && cell.c === 0)?.v;
}

describe('file types', () => {
  it('maps extensions to views and formats', () => {
    expect(viewOf('Report.DOCX')).toBe('docx');
    expect(viewOf('data.tsv')).toBe('xlsx');
    expect(formatOf('data.tsv')).toBe('csv');
    expect(formatOf('book.xlsm')).toBe('xlsx');
    expect(formatOf('deck.pptm')).toBe('pptx');
    expect(formatOf('notes.txt')).toBeUndefined();
    expect(formatOf('no-extension')).toBeUndefined();
  });

  it('offers only the file’s own extension when saving as', () => {
    expect(saveTypes('Book.xlsm')).toEqual([
      { description: 'Excel workbook', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsm'] } },
    ]);
    expect(saveTypes('data.tsv')[0].accept).toEqual({ 'text/csv': ['.tsv'] });
  });
});

describe('DocumentHost', () => {
  it('opens each format editable, PDF read-only', async () => {
    const workbook = new DocumentHost('xlsx', 'sample.xlsx', fixture('sample.xlsx'));
    expect(await workbook.handle({ type: 'ready' })).toEqual([expect.objectContaining({ type: 'workbook', editable: true })]);

    const csv = new DocumentHost('csv', 'sample.csv', fixture('sample.csv'));
    expect(await csv.handle({ type: 'ready' })).toEqual([expect.objectContaining({ type: 'workbook', editable: true, format: 'csv' })]);

    const docx = (await new DocumentHost('docx', 'sample.docx', fixture('sample.docx')).handle({ type: 'ready' })).find((m) => m.type === 'docx');
    expect((docx as Extract<HostMessage, { type: 'docx' }>).blocks?.length).toBeGreaterThan(0);

    const pptx = await new DocumentHost('pptx', 'sample.pptx', fixture('sample.pptx')).handle({ type: 'ready' });
    expect(pptx.find((m) => m.type === 'presentation')).toMatchObject({ editable: true });

    const pdf = new DocumentHost('pdf', 'sample.pdf', fixture('sample.pdf'));
    expect(pdf.editable).toBe(false);
    expect(await pdf.handle({ type: 'ready' })).toEqual([expect.objectContaining({ type: 'pdf' })]);
    expect(await pdf.handle(setA1('x'))).toEqual([{ type: 'edited', ok: false }]);
  });

  it('tracks undo, redo and unsaved changes', async () => {
    const host = new DocumentHost('xlsx', 'sample.xlsx', fixture('sample.xlsx'));
    let changes = 0;
    host.onDidChange = () => changes++;
    await host.handle({ type: 'ready' });
    const original = await a1(host);
    expect(host.dirty).toBe(false);

    const replies = await host.handle(setA1('changed'));
    expect(replies.at(-1)).toEqual({ type: 'edited', ok: true });
    expect(replies.some((m) => m.type === 'cells')).toBe(true);
    expect([host.dirty, host.canUndo, host.canRedo]).toEqual([true, true, false]);
    expect(await a1(host)).toBe('changed');

    expect((await host.undo()).some((m) => m.type === 'cells')).toBe(true);
    expect([host.dirty, host.canUndo, host.canRedo]).toEqual([false, false, true]);
    expect(await a1(host)).toBe(original);

    await host.redo();
    expect(host.dirty).toBe(true);
    expect(await a1(host)).toBe('changed');
    expect(changes).toBe(3);
  });

  it('is clean after saving, and dirty again when undoing past the save', async () => {
    const host = new DocumentHost('xlsx', 'sample.xlsx', fixture('sample.xlsx'));
    await host.handle({ type: 'ready' });
    await host.handle(setA1('one'));
    const saved = await host.contents();
    host.markSaved();
    expect(host.dirty).toBe(false);

    await host.undo();
    expect(host.dirty).toBe(true);
    await host.redo();
    expect(host.dirty).toBe(false);

    // A new edit after undoing drops the redo history; the saved state can't be reached again by redo.
    await host.undo();
    await host.handle(setA1('two'));
    expect([host.dirty, host.canRedo]).toEqual([true, false]);

    const reopened = new DocumentHost('xlsx', 'saved.xlsx', saved);
    await reopened.handle({ type: 'ready' });
    expect(await a1(reopened)).toBe('one');
  });

  it('reports refused edits without changing state', async () => {
    const host = new DocumentHost('xlsx', 'sample.xlsx', fixture('sample.xlsx'));
    await host.handle({ type: 'ready' });
    const replies = await host.handle({ type: 'edit', op: { type: 'deleteSheet', sheet: 99 } });
    expect(replies).toEqual([expect.objectContaining({ type: 'notice' }), { type: 'edited', ok: false }]);
    expect([host.dirty, host.canUndo]).toEqual([false, false]);
  });

  it('starts over from new contents on reset', async () => {
    const host = new DocumentHost('csv', 'sample.csv', fixture('sample.csv'));
    await host.handle({ type: 'ready' });
    await host.handle(setA1('edited'));
    const messages = await host.reset(new TextEncoder().encode('fresh,row\n'));
    expect(messages).toEqual([expect.objectContaining({ type: 'workbook' })]);
    expect([host.dirty, host.canUndo, host.canRedo]).toEqual([false, false, false]);
    expect(await a1(host)).toBe('fresh');
  });
});
