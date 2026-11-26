import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import type { HostMessage } from '@office-workbench/core';
import { formatOf, viewOf } from '../src/common/files';
import { createViewerHost } from '../src/viewer/session';

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`../../../test-fixtures/${name}`, import.meta.url)));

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
});

describe('viewer host (read-only)', () => {
  it('opens a workbook read-only and serves its sheets', async () => {
    const host = createViewerHost('xlsx', 'sample.xlsx', fixture('sample.xlsx'));
    const [workbook] = await host.handle({ type: 'ready' });
    expect(workbook).toMatchObject({ type: 'workbook', editable: false, format: 'xlsx' });
    const [sheet] = await host.handle({ type: 'loadSheet', index: 0 });
    expect(sheet.type).toBe('sheet');
  });

  it('opens CSV read-only', async () => {
    const host = createViewerHost('csv', 'sample.csv', fixture('sample.csv'));
    const [workbook] = await host.handle({ type: 'ready' });
    expect(workbook).toMatchObject({ type: 'workbook', editable: false, format: 'csv' });
  });

  it('sends Word documents without the editable outline', async () => {
    const host = createViewerHost('docx', 'sample.docx', fixture('sample.docx'));
    const messages = await host.handle({ type: 'ready' });
    const docx = messages.find((m) => m.type === 'docx') as Extract<HostMessage, { type: 'docx' }>;
    expect(docx.data.byteLength).toBeGreaterThan(0);
    expect(docx.blocks).toBeUndefined();
  });

  it('opens presentations read-only', async () => {
    const host = createViewerHost('pptx', 'sample.pptx', fixture('sample.pptx'));
    const messages = await host.handle({ type: 'ready' });
    expect(messages.find((m) => m.type === 'presentation')).toMatchObject({ editable: false });
  });

  it('refuses edits', async () => {
    const host = createViewerHost('xlsx', 'sample.xlsx', fixture('sample.xlsx'));
    await host.handle({ type: 'ready' });
    const replies = await host.handle({ type: 'edit', op: { type: 'clear', sheet: 0, range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } } } as never });
    expect(replies).toEqual([expect.objectContaining({ type: 'notice' }), { type: 'edited', ok: false }]);
  });

  it('serves PDFs as is', async () => {
    const data = fixture('sample.pdf');
    const [pdf] = await createViewerHost('pdf', 'sample.pdf', data).handle({ type: 'ready' });
    expect(pdf).toMatchObject({ type: 'pdf', fileName: 'sample.pdf' });
  });
});
