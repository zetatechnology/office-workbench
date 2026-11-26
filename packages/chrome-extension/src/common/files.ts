// Supported file types, and getting files from the picker or a drop.
import type { ViewerKind } from '@office-workbench/core';
import { t, type MessageKey } from './i18n';

/** The view that shows each extension (CSV/TSV use the workbook grid). */
const VIEWS: Record<string, ViewerKind> = {
  docx: 'docx', docm: 'docx',
  xlsx: 'xlsx', xlsm: 'xlsx', csv: 'xlsx', tsv: 'xlsx', tab: 'xlsx',
  pptx: 'pptx', pptm: 'pptx',
  pdf: 'pdf',
};

export type FileFormat = 'docx' | 'xlsx' | 'csv' | 'pptx' | 'pdf';

function extensionOf(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot >= 0 ? name.slice(dot + 1).toLowerCase() : '';
}

export function viewOf(name: string): ViewerKind | undefined {
  return VIEWS[extensionOf(name)];
}

export function formatOf(name: string): FileFormat | undefined {
  const view = viewOf(name);
  if (view === 'xlsx' && ['csv', 'tsv', 'tab'].includes(extensionOf(name))) return 'csv';
  return view;
}

/** PDF files are view-only; the other formats can be edited and saved. */
export function isEditable(format: FileFormat): boolean {
  return format !== 'pdf';
}

export const SUPPORTED_EXTENSIONS = Object.keys(VIEWS).map((ext) => `.${ext}`);

/** A file to open: a handle when the browser gives one (needed to save back), else a snapshot. */
export interface FileSource {
  name: string;
  handle?: FileSystemFileHandle;
  file?: File;
}

const MIME_TYPES: Record<FileFormat, Record<string, string[]>> = {
  docx: { 'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx', '.docm'] },
  xlsx: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx', '.xlsm'] },
  pptx: { 'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx', '.pptm'] },
  pdf: { 'application/pdf': ['.pdf'] },
  csv: { 'text/csv': ['.csv'], 'text/tab-separated-values': ['.tsv', '.tab'] },
};

const FORMAT_NAMES: Record<FileFormat, MessageKey> = {
  docx: 'formatDocx',
  xlsx: 'formatXlsx',
  pptx: 'formatPptx',
  pdf: 'formatPdf',
  csv: 'formatCsv',
};

const pickerTypes = () => [
  { description: t('pickerDescription'), accept: Object.assign({}, ...Object.values(MIME_TYPES)) as Record<string, string[]> },
];

/**
 * Save-as choices for a file: only its own extension, since the contents stay in that format
 * (a .xlsm stays .xlsm, a .tsv keeps tabs).
 */
export function saveTypes(name: string): { description: string; accept: Record<string, string[]> }[] {
  const format = formatOf(name);
  if (!format) return [];
  const [mime] = Object.keys(MIME_TYPES[format]);
  return [{ description: t(FORMAT_NAMES[format]), accept: { [mime]: [`.${extensionOf(name)}`] } }];
}

/** Asks for files with the system picker; resolves empty when cancelled. */
export async function pickFiles(): Promise<FileSource[]> {
  if (!window.showOpenFilePicker) return pickWithInput();
  try {
    const handles = await window.showOpenFilePicker({ multiple: true, id: 'office-workbench', types: pickerTypes() });
    return handles.map((handle) => ({ name: handle.name, handle }));
  } catch (e) {
    if ((e as Error).name === 'AbortError') return [];
    throw e;
  }
}

/** Fallback for browsers without showOpenFilePicker: files open read-only (no handle). */
function pickWithInput(): Promise<FileSource[]> {
  return new Promise((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.multiple = true;
    input.accept = SUPPORTED_EXTENSIONS.join(',');
    input.onchange = () => resolve([...(input.files ?? [])].map((file) => ({ name: file.name, file })));
    input.oncancel = () => resolve([]);
    input.click();
  });
}

/** True when a drag carries files (not text or links). */
export function hasFiles(event: DragEvent): boolean {
  return !!event.dataTransfer && [...event.dataTransfer.types].includes('Files');
}

/**
 * The files of a drop. Must be called synchronously from the drop handler: the data transfer is
 * emptied once the handler returns, so every item is read before the first await.
 */
export function droppedFiles(event: DragEvent): Promise<{ files: FileSource[]; skipped: string[] }> {
  const items = [...(event.dataTransfer?.items ?? [])].filter((item) => item.kind === 'file');
  const pending = items.map((item) => ({ handle: item.getAsFileSystemHandle?.(), file: item.getAsFile() }));
  return (async () => {
    const files: FileSource[] = [];
    const skipped: string[] = [];
    for (const { handle: handlePromise, file } of pending) {
      const handle = await handlePromise?.catch(() => null);
      if (handle?.kind === 'directory') {
        skipped.push(handle.name);
      } else if (handle) {
        files.push({ name: handle.name, handle: handle as FileSystemFileHandle });
      } else if (file) {
        files.push({ name: file.name, file });
      }
    }
    return { files, skipped };
  })();
}
