// Viewer tab: reads the file named by ?id=, then loads the matching view (the same bundles as the
// VS Code webviews) with a stand-in for `acquireVsCodeApi` that talks to an in-page host. The page
// does what VS Code does around the views: undo/redo and save keys, saving, and noticing when the
// file changes on disk.
import { EncodingError, MAX_FILE_BYTES, type HostMessage, type WebviewMessage } from '@office-workbench/core';
import { formatOf, pickFiles, saveTypes, viewOf, type FileFormat } from '../common/files';
import { describeSkipped, enableFileDrop, openFiles, toast } from '../common/open';
import { getFile, updateFile, type StoredFile } from '../common/store';
import { DocumentHost } from './session';
import './viewer.css';

const app = document.getElementById('app')!;
const fileNameLabel = document.getElementById('file-name')!;
const dirtyMark = document.getElementById('dirty')!;
const badge = document.getElementById('badge')!;
const editActions = document.getElementById('edit-actions')!;
const undoButton = document.getElementById('undo-button') as HTMLButtonElement;
const redoButton = document.getElementById('redo-button') as HTMLButtonElement;
const saveButton = document.getElementById('save-button') as HTMLButtonElement;
const saveAsButton = document.getElementById('save-as-button') as HTMLButtonElement;
const id = new URLSearchParams(location.search).get('id') ?? '';

let record: StoredFile | undefined;
let host: DocumentHost | undefined;
/** `lastModified` of the file as last read or written here, to notice changes by other programs. */
let knownModified: number | undefined;
let saving = false;

/** Host work runs one item at a time: view requests, undo/redo, saves and reloads. */
let queue: Promise<unknown> = Promise.resolve();
function enqueue<T>(fn: () => Promise<T>): Promise<T> {
  const result = queue.then(fn);
  queue = result.catch(() => undefined);
  return result;
}

function deliver(messages: HostMessage[]): void {
  // Cloned like postMessage: views may hand buffers to workers (pdf.js transfers its data).
  for (const message of messages) window.dispatchEvent(new MessageEvent('message', { data: structuredClone(message) }));
}

// --- Status and header -------------------------------------------------------------------------

function showStatus(text: string, kind: 'loading' | 'error' = 'loading', actions: HTMLButtonElement[] = []): void {
  const box = document.createElement('div');
  box.className = 'ow-status';
  box.dataset.kind = kind;
  box.append(Object.assign(document.createElement('div'), { textContent: text }));
  if (actions.length) {
    const row = document.createElement('div');
    row.className = 'ow-status-actions';
    row.append(...actions);
    box.append(row);
  }
  app.replaceChildren(box);
}

function button(label: string, onClick: () => void, secondary = false): HTMLButtonElement {
  const node = document.createElement('button');
  node.type = 'button';
  node.className = secondary ? 'ow-button secondary' : 'ow-button';
  node.textContent = label;
  node.onclick = onClick;
  return node;
}

function updateHeader(): void {
  if (!record) return;
  const dirty = !!host?.dirty;
  document.title = `${dirty ? '● ' : ''}${record.name} – Office Workbench`;
  fileNameLabel.textContent = record.name;
  fileNameLabel.title = record.name;
  dirtyMark.hidden = !dirty;
  undoButton.disabled = !host?.canUndo;
  redoButton.disabled = !host?.canRedo;
  saveButton.disabled = !dirty;
  if (host && !host.editable) {
    badge.textContent = 'Read-only';
    badge.title = 'PDF files are shown read-only.';
  } else if (host && !record.handle) {
    badge.textContent = 'Copy';
    badge.title = 'Opened without access to the original file: saving asks where to save.';
  }
  badge.hidden = !host || (host.editable && !!record.handle);
}

async function openInNewTabs(): Promise<void> {
  try {
    const skipped = await openFiles(await pickFiles());
    if (skipped.length) toast(describeSkipped(skipped), 'error');
  } catch (e) {
    toast((e as Error).message, 'error');
  }
}

// --- Saving ------------------------------------------------------------------------------------

async function writeTo(handle: FileSystemFileHandle, data: Uint8Array): Promise<void> {
  // The browser writes to a temporary file and swaps it in on close, so a failed write leaves the file as it was.
  const writable = await handle.createWritable();
  try {
    await writable.write(data as Uint8Array<ArrayBuffer>);
    await writable.close();
  } catch (e) {
    await writable.abort().catch(() => undefined);
    throw e;
  }
}

function describeSaveError(e: unknown, name: string): string {
  if (e instanceof EncodingError) return `${e.message} Remove that character to save the file.`;
  const err = e as Error;
  if (err.name === 'NotFoundError') return `${name} was moved or deleted. Use "Save as" to save it somewhere else.`;
  return `Could not save ${name}: ${err.message} If the file is open in another program (such as Excel), close it there or use "Save as".`;
}

/** Writes the current contents to the open file (Ctrl+S). Without a handle, asks where to save. */
async function save(): Promise<void> {
  if (!host?.editable || !record || saving) return;
  if (!record.handle) return saveAs();
  const handle = record.handle;
  const name = record.name;
  // Asked right away, while the key press or click still counts as a user gesture.
  const permission = await handle.queryPermission({ mode: 'readwrite' });
  if (permission !== 'granted' && (await handle.requestPermission({ mode: 'readwrite' })) !== 'granted') {
    toast(`Saving needs permission to change ${name}.`, 'error');
    return;
  }
  saving = true;
  try {
    // Queued behind the edits sent so far (e.g. typing committed by Ctrl+S).
    await enqueue(async () => {
      if (!host!.dirty) return;
      const onDisk = await handle.getFile();
      if (knownModified !== undefined && onDisk.lastModified !== knownModified) {
        const overwrite = confirm(`${name} was changed by another program after it was opened here.\n\nOverwrite it with your changes?`);
        if (!overwrite) return;
      }
      await writeTo(handle, await host!.contents());
      knownModified = (await handle.getFile()).lastModified;
      host!.markSaved();
      toast(`Saved ${name}`);
    });
  } catch (e) {
    toast(describeSaveError(e, name), 'error');
  } finally {
    saving = false;
  }
}

/** Saves to a new file chosen by the user (Ctrl+Shift+S); the tab then shows that file. */
async function saveAs(): Promise<void> {
  if (!host?.editable || !record || saving) return;
  if (!window.showSaveFilePicker) return download();
  let handle: FileSystemFileHandle;
  try {
    handle = await window.showSaveFilePicker({
      suggestedName: record.name,
      types: saveTypes(record.name),
      excludeAcceptAllOption: true,
      id: 'office-workbench-save',
      ...(record.handle ? { startIn: record.handle } : {}),
    });
  } catch (e) {
    if ((e as Error).name !== 'AbortError') toast((e as Error).message, 'error');
    return;
  }
  saving = true;
  try {
    await enqueue(async () => {
      await writeTo(handle, await host!.contents());
      knownModified = (await handle.getFile()).lastModified;
      host!.markSaved();
      record = { ...record!, name: handle.name, handle, file: undefined, opened: Date.now() };
      await updateFile(record);
      toast(`Saved as ${handle.name}`);
    });
  } catch (e) {
    toast(describeSaveError(e, handle.name), 'error');
  } finally {
    saving = false;
    updateHeader();
  }
}

/** Fallback without the File System Access API: download a copy. */
async function download(): Promise<void> {
  const data = await enqueue(() => host!.contents());
  const url = URL.createObjectURL(new Blob([data as Uint8Array<ArrayBuffer>]));
  const link = Object.assign(document.createElement('a'), { href: url, download: record!.name });
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 10_000);
}

function undo(): void {
  void enqueue(() => host!.undo()).then(deliver);
}

function redo(): void {
  void enqueue(() => host!.redo()).then(deliver);
}

// --- Changes on disk ---------------------------------------------------------------------------

let warnedModified: number | undefined;

/**
 * Picks up changes made by other programs when the tab comes back into focus: reloads when there
 * are no unsaved changes here, otherwise warns (saving asks before overwriting).
 */
function checkDisk(): void {
  const handle = record?.handle;
  if (!handle || !host || saving) return;
  void enqueue(async () => {
    if ((await handle.queryPermission({ mode: 'read' })) !== 'granted') return;
    const file = await handle.getFile().catch(() => undefined);
    if (!file || file.lastModified === knownModified) return;
    if (host!.dirty) {
      if (warnedModified !== file.lastModified) toast(`${record!.name} was changed by another program. Saving will ask before overwriting it.`);
      warnedModified = file.lastModified;
      return;
    }
    const data = new Uint8Array(await file.arrayBuffer());
    knownModified = file.lastModified;
    deliver(await host!.reset(data));
    toast(`${record!.name} was changed by another program and has been reloaded.`);
  });
}

// --- Loading -----------------------------------------------------------------------------------

/** The file's contents, asking for access again when the browser no longer grants it. */
function readFile(stored: StoredFile): Promise<File> {
  if (!stored.handle) return Promise.resolve(stored.file!);
  const handle = stored.handle;
  return handle.queryPermission({ mode: 'read' }).then((state) => {
    if (state === 'granted') return handle.getFile();
    // requestPermission needs a user gesture (e.g. after the tab was reloaded or restored).
    return new Promise<File>((resolve, reject) => {
      const allow = button(`Open ${stored.name}`, () => {
        handle.requestPermission({ mode: 'read' }).then((result) => {
          if (result === 'granted') resolve(handle.getFile());
          else showStatus('Access to the file was not allowed.', 'error', [allow]);
        }, reject);
      });
      showStatus('Allow Office Workbench to read this file again.', 'loading', [allow]);
    });
  });
}

/** Stands in for VS Code's webview API: requests go to the host in order, replies come back as message events. */
function installHostBridge(): void {
  const stateKey = `state:${id}`;
  const api = {
    postMessage(message: WebviewMessage) {
      // The view asks to save after committing typing (Ctrl+S while editing text).
      if (message.type === 'save') return void save();
      const request = structuredClone(message);
      void enqueue(() => host!.handle(request)).then(deliver, (e: Error) => deliver([{ type: 'error', message: e.message }]));
    },
    getState(): unknown {
      try {
        return JSON.parse(sessionStorage.getItem(stateKey) ?? 'null');
      } catch {
        return null;
      }
    },
    setState(state: unknown) {
      try {
        sessionStorage.setItem(stateKey, JSON.stringify(state));
      } catch {
        // Storage full or unavailable: the view just starts fresh next time.
      }
    },
  };
  (window as unknown as { acquireVsCodeApi: () => typeof api }).acquireVsCodeApi = () => api;
}

function loadView(view: string): void {
  const style = document.createElement('link');
  style.rel = 'stylesheet';
  style.href = `webview/${view}.css`;
  document.head.append(style);
  const script = document.createElement('script');
  script.src = `webview/${view}.js`;
  document.body.append(script);
}

async function start(): Promise<void> {
  record = id ? await getFile(id) : undefined;
  if (!record) {
    showStatus('This file is no longer available here. Open it again.', 'error', [button('Open…', () => void openInNewTabs())]);
    return;
  }
  const name = record.name;
  updateHeader();
  const format = formatOf(name) as FileFormat;
  showStatus(`Opening ${name}…`);

  let data: Uint8Array;
  try {
    const file = await readFile(record);
    if (file.size > MAX_FILE_BYTES) throw new Error(`The file is too large to open (${Math.round(file.size / 1024 / 1024)} MB).`);
    data = new Uint8Array(await file.arrayBuffer());
    knownModified = record.handle ? file.lastModified : undefined;
  } catch (e) {
    const err = e as Error;
    const text = err.name === 'NotFoundError' ? `${name} was moved or deleted.` : `Could not read ${name}.\n${err.message}`;
    showStatus(text, 'error', [button('Open…', () => void openInNewTabs(), true)]);
    return;
  }

  host = new DocumentHost(format, name, data);
  host.onDidChange = updateHeader;
  editActions.hidden = !host.editable;
  updateHeader();
  installHostBridge();
  loadView(viewOf(name)!);
}

// --- Events ------------------------------------------------------------------------------------

document.getElementById('open-button')!.addEventListener('click', () => void openInNewTabs());
undoButton.addEventListener('click', undo);
redoButton.addEventListener('click', redo);
saveButton.addEventListener('click', () => void save());
saveAsButton.addEventListener('click', () => void saveAs());

enableFileDrop((files, skipped) => {
  void openFiles(files).then((unsupported) => {
    const names = [...unsupported, ...skipped.map((name) => `${name} (folder)`)];
    if (names.length) toast(describeSkipped(names), 'error');
  });
}, 'Drop to open in a new tab');

// Runs after the views' own handlers, which keep these keys while text is being typed
// (guardUndoKeys / commitOnSave), as VS Code's keybindings do.
window.addEventListener('keydown', (e) => {
  if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
  const key = e.key.toLowerCase();
  if (key === 's') {
    e.preventDefault(); // never "Save page as"
    // A cell being edited commits when it loses focus, before the save is queued.
    const active = document.activeElement;
    if (active instanceof HTMLElement && active.matches('.cell-editor.active')) active.blur();
    void (e.shiftKey ? saveAs() : save());
  } else if ((key === 'z' || key === 'y') && host?.editable) {
    // The cell editor and inputs (formula bar, sheet rename) undo their own typing; the Word and
    // PowerPoint text editors stop these keys themselves while there is typing to undo.
    if (document.activeElement?.matches('.cell-editor.active, input')) return;
    e.preventDefault();
    if (key === 'y' || e.shiftKey) redo();
    else undo();
  }
});

window.addEventListener('beforeunload', (e) => {
  if (host?.dirty) e.preventDefault();
});

window.addEventListener('focus', checkDisk);
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'visible') checkDisk();
});

void start().catch((e: Error) => showStatus(e.message, 'error'));
