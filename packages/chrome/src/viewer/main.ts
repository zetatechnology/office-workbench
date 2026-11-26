// Viewer tab: reads the file named by ?id=, then loads the matching view (the same bundles as the
// VS Code webviews) with a stand-in for `acquireVsCodeApi` that talks to an in-page host.
import { MAX_FILE_BYTES, type HostMessage, type WebviewMessage } from '@office-workbench/core';
import { formatOf, pickFiles, viewOf, type FileFormat } from '../common/files';
import { describeSkipped, enableFileDrop, openFiles, toast } from '../common/open';
import { getFile, type StoredFile } from '../common/store';
import { createViewerHost, type ViewerHost } from './session';
import './viewer.css';

const app = document.getElementById('app')!;
const fileNameLabel = document.getElementById('file-name')!;
const id = new URLSearchParams(location.search).get('id') ?? '';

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

async function openInNewTabs(): Promise<void> {
  try {
    const skipped = await openFiles(await pickFiles());
    if (skipped.length) toast(describeSkipped(skipped), 'error');
  } catch (e) {
    toast((e as Error).message, 'error');
  }
}

/** The file's contents, asking for access again when the browser no longer grants it. */
function readFile(record: StoredFile): Promise<File> {
  if (!record.handle) return Promise.resolve(record.file!);
  const handle = record.handle;
  return handle.queryPermission({ mode: 'read' }).then((state) => {
    if (state === 'granted') return handle.getFile();
    // requestPermission needs a user gesture (e.g. after the tab was reloaded or restored).
    return new Promise<File>((resolve, reject) => {
      const allow = button(`Open ${record.name}`, () => {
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
function installHostBridge(host: ViewerHost): void {
  const stateKey = `state:${id}`;
  let queue: Promise<unknown> = Promise.resolve();
  const deliver = (messages: HostMessage[]) => {
    // Cloned like postMessage: views may hand buffers to workers (pdf.js transfers its data).
    for (const message of messages) window.dispatchEvent(new MessageEvent('message', { data: structuredClone(message) }));
  };
  const api = {
    postMessage(message: WebviewMessage) {
      const request = structuredClone(message);
      queue = queue
        .then(() => host.handle(request))
        .then(deliver, (e: Error) => deliver([{ type: 'error', message: e.message }]));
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
  const record = id ? await getFile(id) : undefined;
  if (!record) {
    showStatus('This file is no longer available here. Open it again.', 'error', [button('Open…', () => void openInNewTabs())]);
    return;
  }
  document.title = `${record.name} – Office Workbench`;
  fileNameLabel.textContent = record.name;
  fileNameLabel.title = record.name;
  const format = formatOf(record.name) as FileFormat;
  const view = viewOf(record.name)!;
  showStatus(`Opening ${record.name}…`);

  let data: Uint8Array;
  try {
    const file = await readFile(record);
    if (file.size > MAX_FILE_BYTES) throw new Error(`The file is too large to open (${Math.round(file.size / 1024 / 1024)} MB).`);
    data = new Uint8Array(await file.arrayBuffer());
  } catch (e) {
    const err = e as Error;
    const text = err.name === 'NotFoundError' ? `${record.name} was moved or deleted.` : `Could not read ${record.name}.\n${err.message}`;
    showStatus(text, 'error', [button('Open…', () => void openInNewTabs(), true)]);
    return;
  }

  document.getElementById('badge')!.hidden = false;
  installHostBridge(createViewerHost(format, record.name, data));
  loadView(view);
}

document.getElementById('open-button')!.addEventListener('click', () => void openInNewTabs());

enableFileDrop((files, skipped) => {
  void openFiles(files).then((unsupported) => {
    const names = [...unsupported, ...skipped.map((name) => `${name} (folder)`)];
    if (names.length) toast(describeSkipped(names), 'error');
  });
}, 'Drop to open in a new tab');

// Saving is not available yet; keep Ctrl+S from saving the page as HTML.
window.addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
    e.preventDefault();
    toast('Saving is not available in Chrome yet.');
  }
});

void start().catch((e: Error) => showStatus(e.message, 'error'));
