// Opening files in viewer tabs (or switching to the tab that already shows one), and the
// page-wide drop target shared by the launcher and viewer.
import { droppedFiles, formatOf, hasFiles, type FileSource } from './files';
import { t } from './i18n';
import { putFile } from './store';

export function viewerUrl(id: string): string {
  return `viewer.html?id=${encodeURIComponent(id)}`;
}

function openTab(path: string, active: boolean): void {
  // chrome.tabs is not subject to the popup blocker (the user gesture is gone after awaiting the
  // picker); window.open covers serving the pages without the extension (e.g. for testing).
  if (globalThis.chrome?.tabs) void chrome.tabs.create({ url: chrome.runtime.getURL(path), active });
  else window.open(path, '_blank');
}

const CHANNEL = 'office-workbench-tabs';
type TabMessage = { type: 'where'; id: string; nonce: string } | { type: 'here'; nonce: string };

/** Brings the viewer tab showing file `id` to the front; resolves false when no tab shows it. */
export function focusOpenTab(id: string): Promise<boolean> {
  return new Promise((resolve) => {
    const channel = new BroadcastChannel(CHANNEL);
    const nonce = crypto.randomUUID();
    const done = (found: boolean) => {
      clearTimeout(timer);
      channel.close();
      resolve(found);
    };
    const timer = setTimeout(() => done(false), 300);
    channel.onmessage = (e: MessageEvent<TabMessage>) => {
      if (e.data.type === 'here' && e.data.nonce === nonce) done(true);
    };
    channel.postMessage({ type: 'where', id, nonce } satisfies TabMessage);
  });
}

/** In a viewer tab: answers focusOpenTab for the file it shows, and comes to the front. */
export function answerForOpenFile(currentId: () => string | undefined): void {
  const channel = new BroadcastChannel(CHANNEL);
  channel.onmessage = (e: MessageEvent<TabMessage>) => {
    if (e.data.type !== 'where' || e.data.id !== currentId()) return;
    channel.postMessage({ type: 'here', nonce: e.data.nonce } satisfies TabMessage);
    void bringToFront();
  };
}

async function bringToFront(): Promise<void> {
  if (!globalThis.chrome?.tabs) return window.focus();
  const tab = await chrome.tabs.getCurrent();
  if (tab?.id === undefined) return;
  await chrome.tabs.update(tab.id, { active: true });
  await chrome.windows.update(tab.windowId, { focused: true });
}

/**
 * Opens each supported file in a viewer tab, or switches to the tab already showing it. With
 * `replaceCurrent`, the first file to open goes to this tab. Returns the names of unsupported
 * files that were skipped.
 */
export async function openFiles(files: FileSource[], options: { replaceCurrent?: boolean } = {}): Promise<string[]> {
  const supported = files.filter((f) => formatOf(f.name));
  const skipped = files.filter((f) => !formatOf(f.name)).map((f) => f.name);
  const ids: string[] = [];
  for (const file of supported) {
    const id = await putFile(file);
    if (!(await focusOpenTab(id))) ids.push(id);
  }
  ids.forEach((id, i) => {
    if (i === 0 && options.replaceCurrent) return;
    openTab(viewerUrl(id), i === 0);
  });
  if (options.replaceCurrent && ids.length > 0) location.assign(viewerUrl(ids[0]));
  return skipped;
}

export function describeSkipped(skipped: string[]): string {
  return t('notSupported', skipped.join(', '));
}

/**
 * Makes the whole page a drop target for files, showing an overlay while files are dragged over
 * it. Drags of text or links inside the page are left alone.
 */
export function enableFileDrop(onDrop: (files: FileSource[], folders: string[]) => void, label = t('dropToOpen')): void {
  const overlay = document.createElement('div');
  overlay.className = 'ow-drop-overlay';
  overlay.hidden = true;
  overlay.append(Object.assign(document.createElement('div'), { className: 'ow-drop-label', textContent: label }));
  document.body.append(overlay);

  // dragenter/dragleave fire for every child element; count them to know when the drag leaves the page.
  let depth = 0;
  const hide = () => {
    depth = 0;
    overlay.hidden = true;
  };
  window.addEventListener('dragenter', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    depth++;
    overlay.hidden = false;
  });
  window.addEventListener('dragover', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    e.dataTransfer!.dropEffect = 'copy';
  });
  window.addEventListener('dragleave', (e) => {
    if (!hasFiles(e)) return;
    if (--depth <= 0) hide();
  });
  window.addEventListener('drop', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    hide();
    void droppedFiles(e).then(({ files, skipped }) => onDrop(files, skipped.map((name) => t('folder', name))));
  });
}

let toastTimer: ReturnType<typeof setTimeout> | undefined;

/** A short message at the bottom of the page. */
export function toast(message: string, kind: 'info' | 'error' = 'info'): void {
  let node = document.querySelector<HTMLElement>('.ow-toast');
  if (!node) {
    node = document.createElement('div');
    node.className = 'ow-toast';
    node.setAttribute('role', 'status');
    document.body.append(node);
  }
  node.textContent = message;
  node.dataset.kind = kind;
  node.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (node.hidden = true), 6000);
}
