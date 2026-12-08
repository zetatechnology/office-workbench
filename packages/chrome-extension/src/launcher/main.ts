// Launcher: choose files with the picker, drop them anywhere on the page, or reopen a recent file.
import { pickFiles, type FileSource } from '../common/files';
import { language, localize, t } from '../common/i18n';
import { describeSkipped, enableFileDrop, focusOpenTab, openFiles, toast, viewerUrl } from '../common/open';
import { pruneFiles, putFile, recentFiles, removeFile, type StoredFile } from '../common/store';
import './launcher.css';

const recentSection = document.getElementById('recent')!;
const recentList = document.getElementById('recent-list')!;
const dateFormat = new Intl.DateTimeFormat(language, { dateStyle: 'medium', timeStyle: 'short' });

async function open(files: FileSource[], skipped: string[] = []): Promise<void> {
  try {
    // The first file replaces the launcher, the rest open in new tabs.
    skipped.push(...(await openFiles(files, { replaceCurrent: true })));
    if (skipped.length) toast(describeSkipped(skipped), 'error');
  } catch (e) {
    toast(t('openFailed', (e as Error).message), 'error');
  }
}

async function openRecent(record: StoredFile): Promise<void> {
  try {
    // Ask for access here, while the click counts as a user gesture; the viewer then reads it directly.
    await record.handle!.requestPermission({ mode: 'read' });
    const id = await putFile({ name: record.name, handle: record.handle });
    if (!(await focusOpenTab(id))) location.assign(viewerUrl(id));
    else void renderRecent();
  } catch (e) {
    toast(t('openFailed', (e as Error).message), 'error');
  }
}

async function renderRecent(): Promise<void> {
  const records = await recentFiles();
  recentList.replaceChildren(
    ...records.map((record) => {
      const item = document.createElement('li');
      item.className = 'recent-item';
      const openButton = document.createElement('button');
      openButton.type = 'button';
      openButton.className = 'recent-open';
      openButton.title = record.name;
      openButton.append(
        Object.assign(document.createElement('span'), { className: 'recent-name', textContent: record.name }),
        Object.assign(document.createElement('span'), {
          className: 'recent-time',
          textContent: t('recentOpened', dateFormat.format(record.opened)),
        }),
      );
      openButton.onclick = () => void openRecent(record);
      const remove = document.createElement('button');
      remove.type = 'button';
      remove.className = 'recent-remove';
      remove.textContent = '×';
      remove.title = t('recentRemove');
      remove.setAttribute('aria-label', `${t('recentRemove')}: ${record.name}`);
      remove.onclick = () => void removeFile(record.id).then(renderRecent);
      item.append(openButton, remove);
      return item;
    }),
  );
  recentSection.hidden = records.length === 0;
}

localize();

document.getElementById('drop-zone')!.addEventListener('click', () => {
  pickFiles().then((files) => open(files), (e: Error) => toast(e.message, 'error'));
});

enableFileDrop((files, folders) => void open(files, folders));

// Coming back to the launcher (e.g. with the Back button) shows the list as it is now.
window.addEventListener('pageshow', () => void renderRecent().catch(() => undefined));

void pruneFiles()
  .catch(() => undefined)
  .then(renderRecent);
