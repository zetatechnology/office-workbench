// Launcher: choose files with the picker or drop them anywhere on the page.
import { pickFiles, type FileSource } from '../common/files';
import { describeSkipped, enableFileDrop, openFiles, toast } from '../common/open';
import { pruneFiles } from '../common/store';
import './launcher.css';

async function open(files: FileSource[], skipped: string[] = []): Promise<void> {
  try {
    // The first file replaces the launcher, the rest open in new tabs.
    skipped.push(...(await openFiles(files, { replaceCurrent: true })));
    if (skipped.length) toast(describeSkipped(skipped), 'error');
  } catch (e) {
    toast(`Could not open the file: ${(e as Error).message}`, 'error');
  }
}

document.getElementById('drop-zone')!.addEventListener('click', () => {
  pickFiles().then((files) => open(files), (e: Error) => toast(e.message, 'error'));
});

enableFileDrop((files, skipped) => void open(files, skipped.map((name) => `${name} (folder)`)));

void pruneFiles().catch(() => undefined);
