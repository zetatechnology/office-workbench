// Loads packages/chrome-extension/dist into Chrome for Testing and drives the launcher and viewer.
// File pickers cannot be automated, so files are put in the origin private file system (OPFS),
// whose handles behave like picked files (readable, writable, no permission prompt), and stored
// the way the launcher stores picked files.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import puppeteer, { type Browser, type Page } from 'puppeteer';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';

const here = path.dirname(fileURLToPath(import.meta.url));
const dist = path.resolve(here, '../dist');
const fixture = (name: string) => readFileSync(path.resolve(here, '../../../test-fixtures', name)).toString('base64');

let browser: Browser;
let origin: string;

/**
 * Chrome for Testing with the extension. GitHub's Ubuntu runners block Chrome's sandbox (AppArmor).
 * Chrome on Linux ignores --lang for the UI language and reads LANGUAGE/LANG instead, so set both.
 */
function launch(lang: string): Promise<Browser> {
  const args = [`--lang=${lang}`, ...(process.env.CI ? ['--no-sandbox'] : [])];
  const posixLocale = lang.replace('-', '_');
  const env = { ...process.env, LANGUAGE: posixLocale, LANG: `${posixLocale}.UTF-8` };
  return puppeteer.launch({ headless: true, enableExtensions: [dist], pipe: true, args, env });
}

beforeAll(async () => {
  browser = await launch('en-US');
  const worker = await browser.waitForTarget((t) => t.type() === 'service_worker' && t.url().startsWith('chrome-extension://'));
  // URL.origin is "null" for chrome-extension: URLs in Node.
  origin = worker.url().split('/').slice(0, 3).join('/');
});

afterAll(async () => {
  await browser?.close();
});

/** A new tab on an extension page, collecting console errors and uncaught exceptions. */
async function openPage(pagePath: string): Promise<{ page: Page; errors: string[] }> {
  const page = await browser.newPage();
  const errors: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(message.text());
  });
  page.on('pageerror', (error) => errors.push(String(error)));
  await page.goto(`${origin}/${pagePath}`);
  return { page, errors };
}

/** Copies a fixture into OPFS (under `name`) and stores its handle; returns the record id. */
async function addFile(page: Page, fixtureName: string, name = fixtureName): Promise<string> {
  return page.evaluate(
    async (name, base64) => {
      const bytes = Uint8Array.from(atob(base64), (c) => c.charCodeAt(0));
      const root = await navigator.storage.getDirectory();
      const handle = await root.getFileHandle(name, { create: true });
      const writable = await handle.createWritable();
      await writable.write(bytes);
      await writable.close();
      const id = crypto.randomUUID();
      await new Promise<void>((resolve, reject) => {
        const request = indexedDB.open('office-workbench', 1);
        request.onupgradeneeded = () => request.result.createObjectStore('files', { keyPath: 'id' });
        request.onsuccess = () => {
          const tx = request.result.transaction('files', 'readwrite');
          tx.objectStore('files').put({ id, name, handle, opened: Date.now() });
          tx.oncomplete = () => resolve();
          tx.onerror = () => reject(tx.error);
        };
      });
      return id;
    },
    name,
    fixture(fixtureName),
  );
}

/** Size and modification time of an OPFS file. */
function opfsFile(page: Page, name: string): Promise<{ size: number; lastModified: number }> {
  return page.evaluate(async (name) => {
    const file = await (await (await navigator.storage.getDirectory()).getFileHandle(name)).getFile();
    return { size: file.size, lastModified: file.lastModified };
  }, name);
}

describe('Chrome extension', () => {
  it('shows the launcher', async () => {
    const { page, errors } = await openPage('launcher.html');
    expect(await page.$eval('.drop-title', (el) => el.textContent)).toBe('Drop files here');
    expect(errors).toEqual([]);
    await page.close();
  });

  it('follows a Japanese browser UI', async () => {
    const japanese = await launch('ja');
    try {
      const worker = await japanese.waitForTarget((t) => t.type() === 'service_worker' && t.url().startsWith('chrome-extension://'));
      const page = await japanese.newPage();
      await page.goto(`${worker.url().split('/').slice(0, 3).join('/')}/viewer.html`);
      expect(await page.$eval('#open-button', (el) => el.textContent)).toBe('開く…');
      expect(await page.$eval('html', (el) => el.lang)).toBe('ja');
    } finally {
      await japanese.close();
    }
  });

  it('opens a dropped file (without a handle) as a copy', async () => {
    const { page, errors } = await openPage('launcher.html');
    await page.evaluate(async (base64) => {
      const bytes = Uint8Array.from(atob(base64), (c) => c.charCodeAt(0));
      const data = new DataTransfer();
      data.items.add(new File([bytes], 'dropped.csv'));
      window.dispatchEvent(new DragEvent('drop', { dataTransfer: data, bubbles: true }));
    }, fixture('sample.csv'));
    await page.waitForFunction(() => location.pathname.endsWith('/viewer.html'));
    await page.waitForSelector('.grid-cells');
    expect(await page.$eval('#badge', (el) => !el.hidden && el.textContent)).toBe('Copy');
    expect(await page.title()).toBe('dropped.csv – Office Workbench');
    expect(errors).toEqual([]);
    await page.close();
  });

  it('shows PDFs under the extension CSP (direct worker, wasm decoders)', async () => {
    const { page, errors } = await openPage('launcher.html');
    const id = await addFile(page, 'sample.pdf');
    await page.goto(`${origin}/viewer.html?id=${id}`);
    await page.waitForSelector('.pdfViewer .page canvas', { timeout: 20_000 });
    await page.waitForFunction(() => document.querySelector('.textLayer')?.textContent?.includes('Office Workbench'));
    expect(await page.$eval('#badge', (el) => el.textContent)).toBe('Read-only');
    expect(await page.$eval('#edit-actions', (el) => (el as HTMLElement).hidden)).toBe(true);
    expect(errors).toEqual([]);
    await page.close();
  });

  it('edits a workbook, undoes, redoes and saves it back to the file', async () => {
    const { page, errors } = await openPage('launcher.html');
    const id = await addFile(page, 'sample.xlsx', 'edit.xlsx');
    const before = await opfsFile(page, 'edit.xlsx');
    await page.goto(`${origin}/viewer.html?id=${id}`);
    await page.waitForSelector('.grid-cells');
    // Select A1, move down to an empty row and type.
    await page.click('.grid-body', { offset: { x: 10, y: 10 } });
    for (let i = 0; i < 15; i++) await page.keyboard.press('ArrowDown');
    await page.keyboard.type('e2e value');
    await page.keyboard.press('Enter');
    await page.waitForFunction(() => document.title.startsWith('● '));
    await page.waitForFunction(() => document.querySelector('.grid-cells')!.textContent!.includes('e2e value'));

    await page.keyboard.down('Control');
    await page.keyboard.press('z');
    await page.keyboard.up('Control');
    // The header updates when the worker replies, the grid once the view has the undone cells.
    await page.waitForFunction(() => !document.title.startsWith('● '));
    await page.waitForFunction(() => !document.querySelector('.grid-cells')!.textContent!.includes('e2e value'));

    await page.keyboard.down('Control');
    await page.keyboard.press('y');
    await page.keyboard.press('s');
    await page.keyboard.up('Control');
    await page.waitForFunction(() => document.querySelector('.ow-toast')?.textContent === 'Saved edit.xlsx');
    expect(await page.title()).toBe('edit.xlsx – Office Workbench');
    const after = await opfsFile(page, 'edit.xlsx');
    expect(after.lastModified).toBeGreaterThan(before.lastModified);

    // The saved file has the edit.
    await page.reload();
    await page.waitForSelector('.grid-cells');
    await page.waitForFunction(() => document.querySelector('.grid-cells')!.textContent!.includes('e2e value'));
    expect(errors).toEqual([]);
    await page.close();
  });

  it('reloads a file changed by another program when it has no unsaved changes', async () => {
    const { page, errors } = await openPage('launcher.html');
    const id = await addFile(page, 'sample.csv', 'changed.csv');
    await page.goto(`${origin}/viewer.html?id=${id}`);
    await page.waitForSelector('.grid-cells');
    await new Promise((resolve) => setTimeout(resolve, 1100)); // a later modification time
    await page.evaluate(async () => {
      const handle = await (await navigator.storage.getDirectory()).getFileHandle('changed.csv');
      const writable = await handle.createWritable();
      await writable.write('changed elsewhere,1\n');
      await writable.close();
      window.dispatchEvent(new Event('focus'));
    });
    await page.waitForFunction(() => document.querySelector('.grid-cells')!.textContent!.includes('changed elsewhere'));
    expect(await page.$eval('.ow-toast', (el) => el.textContent)).toBe('changed.csv was changed by another program and has been reloaded.');
    expect(errors).toEqual([]);
    await page.close();
  });

  it('lists recent files and switches to the tab already showing one', async () => {
    const { page: viewer } = await openPage('launcher.html');
    const id = await addFile(viewer, 'sample.docx', 'recent.docx');
    await viewer.goto(`${origin}/viewer.html?id=${id}`);
    await viewer.waitForSelector('.docx-wrapper, .docx');

    const { page: launcher, errors } = await openPage('launcher.html');
    await launcher.waitForSelector('.recent-item');
    const names = await launcher.$$eval('.recent-name', (els) => els.map((el) => el.textContent));
    expect(names).toContain('recent.docx');
    const pagesBefore = (await browser.pages()).length;
    await launcher.evaluate(() => {
      const button = [...document.querySelectorAll<HTMLButtonElement>('.recent-open')].find((b) => b.textContent!.includes('recent.docx'));
      button!.click();
    });
    await new Promise((resolve) => setTimeout(resolve, 1000));
    // The viewer answered: the launcher stays, and no new tab was opened.
    expect(launcher.url()).toBe(`${origin}/launcher.html`);
    expect((await browser.pages()).length).toBe(pagesBefore);

    // Removing it from the list.
    await launcher.evaluate(() => {
      const row = [...document.querySelectorAll('.recent-item')].find((r) => r.textContent!.includes('recent.docx'));
      row!.querySelector<HTMLButtonElement>('.recent-remove')!.click();
    });
    await launcher.waitForFunction(() => ![...document.querySelectorAll('.recent-name')].some((el) => el.textContent === 'recent.docx'));
    expect(errors).toEqual([]);
    await launcher.close();
    await viewer.close();
  });
});
