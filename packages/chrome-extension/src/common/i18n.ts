// UI text of the Chrome extension's own pages in English and Japanese, following the browser's
// UI language. (The views shared with VS Code are in English.) The manifest's name and
// description come from _locales instead.

const en = {
  dropTitle: 'Drop files here',
  dropSub: 'or click to choose files',
  privacyNote: 'Files are read on this computer and are never uploaded.',
  recentTitle: 'Recent files',
  recentRemove: 'Remove from the list',
  recentOpened: 'Opened {0}',
  dropToOpen: 'Drop to open',
  dropToOpenInNewTab: 'Drop to open in a new tab',
  notSupported: 'Not supported: {0}. Office Workbench opens .docx, .xlsx, .pptx, .pdf and .csv files.',
  folder: '{0} (folder)',
  openFailed: 'Could not open the file: {0}',
  pickerDescription: 'Office documents',
  formatDocx: 'Word document',
  formatXlsx: 'Excel workbook',
  formatPptx: 'PowerPoint presentation',
  formatPdf: 'PDF document',
  formatCsv: 'CSV / TSV file',
  open: 'Open…',
  openTitle: 'Open files in new tabs',
  undo: 'Undo',
  undoTitle: 'Undo (Ctrl+Z)',
  redo: 'Redo',
  redoTitle: 'Redo (Ctrl+Y)',
  save: 'Save',
  saveTitle: 'Save (Ctrl+S)',
  saveAs: 'Save as…',
  saveAsTitle: 'Save as (Ctrl+Shift+S)',
  unsaved: 'Unsaved changes',
  readOnly: 'Read-only',
  readOnlyTitle: 'PDF files are shown read-only.',
  copy: 'Copy',
  copyTitle: 'Opened without access to the original file: saving asks where to save.',
  notAvailable: 'This file is no longer available here. Open it again.',
  opening: 'Opening {0}…',
  allowAgain: 'Allow Office Workbench to read this file again.',
  openNamed: 'Open {0}',
  accessDenied: 'Access to the file was not allowed.',
  tooLarge: 'The file is too large to open ({0} MB).',
  movedOrDeleted: '{0} was moved or deleted.',
  couldNotRead: 'Could not read {0}.\n{1}',
  needWrite: 'Saving needs permission to change {0}.',
  changedConfirm: '{0} was changed by another program after it was opened here.\n\nOverwrite it with your changes?',
  saved: 'Saved {0}',
  savedAs: 'Saved as {0}',
  encodingError: '{0} Remove that character to save the file.',
  saveMovedOrDeleted: '{0} was moved or deleted. Use "Save as" to save it somewhere else.',
  saveFailed: 'Could not save {0}: {1} If the file is open in another program (such as Excel), close it there or use "Save as".',
  changedWarning: '{0} was changed by another program. Saving will ask before overwriting it.',
  reloaded: '{0} was changed by another program and has been reloaded.',
};

export type MessageKey = keyof typeof en;

const ja: Record<MessageKey, string> = {
  dropTitle: 'ここにファイルをドロップ',
  dropSub: 'またはクリックしてファイルを選択',
  privacyNote: 'ファイルはこのコンピューター上で読み込まれ、アップロードされることはありません。',
  recentTitle: '最近使ったファイル',
  recentRemove: '一覧から削除',
  recentOpened: '前回: {0}',
  dropToOpen: 'ドロップして開く',
  dropToOpenInNewTab: 'ドロップして新しいタブで開く',
  notSupported: '対応していないファイルです: {0}。開けるのは .docx / .xlsx / .pptx / .pdf / .csv ファイルです。',
  folder: '{0}（フォルダー）',
  openFailed: 'ファイルを開けませんでした: {0}',
  pickerDescription: 'Office ファイル',
  formatDocx: 'Word 文書',
  formatXlsx: 'Excel ブック',
  formatPptx: 'PowerPoint プレゼンテーション',
  formatPdf: 'PDF ファイル',
  formatCsv: 'CSV / TSV ファイル',
  open: '開く…',
  openTitle: 'ファイルを新しいタブで開く',
  undo: '元に戻す',
  undoTitle: '元に戻す (Ctrl+Z)',
  redo: 'やり直し',
  redoTitle: 'やり直し (Ctrl+Y)',
  save: '保存',
  saveTitle: '上書き保存 (Ctrl+S)',
  saveAs: '名前を付けて保存…',
  saveAsTitle: '名前を付けて保存 (Ctrl+Shift+S)',
  unsaved: '未保存の変更があります',
  readOnly: '読み取り専用',
  readOnlyTitle: 'PDF は閲覧のみです。',
  copy: 'コピー',
  copyTitle: '元のファイルにアクセスできない状態で開いています。保存するときに保存先を選びます。',
  notAvailable: 'このファイルはここでは開けなくなりました。もう一度開いてください。',
  opening: '{0} を開いています…',
  allowAgain: 'このファイルを読み込むには、もう一度アクセスを許可してください。',
  openNamed: '{0} を開く',
  accessDenied: 'ファイルへのアクセスが許可されませんでした。',
  tooLarge: 'ファイルが大きすぎるため開けません（{0} MB）。',
  movedOrDeleted: '{0} は移動または削除されました。',
  couldNotRead: '{0} を読み込めませんでした。\n{1}',
  needWrite: '保存するには {0} への書き込みを許可してください。',
  changedConfirm: '{0} は、ここで開いた後に別のプログラムで変更されています。\n\nこちらの変更で上書きしますか？',
  saved: '{0} を保存しました',
  savedAs: '{0} として保存しました',
  encodingError: '{0} その文字を削除すると保存できます。',
  saveMovedOrDeleted: '{0} は移動または削除されました。「名前を付けて保存」で別の場所に保存してください。',
  saveFailed: '{0} を保存できませんでした: {1} 別のプログラム（Excel など）で開いている場合は、そちらで閉じるか「名前を付けて保存」を使ってください。',
  changedWarning: '{0} が別のプログラムで変更されました。保存するときに上書きするか確認します。',
  reloaded: '{0} が別のプログラムで変更されたため、読み込み直しました。',
};

/** The browser's UI language inside the extension; English elsewhere (tests, plain pages). */
export const language: 'en' | 'ja' = globalThis.chrome?.i18n?.getUILanguage?.().toLowerCase().startsWith('ja') ? 'ja' : 'en';

const messages = language === 'ja' ? ja : en;

/** The message for `key`, with {0}, {1}… replaced by `args`. */
export function t(key: MessageKey, ...args: (string | number)[]): string {
  return messages[key].replace(/\{(\d)\}/g, (_, i: string) => String(args[Number(i)] ?? ''));
}

/** Fills elements marked data-i18n (text) and data-i18n-title (tooltip). */
export function localize(root: ParentNode = document): void {
  document.documentElement.lang = language;
  for (const node of root.querySelectorAll<HTMLElement>('[data-i18n]')) node.textContent = t(node.dataset.i18n as MessageKey);
  for (const node of root.querySelectorAll<HTMLElement>('[data-i18n-title]')) node.title = t(node.dataset.i18nTitle as MessageKey);
}
