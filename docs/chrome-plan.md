# Office Workbench for Chrome 実装方針（ドラフト）

VS Code 版と同じ core / webview を使い、Chrome 拡張機能として Word / Excel / PowerPoint / PDF / CSV を閲覧・編集する。

## 1. スコープ

| 区分 | 内容 |
|---|---|
| 入口 | 拡張機能アイコン → 拡張機能ページ（ランチャー）を新しいタブで開く。ファイル選択またはドラッグ＆ドロップで開く |
| 対象形式 | VS Code 版と同じ（`.docx/.docm`、`.xlsx/.xlsm`、`.pptx/.pptm`、`.pdf`、`.csv/.tsv/.tab`） |
| 編集 | VS Code 版と同じ編集機能。Undo / Redo、元ファイルへの上書き保存、名前を付けて保存 |
| 対象外（当面） | 既定のプログラム（ファイルの関連付け）、Web 上のファイルの横取り、Git 差分、言語モデルツール、Markdown 表示・PDF 書き出し、CSV のテキスト表示、Hot Exit 相当のバックアップ |

## 2. 基本方針

1. **core と webview はそのまま共有する**。`packages/core` は VS Code 非依存（Node API も未使用）なので、ブラウザでそのまま動く。webview の VS Code 依存は `common/host.ts` の `acquireVsCodeApi()` だけ
2. **ホスト役（VS Code の Extension Host が担っていた部分）は拡張機能ページ内で動かす**。`scripts/dev-preview.mjs` が「`acquireVsCodeApi` を差し替えて core に転送する」形をすでに実証しているので、それをブラウザ内で完結させる
3. **権限はゼロを目指す**。`chrome.tabs.create` も IndexedDB も権限不要。Web Store の審査と利用者の不安を最小にする
4. **ファイルアクセスは File System Access API**。ハンドルを持つことで上書き保存できる

## 3. アーキテクチャ

```
┌──────────────── Chrome 拡張機能（MV3） ────────────────┐
│ service worker: action.onClicked → launcher.html を開く │
│                                                        │
│ launcher.html（ランチャー）                              │
│  ├ ドロップゾーン / 「ファイルを開く」(showOpenFilePicker) │
│  └ 最近使ったファイル（IndexedDB のハンドル）              │
│        │ ハンドルを IndexedDB に保存し id を渡す           │
│        ▼                                               │
│ viewer.html?id=<id>（1 タブ = 1 ファイル）               │
│  ├ host.js（ChromeHost）                               │
│  │   ├ FileSystemFileHandle の読み書き・権限要求          │
│  │   ├ core の Session（WorkbookSession など）           │
│  │   ├ Undo / Redo スタック・未保存カウント                │
│  │   └ Ctrl+S / Ctrl+Z / Ctrl+Y、beforeunload、タイトル  │
│  └ docx.js / xlsx.js / pptx.js / pdf.js（既存 webview）  │
└────────────────────────────────────────────────────────┘
```

- **ファイルの受け渡し**: `FileSystemFileHandle` は URL に載せられないため、IndexedDB（構造化複製できる）に保存して `?id=` で渡す。タブの再読み込みやタブ復元でも同じファイルを開き直せる（読み取り権限が切れていれば「再度開く」ボタンでユーザー操作から `requestPermission`）
- **ホストとビューのつなぎ**: 拡張機能ページはインラインスクリプト不可のため、`viewer.js` が `acquireVsCodeApi` を定義してからビューのバンドルを読み込む。メッセージは dev-preview と同じく順番を保つキューで処理し、返信は `message` イベントとして配る
- **処理スレッド**: core（DocumentHost）は Worker（`viewer-worker.js`）で動かす。ページ側の `RemoteHost` が同じ操作を Worker に送り、未保存・Undo / Redo の状態を返信ごとに受け取る。C3 で計測した結果（Node、core のみ）:

  | ファイル | 最初のシートの表示 | 1 セル編集 | 保存 |
  |---|---|---|---|
  | CSV 10 万行 × 10 列（10 MB） | 0.04 秒 | 0.01 秒未満 | 0.01 秒 |
  | xlsx 2 万行 × 10 列 | 2.0 秒 | 0.2 秒 | 0.5 秒 |
  | xlsx 10 万行 × 10 列（シート XML 45 MB） | 11.6 秒 | 1.2 秒 | 3.7 秒 |

  VS Code では別プロセス（拡張ホスト）で動くが、Chrome でメインスレッドに置くとこの間ページが固まるため Worker に移した（xlsx の読み込み自体の高速化は core 側の今後の課題）
- **同じファイルを複数タブで開いた場合**: ファイルを記録するときに `isSameEntry()` で同じファイルの記録を再利用し（id が同じになる）、BroadcastChannel でその id を表示中のタブを探して前面に出す。見つからなければ新しいタブで開く

### パッケージ構成

```
packages/
  core/               解析・編集のロジック（共通）
  viewer/             表示・編集の画面（共通。旧 webview。pdf の worker 読み込みを差し替え可能にする小改修）
  vscode-extension/   VS Code 拡張（旧 extension）
  chrome-extension/   Chrome 拡張（新規）
    manifest.json       Chrome 版独自の version（タグ chrome-v<version>）
    _locales/           拡張機能名・説明（en / ja）
    icons/              16 / 32 / 48 / 128 px（npm run chrome-icons で生成）
    static/             launcher.html / viewer.html
    src/background.ts   service worker
    src/common/         ファイル種別・IndexedDB・タブで開く処理・UI 文言（en / ja）・テーマ（--vscode-* 変数のライト / ダーク）
    src/launcher/       ランチャー画面（最近使ったファイル）
    src/viewer/         ビューア（保存・キー操作・変更検知）、DocumentHost（session.ts）とそれを動かす Worker
    test/               単体テスト（DocumentHost など）
    e2e/                Puppeteer で拡張機能を読み込む E2E テスト
```

ビューアのバンドルは各拡張機能の `dist/webview/` に出力する（VS Code の webview 用 HTML と Chrome の viewer.html が参照する場所）。

## 4. ファイルの開き方・保存

| 操作 | 実装 |
|---|---|
| ファイルを開く | `showOpenFilePicker`（対象拡張子で絞り込み）。`<input type=file>` はハンドルが取れないため使わない |
| ドラッグ＆ドロップ | ランチャーとビューアの両方で受け付ける。`DataTransferItem.getAsFileSystemHandle()` でハンドルを取る（取れない場合は読み取り専用で開き、保存は「名前を付けて保存」）。複数ファイルはそれぞれ新しいタブで開く。ビューアへのドロップも新しいタブで開く |
| 上書き保存（Ctrl+S） | 初回に `requestPermission({ mode: 'readwrite' })`（キー操作・クリックがユーザー操作として扱われる）→ `createWritable()` で書き込み |
| 名前を付けて保存（Ctrl+Shift+S） | `showSaveFilePicker`。保存後はそのファイルを開いている状態にする |
| 他のプログラムによる変更 | ファイル監視はできないため、タブのフォーカス時に `lastModified` を比べ、未保存の変更がなければ再読み込み。保存前にも比べ、変わっていれば確認ダイアログ |
| 書き込み失敗 | Office で開いていてロックされている場合など。理由をトーストで表示し、「名前を付けて保存」を案内 |
| 未保存の表示 | タブのタイトル先頭に「● 」、ページを閉じるときに `beforeunload` で警告 |

## 5. 画面

- **ランチャー**: ドロップゾーン（クリックでファイル選択）、最近使ったファイル（最大 30 件、削除可能）
- **ビューア**: 既存 webview の上に細いヘッダー（ファイル名、未保存の印、保存ボタン、名前を付けて保存）。ページ全体がドロップ先
- **テーマ**: 既存 CSS は `--vscode-*` 変数に依存しているので、`theme.css` でライト / ダークを `prefers-color-scheme` で定義する（値は dev-preview の `THEMES` を流用し、dev-preview もこの CSS を使うようにして二重管理を避ける）
- **キー操作**: VS Code が担っていた Ctrl+Z / Ctrl+Y / Ctrl+S を ChromeHost が受け持つ（dev-preview と同じく、入力中のセルエディタでは奪わない）
- **UI 言語**: Chrome 版独自の部分（ランチャー、ヘッダー、メッセージ）はブラウザの言語に従って英語 / 日本語（`src/common/i18n.ts`）。拡張機能名・説明は `_locales`。VS Code 版と共通のビューア部分は英語のまま

## 6. Manifest V3 と CSP

- `permissions`: なし。`action` と `background.service_worker` のみ
- `content_security_policy.extension_pages`: `script-src 'self' 'wasm-unsafe-eval'; object-src 'self'`（pdf.js の wasm デコーダのため）
- pdf.js の worker: 拡張機能ページでは blob: の Worker が既定の CSP で許可されないため、`chrome-extension://` 上の `pdf.worker.js` を直接読み込む。`pdf/main.ts` の worker 生成をホストから差し替えられるようにする
- CMap・フォント・wasm・ICC: 既存と同じく `pdfjs/` に同梱
- docx-preview が挿入する `<style>`: MV3 の既定 CSP は style を制限しないので対応不要

## 7. ビルド・テスト・配布

- `scripts/build.mjs` に Chrome 用の出力（`packages/chrome-extension/dist`）を追加。webview バンドルは共通、`manifest.json`・アイコン・`pdfjs/`・`ThirdPartyNotices.txt`・`LICENSE` をコピー
- `npm run package:chrome` で Web Store 用の zip を作る（ソースマップは除く）。`manifest.json` の `version` は Chrome 版独自で、リリースは `chrome-v<version>` タグ（`release-chrome.yml`）。提出の手順と掲載情報は [chrome-web-store.md](chrome-web-store.md)
- テスト: core は既存の Vitest。ChromeHost のセッション管理（Undo / Redo・未保存カウント・保存の順序）は DOM・Chrome API から切り離して Vitest で検証
- 動作確認: `chrome://extensions` →「パッケージ化されていない拡張機能を読み込む」で `packages/chrome-extension/dist`
- E2E: `npm run test:e2e`。Puppeteer が Chrome for Testing に拡張機能を読み込み、ランチャー・ドロップ・PDF（拡張機能の CSP 下）・Excel の編集と保存・変更検知・最近使ったファイルとタブの切り替え・日本語 UI を確認する。ファイル選択画面は自動化できないため、OPFS のファイルハンドルを選んだファイルの代わりに使う。CI でも実行

## 8. マイルストーン

| Phase | 内容 |
|---|---|
| C1 閲覧（済） | パッケージ追加、ビルド、ランチャー（ファイル選択・D&D）、ビューア（全形式の表示）、テーマ、pdf.js の worker 対応 |
| C2 編集・保存（済） | ChromeHost のセッション・Undo / Redo、上書き保存・名前を付けて保存、未保存表示と警告、変更検知 |
| C3 仕上げ（済） | 最近使ったファイル、同じファイルのタブへの切り替え、大きなファイルの Worker 化、英語 / 日本語、アイコン、Chrome 版独自のバージョン、Web Store 用の zip・説明文・プライバシーポリシー、E2E テスト、リリースのワークフロー |
| 公開 | `main` へのマージ（公開リポジトリに出る）、Chrome Web Store・Edge アドオンへの初回提出（手作業）、以後はタグでリリース |

## 9. 決めておきたい論点

- 配布方法（Chrome Web Store 公開 / 限定公開 / 社内配布）と、Edge アドオンにも出すか（同じ zip で出せる）
- 16 / 32 px アイコンを小さいサイズ向けにデザインし直すか（現在は 256 px からの縮小）
- 公開後の候補: Web 上の Office ファイルをダウンロードせずに開く、Markdown 表示・2 ファイル比較、Markdown の PDF 書き出し、既定のプログラム（PWA 版）
