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
- **ホストとビューのつなぎ**: 拡張機能ページはインラインスクリプト不可のため、`host.js` を viewer バンドルの前に読み込み、`acquireVsCodeApi` を定義する。メッセージは dev-preview と同じく順番を保つキューで処理し、返信は `message` イベントとして配る
- **処理スレッド**: 最初はページのメインスレッドで core を動かす。大きなファイルで UI が固まる場合は、メッセージがすでに直列化可能なので Worker に移す
- **同じファイルを複数タブで開いた場合**: 当面は別々のセッションとして扱い、保存時の変更検知（後述）で上書き事故を防ぐ。必要なら `isSameEntry()` で既存タブにフォーカスする

### パッケージ構成

```
packages/
  core/               解析・編集のロジック（共通）
  viewer/             表示・編集の画面（共通。旧 webview。pdf の worker 読み込みを差し替え可能にする小改修）
  vscode-extension/   VS Code 拡張（旧 extension）
  chrome-extension/   Chrome 拡張（新規）
    manifest.json       version はビルド時に入れる
    static/             launcher.html / viewer.html
    src/background.ts   service worker
    src/common/         ファイル種別・IndexedDB・タブで開く処理・テーマ（--vscode-* 変数のライト / ダーク）
    src/launcher/       ランチャー画面
    src/viewer/         ビューア（in-page のホスト。セッション・今後は保存・キー操作）
    test/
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

- **ランチャー**: ドロップゾーン、「ファイルを開く」ボタン、最近使ったファイル（最大 20 件程度、削除可能）
- **ビューア**: 既存 webview の上に細いヘッダー（ファイル名、未保存の印、保存ボタン、名前を付けて保存）。ページ全体がドロップ先
- **テーマ**: 既存 CSS は `--vscode-*` 変数に依存しているので、`theme.css` でライト / ダークを `prefers-color-scheme` で定義する（値は dev-preview の `THEMES` を流用し、dev-preview もこの CSS を使うようにして二重管理を避ける）
- **キー操作**: VS Code が担っていた Ctrl+Z / Ctrl+Y / Ctrl+S を ChromeHost が受け持つ（dev-preview と同じく、入力中のセルエディタでは奪わない）
- **UI 言語**: 当面は既存 UI と同じ（英語）。ランチャーなど新規部分も英語で作り、必要になれば `_locales` で日本語化

## 6. Manifest V3 と CSP

- `permissions`: なし。`action` と `background.service_worker` のみ
- `content_security_policy.extension_pages`: `script-src 'self' 'wasm-unsafe-eval'; object-src 'self'`（pdf.js の wasm デコーダのため）
- pdf.js の worker: 拡張機能ページでは blob: の Worker が既定の CSP で許可されないため、`chrome-extension://` 上の `pdf.worker.js` を直接読み込む。`pdf/main.ts` の worker 生成をホストから差し替えられるようにする
- CMap・フォント・wasm・ICC: 既存と同じく `pdfjs/` に同梱
- docx-preview が挿入する `<style>`: MV3 の既定 CSP は style を制限しないので対応不要

## 7. ビルド・テスト・配布

- `scripts/build.mjs` に Chrome 用の出力（`packages/chrome-extension/dist`）を追加。webview バンドルは共通、`manifest.json`・アイコン・`pdfjs/`・`ThirdPartyNotices.txt`・`LICENSE` をコピー
- `npm run package:chrome` で Web Store 用の zip を作る。`manifest.json` の `version` はルートのバージョンと合わせる
- テスト: core は既存の Vitest。ChromeHost のセッション管理（Undo / Redo・未保存カウント・保存の順序）は DOM・Chrome API から切り離して Vitest で検証
- 動作確認: `chrome://extensions` →「パッケージ化されていない拡張機能を読み込む」で `packages/chrome-extension/dist`。必要になれば Puppeteer で E2E

## 8. マイルストーン

| Phase | 内容 |
|---|---|
| C1 閲覧（済） | パッケージ追加、ビルド、ランチャー（ファイル選択・D&D）、ビューア（全形式の表示）、テーマ、pdf.js の worker 対応 |
| C2 編集・保存（済） | ChromeHost のセッション・Undo / Redo、上書き保存・名前を付けて保存、未保存表示と警告、変更検知 |
| C3 仕上げ | 最近使ったファイル、タブ再読み込み時の復元、大きなファイルの Worker 化（必要なら）、アイコン、Web Store 用の zip と説明文 |

## 9. 決めておきたい論点

- 拡張機能の名前と配布方法（Chrome Web Store 公開 / 社内配布 / 非公開）。公開する場合はプライバシーポリシー（ファイルを外部に送らない旨）が必要
- Edge アドオンにも出すか（同じ zip でほぼ出せる）
- 同じファイルを複数タブで開いたとき、既存タブに切り替えるか
