# Chrome Web Store / Edge Add-ons への提出

Chrome 拡張機能を公開するときの手順と、掲載情報の下書き。

## 初回の手順

1. Chrome Web Store の開発者登録（Google アカウント、登録料 5 ドル）。公開者名・連絡先メールを設定
2. `npm run package:chrome` で `packages/chrome-extension/office-workbench-chrome-<version>.zip` を作る
3. デベロッパー ダッシュボードで「新しいアイテム」→ zip をアップロード
4. 下記の掲載情報・プライバシー・配布を入力して審査に提出
5. 承認後、拡張機能 ID を控える（リリースの自動化で `CWS_EXTENSION_ID` に使う）
6. Edge アドオン（Microsoft Partner Center）にも同じ zip と掲載情報で提出できる

2 回目以降は「リリース」の手順で、タグを push すると `release-chrome.yml` がビルド・GitHub Release への添付・（シークレットがあれば）ストアへのアップロードまで行う。

## 掲載情報

| 項目 | 内容 |
|---|---|
| 名前 | Office Workbench（manifest の `_locales` から） |
| 概要（132 文字以内） | manifest の `extDescription`（en / ja） |
| カテゴリ | 仕事効率化（Productivity） → ツール（Tools） |
| 言語 | 英語（既定）、日本語 |
| アイコン | `packages/chrome-extension/icons/icon-128.png` |
| スクリーンショット | 1280×800 または 640×400 を 1〜5 枚。例: ランチャー、Excel の編集、Word の段落編集、PowerPoint、PDF。ライト / ダークを混ぜてもよい |
| プロモーション タイル（任意） | 440×280 |
| ホームページ / サポート | https://github.com/zetatechnology/office-workbench （Issues） |

### 説明（英語）

> Open and edit Office files right in Chrome — no upload, no account, no Office installation needed.
>
> • Word (.docx): page view, and editing of paragraph text
> • Excel (.xlsx): sheets with number formats, fonts, borders and merged cells; edit cells and formulas, insert and delete rows, columns and sheets
> • PowerPoint (.pptx): slides with shapes, images and tables; edit text, duplicate, reorder and delete slides
> • CSV / TSV: table view and editing, keeping the file's encoding (UTF-8, Shift_JIS, UTF-16), delimiter and line endings
> • PDF: view, search, outline
>
> Click the toolbar button, then choose files or drop them onto the page. Save back to the same file with Ctrl+S, or save as a new file. Undo and redo, unsaved-change warnings, and automatic reload when a file is changed by another program.
>
> Saving changes only the parts of the file you edited — charts, images, macros and everything else are kept as they were.
>
> Privacy: files are processed on your computer and never uploaded. The extension requests no permissions and collects no data.

### 説明（日本語）

> Office ファイルを Chrome でそのまま開いて編集できます。アップロード、アカウント、Office のインストールは不要です。
>
> • Word（.docx）: ページ表示と段落テキストの編集
> • Excel（.xlsx）: 数値書式・フォント・罫線・結合セルを含むシート表示、セル・数式の編集、行・列・シートの挿入と削除
> • PowerPoint（.pptx）: 図形・画像・表を含むスライド表示、テキストの編集、スライドの複製・並べ替え・削除
> • CSV / TSV: 表として表示・編集。文字コード（UTF-8・Shift_JIS・UTF-16）、区切り文字、改行コードを保ったまま保存
> • PDF: 表示、検索、目次
>
> ツールバーのボタンを押し、ファイルを選ぶかページにドロップして開きます。Ctrl+S で元のファイルに上書き保存、名前を付けて保存もできます。元に戻す・やり直し、未保存の警告、他のプログラムでファイルが変更されたときの自動再読み込みに対応しています。
>
> 保存時は編集した部分だけを書き換え、グラフ・画像・マクロなどはそのまま残します。
>
> プライバシー: ファイルはお使いのコンピューター上で処理され、アップロードされることはありません。権限は要求せず、データも収集しません。

## プライバシー（ダッシュボードの「プライバシーへの取り組み」）

| 項目 | 回答 |
|---|---|
| 単一用途の説明 | Word・Excel・PowerPoint・PDF・CSV ファイルを表示・編集する（View and edit Office, PDF and CSV files that the user opens） |
| 権限が必要な理由 | 権限は要求していない（manifest の `permissions` / `host_permissions` は空） |
| リモートコード | 使用しない（すべてのスクリプトをパッケージに同梱。CSP は `script-src 'self' 'wasm-unsafe-eval'`。wasm は pdf.js の画像デコーダ） |
| 収集するデータ | なし（すべての項目にチェックを入れない） |
| 開示事項への同意 | 3 項目とも同意（第三者に販売しない／単一用途以外に使わない／信用評価に使わない） |
| プライバシー ポリシーの URL | https://github.com/zetatechnology/office-workbench/blob/main/packages/chrome-extension/PRIVACY.md （公開リポジトリの `main` にマージした後に有効） |

## 配布

- 公開設定: 公開（または限定公開でテストしてから公開）
- 地域: すべての地域
- 価格: 無料
