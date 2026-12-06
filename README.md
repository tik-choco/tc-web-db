# TC DB

TC DB は、データベースの構造を図で確認し、ブラウザ上で行の閲覧・編集や SQL の実行ができる Web アプリです。プレーン SQL（`pg_dump` を含む）、CSV、SQLite ファイルを取り込めます。データベースを SQL ダンプに、テーブルやクエリ結果を CSV に書き出せます。データはブラウザの IndexedDB に保存されます。PWA としてホーム画面に追加できます。

## 公開先

公開予定先は [GitHub Pages の TC DB](https://tik-choco.github.io/tc-web-db/) です。

リポジトリの Settings → Pages で公開ソースを GitHub Actions に設定すると、`main` への push で自動公開されます。Actions の「Deploy to GitHub Pages」から手動でも公開できます。

## ローカルでの起動

Node.js 22 以上が必要です。

```sh
npm ci
npm run dev
```

表示された URL (通常は http://localhost:5173/) をブラウザで開きます。

## コマンド

| コマンド | 内容 |
| --- | --- |
| `npm run dev` | 開発サーバーを起動 |
| `npm run build` | 型検査をして `dist/` に本番ビルド |
| `npm run preview` | ビルド結果をローカルで確認 |
| `npm run typecheck` | 型検査のみ |
| `npm test` | SQL・CSV の処理とデータベース操作をテスト |
| `npm run check:dist` | ビルド成果物の相対パスとデータベース用ファイルを検査 |

依存関係をインストール済みなら、型検査・ビルド・テストはネットワーク接続なしで実行できます。

## サブパスでの公開について

ビルドの `base` は相対パス（`./`）です。`dist/` を `/tc-web-db/` 配下に配置すると、PGlite と sql.js の WebAssembly や PGlite のデータファイルもその配下から読み込まれます。
