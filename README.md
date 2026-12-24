# Yahoo! 商品台帳

GitHub Pages で動作する静的Webアプリです。Node.jsサーバー・API・データベースは不要です。

## GitHub Pagesへの公開

1. このフォルダの内容をGitHubリポジトリの `main` ブランチ直下へアップロードします。
2. GitHubリポジトリの **Settings → Pages → Build and deployment** を開きます。
3. **Source** を **GitHub Actions** に設定します。
4. `main` ブランチへ push すると `.github/workflows/deploy.yml` が自動でビルド・公開します。
5. 公開URLは `https://<ユーザー名>.github.io/<リポジトリ名>/` です。

## 使い方

- 初期商品データは `client/public/products.json` から読み込みます。
- 編集内容・選択状態は利用中のブラウザの `localStorage` に自動保存されます。
- Excelを取り込んで価格を比較し、選択した価格変更商品をYahoo!用Shift-JIS CSVとして出力できます。
- ブラウザごとに保存されます。別のPC・ブラウザとの自動同期やサーバー共有は行いません。
- ブラウザデータの消去前に、必要な価格変更CSVなどを保存してください。

## ローカル確認

```bash
pnpm install
pnpm build:static
pnpm dev:static
```

生成物は `dist/public` です。
