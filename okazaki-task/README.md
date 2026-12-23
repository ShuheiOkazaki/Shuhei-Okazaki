# 岡崎用 タスク管理（GAS + スプレッドシート）

## セットアップ
1. 新しいGoogleスプレッドシートを作成 → 拡張機能 → Apps Script
2. `Code.gs` と `Index.html`（ファイル名は `Index`）を貼り付け。`appsscript.json` は「プロジェクトの設定 → appsscript.json を表示」で上書き
3. デプロイ → 新しいデプロイ → ウェブアプリ（実行: 自分 / アクセス: stmn.co.jp 内）
4. 初回アクセス時に `Tasks` / `Config` シートが自動作成されます

## Config シート
- `ASSIGNEES` 担当者候補（カンマ区切り）／`BANNER_FORM_URL` バナー依頼フォームURL
- `FORM_*` は「回答を取り込む」用。回答シート名と見出し名を実際のフォームに合わせてください
- 5分ごとの自動取り込みは Apps Script で `installImportTrigger` を1回実行

## 注意
- Tasks シートのデータはスプレッドシートの共有範囲に従います。機密性の高い内容や個人情報は最小限に
- 実際の運用データ（顧客情報等）はこのリポジトリにコミットしないでください
