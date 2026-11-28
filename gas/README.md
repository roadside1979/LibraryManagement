# Google Apps Script (GAS) 控え

このフォルダには、Google スプレッドシート連携用の Google Apps Script プロジェクトのソースコード控えを保存しています。

- **プロジェクト名**: `LibraryManagementSystem`
- **対象シート名**: `LibraryManagement`
- **控えファイル**: [`コード.gs`](./コード.gs)

## 実装されているエンドポイント（`doGet` / `doPost`）

- `action=addBook`: 書籍の重複チェック（ISBN＋タイトル または ISBN＋著者）を行い、`LibraryManagement` シートに行を追加して `{ success, message }` の JSON を返します。
- `action=getBooks`: `LibraryManagement` シートの全行をヘッダー行をキーとしたオブジェクト配列の JSON として返します。

## 注意事項

- このファイルはローカルリポジトリ上の控えです。変更を本番の Web アプリに反映するには、Google Apps Script エディタ側にも反映し、Web アプリを再デプロイする必要があります。
