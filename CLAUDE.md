# としょまちを直すとき

- 直すのは `app.gs`。`loader.gs` を変えると、利用者がスマホで貼り替える必要があるので、できるだけ変えない。
- `main` に入れるとすぐ本番に反映される。必ず先に `node test/app.test.js && node test/rakuten.test.js && node test/recommend.test.js && node test/loader.test.js` を通す。
- 直したら `VERSION` を上げる（アプリの設定画面に出る）。最後の行 `// END toshomachi` は消さない。
- 画面から呼ぶ機能を増やしたら、`api()` の一覧に足す。
- シートの列は末尾にだけ足す。並べ替えや削除をすると、登録済みの本が読めなくなる。
- 新しい Google サービスを使うときは `loader.gs` の `permissions_()` にも足し、貼り替えと再承認を利用者に伝える。
- 公開リポジトリなので、キーや個人情報を入れない。
- カーリルへのリンク表示は利用条件なので消さない。
- 本の情報源は Google ブックス（APIキー必須）。楽天のキーがあれば楽天を優先する。国会図書館サーチは Apps Script から 503 で断られた（2026-12-27）ので使わない。
