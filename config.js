// 全体工程表の設定（GitHub に公開される。ここには社員名・メール・共有リンクを書かないこと）
// clientId / tenantId は Entra の「アプリの登録」の概要に出る ID（秘密の値ではない）
// folder は 工程データ フォルダの場所（接続テストの画面で調べて貼る。ID だけで名前は入らない）
window.KOTEI_CONFIG = {
  clientId: "9a4c8447-3e6a-437b-85d0-4662ded35f42",   // アプリケーション (クライアント) ID
  tenantId: "acd238cd-b6aa-4b5a-8056-44ed0177515f",   // ディレクトリ (テナント) ID
  folder: {       // 工程データ フォルダ
    driveId: "b!fW3m73KhV0i7xf8c58hB1ha1ymrf1RZIq3ibCMmfIEMZJwRVBBcZSqMjvDbFdiXW",
    itemId: "01NJOWDERZ6F2LIAJIHZEI7OHUJ44H2GUD"
  },
  kikaiFolder: {  // 自社機械稼働表の 稼働データ フォルダ（読むだけ。2026-11-30 工程を直したとき機械の予定が残っていたら警告）
    driveId: "b!fW3m73KhV0i7xf8c58hB1ha1ymrf1RZIq3ibCMmfIEMZJwRVBBcZSqMjvDbFdiXW",
    itemId: "01NJOWDESCMVESZPAWFJCK3KKPBSCGAJKG"
  }
};
