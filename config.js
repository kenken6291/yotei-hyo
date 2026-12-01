// =====================================================
//  予定表管理サイト 設定ファイル（config.js）
//  GASを再デプロイしてURLが変わったら、ここだけ書き換えてください。
// =====================================================
const APP_CONFIG = {
  // デプロイしたGASのWebアプリURL
  GAS_API_URL: "https://script.google.com/macros/s/AKfycbywgza4WCrQaQZ3xROLlZN9-NwDFxQygi3T-G27nwB2cGkNMbXu_uBHlG2UxApKpJT6/exec",

  // バージョン情報（画面下部と使い方ガイドに表示されます）
  APP_VERSION: "v2.0.0",
  APP_UPDATED: "2026-12-01",
  APP_CHANGELOG: [
    "v2.0.0 (2026-12-01) 音声入力をGeminiで整えて予定・ToDoに登録する機能を追加／各入力欄に「AIで整える」ボタンを追加／GAS URLをconfig.jsへ分離／バージョン表示を追加"
  ]
};
