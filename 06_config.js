/* ===========================
   設定（ここを変更してください）
   =========================== */
const CONFIG = {
  // 要変更： 管理者通知先メールアドレス（エラー発生時）
  ADMIN_EMAIL: "admin@example.com",

  // 要変更：PDFを格納するGoogle DriveフォルダID
  PDF_DEST_FOLDER_ID: "your-folder-id-here",

  // 実行上限：一回の自動実行で処理する最大件数（要件は最大10件）
  MAX_SEND_PER_RUN: 10,

  // リトライ設定
  MAX_RETRY: 3,
  RETRY_DELAY_MS: 2000, // リトライ間隔（ミリ秒）

  // タイムゾーン（JST）
  TIMEZONE: "Asia/Tokyo",
};