/**
 * PDF 自動メール送信システム - GAS 実装
 * - 可読性重視でコメント多め
 * - 要変更箇所は CONFIG にまとめています
 *
 * 注意：
 * - CONFIG.ADMIN_EMAIL / CONFIG.PDF_DEST_FOLDER_ID を必ず変更してください（要変更）
 * - このファイルは一式。必要に応じて分割してください。
 */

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

/* ===========================
   ユーティリティ / カスタムエラー
   =========================== */

/**
 * カスタムエラークラス
 */
class AppError extends Error {
  constructor(type, message) {
    super(message);
    this.name = "AppError";
    this.type = type || "GENERAL";
  }
}

/**
 * 現在日時を JST フォーマットで返す（ex: 2025-12-12 09:00:00）
 */
function nowStr() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss");
}

/**
 * 簡易メールアドレス検証（厳密ではないが実用的）
 */
function isValidEmail(email) {
  if (!email || typeof email !== "string") return false;
  // シンプルな正規表現（詳細検証は必要に応じて強化）
  const re = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return re.test(email.trim());
}

/**
 * リトライラッパー（同期処理向け）
 * fn: 実行する関数（引数は args 配列）
 */
function withRetry(fn, args, maxRetry = CONFIG.MAX_RETRY, delayMs = CONFIG.RETRY_DELAY_MS) {
  let attempt = 0;
  while (attempt <= maxRetry) {
    try {
      return fn.apply(null, args || []);
    } catch (e) {
      attempt++;
      if (attempt > maxRetry) {
        throw e;
      }
      Utilities.sleep(delayMs);
    }
  }
}

/* ===========================
   シート作成関連
   =========================== */

/**
 * 指定シートが存在するか。なければ作成して返す
 */
function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

/**
 * シート群を作成する関数（ヘッダーは別関数で設定）
 * - データ入力シート
 * - PDF変換履歴シート
 * - 送信履歴シート
 * - 実行ログ管理シート
 * - 設定シート
 */
function createSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = [
    "データ入力シート",
    "PDF変換履歴",
    "送信履歴",
    "実行ログ管理",
    "設定",
  ];
  sheetNames.forEach((name) => {
    getOrCreateSheet(ss, name);
  });
  logExecution("createSheets", "シート群を作成または確認しました");
}

/**
 * 各シートにヘッダーを設定する関数
 */
function setupHeaders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // データ入力シート
  const dataSheet = getOrCreateSheet(ss, "データ入力シート");
  dataSheet.clearContents();
  // 1列目にチェックボックス (1行目はヘッダーなので2行目以降に10行分作成)
  dataSheet.getRange(1, 1, 1, 5).setValues([["送信? (チェックボックス)", "メールアドレス", "件名", "本文", "送信予定日"]]);
  // チェックボックス列は2行目から11行目まで（10件）をデフォルトでチェックボックスにする
  dataSheet.getRange(2, 1, 10, 1).insertCheckboxes();

  // PDF変換履歴シート
  const pdfHist = getOrCreateSheet(ss, "PDF変換履歴");
  pdfHist.clearContents();
  pdfHist.getRange(1, 1, 1, 3).setValues([["変換日時", "ファイル名", "ファイルID"]]);

  // 送信履歴シート
  const sendHist = getOrCreateSheet(ss, "送信履歴");
  sendHist.clearContents();
  sendHist.getRange(1, 1, 1, 4).setValues([["送信日時", "送信先", "PDF作成完了・未完了", "メール送信完了・未完了"]]);

  // 実行ログ管理シート
  const logSheet = getOrCreateSheet(ss, "実行ログ管理");
  logSheet.clearContents();
  logSheet.getRange(1, 1, 1, 2).setValues([["日時", "内容"]]);

  // 設定シート（トリガー情報などをここに出力）
  const configSheet = getOrCreateSheet(ss, "設定");
  configSheet.clearContents();
  configSheet.getRange(1, 1, 1, 2).setValues([["設定項目", "値"]]);

  logExecution("setupHeaders", "ヘッダーを設定しました");
}

/**
 * PDF変換用シートを体裁良く作成する関数
 * name: 作成するシート名（例 "PDF出力テンプレート"）
 * - ヘッダーではなく、PDFに出力するレイアウト（会社名、タイトル、本文、担当）
 */
function createPdfTemplateSheet(name = "PDF変換テンプレート") {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // 既にある場合は上書き（内容は初期化）
  let sheet = ss.getSheetByName(name);
  if (sheet) {
    sheet.clear();
  } else {
    sheet = ss.insertSheet(name);
  }

  // 体裁サンプル（必要に応じて自由に編集してください）
  sheet.getRange("A1").setValue("会社名：");
  sheet.getRange("B1").setValue("株式会社 サンプル");
  sheet.getRange("A2").setValue("タイトル：");
  sheet.getRange("B2").setValue("月次レポート");
  sheet.getRange("A4").setValue("本文：");
  sheet.getRange("A5").setValue("ここに本文が入ります。");
  sheet.getRange("A10").setValue("担当：");
  sheet.getRange("B10").setValue("担当者名");

  // フォントサイズや行高さを整える（見た目を良く）
  sheet.setRowHeights(1, 12, 20);
  sheet.getRange("A1:B2").setFontWeight("bold");
  sheet.autoResizeColumns(1, 2);

  logExecution("createPdfTemplateSheet", `テンプレートシート "${name}" を作成しました`);
  return sheet.getName();
}

/**
 * 初期化関数（createSheets, setupHeaders, createPdfTemplateSheet を統合）
 */
function initialize() {
  try {
    createSheets();
    setupHeaders();
    createPdfTemplateSheet("PDF変換テンプレート");
    logExecution("initialize", "初期化が完了しました");
    return true;
  } catch (e) {
    logExecution("initialize", `初期化でエラー: ${e.message}`);
    throw e;
  }
}

/* ===========================
   PDF 変換関連
   =========================== */

/**
 * 指定のシートを PDF に変換して Drive に保存する
 * - sheetName: PDF 変換元シート名
 * - destFolderId: 保存先フォルダID（指定がなければ CONFIG.PDF_DEST_FOLDER_ID を使用）
 * - options: 変換オプション（任意）
 *
 * 戻り値: {fileId, fileName, timestamp}
 */
function convertSheetToPdf(sheetName, destFolderId, options) {
  destFolderId = destFolderId || CONFIG.PDF_DEST_FOLDER_ID;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new AppError("NOT_FOUND", `指定したシートが見つかりません: ${sheetName}`);
  }

  const folder = DriveApp.getFolderById(destFolderId);
  if (!folder) {
    throw new AppError("NOT_FOUND", `保存先フォルダが見つかりません: ${destFolderId}`);
  }

  // シートごとの gid
  const ssId = ss.getId();
  const gid = sheet.getSheetId();

  // ファイル名に使うタイムスタンプ
  const timestamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyyMMdd_HHmmss");

  // ファイル名：{{PDF変換用}}_{{日時}}_.PDF
  // ここでは sheetName をベースにする
  const safeSheetName = sheetName.replace(/[\\\/:*?"<>|]/g, "_");
  const fileName = `${safeSheetName}_${timestamp}.pdf`;

  // PDF 出力パラメータ（Google Sheets のエクスポートパラメータ）
  // 要件に合わせて用紙 A4、portrait、余白（mm -> inch換算）
  // Google の export?format=pdf パラメータを組み立てる
  const topMarginIn = (20 / 25.4).toFixed(4); // 20mm -> inch
  const bottomMarginIn = topMarginIn;
  const leftMarginIn = (15 / 25.4).toFixed(4); // 15mm -> inch
  const rightMarginIn = leftMarginIn;

  const exportParams = [
    "exportFormat=pdf",
    "format=pdf",
    "size=A4",
    "portrait=true",
    "fitw=true", // 幅に合わせる
    "sheetnames=false",
    "printtitle=false",
    "pagenumbers=true", // ページ番号
    "gridlines=false", // グリッド線非表示
    "fzr=false", // frozen rows
    `top_margin=${topMarginIn}`,
    `bottom_margin=${bottomMarginIn}`,
    `left_margin=${leftMarginIn}`,
    `right_margin=${rightMarginIn}`,
    `gid=${gid}`,
  ].join("&");

  const url = `https://docs.google.com/spreadsheets/d/${ssId}/export?${exportParams}`;

  // 実際に取得する（OAuthトークンが必要）
  const token = ScriptApp.getOAuthToken();
  const response = UrlFetchApp.fetch(url, {
    headers: {
      Authorization: 'Bearer ' + token,
    },
    muteHttpExceptions: true,
  });

  if (response.getResponseCode() !== 200) {
    throw new AppError("EXPORT_FAIL", `PDF 取得に失敗しました。HTTP:${response.getResponseCode()}`);
  }

  const blob = response.getBlob().setName(fileName);
  const createdFile = folder.createFile(blob);

  // 履歴に記録
  recordPdfHistory(nowStr(), fileName, createdFile.getId());

  logExecution("convertSheetToPdf", `PDFを作成しました: ${fileName} (${createdFile.getId()})`);
  return { fileId: createdFile.getId(), fileName, timestamp: nowStr() };
}

/**
 * PDF変換履歴シートに記録
 */
function recordPdfHistory(timestamp, fileName, fileId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet(ss, "PDF変換履歴");
  sheet.appendRow([timestamp, fileName, fileId]);
}

/* ===========================
   メール送信関連
   =========================== */

/**
 * データ入力シートから送信予定の行を読み取り、最大 MAX_SEND_PER_RUN 件までPDF生成＋メール送信を行う
 * - 自動実行用に設計（トリガーから呼ばれる想定）
 */
function sendPendingEmails() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet(ss, "データ入力シート");

  // データ範囲を読み取る（ヘッダーが1行目にあると仮定）
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    logExecution("sendPendingEmails", "データがありません");
    return;
  }
  const dataRange = sheet.getRange(2, 1, Math.max(1, lastRow - 1), 5); // チェック, メール, 件名, 本文, 送信予定日
  const rows = dataRange.getValues();

  let processed = 0;
  for (let i = 0; i < rows.length; i++) {
    if (processed >= CONFIG.MAX_SEND_PER_RUN) break;
    const rowIndex = i + 2; // 実際のシート行番号
    const [checked, email, subject, body, scheduledDate] = rows[i];

    // チェックボックスがonかつメールアドレスが有効な場合に処理
    if (checked === true) {
      try {
        // バリデーション
        if (!isValidEmail(email)) {
          throw new AppError("VALIDATION", `メールアドレスが無効: ${email} (行: ${rowIndex})`);
        }
        if (!subject || !body) {
          throw new AppError("VALIDATION", `件名または本文が空です (行: ${rowIndex})`);
        }

        // PDF を作成（テンプレートシート名は "PDF変換テンプレート" としているが、実運用ではテンプレートに差し込み等を行う）
        // ここでは単純にテンプレートシートをPDFにして送信する実装
        const pdfResult = withRetry(convertSheetToPdf, ["PDF変換テンプレート", CONFIG.PDF_DEST_FOLDER_ID]);

        // メール送信（添付）
        const mailOptions = {
          attachments: [DriveApp.getFileById(pdfResult.fileId).getBlob()],
          name: "自動送信システム",
        };

        // 実際に送信
        MailApp.sendEmail(email, subject, body, mailOptions);

        // 送信履歴に記録
        recordSendHistory(nowStr(), email, "完了", "完了");

        // 処理済みフラグを外す（任意：チェックを外して再送を防止）
        sheet.getRange(rowIndex, 1).setValue(false);

        logExecution("sendPendingEmails", `送信成功: ${email} (行 ${rowIndex})`);
        processed++;
      } catch (e) {
        // エラーハンドリング：ログ記録、管理者へ通知
        const errMsg = `行 ${rowIndex} の処理でエラー: ${e.message || e}`;
        recordSendHistory(nowStr(), email || "不明", "未完了", `エラー: ${e.message || e}`);
        logExecution("sendPendingEmails", errMsg);

        // 管理者に通知（リトライは withRetry 内で行う）
        try {
          MailApp.sendEmail(CONFIG.ADMIN_EMAIL, "[自動送信システム] エラー通知", `${errMsg}\n\n詳細:\n${e.stack || e}`);
        } catch (mailErr) {
          logExecution("sendPendingEmails", `管理者通知に失敗: ${mailErr.message || mailErr}`);
        }
      }
    } // end if checked
  } // end for

  logExecution("sendPendingEmails", `処理件数: ${processed}`);
}

/**
 * 送信履歴を記録する
 */
function recordSendHistory(timestamp, toEmail, pdfStatus, mailStatus) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet(ss, "送信履歴");
  sheet.appendRow([timestamp, toEmail, pdfStatus, mailStatus]);
}

/* ===========================
   実行ログ管理
   =========================== */

/**
 * 実行ログ管理シートに出力
 * - 内容: 日時、メッセージ
 */
function logExecution(tag, message) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet(ss, "実行ログ管理");
  sheet.appendRow([nowStr(), `[${tag}] ${message}`]);
}

/* ===========================
   トリガー設定（毎月1日 09:00）と実行用ラッパー
   =========================== */

/**
 * トリガーを作成（存在すれば削除して再作成）
 * - 毎月1日 09:00 に mainScheduledRunner を実行
 */
function setupMonthlyTrigger() {
  // 既存の同名トリガーを削除
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === "mainScheduledRunner") {
      ScriptApp.deleteTrigger(t);
    }
  });

  // 毎月1日の09:00に実行（時間ベーストリガー）
  // GAS の time-based トリガーは「毎月の第何週・曜日」等はないため、createTimeDrivenTrigger を月次にする
  ScriptApp.newTrigger("mainScheduledRunner")
    .timeBased()
    .onMonthDay(1)
    .atHour(9)
    .nearMinute(0)
    .create();

  // 設定シートにトリガー情報を書き出す
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = getOrCreateSheet(ss, "設定");
  configSheet.appendRow([`トリガー: 毎月1日 09:00`, `設定日時: ${nowStr()}`]);

  logExecution("setupMonthlyTrigger", "月次トリガーを作成しました（毎月1日 09:00）");
}

/**
 * トリガーから呼ばれるメイン関数（トリガー用）
 * - initialize() は含めない（要件）
 */
function mainScheduledRunner() {
  const tag = "mainScheduledRunner";
  logExecution(tag, "スケジュール実行を開始します");
  try {
    // 送信処理（最大 CONFIG.MAX_SEND_PER_RUN 件）
    sendPendingEmails();
    logExecution(tag, "スケジュール実行が正常終了しました");
  } catch (e) {
    logExecution(tag, `スケジュール実行でエラー: ${e.message || e}`);
    // 管理者通知
    try {
      MailApp.sendEmail(CONFIG.ADMIN_EMAIL, "[自動送信システム] スケジュール実行エラー", `エラー:\n${e.message || e}\n\n${e.stack || ""}`);
    } catch (mailErr) {
      logExecution(tag, `管理者通知に失敗: ${mailErr.message || mailErr}`);
    }
  }
}

/* ===========================
   手動再送用（カスタムメニュー経由）
   =========================== */

/**
 * onOpen: カスタムメニューを追加
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("自動送信メニュー")
    .addItem("初期化 (シート作成 + ヘッダー)", "initialize")
    .addItem("月次トリガー作成", "setupMonthlyTrigger")
    .addSeparator()
    .addItem("手動再送（チェック行）", "resendSelected")
    .addToUi();
}

/**
 * データ入力シートのチェックが入っている行を手動再送する
 * - 自動と同じく最大 CONFIG.MAX_SEND_PER_RUN 件まで処理
 */
function resendSelected() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet(ss, "データ入力シート");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert("再送するデータがありません");
    return;
  }
  const rows = sheet.getRange(2, 1, Math.max(1, lastRow - 1), 5).getValues();

  let count = 0;
  for (let i = 0; i < rows.length; i++) {
    if (count >= CONFIG.MAX_SEND_PER_RUN) break;
    const rowIndex = i + 2;
    const [checked, email, subject, body] = rows[i];
    if (checked === true) {
      try {
        if (!isValidEmail(email)) throw new AppError("VALIDATION", `メールアドレスが無効: ${email}`);
        // PDF 作成 + 送信（自動処理と同じ）
        const pdfResult = withRetry(convertSheetToPdf, ["PDF変換テンプレート", CONFIG.PDF_DEST_FOLDER_ID]);
        MailApp.sendEmail(email, subject, body, { attachments: [DriveApp.getFileById(pdfResult.fileId).getBlob()] });
        recordSendHistory(nowStr(), email, "完了", "完了");
        sheet.getRange(rowIndex, 1).setValue(false);
        count++;
      } catch (e) {
        recordSendHistory(nowStr(), email || "不明", "未完了", `エラー: ${e.message || e}`);
        logExecution("resendSelected", `手動再送エラー (行 ${rowIndex}): ${e.message || e}`);
        try { MailApp.sendEmail(CONFIG.ADMIN_EMAIL, "[自動送信システム] 手動再送エラー", `行 ${rowIndex} の再送でエラー: ${e.message || e}`); } catch (_) {}
      }
    }
  }

  SpreadsheetApp.getUi().alert(`再送処理が完了しました（${count} 件処理）`);
}

/* ===========================
   補助 / 開発用
   =========================== */

/**
 * テスト用ラッパー（開発時に使うと便利）
 */
function dev_testInitialize() {
  initialize();
  setupMonthlyTrigger();
}
