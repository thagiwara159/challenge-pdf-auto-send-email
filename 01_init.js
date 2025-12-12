/** 
 * ===========================
 *  シート作成関連
 * =========================== 
 */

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