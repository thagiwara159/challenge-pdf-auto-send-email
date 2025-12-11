// 各シートのヘッダー・構成設定の関数
function setupSheetHeaders(ss) {

  // ======== データ入力シート確認 ========
  const dataSheet = ss.getSheetByName("データ入力シート");
  if (!dataSheet) {
    Logger.log("データ入力シートが存在しないため処理を終了します。データ入力シートを作成して下さい。");
    return;
  }

  // ======== 送信履歴シート確認 ========
  const historySheet = ss.getSheetByName("送信履歴シート");
  if (!historySheet) {
    Logger.log("送信履歴シートが存在しないため処理を終了します。送信履歴シートを作成して下さい。");
    return;
  }

  // ======== 設定シート確認 ========
  const settingSheet = ss.getSheetByName("設定シート");
  if (!settingSheet){
    Logger.log("設定シートが存在しないため処理を終了します。設定シートを作成して下さい。");
    return;
  }

  // ======== 追加：既存データ or フィルタがある場合は中断 ========
  if (sheetHasDataOrFilter(dataSheet)) {
    Logger.log("データ入力シートに既存データまたはフィルタが存在するため、ヘッダー設定を中断します。");
    return;
  }

  if (sheetHasDataOrFilter(historySheet)) {
    Logger.log("送信履歴シートに既存データまたはフィルタが存在するため、ヘッダー設定を中断します。");
    return;
  }

  // ======= データ入力シート設定 ======== 
  const dataHeaders = ["再送", "名前", "メールアドレス", "帳票テンプレート", "金額", "送信予定日"];
  const dataRows = 10;

  // ヘッダー設定
  dataSheet.getRange(1, 1, 1, dataHeaders.length)
    .setValues([dataHeaders])
    .setFontSize(12)
    .setFontWeight("bold");

  // 表形式（枠線＋フィルター）
  dataSheet.getRange(1, 1, dataRows + 1, dataHeaders.length)
    .setBorder(true, true, true, true, true, true);
  dataSheet.getRange(1, 1, 1, dataHeaders.length).createFilter();

  // チェックボックス
  dataSheet.getRange(2, 1, dataRows).insertCheckboxes();

  // ドロップダウン（4列目）
  const templateRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(["見積書", "請求書"], true)
    .setAllowInvalid(false)
    .build();
  dataSheet.getRange(2, 4, dataRows).setDataValidation(templateRule);


  // ======== 送信履歴シート設定 ========
  const historyHeaders = ["送信日時", "送信先", "PDF作成完了・未完了", "メール送信完了・未完了"];
  const historyRows = 50;

  // ヘッダー設定
  historySheet.getRange(1, 1, 1, historyHeaders.length)
    .setValues([historyHeaders])
    .setFontSize(12)
    .setFontWeight("bold");

  // 表形式（枠線＋フィルター）
  historySheet.getRange(1, 1, historyRows + 1, historyHeaders.length)
    .setBorder(true, true, true, true, true, true);
  historySheet.getRange(1, 1, 1, historyHeaders.length).createFilter();
}

/**
 * シートに「データ」または「フィルタ」が存在するか確認する関数
 * どこかに値があれば true
 * フィルタが設定されていれば true
 */
function sheetHasDataOrFilter(sheet) {
  const range = sheet.getDataRange();
  const values = range.getValues();

  // 1: どこかに値があれば true
  const hasData = values.some(row => row.some(col => col !== "" && col !== null));
  if (hasData) return true;

  // 2: フィルタが付いていれば true
  if (sheet.getFilter()) return true;

  return false;
}
