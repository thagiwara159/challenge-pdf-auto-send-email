// 各シート作成の関数
function createSheets(ss) {
  const dataSheetName = "データ入力シート";
  const sendHistorysheetName = "送信履歴シート";
  const settingSheetName = "設定シート"

  // データ入力シートがなければ作成
  if (!ss.getSheetByName(dataSheetName)){
    ss.insertSheet(dataSheetName);
    Logger.log(`${dataSheetName}を作成しました。`);
  }
  // 送信履歴シートがなければ作成
  if (!ss.getSheetByName(sendHistorysheetName)){
    ss.insertSheet(sendHistorysheetName);
    Logger.log(`${sendHistorysheetName}を作成しました。`);
  }
  // 設定シートがなければ作成
  if (!ss.getSheetByName(settingSheetName)){
    ss.insertSheet(settingSheetName);
    Logger.log(`${settingSheetName}を作成しました。`);
  }
}