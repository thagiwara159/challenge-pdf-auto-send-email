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