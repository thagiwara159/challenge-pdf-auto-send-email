/**
 * PDFの初期データを設定する代わりに別スプレッドシートから
 * PDF変換用シートのテンプレートを取得してくる関数
 */ 
function copyTemplateSheets(targetSs) {
  // PDF変換用シートのテンプレートを取得してくるスプレッドシートID  
  const TEMPLATE_SPREADSHEET_ID = "1i6Ppofx40JQux305DY_x8Ss7pt2bjlMzL6riBeWmqXw";
  // コピーしたいシート名
  const TEMPLATE_SHEET_NAMES = ["見積書", "請求書"];
  const DEST_PREFIX = "PDF変換用_";

  // === 既存シートの有無チェック ===
  const existingStatus = TEMPLATE_SHEET_NAMES.map(name => {
    return {
      name,
      exists: !!targetSs.getSheetByName(`${DEST_PREFIX}${name}`)
    };
  });

  const existCount = existingStatus.filter(s => s.exists).length;

  if (existCount === 2) {
    // どちらも存在 → 中断
    Logger.log("中断：既にPDF変換用_見積書とPDF変換用_請求書が存在しています。");
    return;
  }

  // どちらか1つだけ存在 → 存在しない方のみコピー
  // どちらもない → 両方コピー
  const sheetsToCopy = existingStatus
    .filter(s => !s.exists) // 無いものだけ選ぶ
    .map(s => s.name);

  Logger.log("コピー対象シート: " + sheetsToCopy.join(", "));

  let templateSs;

  // テンプレートスプレッドシート取得
  try {
    templateSs = SpreadsheetApp.openById(TEMPLATE_SPREADSHEET_ID);
  } catch (e) {
    Logger.log("エラー：テンプレートスプレッドシートが見つかりません。IDを確認してください。");
    return;
  }

  // === コピー実行 ===
  sheetsToCopy.forEach(sheetName => {
    const templateSheet = templateSs.getSheetByName(sheetName);

    if (!templateSheet) {
      Logger.log(`エラー：テンプレート内にシート「${sheetName}」が見つかりません。`);
      return;
    }

    const copiedSheet = templateSheet.copyTo(targetSs);
    copiedSheet.setName(`${DEST_PREFIX}${sheetName}`);

    Logger.log(`シート「${sheetName}」を「${DEST_PREFIX}${sheetName}」としてコピーしました。`);
  });
}
