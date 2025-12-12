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