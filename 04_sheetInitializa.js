function sheetInitializa() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    createSheets(ss);

    setupSheetHeaders(ss);

    copyTemplateSheets(ss);

}