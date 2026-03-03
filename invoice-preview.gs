function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Invoice Preview Tools')
    .addItem('Generate Preview Ad Hoc', 'generatePreviewAdHoc')
    .addSeparator()
    .addItem('Generate Preview Weekly ', 'generatePreviewWeekly')
    .addSeparator()
    .addItem('Generate Preview Monthly', 'generatePreviewMonthly')
    .addToUi();
}

function generatePreviewAdHoc() {
  generateInvoicePreview("adhoc")
}


function generatePreviewWeekly() {
  generateInvoicePreview("weekly")
}


function generatePreviewMonthly() {
  generateInvoicePreview("monthly")
}


const SOURCE_SHEET_NAME = "worksheet";
const OUTPUT_SHEET_NAME = "invoice-preview";
const STATUS_EXECUTED = "executed";
const STATUS_REVIEWING = "Reviewing";
const STATUS_COL_INDEX = 5; // 1-based column index for Status

const COL = {
  CLIENT: 0,
  PAYMENT_FREQUENCY: 1,
  DESCRIPTION: 2,
  PRICE: 3,
  STATUS: 4,
  EXECUTION_DATE: 5,
};

function generateInvoicePreview(tipoPagamento) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const source = ss.getSheetByName(SOURCE_SHEET_NAME);
  if (!source) {
    SpreadsheetApp.getUi().alert(`Sheet "${SOURCE_SHEET_NAME}" not found.`);
    return;
  }

  const data = source.getDataRange().getValues();
  const rows = data.slice(1);

  const hasReviewing = rows.some(
    (r) =>
      String(r[COL.STATUS]).trim().toLowerCase() === STATUS_REVIEWING.toLowerCase()
  );

  if (hasReviewing) {
    SpreadsheetApp.getUi().alert(
      `There are items in "${STATUS_REVIEWING}" status. Please resolve them before generating a new preview.`
    );
    return;
  }

  const executedRows = rows.filter(
    (r) =>
      String(r[COL.STATUS]).trim().toLowerCase() === STATUS_EXECUTED &&
      String(r[COL.PAYMENT_FREQUENCY]).trim().toLowerCase() === tipoPagamento.trim().toLowerCase()
  );

  if (executedRows.length === 0) {
    SpreadsheetApp.getUi().alert(`No executed records found for tipo pagamento "${tipoPagamento}".`);
    return;
  }

  const grouped = groupByClient(executedRows);
  writePreInvoiceSheet(ss, grouped);
  updateStatusToReviewing(source, data, tipoPagamento);

  SpreadsheetApp.getUi().alert(
    `Done! Pre-invoice generated for ${Object.keys(grouped).length} client(s).`
  );
}

function groupByClient(rows) {
  const clients = {};

  for (const row of rows) {
    const client = String(row[COL.CLIENT]).trim();
    const description = String(row[COL.DESCRIPTION]).trim();
    const price = Number(row[COL.PRICE]) || 0;

    if (!clients[client]) {
      clients[client] = {};
    }

    if (!clients[client][description]) {
      clients[client][description] = { price, units: 0 };
    }

    clients[client][description].units += 1;
  }

  return clients;
}

function writePreInvoiceSheet(ss, grouped) {
  let sheet = ss.getSheetByName(OUTPUT_SHEET_NAME);

  if (sheet) {
    sheet.clear();
  } else {
    sheet = ss.insertSheet(OUTPUT_SHEET_NAME);
  }

  const headerRow = ["Client", "Description", "Units", "Price", "Total"];
  sheet.appendRow(headerRow);

  const outputRows = [];
  const clientTotalRowIndices = [];
  let currentRow = 2;

  for (const [client, items] of Object.entries(grouped)) {
    let clientTotal = 0;

    for (const [description, { units, price }] of Object.entries(items)) {
      const total = units * price;
      clientTotal += total;
      outputRows.push([client, description, units, price, total]);
      currentRow++;
    }

    outputRows.push(["", `TOTAL - ${client}`, "", "", clientTotal]);
    clientTotalRowIndices.push(currentRow);
    currentRow++;
  }

  if (outputRows.length > 0) {
    sheet.getRange(2, 1, outputRows.length, 5).setValues(outputRows);
  }

  formatSheet(sheet, outputRows.length, clientTotalRowIndices);
}

function formatSheet(sheet, totalRows, clientTotalRowIndices) {
  const headerRange = sheet.getRange(1, 1, 1, 5);
  headerRange.setFontWeight("bold");
  headerRange.setBackground("#4a86c8");
  headerRange.setFontColor("#ffffff");

  if (totalRows > 0) {
    sheet.getRange(2, 4, totalRows, 2).setNumberFormat("$#,##0.00");
  }

  for (const rowIdx of clientTotalRowIndices) {
    const totalRange = sheet.getRange(rowIdx, 1, 1, 5);
    totalRange.setFontWeight("bold");
    totalRange.setBackground("#e8e8e8");
  }

  sheet.autoResizeColumns(1, 5);
}

function updateStatusToReviewing(source, data, tipoPagamento) {
  for (let i = 1; i < data.length; i++) {
    if (
      String(data[i][COL.STATUS]).trim().toLowerCase() === STATUS_EXECUTED &&
      String(data[i][COL.PAYMENT_FREQUENCY]).trim().toLowerCase() === tipoPagamento.trim().toLowerCase()
    ) {
      source.getRange(i + 1, STATUS_COL_INDEX).setValue(STATUS_REVIEWING);
    }
  }
}
