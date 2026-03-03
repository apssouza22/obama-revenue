function onOpen() {
  SpreadsheetApp.getUi()
  .createMenu('Invoice Tools')
  .addItem('Generate Ad Hoc', 'generatePreviewAdHoc')
  .addSeparator()
  .addItem('Generate Weekly ', 'generatePreviewWeekly')
  .addSeparator()
  .addItem('Generate Monthly', 'generatePreviewMonthly')
  .addToUi();

  SpreadsheetApp.getUi()
  .createMenu('Reconciliation Tools')
  .addItem('Reconcile Bank Statements', 'reconcileBankStatements')
  .addSeparator()
  .addItem('Update Paid Invoices', 'updatePaidInvoices')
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
const STATUS_SENT = "Sent";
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

  const fromDate = source.getRange("K3").getValue();
  const toDate = source.getRange("L3").getValue();
  const hasDateFilter = fromDate instanceof Date && toDate instanceof Date;

  const data = source.getDataRange().getValues();
  const rows = data.slice(1);

  const executedRows = rows.filter((r) => {
    const statusMatch = String(r[COL.STATUS]).trim().toLowerCase() === STATUS_EXECUTED;
    const freqMatch = String(r[COL.PAYMENT_FREQUENCY]).trim().toLowerCase() === tipoPagamento.trim().toLowerCase();

    if (!statusMatch || !freqMatch) return false;

    if (hasDateFilter) {
      const execDate = r[COL.EXECUTION_DATE];
      if (!(execDate instanceof Date)) return false;
      return execDate >= fromDate && execDate <= toDate;
    }

    return true;
  });

  if (executedRows.length === 0) {
    const periodMsg = hasDateFilter
        ? ` within period ${fromDate.toLocaleDateString()} – ${toDate.toLocaleDateString()}`
        : "";
    SpreadsheetApp.getUi().alert(`No executed records found for tipo pagamento "${tipoPagamento}"${periodMsg}.`);
    return;
  }

  const grouped = groupByClient(executedRows);
  const period = hasDateFilter ? { from: fromDate, to: toDate } : null;
  writePreInvoiceSheet(ss, grouped, period);
  updateStatusToSent(source, data, tipoPagamento);
  generateInvoices();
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

function writePreInvoiceSheet(ss, grouped, period) {
  let sheet = ss.getSheetByName(OUTPUT_SHEET_NAME);

  if (sheet) {
    sheet.clear();
  } else {
    sheet = ss.insertSheet(OUTPUT_SHEET_NAME);
  }

  let startRow = 1;

  if (period) {
    sheet.getRange(1, 1).setValue("Period:");
    sheet.getRange(1, 2).setValue(
        `${period.from.toLocaleDateString()} – ${period.to.toLocaleDateString()}`
    );
    const periodRange = sheet.getRange(1, 1, 1, 2);
    periodRange.setFontWeight("bold");
    periodRange.setFontSize(11);
    startRow = 3;
  }

  const headerRow = ["Client", "Description", "Units", "Price", "Total"];
  sheet.getRange(startRow, 1, 1, headerRow.length).setValues([headerRow]);

  const outputRows = [];
  const clientTotalRowIndices = [];
  let currentRow = startRow + 1;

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
    sheet.getRange(startRow + 1, 1, outputRows.length, 5).setValues(outputRows);
  }

  formatSheet(sheet, startRow, outputRows.length, clientTotalRowIndices);
}

function formatSheet(sheet, headerRow, totalRows, clientTotalRowIndices) {
  const headerRange = sheet.getRange(headerRow, 1, 1, 5);
  headerRange.setFontWeight("bold");
  headerRange.setBackground("#4a86c8");
  headerRange.setFontColor("#ffffff");

  if (totalRows > 0) {
    sheet.getRange(headerRow + 1, 4, totalRows, 2).setNumberFormat("$#,##0.00");
  }

  for (const rowIdx of clientTotalRowIndices) {
    const totalRange = sheet.getRange(rowIdx, 1, 1, 5);
    totalRange.setFontWeight("bold");
    totalRange.setBackground("#e8e8e8");
  }

  sheet.autoResizeColumns(1, 5);
}

function updateStatusToSent(source, data, tipoPagamento) {
  for (let i = 1; i < data.length; i++) {
    if (
        String(data[i][COL.STATUS]).trim().toLowerCase() === STATUS_EXECUTED &&
        String(data[i][COL.PAYMENT_FREQUENCY]).trim().toLowerCase() === tipoPagamento.trim().toLowerCase()
    ) {
      source.getRange(i + 1, STATUS_COL_INDEX).setValue(STATUS_SENT);
    }
  }
}
