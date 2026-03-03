function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Invoice Generate Tools')
    .addItem('Generate invoice from preview', 'generateInvoices')
    .addToUi();
}

const PREVIEW_SHEET_NAME = "invoice-preview";
const TEMPLATE_SHEET_NAME = "invoice-template";
const INVOICE_FOLDER_NAME = "Invoices";
const RECONCILIATION_SHEET_NAME = "invoice-reconciliation";

const PREVIEW_COL = {
  CLIENT: 0,
  DESCRIPTION: 1,
  UNITS: 2,
  PRICE: 3,
  TOTAL: 4,
};

function generateInvoices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const previewSheet = ss.getSheetByName(PREVIEW_SHEET_NAME);
  const templateSheet = ss.getSheetByName(TEMPLATE_SHEET_NAME);

  if (!previewSheet) {
    ui.alert(`Sheet "${PREVIEW_SHEET_NAME}" not found.`);
    return;
  }
  if (!templateSheet) {
    ui.alert(`Sheet "${TEMPLATE_SHEET_NAME}" not found.`);
    return;
  }

  const previewData = previewSheet.getDataRange().getValues();
  const period = String(previewSheet.getRange("B1").getValue()).trim();
  const clientGroups = parsePreviewData(previewData);
  const clientNames = Object.keys(clientGroups);

  if (clientNames.length === 0) {
    ui.alert("No client data found in the preview sheet.");
    return;
  }

  const rootFolder = getOrCreateInvoiceFolder(ss);
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmmss");
  const generatedFiles = [];
  const invoiceRecords = [];

  for (const clientName of clientNames) {
    const clientData = clientGroups[clientName];
    const clientFolder = getOrCreateSubFolder(rootFolder, clientName);
    const { sheet: invoiceSheet, invoiceNumber, dueDate } = createInvoiceFromTemplate(ss, templateSheet, clientName, clientData, period);
    SpreadsheetApp.flush();

    const file = exportSheetAsPdf(ss, invoiceSheet, clientFolder, clientName, timestamp);
    generatedFiles.push(file);

    invoiceRecords.push({
      client: clientName,
      invoiceNumber: invoiceNumber,
      total: clientData.total,
      dueDate: dueDate,
    });

    ss.deleteSheet(invoiceSheet);
  }

  updateReconciliationSheet(ss, invoiceRecords);
  showDownloadLinks(rootFolder, generatedFiles);
}

function parsePreviewData(data) {
  const clients = {};

  let headerIndex = 0;
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][PREVIEW_COL.CLIENT]).trim().toUpperCase() === "CLIENT") {
      headerIndex = i;
      break;
    }
  }

  for (let i = headerIndex + 1; i < data.length; i++) {
    const client = String(data[i][PREVIEW_COL.CLIENT]).trim();
    const description = String(data[i][PREVIEW_COL.DESCRIPTION]).trim();
    const units = Number(data[i][PREVIEW_COL.UNITS]) || 0;
    const price = Number(data[i][PREVIEW_COL.PRICE]) || 0;
    const total = Number(data[i][PREVIEW_COL.TOTAL]) || 0;

    if (description.toUpperCase().startsWith("TOTAL -") || !client) continue;

    if (!clients[client]) {
      clients[client] = { items: [], total: 0 };
    }

    clients[client].items.push({ description, units, price, total });
    clients[client].total += total;
  }

  return clients;
}

function createInvoiceFromTemplate(ss, templateSheet, clientName, clientData, period) {
  const sheetName = sanitizeSheetName(`Invoice-${clientName}`);
  const existing = ss.getSheetByName(sheetName);
  if (existing) ss.deleteSheet(existing);

  const invoiceSheet = templateSheet.copyTo(ss);
  invoiceSheet.setName(sheetName);

  const now = new Date();
  const tz = Session.getScriptTimeZone();
  const dueDate = new Date(now.getFullYear(), now.getMonth() + 1, now.getDate());
  const invoiceNumber = Utilities.formatDate(now, tz, "yyyyMMddHHmmss");

  invoiceSheet.createTextFinder("{{CLIENT_NAME}}").replaceAllWith(clientName);
  invoiceSheet.createTextFinder("{{DUE_DATE}}").replaceAllWith(Utilities.formatDate(dueDate, tz, "dd/MM/yyyy"));
  invoiceSheet.createTextFinder("{{INVOICE_NUMBER}}").replaceAllWith(invoiceNumber);
  invoiceSheet.createTextFinder("{{PERIOD}}").replaceAllWith(period || "");

  populateLineItems(invoiceSheet, clientData);

  return { sheet: invoiceSheet, invoiceNumber, dueDate };
}

function findTableBoundaries(sheet) {
  const data = sheet.getDataRange().getValues();
  let headerRow = -1;
  let totalDueRow = -1;
  const colMap = {};

  for (let i = 0; i < data.length; i++) {
    const cellTexts = data[i].map(c => String(c).trim().toUpperCase());

    if (headerRow === -1 && (cellTexts.includes("ITEN") || cellTexts.includes("ITEM"))) {
      headerRow = i + 1;
      for (let c = 0; c < cellTexts.length; c++) {
        if (cellTexts[c] === "ITEN" || cellTexts[c] === "ITEM") colMap.item = c + 1;
        if (cellTexts[c] === "DESCRIPTION") colMap.description = c + 1;
        if (cellTexts[c] === "UNITS") colMap.units = c + 1;
        if (cellTexts[c] === "PRICE") colMap.price = c + 1;
        if (cellTexts[c] === "TOTAL") colMap.total = c + 1;
      }
    }

    if (cellTexts.some(c => c.includes("TOTAL DUE"))) {
      totalDueRow = i + 1;
    }
  }

  return { headerRow, totalDueRow, colMap };
}

function populateLineItems(sheet, clientData) {
  const { headerRow, totalDueRow, colMap } = findTableBoundaries(sheet);
  if (headerRow === -1 || totalDueRow === -1) return;

  const itemStartRow = headerRow + 1;
  const availableRows = totalDueRow - itemStartRow;
  const neededRows = clientData.items.length + 1;

  if (neededRows > availableRows) {
    sheet.insertRowsAfter(itemStartRow, neededRows - availableRows);
  } else if (neededRows < availableRows) {
    sheet.deleteRows(itemStartRow + neededRows, availableRows - neededRows);
  }

  for (let i = 0; i < clientData.items.length; i++) {
    const item = clientData.items[i];
    const row = itemStartRow + i;

    if (colMap.item) sheet.getRange(row, colMap.item).setValue(i + 1);
    if (colMap.description) sheet.getRange(row, colMap.description).setValue(item.description);
    if (colMap.units) sheet.getRange(row, colMap.units).setValue(item.units);
    if (colMap.price) sheet.getRange(row, colMap.price).setValue(item.price);
    if (colMap.total) sheet.getRange(row, colMap.total).setValue(item.total);
  }

  updateTotalDue(sheet, colMap, clientData.total);
}

function updateTotalDue(sheet, colMap, totalValue) {
  const data = sheet.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    const cellTexts = data[i].map(c => String(c).trim().toUpperCase());
    if (cellTexts.some(c => c.includes("TOTAL DUE"))) {
      if (colMap.total) {
        sheet.getRange(i + 1, colMap.total).setValue(totalValue);
      }
      break;
    }
  }
}

function updateReconciliationSheet(ss, invoiceRecords) {
  let reconSheet = ss.getSheetByName(RECONCILIATION_SHEET_NAME);
  const tz = Session.getScriptTimeZone();

  if (!reconSheet) {
    reconSheet = ss.insertSheet(RECONCILIATION_SHEET_NAME);
    const headers = ["Client", "Invoice Number", "Total", "Due Date", "Status"];
    reconSheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
    reconSheet.setFrozenRows(1);
  }

  const newRows = invoiceRecords.map(record => [
    record.client,
    record.invoiceNumber,
    record.total,
    Utilities.formatDate(record.dueDate, tz, "dd/MM/yyyy"),
    "Pending",
  ]);

  const lastRow = Math.max(reconSheet.getLastRow(), 1);
  reconSheet.getRange(lastRow + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
}

function exportSheetAsPdf(ss, sheet, folder, clientName, timestamp) {
  const url = "https://docs.google.com/spreadsheets/d/" + ss.getId() + "/export?" +
    "format=pdf&gid=" + sheet.getSheetId() +
    "&size=A4&portrait=true&fitw=true&gridlines=false" +
    "&printtitle=false&sheetnames=false&pagenum=UNDEFINED&fzr=false";

  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true,
  });

  const fileName = "Invoice_" + sanitizeSheetName(clientName) + "_" + timestamp + ".pdf";
  const blob = response.getBlob().setName(fileName);
  return folder.createFile(blob);
}

function getOrCreateInvoiceFolder(ss) {
  const parentFolder = DriveApp.getFileById(ss.getId()).getParents().next();
  const subFolders = parentFolder.getFoldersByName(INVOICE_FOLDER_NAME);

  if (subFolders.hasNext()) return subFolders.next();
  return parentFolder.createFolder(INVOICE_FOLDER_NAME);
}

function getOrCreateSubFolder(parentFolder, folderName) {
  const sanitized = sanitizeSheetName(folderName);
  const existing = parentFolder.getFoldersByName(sanitized);

  if (existing.hasNext()) return existing.next();
  return parentFolder.createFolder(sanitized);
}

function showDownloadLinks(folder, files) {
  let html = '<div style="font-family: Arial, sans-serif; padding: 10px;">';
  html += '<p>Invoices saved to <a href="' + folder.getUrl() + '" target="_blank">' + INVOICE_FOLDER_NAME + '</a> folder.</p>';
  html += '<ul style="list-style: none; padding: 0;">';

  for (const file of files) {
    html += '<li style="margin: 8px 0;">';
    html += '<a href="' + file.getUrl() + '" target="_blank" style="text-decoration: none;">';
    html += '📄 ' + file.getName() + '</a></li>';
  }

  html += '</ul></div>';

  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(html).setWidth(600).setHeight(300),
    "Invoices Generated"
  );
}

function sanitizeSheetName(name) {
  return name.replace(/[\\\/\?\*\[\]]/g, "_").substring(0, 100);
}

