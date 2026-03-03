
const CLIENTS_SHEET_NAME = "Clients";

const CLIENTS_COL = {
  CLIENT_NAME: 0,
  PAYMENT_IDENTIFICATION: 1,
  CONTACT_EMAIL: 2,
};

function getClients() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CLIENTS_SHEET_NAME);

  if (!sheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${CLIENTS_SHEET_NAME}" not found.`);
    return [];
  }

  const data = sheet.getDataRange().getValues();
  const rows = data.slice(1);

  return rows
  .filter(row => String(row[CLIENTS_COL.CLIENT_NAME]).trim() !== "")
  .map(row => ({
    clientName: String(row[CLIENTS_COL.CLIENT_NAME]).trim(),
    paymentIdentification: String(row[CLIENTS_COL.PAYMENT_IDENTIFICATION]).trim(),
    contactEmail: String(row[CLIENTS_COL.CONTACT_EMAIL]).trim(),
  }));
}

const BANK_STATEMENT_SHEET_NAME = "bank-statement";

const BANK_STATEMENT_COL = {
  DESCRIPTION: 0,
  AMOUNT: 1,
  DATE: 2,
  INVOICE_NUMBER: 3,
  CLIENT: 4,
};

function getBankStatements() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(BANK_STATEMENT_SHEET_NAME);

  if (!sheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${BANK_STATEMENT_SHEET_NAME}" not found.`);
    return [];
  }

  const data = sheet.getDataRange().getValues();
  const rows = data.slice(1);

  return rows
  .filter(row => String(row[BANK_STATEMENT_COL.DESCRIPTION]).trim() !== "")
  .map(row => ({
    description: String(row[BANK_STATEMENT_COL.DESCRIPTION]).trim(),
    total: Number(row[BANK_STATEMENT_COL.AMOUNT]) || 0,
    date: row[BANK_STATEMENT_COL.DATE],
  }));
}

const STATUS_PENDING = "pending";
const STATUS_PAID = "Paid";

const RECONCILIATION_COL = {
  CLIENT: 0,
  INVOICE_NUMBER: 1,
  TOTAL: 2,
  DUE_DATE: 3,
  STATUS: 4,
};

function getPendingInvoices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(RECONCILIATION_SHEET_NAME);

  if (!sheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${RECONCILIATION_SHEET_NAME}" not found.`);
    return [];
  }

  const data = sheet.getDataRange().getValues();
  const rows = data.slice(1);

  return rows
  .filter(row => String(row[RECONCILIATION_COL.STATUS]).trim().toLowerCase() === STATUS_PENDING)
  .map(row => ({
    client: String(row[RECONCILIATION_COL.CLIENT]).trim(),
    invoiceNumber: String(row[RECONCILIATION_COL.INVOICE_NUMBER]).trim(),
    total: Number(row[RECONCILIATION_COL.TOTAL]) || 0,
    dueDate: row[RECONCILIATION_COL.DUE_DATE],
    status: String(row[RECONCILIATION_COL.STATUS]).trim(),
  }));
}

function reconcileBankStatements() {
  const clients = getClients();
  const invoices = getPendingInvoices();

  if (clients.length === 0 || invoices.length === 0) return;

  const clientByName = {};
  for (const client of clients) {
    clientByName[client.clientName.toLowerCase()] = client;
  }

  const invoicesWithPaymentId = invoices.map(invoice => {
    const client = clientByName[invoice.client.toLowerCase()];
    return {
      ...invoice,
      paymentIdentification: client ? client.paymentIdentification : "",
    };
  });

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bankSheet = ss.getSheetByName(BANK_STATEMENT_SHEET_NAME);

  if (!bankSheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${BANK_STATEMENT_SHEET_NAME}" not found.`);
    return;
  }

  const bankData = bankSheet.getDataRange().getValues();

  for (let i = 1; i < bankData.length; i++) {
    const description = String(bankData[i][BANK_STATEMENT_COL.DESCRIPTION]).trim();
    const amount = Number(bankData[i][BANK_STATEMENT_COL.AMOUNT]) || 0;

    if (!description) continue;

    const matchedInvoice = invoicesWithPaymentId.find(inv =>{
          return inv.paymentIdentification &&
              description.toLowerCase().includes(inv.paymentIdentification.toLowerCase()) && amount === inv.total;
        }
    );

    if (matchedInvoice) {
      bankSheet.getRange(i + 1, BANK_STATEMENT_COL.INVOICE_NUMBER + 1).setValue(matchedInvoice.invoiceNumber);
      bankSheet.getRange(i + 1, BANK_STATEMENT_COL.CLIENT + 1).setValue(matchedInvoice.client);
    }
  }
}

function updatePaidInvoices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bankSheet = ss.getSheetByName(BANK_STATEMENT_SHEET_NAME);

  if (!bankSheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${BANK_STATEMENT_SHEET_NAME}" not found.`);
    return;
  }

  const bankData = bankSheet.getDataRange().getValues();
  const paidInvoiceNumbers = new Set();

  for (let i = 1; i < bankData.length; i++) {
    const invoiceNumber = String(bankData[i][BANK_STATEMENT_COL.INVOICE_NUMBER]).trim();
    if (invoiceNumber) {
      paidInvoiceNumbers.add(invoiceNumber);
    }
  }

  if (paidInvoiceNumbers.size === 0) return;

  const reconSheet = ss.getSheetByName(RECONCILIATION_SHEET_NAME);

  if (!reconSheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${RECONCILIATION_SHEET_NAME}" not found.`);
    return;
  }

  const reconData = reconSheet.getDataRange().getValues();

  for (let i = 1; i < reconData.length; i++) {
    const invoiceNumber = String(reconData[i][RECONCILIATION_COL.INVOICE_NUMBER]).trim();
    const status = String(reconData[i][RECONCILIATION_COL.STATUS]).trim().toLowerCase();

    if (status === STATUS_PENDING && paidInvoiceNumbers.has(invoiceNumber)) {
      reconSheet.getRange(i + 1, RECONCILIATION_COL.STATUS + 1).setValue(STATUS_PAID);
    }
  }
}
