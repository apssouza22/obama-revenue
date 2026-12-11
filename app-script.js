/***
 * ========================================================================================================================================
 * Configuration
 * ========================================================================================================================================
 */
const APP = Object.freeze({
  TITLE: "Obama Finance",
  SCRIPT_INSTALL_VERSION: "2026.12.11-icons-webapp",
  ICONS_BASE: "https://raw.githubusercontent.com/apssouza22/obama-revenue/refs/heads/main/webapp/icons",
  PWA_LAUNCHER_URL: "https://apssouza22.github.io/obama-revenue/",
  DEBUG_PREFIX: "[ObamaFinance:Invoice]",
  LEGACY_MOBILE_TRIGGER_HANDLER: "handleMobileSheetEdit",
  ALL_CLIENTS: "all",
});

const SHEET_NAMES = Object.freeze({
  WORKSHEET: "worksheet",
  WEEKLY_TOTALS: "report",
  SCHEDULE: "schedule",
  INVOICE_TEMPLATE: "invoice-template",
  RECONCILIATION: "invoice-reconciliation",
  CLIENTS: "Clients",
  BANK_STATEMENT: "bank-statement",
  STATEMENT_TEMP: "invoice-report-temp",
});

const DRIVE_FOLDERS = Object.freeze({
  INVOICES: "Invoices",
  STATEMENTS: "report",
});

const WORKSHEET_COL = Object.freeze({
  CLIENT: 0,
  PAYMENT_FREQUENCY: 1,
  DESCRIPTION: 2,
  PRICE: 3,
  STATUS: 4,
  EXECUTION_DATE: 5,
});

const CLIENTS_COL = Object.freeze({
  CLIENT_NAME: 0,
  PAYMENT_IDENTIFICATION: 1,
  CONTACT_DETAILS: 2,
  SCHEDULE: 4,
});

const CLIENT_SCHEDULE = Object.freeze({
  WEEKLY: "weekly",
  FORTNIGHTLY: "fortnightly",
  MONTHLY: "monthly",
});

const BANK_STATEMENT_COL = Object.freeze({
  DATE: 0,
  DESCRIPTION: 1,
  AMOUNT: 2,
  INVOICE_NUMBER: 3,
  CLIENT: 4,
});

const RECONCILIATION_COL = Object.freeze({
  CLIENT: 0,
  INVOICE_NUMBER: 1,
  PERIOD: 2,
  TOTAL: 3,
  DUE_DATE: 4,
  STATUS: 5,
  PAID_DATE: 6,
});

const RECONCILIATION_HEADERS = Object.freeze(["Client", "Invoice Number", "Period", "Total", "Due Date", "Status", "Paid Date"]);

const STATUS = Object.freeze({
  EXECUTED: "executed",
  SENT: "Sent",
  PENDING: "Pending",
  PAID: "Paid",
});

const FORMATS = Object.freeze({
  DATE: "dd/MM/yyyy",
  COMPACT_DATE: "yyyyMMdd",
  DOLLARS: "$#,##0.00",
  EUROS: "€#,##0.00",
});

const COLORS = Object.freeze({
  FULL_MATCH: "#b6d7a8",
  PARTIAL_MATCH: "#ffe599",
  STATEMENT_HEADER: "#4a86c8",
  STATEMENT_HEADER_TEXT: "#ffffff",
  STATEMENT_SUBTITLE: "#666666",
  STATEMENT_FOOTER: "#f3f3f3",
});

const INVOICE_FORM_DIALOG = Object.freeze({ WIDTH: 360, HEIGHT: 640 });

/**
 * @typedef {Object} InvoiceRequestFields
 * @property {string} client Client name or `APP.ALL_CLIENTS` (`"all"`).
 * @property {string} fromDate Inclusive start date (`yyyy-MM-dd`).
 * @property {string} toDate Inclusive end date (`yyyy-MM-dd`).
 * @property {string} status `STATUS.PENDING` or `STATUS.PAID`.
 * @property {string} [paymentDate] Due or paid date (`yyyy-MM-dd`).
 */

/**
 * @typedef {Object} InvoiceFormRenderOptions
 * @property {boolean} inDialog When true, renders for `showModalDialog`; otherwise for `doGet`.
 * @property {string[]} clientNames Sorted client names for the dropdown.
 */

/**
 * @typedef {Object} InvoiceGenerationResult
 * @property {GoogleAppsScript.Drive.Folder} folder Root invoices folder.
 * @property {GoogleAppsScript.Drive.File[]} files Generated invoice PDFs.
 * @property {string[]} drafts Client names that received a Gmail draft.
 * @property {{ name: string, url: string }[]} whatsappLinks Pre-built WhatsApp URLs per client.
 */

/**
 * @typedef {Object} InvoiceClientResult
 * @property {string} [error] User-facing error message.
 * @property {string} [folderUrl] Invoices folder URL on success.
 * @property {{ name: string, url: string }[]} [files] Invoice PDF links.
 * @property {string[]} [drafts] Clients with draft emails.
 * @property {{ name: string, url: string }[]} [whatsappLinks] WhatsApp links.
 */

/**
 * @typedef {Object} SheetDataRow
 * @property {Array<*>} values Raw sheet row values.
 * @property {number} rowNumber One-based row index in the sheet.
 */

/**
 * @typedef {Object} StatementFileResult
 * @property {GoogleAppsScript.Drive.Folder} folder Client statements folder.
 * @property {GoogleAppsScript.Drive.File} file Statement PDF.
 */

/**
 * @typedef {Object} IsoWeekInfo
 * @property {number} isoYear
 * @property {number} week
 * @property {Date} monday
 * @property {Date} sunday
 */

/**
 * @typedef {Object} WeeklyTotalRow
 * @property {number} sortKey
 * @property {string} label
 * @property {string} periodLabel
 * @property {number} total
 */

/**
 * @typedef {Object} InvoiceTemplateColumns
 * @property {number} [item]
 * @property {number} [description]
 * @property {number} [units]
 * @property {number} [price]
 * @property {number} [total]
 */

/**
 * @typedef {Object} InvoiceWithClient
 * @property {ReconciliationRecord} invoice
 * @property {Client} client
 */

/**
 * @typedef {Object} DebugErrorInfo
 * @property {string} message
 * @property {string} stack
 */

/**
 * @typedef {Object} DebugFileInfo
 * @property {string} name
 * @property {string} id
 * @property {string} url
 * @property {number} size
 */

/**
 * @typedef {Object} WhatsAppLink
 * @property {string} name
 * @property {string} url
 */

/***
 * ========================================================================================================================================
 * Utilities
 * ========================================================================================================================================
 */
/** Error surfaced to the user in a dialog instead of a raw stack trace. */
class UserFacingError extends Error {
  /**
   * @param {string} message
   */
  constructor(message) {
    super(message);
    this.name = "UserFacingError";
  }
}

/** String normalization and comparison helpers. */
class Text {
  /**
   * @param {*} value
   * @returns {string}
   */
  static clean(value) {
    return String(value).trim();
  }

  /**
   * @param {*} a
   * @param {*} b
   * @returns {boolean}
   */
  static equalsIgnoringCase(a, b) {
    return Text.clean(a).toLowerCase() === Text.clean(b).toLowerCase();
  }

  /**
   * @param {string} a
   * @param {string} b
   * @returns {number}
   */
  static compareNames(a, b) {
    return a.localeCompare(b, undefined, { sensitivity: "base" });
  }

  /**
   * @param {*} text
   * @returns {string}
   */
  static escapeHtml(text) {
    return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
  }

  /**
   * @param {string} name
   * @returns {string}
   */
  static toSafeFileName(name) {
    return name.replace(/[\\\/\?\*\[\]]/g, "_").substring(0, 100);
  }

  /**
   * @param {string[]} values
   * @returns {string[]}
   */
  static uniqueIgnoringCase(values) {
    const seen = new Set();
    return values.filter(value => {
      const key = value.toLowerCase();
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  }
}

/** Structured logging for the invoice pipeline. */
class DebugLog {
  /**
   * @param {string} step
   * @param {Object} [details]
   */
  static write(step, details) {
    const payload = details === undefined ? "" : " " + JSON.stringify(details);
    Logger.log(APP.DEBUG_PREFIX + " " + step + payload);
  }

  /**
   * @param {Error} err
   * @returns {DebugErrorInfo}
   */
  static describeError(err) {
    return { message: err.message || String(err), stack: err.stack || "" };
  }

  /**
   * @param {GoogleAppsScript.Drive.File} file
   * @returns {DebugFileInfo}
   */
  static describeFile(file) {
    return { name: file.getName(), id: file.getId(), url: file.getUrl(), size: file.getSize() };
  }
}

/** Parses and formats worksheet date cells. */
class SheetDates {
  /**
   * @param {*} value
   * @returns {Date|null}
   */
  static parse(value) {
    if (SheetDates.isValidDate(value)) {
      return value;
    }

    if (typeof value === "number" && !isNaN(value)) {
      return SheetDates.validOrNull(new Date(Math.round((value - 25569) * 86400000)));
    }

    const text = String(value || "").trim();
    if (!text) {
      return null;
    }

    const dayMonthYear = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (dayMonthYear) {
      return SheetDates.validOrNull(new Date(Number(dayMonthYear[3]), Number(dayMonthYear[2]) - 1, Number(dayMonthYear[1])));
    }

    const yearMonthDay = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (yearMonthDay) {
      return SheetDates.validOrNull(new Date(Number(yearMonthDay[1]), Number(yearMonthDay[2]) - 1, Number(yearMonthDay[3])));
    }

    return SheetDates.validOrNull(new Date(text));
  }

  /**
   * @param {*} value
   * @returns {boolean}
   */
  static isValidDate(value) {
    return value instanceof Date && !isNaN(value.getTime());
  }

  /**
   * @param {Date} date
   * @returns {Date|null}
   */
  static validOrNull(date) {
    return isNaN(date.getTime()) ? null : date;
  }

  /**
   * @param {Date} date
   * @param {string} [pattern]
   * @returns {string}
   */
  static format(date, pattern) {
    return Utilities.formatDate(date, Session.getScriptTimeZone(), pattern || FORMATS.DATE);
  }

  /**
   * @param {*} value
   * @returns {string}
   */
  static formatIfDate(value) {
    return value instanceof Date ? SheetDates.format(value) : String(value || "").trim();
  }

  /**
   * @param {Date} date
   * @returns {IsoWeekInfo}
   */
  static isoWeekOf(date) {
    const thursday = SheetDates.thursdayOfWeekContaining(date);
    const isoYear = thursday.getFullYear();
    const weekOneThursday = SheetDates.thursdayOfWeekContaining(new Date(isoYear, 0, 4));
    const week = 1 + Math.floor((thursday - weekOneThursday) / 86400000 / 7);
    const monday = new Date(thursday.getFullYear(), thursday.getMonth(), thursday.getDate() - 3);
    const sunday = new Date(thursday.getFullYear(), thursday.getMonth(), thursday.getDate() + 3);
    return { isoYear, week, monday, sunday };
  }

  /**
   * @param {Date} date
   * @returns {Date}
   */
  static thursdayOfWeekContaining(date) {
    const day = new Date(date.getFullYear(), date.getMonth(), date.getDate());
    const isoDayOfWeek = day.getDay() === 0 ? 7 : day.getDay();
    day.setDate(day.getDate() + 4 - isoDayOfWeek);
    return day;
  }

  /**
   * @param {Date} date
   * @returns {Date}
   */
  static mondayOfWeekContaining(date) {
    return SheetDates.isoWeekOf(date).monday;
  }

  /**
   * @param {Date} monday
   * @returns {Date[]}
   */
  static weekdaysMondayToFriday(monday) {
    return [0, 1, 2, 3, 4].map(offset => new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + offset));
  }

  /**
   * @param {Date} earlier
   * @param {Date} later
   * @returns {number}
   */
  static wholeWeeksBetween(earlier, later) {
    const dayMs = 86400000;
    const start = Date.UTC(earlier.getFullYear(), earlier.getMonth(), earlier.getDate());
    const end = Date.UTC(later.getFullYear(), later.getMonth(), later.getDate());
    return Math.round((end - start) / dayMs / 7);
  }

  /**
   * @param {Date} date
   * @returns {number} ISO weekday (Monday = 1 … Sunday = 7).
   */
  static isoWeekday(date) {
    const day = date.getDay();
    return day === 0 ? 7 : day;
  }

  /**
   * @param {Date} date
   * @returns {number} Which occurrence of this weekday in the month (e.g. 2nd Tuesday → 2).
   */
  static nthWeekdayOfMonth(date) {
    const weekday = date.getDay();
    let count = 0;
    for (let day = 1; day <= date.getDate(); day++) {
      if (new Date(date.getFullYear(), date.getMonth(), day).getDay() === weekday) {
        count += 1;
      }
    }
    return count;
  }

  /**
   * @param {Date} left
   * @param {Date} right
   * @returns {boolean}
   */
  static sameCalendarDay(left, right) {
    return left.getFullYear() === right.getFullYear()
        && left.getMonth() === right.getMonth()
        && left.getDate() === right.getDate();
  }
}

/***
 * ========================================================================================================================================
 * Spreadsheet access
 * ========================================================================================================================================
 */
/** Spreadsheet I/O with case-insensitive sheet lookup. */
class SpreadsheetGateway {
  /**
   * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
   */
  constructor(spreadsheet) {
    this.spreadsheet = spreadsheet;
  }

  /**
   * @returns {SpreadsheetGateway}
   */
  static active() {
    return new SpreadsheetGateway(SpreadsheetApp.getActiveSpreadsheet());
  }

  get id() {
    return this.spreadsheet.getId();
  }

  /**
   * @param {string} name
   * @returns {GoogleAppsScript.Spreadsheet.Sheet|null}
   */
  findSheet(name) {
    const targetName = String(name).toLowerCase();
    return this.spreadsheet.getSheets().find(sheet => sheet.getName().toLowerCase() === targetName) || null;
  }

  /**
   * @param {string} name
   * @returns {boolean}
   */
  hasSheet(name) {
    return this.findSheet(name) !== null;
  }

  /**
   * @param {string} name
   * @returns {GoogleAppsScript.Spreadsheet.Sheet}
   */
  requireSheet(name) {
    const sheet = this.findSheet(name);
    if (!sheet) {
      throw new UserFacingError(`Sheet "${name}" not found.`);
    }
    return sheet;
  }

  /**
   * @param {string} name
   * @param {(sheet: GoogleAppsScript.Spreadsheet.Sheet) => void} [initializeNewSheet]
   */
  findOrCreateSheet(name, initializeNewSheet) {
    const existing = this.findSheet(name);
    if (existing) return existing;

    const created = this.spreadsheet.insertSheet(name);
    if (initializeNewSheet) initializeNewSheet(created);
    return created;
  }

  /**
   * @param {string} name
   * @returns {GoogleAppsScript.Spreadsheet.Sheet}
   */
  recreateSheet(name) {
    this.deleteSheetsNamed(name);
    return this.spreadsheet.insertSheet(name);
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} templateSheet
   * @returns {GoogleAppsScript.Spreadsheet.Sheet}
   */
  copySheet(templateSheet) {
    return templateSheet.copyTo(this.spreadsheet);
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   */
  deleteSheet(sheet) {
    this.spreadsheet.deleteSheet(sheet);
  }

  /**
   * @param {string} name
   */
  deleteSheetsNamed(name) {
    const targetName = name.toLowerCase();
    this.spreadsheet.getSheets()
    .filter(sheet => sheet.getName().toLowerCase() === targetName)
    .forEach(sheet => this.spreadsheet.deleteSheet(sheet));
  }

  flush() {
    SpreadsheetApp.flush();
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @returns {SheetDataRow[]}
   */
  static dataRowsOf(sheet) {
    return sheet.getDataRange().getValues()
    .map((values, index) => ({ values, rowNumber: index + 1 }))
    .slice(1);
  }
}

/***
 * ========================================================================================================================================
 * Domain models
 * ========================================================================================================================================
 */
/** Client filter for a single client or all clients. */
class ClientSelection {
  /**
   * @param {string} value Client name or `APP.ALL_CLIENTS`.
   */
  constructor(value) {
    this.value = value;
  }

  get isAllClients() {
    return this.value === APP.ALL_CLIENTS;
  }

  /**
   * @param {string} clientName
   * @returns {boolean}
   */
  includes(clientName) {
    return this.isAllClients || Text.equalsIgnoringCase(clientName, this.value);
  }

  describe() {
    return this.isAllClients ? "" : ` for client "${this.value}"`;
  }
}

/** Inclusive date range for filtering worksheet rows and invoice labels. */
class InvoicePeriod {
  /**
   * @param {Date} from Inclusive start of the billing window.
   * @param {Date} to Inclusive end of the billing window.
   */
  constructor(from, to) {
    this.from = from;
    this.to = to;
  }

  /**
   * @param {string} fromIsoDate `yyyy-MM-dd`
   * @param {string} toIsoDate `yyyy-MM-dd`
   * @returns {InvoicePeriod}
   */
  static fromIsoDates(fromIsoDate, toIsoDate) {
    return new InvoicePeriod(new Date(fromIsoDate + "T00:00:00"), new Date(toIsoDate + "T23:59:59"));
  }

  /**
   * @param {Date|null} date
   * @returns {boolean}
   */
  contains(date) {
    return Boolean(date) && date >= this.from && date <= this.to;
  }

  get label() {
    const from = SheetDates.format(this.from);
    const to = SheetDates.format(this.to);
    return from === to ? "EXECUTION DATE: " + from : "PERIOD:" + from + " – " + to;
  }

  get statementLabel() {
    const from = SheetDates.format(this.from);
    const to = SheetDates.format(this.to);
    return from === to ? from : from + " – " + to;
  }

  describe() {
    return `${this.from.toLocaleDateString()} – ${this.to.toLocaleDateString()}`;
  }
}

/** Parsed invoice generation input from the UI or web app. */
class InvoiceRequest {
  /**
   * @param {InvoiceRequestFields} fields
   */
  constructor({ client, fromDate, toDate, status, paymentDate }) {
    this.clientSelection = new ClientSelection(client);
    this.period = InvoicePeriod.fromIsoDates(fromDate, toDate);
    this.status = status;
    this.dueDate = InvoiceRequest.resolveDueDate(paymentDate);
  }

  /**
   * @param {string} [paymentDate]
   * @returns {Date}
   */
  static resolveDueDate(paymentDate) {
    if (paymentDate) {
      const parsed = SheetDates.parse(paymentDate) || new Date(paymentDate + "T00:00:00");
      if (!isNaN(parsed.getTime())) {
        return parsed;
      }
    }
    return new Date();
  }

  get isPaid() {
    return Text.equalsIgnoringCase(this.status, STATUS.PAID);
  }

  get dueDateLabel() {
    const formattedDate = SheetDates.format(this.dueDate);
    return this.isPaid ? "PAID ON: " + formattedDate : "DUE DATE: " + formattedDate;
  }
}

/** One row from the worksheet sheet. */
class WorkItem {
  /**
   * @param {Array<*>} values Worksheet row aligned with `WORKSHEET_COL`.
   * @param {number} rowNumber One-based worksheet row index.
   */
  constructor(values, rowNumber) {
    this.rowNumber = rowNumber;
    this.client = Text.clean(values[WORKSHEET_COL.CLIENT]);
    this.description = Text.clean(values[WORKSHEET_COL.DESCRIPTION]);
    this.price = Number(values[WORKSHEET_COL.PRICE]) || 0;
    this.status = Text.clean(values[WORKSHEET_COL.STATUS]);
    this.executionDateCell = values[WORKSHEET_COL.EXECUTION_DATE];
    this.executionDate = SheetDates.parse(this.executionDateCell);
  }

  get isExecuted() {
    return this.status.toLowerCase() === STATUS.EXECUTED;
  }

  get hasDateCell() {
    return SheetDates.isValidDate(this.executionDateCell);
  }

  /**
   * @param {ClientSelection} clientSelection
   * @param {InvoicePeriod} period
   */
  isReadyToInvoice(clientSelection, period) {
    return this.isExecuted && clientSelection.includes(this.client) && period.contains(this.executionDate);
  }
}

/** Visit frequency from Clients column D and worksheet execution history. */
class ClientScheduleRules {
  /**
   * @param {*} value
   * @returns {string}
   */
  static normalize(value) {
    const text = Text.clean(value).toLowerCase();
    if (text === CLIENT_SCHEDULE.WEEKLY) return CLIENT_SCHEDULE.WEEKLY;
    if (text === CLIENT_SCHEDULE.FORTNIGHTLY) return CLIENT_SCHEDULE.FORTNIGHTLY;
    if (text === CLIENT_SCHEDULE.MONTHLY) return CLIENT_SCHEDULE.MONTHLY;
    return "";
  }

  /**
   * @param {string} clientName
   * @param {WorkItem[]} workItems
   * @returns {number|null} ISO weekday (1 = Monday … 5 = Friday), or null when unknown.
   */
  static inferWeekday(clientName, workItems) {
    const datedItems = workItems
    .filter(item => Text.equalsIgnoringCase(item.client, clientName) && item.executionDate)
  .filter(item => {
    const weekday = SheetDates.isoWeekday(item.executionDate);
    return weekday >= 1 && weekday <= 5;
  });

    if (datedItems.length === 0) return null;

    const countByWeekday = new Map();
    datedItems.forEach(item => {
      const weekday = SheetDates.isoWeekday(item.executionDate);
      countByWeekday.set(weekday, (countByWeekday.get(weekday) || 0) + 1);
    });

    let bestWeekday = null;
    let bestCount = -1;
    let bestLatest = null;

    countByWeekday.forEach((count, weekday) => {
      const latest = datedItems
      .filter(item => SheetDates.isoWeekday(item.executionDate) === weekday)
      .map(item => item.executionDate)
      .sort((a, b) => b.getTime() - a.getTime())[0];

      if (count > bestCount || (count === bestCount && latest > bestLatest)) {
        bestCount = count;
        bestWeekday = weekday;
        bestLatest = latest;
      }
    });

    return bestWeekday;
  }

  /**
   * @param {string} clientName
   * @param {WorkItem[]} workItems
   * @returns {Date|null}
   */
  static anchorExecutionDate(clientName, workItems) {
    return workItems
    .filter(item => Text.equalsIgnoringCase(item.client, clientName) && item.executionDate)
    .map(item => item.executionDate)
    .sort((a, b) => b.getTime() - a.getTime())[0] || null;
  }

  /**
   * @param {string} schedule
   * @param {Date} visitDate Weekday in the target week.
   * @param {Date} weekMonday ISO Monday of the target week.
   * @param {Date} anchorExecution Latest worksheet execution for the client.
   * @returns {boolean}
   */
  static isVisitDue(schedule, visitDate, weekMonday, anchorExecution) {
    if (!schedule || !anchorExecution) return false;

    const anchorMonday = SheetDates.mondayOfWeekContaining(anchorExecution);

    if (schedule === CLIENT_SCHEDULE.WEEKLY) {
      return true;
    }

    if (schedule === CLIENT_SCHEDULE.FORTNIGHTLY) {
      return SheetDates.wholeWeeksBetween(anchorMonday, weekMonday) % 2 === 0;
    }

    if (schedule === CLIENT_SCHEDULE.MONTHLY) {
      return SheetDates.nthWeekdayOfMonth(visitDate) === SheetDates.nthWeekdayOfMonth(anchorExecution);
    }

    return false;
  }
}

/** Client directory record from the Clients sheet. */
class Client {
  /**
   * @param {string} name
   * @param {string} paymentIdentification Text matched in bank descriptions.
   * @param {string} contactDetails Free-text contacts (email / phone).
   * @param {string} scheduleNormalized `CLIENT_SCHEDULE` value or empty when unset.
   */
  constructor(name, paymentIdentification, contactDetails, scheduleNormalized) {
    this.name = name;
    this.paymentIdentification = paymentIdentification;
    this.contactDetails = contactDetails;
    this.schedule = scheduleNormalized;
  }

  get hasContactDetails() {
    return this.contactDetails !== "";
  }

  /**
   * @param {string} bankDescription
   * @returns {boolean}
   */
  isMentionedIn(bankDescription) {
    return this.paymentIdentification !== ""
        && bankDescription.toLowerCase().includes(this.paymentIdentification.toLowerCase());
  }
}

/** Aggregated line item on a client invoice. */
class InvoiceLine {
  /**
   * @param {string} description
   * @param {number} price Unit price.
   */
  constructor(description, price) {
    this.description = description;
    this.price = price;
    this.units = 0;
  }

  addUnit() {
    this.units += 1;
  }

  get total() {
    return this.units * this.price;
  }
}

/** Grouped invoice for one client before PDF export. */
class ClientInvoice {
  /**
   * @param {string} clientName
   */
  constructor(clientName) {
    this.clientName = clientName;
    this.linesByDescription = new Map();
    this.number = null;
    this.pdfFile = null;
  }

  /**
   * @param {WorkItem[]} workItems
   * @returns {ClientInvoice[]}
   */
  static groupByClient(workItems) {
    const invoicesByClient = new Map();
    for (const item of workItems) {
      if (!invoicesByClient.has(item.client)) {
        invoicesByClient.set(item.client, new ClientInvoice(item.client));
      }
      invoicesByClient.get(item.client).add(item);
    }
    return [...invoicesByClient.values()];
  }

  /**
   * @param {WorkItem} workItem
   */
  add(workItem) {
    if (!this.linesByDescription.has(workItem.description)) {
      this.linesByDescription.set(workItem.description, new InvoiceLine(workItem.description, workItem.price));
    }
    this.linesByDescription.get(workItem.description).addUnit();
  }

  get lines() {
    return [...this.linesByDescription.values()];
  }

  get total() {
    return this.lines.reduce((sum, line) => sum + line.total, 0);
  }

  /**
   * @returns {string}
   */
  assignNumber() {
    this.number = SheetDates.format(new Date(), FORMATS.COMPACT_DATE) + String(Math.floor(Math.random() * 100) + 1);
    return this.number;
  }
}

/** One row from the invoice-reconciliation sheet. */
class ReconciliationRecord {
  /**
   * @param {Array<*>} values Reconciliation row aligned with `RECONCILIATION_COL`.
   * @param {number} rowNumber One-based reconciliation row index.
   */
  constructor(values, rowNumber) {
    this.rowNumber = rowNumber;
    this.client = Text.clean(values[RECONCILIATION_COL.CLIENT]);
    this.invoiceNumber = Text.clean(values[RECONCILIATION_COL.INVOICE_NUMBER]);
    this.period = Text.clean(values[RECONCILIATION_COL.PERIOD]);
    this.total = Number(values[RECONCILIATION_COL.TOTAL]) || 0;
    this.dueDateCell = values[RECONCILIATION_COL.DUE_DATE];
    this.status = Text.clean(values[RECONCILIATION_COL.STATUS]);
    this.paidDateCell = values[RECONCILIATION_COL.PAID_DATE];
  }

  get isPending() {
    return Text.equalsIgnoringCase(this.status, STATUS.PENDING);
  }

  get isPaid() {
    return Text.equalsIgnoringCase(this.status, STATUS.PAID);
  }

  /**
   * @param {string} clientName
   * @returns {boolean}
   */
  belongsTo(clientName) {
    return Text.equalsIgnoringCase(this.client, clientName);
  }
}

/** One row from the bank-statement sheet. */
class BankTransaction {
  /**
   * @param {Array<*>} values Bank statement row aligned with `BANK_STATEMENT_COL`.
   * @param {number} rowNumber One-based bank statement row index.
   */
  constructor(values, rowNumber) {
    this.rowNumber = rowNumber;
    this.paymentDate = Text.clean(values[BANK_STATEMENT_COL.DATE]);
    this.description = Text.clean(values[BANK_STATEMENT_COL.DESCRIPTION]);
    this.amount = Number(values[BANK_STATEMENT_COL.AMOUNT]) || 0;
    this.invoiceNumber = Text.clean(values[BANK_STATEMENT_COL.INVOICE_NUMBER]);
  }
}

/***
 * ========================================================================================================================================
 * Repositories
 * ========================================================================================================================================
 */
/** Reads and updates the worksheet sheet. */
class WorksheetRepository {
  /**
   * @param {SpreadsheetGateway} gateway
   */
  constructor(gateway) {
    this.gateway = gateway;
  }

  /**
   * @returns {WorkItem[]}
   */
  findAll() {
    const sheet = this.gateway.requireSheet(SHEET_NAMES.WORKSHEET);
    return SpreadsheetGateway.dataRowsOf(sheet).map(row => new WorkItem(row.values, row.rowNumber));
  }

  /**
   * @param {WorkItem[]} workItems
   * @returns {number}
   */
  markAsSent(workItems) {
    const sheet = this.gateway.requireSheet(SHEET_NAMES.WORKSHEET);
    workItems.forEach(item => sheet.getRange(item.rowNumber, WORKSHEET_COL.STATUS + 1).setValue(STATUS.SENT));
    return workItems.length;
  }
}

/** Reads the Clients sheet. */
class ClientRepository {
  /**
   * @param {SpreadsheetGateway} gateway
   */
  constructor(gateway) {
    this.gateway = gateway;
  }

  /**
   * @returns {Client[]}
   */
  findAll() {
    const sheet = this.gateway.findSheet(SHEET_NAMES.CLIENTS);
    return sheet ? ClientRepository.readClients(sheet) : [];
  }

  /**
   * @returns {Client[]}
   */
  requireAll() {
    return ClientRepository.readClients(this.gateway.requireSheet(SHEET_NAMES.CLIENTS));
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @returns {Client[]}
   */
  static readClients(sheet) {
    return SpreadsheetGateway.dataRowsOf(sheet)
    .map(row => row.values)
    .filter(values => Text.clean(values[CLIENTS_COL.CLIENT_NAME]) !== "")
    .map(values => new Client(
        Text.clean(values[CLIENTS_COL.CLIENT_NAME]),
        Text.clean(values[CLIENTS_COL.PAYMENT_IDENTIFICATION]),
        Text.clean(values[CLIENTS_COL.CONTACT_DETAILS]),
        ClientScheduleRules.normalize(values[CLIENTS_COL.SCHEDULE])
    ));
  }

  /**
   * @param {Client[]} clients
   * @returns {string[]}
   */
  static sortedNames(clients) {
    return clients.map(client => client.name).sort(Text.compareNames);
  }

  /**
   * @param {Client[]} clients
   * @returns {Map<string, Client>}
   */
  static indexByName(clients) {
    return new Map(clients.map(client => [client.name.toLowerCase(), client]));
  }
}

/** Reads and writes the invoice-reconciliation sheet. */
class ReconciliationRepository {
  /**
   * @param {SpreadsheetGateway} gateway
   */
  constructor(gateway) {
    this.gateway = gateway;
  }

  /**
   * @returns {ReconciliationRecord[]}
   */
  findAll() {
    const sheet = this.gateway.findSheet(SHEET_NAMES.RECONCILIATION);
    return sheet ? ReconciliationRepository.readRecords(sheet) : [];
  }

  /**
   * @returns {ReconciliationRecord[]}
   */
  requireAll() {
    return ReconciliationRepository.readRecords(this.gateway.requireSheet(SHEET_NAMES.RECONCILIATION));
  }

  /**
   * @returns {ReconciliationRecord[]}
   */
  findPending() {
    return this.requireAll().filter(record => record.isPending);
  }

  /**
   * @param {string} clientName
   * @returns {ReconciliationRecord[]}
   */
  findByClient(clientName) {
    return this.requireAll().filter(record => record.belongsTo(clientName));
  }

  /**
   * @param {string[]} clientNames
   * @param {string} periodLabel
   * @returns {string[]}
   */
  findClientsAlreadyInvoiced(clientNames, periodLabel) {
    const wanted = new Set(clientNames.map(name => name.toLowerCase()));
    const alreadyInvoiced = this.findAll()
    .filter(record => wanted.has(record.client.toLowerCase()) && record.period === periodLabel)
    .map(record => record.client);
    return [...new Set(alreadyInvoiced)];
  }

  /**
   * @param {ClientInvoice[]} invoices
   * @param {string} periodLabel
   * @param {InvoiceRequest} request
   */
  appendInvoices(invoices, periodLabel, request) {
    const sheet = this.gateway.findOrCreateSheet(SHEET_NAMES.RECONCILIATION, ReconciliationRepository.writeHeaders);
    const dueDate = SheetDates.format(request.dueDate);
    const rows = invoices.map(invoice => [
      invoice.clientName,
      invoice.number,
      periodLabel,
      invoice.total,
      dueDate,
      request.status,
      request.isPaid ? dueDate : "",
    ]);

    const lastRow = Math.max(sheet.getLastRow(), 1);
    sheet.getRange(lastRow + 1, 1, rows.length, RECONCILIATION_HEADERS.length).setValues(rows);
  }

  /**
   * @param {Map<string, string>} paymentDatesByInvoiceNumber
   */
  markPaid(paymentDatesByInvoiceNumber) {
    const sheet = this.gateway.requireSheet(SHEET_NAMES.RECONCILIATION);
    ReconciliationRepository.readRecords(sheet)
    .filter(record => record.isPending && paymentDatesByInvoiceNumber.has(record.invoiceNumber))
    .forEach(record => {
      sheet.getRange(record.rowNumber, RECONCILIATION_COL.STATUS + 1).setValue(STATUS.PAID);
      sheet.getRange(record.rowNumber, RECONCILIATION_COL.PAID_DATE + 1).setValue(paymentDatesByInvoiceNumber.get(record.invoiceNumber));
    });
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @returns {ReconciliationRecord[]}
   */
  static readRecords(sheet) {
    return SpreadsheetGateway.dataRowsOf(sheet).map(row => new ReconciliationRecord(row.values, row.rowNumber));
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   */
  static writeHeaders(sheet) {
    sheet.getRange(1, 1, 1, RECONCILIATION_HEADERS.length).setValues([RECONCILIATION_HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
}

/** Reads and highlights the bank-statement sheet. */
class BankStatementRepository {
  /**
   * @param {SpreadsheetGateway} gateway
   */
  constructor(gateway) {
    this.gateway = gateway;
    this.cachedSheet = null;
  }

  /**
   * @returns {BankTransaction[]}
   */
  findAll() {
    return SpreadsheetGateway.dataRowsOf(this.sheet()).map(row => new BankTransaction(row.values, row.rowNumber));
  }

  /**
   * @param {BankTransaction} transaction
   * @param {ReconciliationRecord} invoice
   */
  markFullMatch(transaction, invoice) {
    const sheet = this.sheet();
    sheet.getRange(transaction.rowNumber, BANK_STATEMENT_COL.INVOICE_NUMBER + 1).setValue(invoice.invoiceNumber);
    sheet.getRange(transaction.rowNumber, BANK_STATEMENT_COL.CLIENT + 1).setValue(invoice.client);
    this.highlight(sheet, transaction, COLORS.FULL_MATCH);
  }

  /**
   * @param {BankTransaction} transaction
   * @param {string} clientName
   */
  markPartialMatch(transaction, clientName) {
    const sheet = this.sheet();
    sheet.getRange(transaction.rowNumber, BANK_STATEMENT_COL.CLIENT + 1).setValue(clientName);
    this.highlight(sheet, transaction, COLORS.PARTIAL_MATCH);
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {BankTransaction} transaction
   * @param {string} color
   */
  highlight(sheet, transaction, color) {
    sheet.getRange(transaction.rowNumber, 1, 1, Object.keys(BANK_STATEMENT_COL).length).setBackground(color);
  }

  /**
   * @returns {GoogleAppsScript.Spreadsheet.Sheet}
   */
  sheet() {
    if (!this.cachedSheet) {
      this.cachedSheet = this.gateway.requireSheet(SHEET_NAMES.BANK_STATEMENT);
    }
    return this.cachedSheet;
  }
}

/***
 * ========================================================================================================================================
 * Drive and PDF export
 * ========================================================================================================================================
 */
/** Resolves Drive folders for invoices and statements. */
class InvoiceFolders {
  /**
   * @param {SpreadsheetGateway} gateway
   */
  constructor(gateway) {
    this.gateway = gateway;
    this.cachedRoot = null;
  }

  /**
   * @returns {GoogleAppsScript.Drive.Folder}
   */
  root() {
    if (!this.cachedRoot) {
      const parents = DriveApp.getFileById(this.gateway.id).getParents();
      const spreadsheetFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
      this.cachedRoot = InvoiceFolders.findOrCreateChild(spreadsheetFolder, DRIVE_FOLDERS.INVOICES);
    }
    return this.cachedRoot;
  }

  /**
   * @param {string} clientName
   * @returns {GoogleAppsScript.Drive.Folder}
   */
  forClient(clientName) {
    return InvoiceFolders.findOrCreateChild(this.root(), Text.toSafeFileName(clientName));
  }

  /**
   * @param {string} clientName
   * @returns {GoogleAppsScript.Drive.Folder}
   */
  forClientStatements(clientName) {
    return InvoiceFolders.findOrCreateChild(this.forClient(clientName), DRIVE_FOLDERS.STATEMENTS);
  }

  /**
   * @param {GoogleAppsScript.Drive.Folder} parentFolder
   * @param {string} folderName
   * @returns {GoogleAppsScript.Drive.Folder}
   */
  static findOrCreateChild(parentFolder, folderName) {
    const existing = parentFolder.getFoldersByName(folderName);
    return existing.hasNext() ? existing.next() : parentFolder.createFolder(folderName);
  }
}

/** Exports a sheet tab to PDF via the Sheets export API. */
class PdfExporter {
  /**
   * @param {SpreadsheetGateway} gateway
   */
  constructor(gateway) {
    this.gateway = gateway;
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {GoogleAppsScript.Drive.Folder} folder
   * @param {string} clientName
   * @param {string} invoiceNumber
   * @returns {GoogleAppsScript.Drive.File}
   */
  saveInvoice(sheet, folder, clientName, invoiceNumber) {
    const fileName = "Invoice_" + Text.toSafeFileName(clientName) + "_" + invoiceNumber + ".pdf";
    return this.save(sheet, folder, clientName, fileName);
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {GoogleAppsScript.Drive.Folder} folder
   * @param {string} clientName
   * @returns {GoogleAppsScript.Drive.File}
   */
  saveStatement(sheet, folder, clientName) {
    const fileName = "Statement_" + Text.toSafeFileName(clientName) + ".pdf";
    PdfExporter.trashFilesNamed(folder, fileName);
    return this.save(sheet, folder, clientName, fileName);
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {GoogleAppsScript.Drive.Folder} folder
   * @param {string} clientName
   * @param {string} fileName
   * @returns {GoogleAppsScript.Drive.File}
   */
  save(sheet, folder, clientName, fileName) {
    const blob = this.exportSheet(sheet, clientName);
    blob.setName(fileName);
    const file = folder.createFile(blob);
    DebugLog.write("pdf.export.saved", { client: clientName, ...DebugLog.describeFile(file) });
    return file;
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {string} clientName
   * @returns {GoogleAppsScript.Base.Blob}
   */
  exportSheet(sheet, clientName) {
    DebugLog.write("pdf.export.start", { client: clientName, sheetName: sheet.getName(), sheetId: sheet.getSheetId() });

    const response = UrlFetchApp.fetch(this.exportUrl(sheet), {
      headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true,
    });

    const statusCode = response.getResponseCode();
    const blob = response.getBlob();
    const blobBytes = blob.getBytes().length;
    DebugLog.write("pdf.export.response", { client: clientName, statusCode, contentType: blob.getContentType(), blobBytes });

    if (statusCode !== 200) {
      DebugLog.write("pdf.export.failed", { client: clientName, statusCode, preview: blob.getDataAsString().slice(0, 200) });
      throw new Error("PDF export failed for " + clientName + " (HTTP " + statusCode + ").");
    }
    if (blobBytes < 500) {
      throw new Error("PDF export for " + clientName + " returned an empty file (" + blobBytes + " bytes).");
    }
    return blob;
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @returns {string}
   */
  exportUrl(sheet) {
    return "https://docs.google.com/spreadsheets/d/" + this.gateway.id + "/export?"
        + "format=pdf&gid=" + sheet.getSheetId()
        + "&size=A4&portrait=true&fitw=true&gridlines=false"
        + "&printtitle=false&sheetnames=false&pagenum=UNDEFINED&fzr=false";
  }

  /**
   * @param {GoogleAppsScript.Drive.Folder} folder
   * @param {string} fileName
   */
  static trashFilesNamed(folder, fileName) {
    const existing = folder.getFilesByName(fileName);
    while (existing.hasNext()) {
      existing.next().setTrashed(true);
    }
  }
}

/***
 * ========================================================================================================================================
 * Invoice generation
 * ========================================================================================================================================
 */
/** Column layout discovered on a copied invoice template sheet. */
class InvoiceTemplateLayout {
  /**
   * @param {number} headerRow
   * @param {number} totalDueRow
   * @param {InvoiceTemplateColumns} columns
   */
  constructor(headerRow, totalDueRow, columns) {
    this.headerRow = headerRow;
    this.totalDueRow = totalDueRow;
    this.columns = columns;
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @returns {InvoiceTemplateLayout}
   */
  static read(sheet) {
    const rows = InvoiceTemplateLayout.upperCaseCells(sheet);
    let headerRow = -1;
    let totalDueRow = -1;
    const columns = {};

    rows.forEach((cells, index) => {
      if (headerRow === -1 && cells.includes("ITEM")) {
        headerRow = index + 1;
        Object.assign(columns, InvoiceTemplateLayout.mapHeaderColumns(cells));
      }
      if (InvoiceTemplateLayout.isTotalDueRow(cells)) {
        totalDueRow = index + 1;
      }
    });

    return new InvoiceTemplateLayout(headerRow, totalDueRow, columns);
  }

  /**
   * @param {string[]} cells
   * @returns {InvoiceTemplateColumns}
   */
  static mapHeaderColumns(cells) {
    const headerToColumn = { "ITEM": "item", "JOB DESCRIPTION": "description", "UNITS": "units", "PRICE": "price", "TOTAL": "total" };
    const columns = {};
    cells.forEach((cell, index) => {
      if (headerToColumn[cell]) columns[headerToColumn[cell]] = index + 1;
    });
    return columns;
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @returns {number}
   */
  static findFirstTotalDueRow(sheet) {
    const index = InvoiceTemplateLayout.upperCaseCells(sheet).findIndex(InvoiceTemplateLayout.isTotalDueRow);
    return index === -1 ? -1 : index + 1;
  }

  /**
   * @param {string[]} cells
   * @returns {boolean}
   */
  static isTotalDueRow(cells) {
    return cells.some(cell => cell.includes("TOTAL DUE"));
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @returns {string[][]}
   */
  static upperCaseCells(sheet) {
    return sheet.getDataRange().getValues().map(row => row.map(cell => String(cell).trim().toUpperCase()));
  }

  get isValid() {
    return this.headerRow !== -1 && this.totalDueRow !== -1;
  }

  get firstItemRow() {
    return this.headerRow + 1;
  }

  get availableItemRows() {
    return this.totalDueRow - this.firstItemRow;
  }
}

/** Fills a copied invoice-template sheet and returns it for PDF export. */
class InvoiceTemplateRenderer {
  /**
   * @param {SpreadsheetGateway} gateway
   * @param {GoogleAppsScript.Spreadsheet.Sheet} templateSheet
   */
  constructor(gateway, templateSheet) {
    this.gateway = gateway;
    this.templateSheet = templateSheet;
  }

  /**
   * @param {ClientInvoice} invoice
   * @param {InvoiceRequest} request
   * @param {string} statementPeriodLabel Date-only period for `{{PERIOD}}` on the invoice sheet
   * @returns {GoogleAppsScript.Spreadsheet.Sheet}
   */
  render(invoice, request, statementPeriodLabel) {
    const sheet = this.copyTemplateAs(Text.toSafeFileName(`Invoice-${invoice.clientName}`));

    sheet.createTextFinder("{{CLIENT_NAME}}").replaceAllWith(invoice.clientName);
    sheet.createTextFinder("{{DUE_DATE}}").replaceAllWith(request.dueDateLabel);
    sheet.createTextFinder("{{INVOICE_NUMBER}}").replaceAllWith(invoice.number);
    sheet.createTextFinder("{{PERIOD}}").replaceAllWith(statementPeriodLabel || "");

    this.writeLines(sheet, invoice);
    return sheet;
  }

  /**
   * @param {string} sheetName
   * @returns {GoogleAppsScript.Spreadsheet.Sheet}
   */
  copyTemplateAs(sheetName) {
    this.gateway.deleteSheetsNamed(sheetName);
    this.gateway.flush();

    const sheet = this.gateway.copySheet(this.templateSheet);
    sheet.setName(`__invoice_${Utilities.getUuid().slice(0, 8)}`);
    this.gateway.flush();
    this.gateway.deleteSheetsNamed(sheetName);
    this.gateway.flush();
    sheet.setName(sheetName);
    return sheet;
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {ClientInvoice} invoice
   */
  writeLines(sheet, invoice) {
    const layout = InvoiceTemplateLayout.read(sheet);
    const lines = invoice.lines;
    if (!layout.isValid) {
      DebugLog.write("template.lineItemsSkipped", { sheetName: sheet.getName(), headerRow: layout.headerRow, totalDueRow: layout.totalDueRow });
      return;
    }

    InvoiceTemplateRenderer.resizeItemRows(sheet, layout, lines.length + 1);

    const { columns } = layout;
    lines.forEach((line, index) => {
      const row = layout.firstItemRow + index;
      if (columns.item) sheet.getRange(row, columns.item).setValue(index + 1);
      if (columns.description) sheet.getRange(row, columns.description).setValue(line.description);
      if (columns.units) sheet.getRange(row, columns.units).setValue(line.units);
      if (columns.price) sheet.getRange(row, columns.price).setValue(line.price);
      if (columns.total) sheet.getRange(row, columns.total).setValue(line.total);
    });

    const totalDueRow = InvoiceTemplateLayout.findFirstTotalDueRow(sheet);
    if (totalDueRow !== -1 && columns.total) {
      sheet.getRange(totalDueRow, columns.total).setValue(invoice.total);
    }
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {InvoiceTemplateLayout} layout
   * @param {number} neededRows
   */
  static resizeItemRows(sheet, layout, neededRows) {
    const availableRows = layout.availableItemRows;
    if (neededRows > availableRows) {
      sheet.insertRowsAfter(layout.firstItemRow, neededRows - availableRows);
    } else if (neededRows < availableRows) {
      sheet.deleteRows(layout.firstItemRow + neededRows, availableRows - neededRows);
    }
  }
}

/** End-to-end invoice generation pipeline. */
class InvoiceGenerationService {
  /**
   * @param {AppContext} context
   */
  constructor(context) {
    this.gateway = context.gateway;
    this.worksheet = context.worksheet;
    this.reconciliation = context.reconciliation;
    this.folders = context.folders;
    this.pdfExporter = context.pdfExporter;
    this.weeklyTotals = context.weeklyTotals;
    this.notifier = context.notifier;
  }

  /**
   * @param {InvoiceRequest} request
   * @returns {InvoiceGenerationResult}
   */
  generate(request) {
    const workItems = this.findWorkToInvoice(request);
    const invoices = ClientInvoice.groupByClient(workItems);
    const periodLabel = request.period.label;
    this.ensureNotAlreadyInvoiced(invoices, periodLabel);

    const renderer = new InvoiceTemplateRenderer(this.gateway, this.gateway.requireSheet(SHEET_NAMES.INVOICE_TEMPLATE));
    invoices.forEach(invoice => this.createPdf(invoice, request, request.period.statementLabel, renderer));

    this.reconciliation.appendInvoices(invoices, periodLabel, request);
    const sentCount = this.worksheet.markAsSent(workItems);
    DebugLog.write("pipeline.statusUpdated", { sentCount });

    this.weeklyTotals.refresh();

    const result = {
      folder: this.folders.root(),
      files: invoices.map(invoice => invoice.pdfFile),
      drafts: this.notifier.createEmailDrafts(invoices, periodLabel),
      whatsappLinks: this.notifier.buildWhatsAppLinks(invoices, periodLabel),
    };
    DebugLog.write("pipeline.complete", { draftCount: result.drafts.length, whatsappCount: result.whatsappLinks.length });
    return result;
  }

  /**
   * @param {InvoiceRequest} request
   * @returns {WorkItem[]}
   */
  findWorkToInvoice(request) {
    const allItems = this.worksheet.findAll();
    const readyItems = allItems.filter(item => item.isReadyToInvoice(request.clientSelection, request.period));
    DebugLog.write("pipeline.rows", {
      totalRows: allItems.length,
      executedRows: readyItems.length,
      clients: [...new Set(readyItems.map(item => item.client))],
    });

    if (readyItems.length === 0) {
      throw new UserFacingError(`No executed records found${request.clientSelection.describe()} within period ${request.period.describe()}.`);
    }
    return readyItems;
  }

  /**
   * @param {ClientInvoice[]} invoices
   * @param {string} periodLabel
   */
  ensureNotAlreadyInvoiced(invoices, periodLabel) {
    const duplicates = this.reconciliation.findClientsAlreadyInvoiced(invoices.map(invoice => invoice.clientName), periodLabel);
    if (duplicates.length === 0) return;

    DebugLog.write("duplicateCheck.blocked", { period: periodLabel, clients: duplicates });
    throw new UserFacingError("Invoices already exist for the following clients in period " + periodLabel + ":\n\n" + duplicates.join("\n"));
  }

  /**
   * @param {ClientInvoice} invoice
   * @param {InvoiceRequest} request
   * @param {string} statementPeriodLabel
   * @param {InvoiceTemplateRenderer} renderer
   */
  createPdf(invoice, request, statementPeriodLabel, renderer) {
    const folder = this.folders.forClient(invoice.clientName);
    invoice.assignNumber();
    let sheet = null;

    try {
      sheet = renderer.render(invoice, request, statementPeriodLabel);
      this.gateway.flush();
      invoice.pdfFile = this.pdfExporter.saveInvoice(sheet, folder, invoice.clientName, invoice.number);
    } catch (err) {
      DebugLog.write("save.client.error", { client: invoice.clientName, ...DebugLog.describeError(err) });
      throw err;
    } finally {
      if (sheet) {
        this.gateway.deleteSheet(sheet);
        this.gateway.flush();
      }
    }
  }
}

/***
 * ========================================================================================================================================
 * Weekly totals report
 * ========================================================================================================================================
 */
/** Refreshes the weekly totals report sheet. */
class WeeklyTotalsReport {
  /**
   * @param {SpreadsheetGateway} gateway
   * @param {WorksheetRepository} worksheet
   */
  constructor(gateway, worksheet) {
    this.gateway = gateway;
    this.worksheet = worksheet;
  }

  refresh() {
    const weeks = WeeklyTotalsReport.totalsByWeek(this.worksheet.findAll());
    const report = this.gateway.findOrCreateSheet(SHEET_NAMES.WEEKLY_TOTALS);
    report.clearContents();

    const headers = ["Week of the year", "Date from – Date to", "Total"];
    report.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
    report.setFrozenRows(1);

    if (weeks.length > 0) {
      const body = weeks.map(week => [week.label, week.periodLabel, week.total]);
      report.getRange(2, 1, body.length, headers.length).setValues(body);
      report.getRange(2, 3, body.length, 1).setNumberFormat(FORMATS.DOLLARS);
    }

    WeeklyTotalsReport.writeInvoiceTotalsSummary(report);
    report.autoResizeColumns(1, headers.length);
    report.autoResizeColumns(5, 4);
  }

  /**
   * @param {WorkItem[]} workItems
   * @returns {WeeklyTotalRow[]}
   */
  static totalsByWeek(workItems) {
    const weeksByLabel = new Map();

    workItems.filter(item => item.hasDateCell).forEach(item => {
      const { isoYear, week, monday, sunday } = SheetDates.isoWeekOf(item.executionDateCell);
      const label = isoYear + "-W" + String(week).padStart(2, "0");
      if (!weeksByLabel.has(label)) {
        weeksByLabel.set(label, {
          sortKey: isoYear * 100 + week,
          label,
          periodLabel: SheetDates.format(monday) + " – " + SheetDates.format(sunday),
          total: 0,
        });
      }
      weeksByLabel.get(label).total += item.price;
    });

    return [...weeksByLabel.values()].sort((a, b) => a.sortKey - b.sortKey);
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   */
  static writeInvoiceTotalsSummary(sheet) {
    const statusRange = "'" + SHEET_NAMES.RECONCILIATION + "'!F2:F";
    const totalRange = "'" + SHEET_NAMES.RECONCILIATION + "'!D2:D";

    sheet.getRange("E1").setValue("Total pending").setFontWeight("bold");
    sheet.getRange("G1").setValue("Total paid").setFontWeight("bold");
    sheet.getRange("F1").setFormula("=SUMIF(" + statusRange + ', "' + STATUS.PENDING + '", ' + totalRange + ")");
    sheet.getRange("H1").setFormula("=SUMIF(" + statusRange + ', "' + STATUS.PAID + '", ' + totalRange + ")");
    sheet.getRange("F1").setNumberFormat(FORMATS.DOLLARS);
    sheet.getRange("H1").setNumberFormat(FORMATS.DOLLARS);
  }
}

/***
 * ========================================================================================================================================
 * Weekly client schedule
 * ========================================================================================================================================
 */
/** Writes Mon–Fri client lists for the current and next week. */
class WeeklyClientScheduleReport {
  /**
   * @param {SpreadsheetGateway} gateway
   * @param {ClientRepository} clients
   * @param {WorksheetRepository} worksheet
   */
  constructor(gateway, clients, worksheet) {
    this.gateway = gateway;
    this.clients = clients;
    this.worksheet = worksheet;
  }

  refresh() {
    const workItems = this.worksheet.findAll();
    const clientList = this.clients.requireAll();
    const today = new Date();
    const thisWeekMonday = SheetDates.mondayOfWeekContaining(today);
    const nextWeekMonday = new Date(thisWeekMonday.getFullYear(), thisWeekMonday.getMonth(), thisWeekMonday.getDate() + 7);

    const sheet = this.gateway.findOrCreateSheet(SHEET_NAMES.SCHEDULE);
    sheet.clear();
    sheet.clearFormats();

    const rows = [];
    rows.push(...WeeklyClientScheduleReport.buildWeekSection("This week", thisWeekMonday, clientList, workItems));
    rows.push(["", "", "", "", "", ""]);
    rows.push(...WeeklyClientScheduleReport.buildWeekSection("Next week", nextWeekMonday, clientList, workItems));

    if (rows.length === 0) return;

    const columnCount = 6;
    sheet.getRange(1, 1, rows.length, columnCount).setValues(rows);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, columnCount);

    WeeklyClientScheduleReport.boldTitleRows(sheet, rows);
  }

  /**
   * @param {string} title
   * @param {Date} weekMonday
   * @param {Client[]} clientList
   * @param {WorkItem[]} workItems
   * @returns {Array<Array<string>>}
   */
  /**
   * @param {string} name
   * @param {string} schedule
   * @returns {string}
   */
  static formatClientScheduleLabel(name, schedule) {
    if (!schedule) return name;
    return name + " - " + schedule.toUpperCase();
  }

  static buildWeekSection(title, weekMonday, clientList, workItems) {
    const weekDays = SheetDates.weekdaysMondayToFriday(weekMonday);
    const dayLabels = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"];
    const clientsByDay = dayLabels.map(() => new Set());
    const scheduleByName = new Map(clientList.map(client => [client.name.toLowerCase(), client.schedule]));

    clientList.forEach(client => {
      const weekday = ClientScheduleRules.inferWeekday(client.name, workItems);
      if (weekday === null) return;

      const visitDate = weekDays[weekday - 1];
      const anchor = ClientScheduleRules.anchorExecutionDate(client.name, workItems);
      if (!ClientScheduleRules.isVisitDue(client.schedule, visitDate, weekMonday, anchor)) return;

      clientsByDay[weekday - 1].add(client.name);
    });

    workItems.forEach(item => {
      if (!item.executionDate) return;
      const columnIndex = weekDays.findIndex(day => SheetDates.sameCalendarDay(day, item.executionDate));
      if (columnIndex !== -1) {
        clientsByDay[columnIndex].add(item.client);
      }
    });

    const sortedByDay = clientsByDay.map(nameSet =>
      [...nameSet]
      .sort(Text.compareNames)
      .map(name => WeeklyClientScheduleReport.formatClientScheduleLabel(name, scheduleByName.get(name.toLowerCase()) || ""))
    );
    const bodyRowCount = Math.max(...sortedByDay.map(labels => labels.length), 0);
    const headerRow = [title, ...dayLabels];
    const dateRow = ["", ...weekDays.map(day => SheetDates.format(day))];

    const bodyRows = [];
    for (let row = 0; row < bodyRowCount; row++) {
      bodyRows.push(["", ...sortedByDay.map(labels => labels[row] || "")]);
    }

    return [headerRow, dateRow, ...bodyRows];
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {Array<Array<string>>} rows
   */
  static boldTitleRows(sheet, rows) {
    rows.forEach((row, index) => {
      if (row[0] === "This week" || row[0] === "Next week") {
        sheet.getRange(index + 1, 1, 1, 6).setFontWeight("bold");
      }
    });
  }
}

/***
 * ========================================================================================================================================
 * Client statements
 * ========================================================================================================================================
 */
/** Builds a temporary sheet used to export a client statement PDF. */
class StatementSheet {
  /**
   * @param {SpreadsheetGateway} gateway
   */
  constructor(gateway) {
    this.gateway = gateway;
    this.columnCount = 6;
    this.headerRow = 4;
  }

  /**
   * @param {string} clientName
   * @param {ReconciliationRecord[]} records
   * @returns {GoogleAppsScript.Spreadsheet.Sheet}
   */
  build(clientName, records) {
    const sheet = this.gateway.recreateSheet(SHEET_NAMES.STATEMENT_TEMP);
    this.writeTitle(sheet, clientName);
    this.writeHeader(sheet);
    const footerRow = this.writeRecords(sheet, records);
    this.writeOutstandingTotal(sheet, footerRow, records);
    this.applyFinalStyling(sheet, footerRow);
    return sheet;
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {string} clientName
   */
  writeTitle(sheet, clientName) {
    sheet.getRange("A1").setValue(clientName).setFontWeight("bold").setFontSize(14);
    sheet.getRange(1, 1, 1, this.columnCount).merge().setHorizontalAlignment("center");

    sheet.getRange("A2").setValue("Report Date: " + SheetDates.format(new Date())).setFontColor(COLORS.STATEMENT_SUBTITLE);
    sheet.getRange(2, 1, 1, this.columnCount).merge().setHorizontalAlignment("center");
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   */
  writeHeader(sheet) {
    sheet.getRange(this.headerRow, 1, 1, this.columnCount)
    .setValues([["Invoice", "Execution/Period Date", "Amount", "Due Date", "Status", "Paid Date"]])
    .setFontWeight("bold")
    .setBackground(COLORS.STATEMENT_HEADER)
    .setFontColor(COLORS.STATEMENT_HEADER_TEXT)
    .setHorizontalAlignment("center");
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {ReconciliationRecord[]} records
   * @returns {number}
   */
  writeRecords(sheet, records) {
    const firstDataRow = this.headerRow + 1;
    const rows = records.map(record => [
      record.invoiceNumber,
      record.period,
      record.total,
      SheetDates.formatIfDate(record.dueDateCell),
      record.status,
      SheetDates.formatIfDate(record.paidDateCell),
    ]);

    if (rows.length > 0) {
      sheet.getRange(firstDataRow, 1, rows.length, this.columnCount).setValues(rows).setHorizontalAlignment("center");
      sheet.getRange(firstDataRow, 3, rows.length, 1).setNumberFormat(FORMATS.EUROS);
    }
    return firstDataRow + rows.length + 1;
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {number} footerRow
   * @param {ReconciliationRecord[]} records
   */
  writeOutstandingTotal(sheet, footerRow, records) {
    const outstanding = records.filter(record => !record.isPaid).reduce((sum, record) => sum + record.total, 0);
    sheet.getRange(footerRow, 1).setValue("Outstanding Amount:");
    sheet.getRange(footerRow, 3).setValue(outstanding).setNumberFormat(FORMATS.EUROS);
    sheet.getRange(footerRow, 1, 1, 1).setFontWeight("bold");
    sheet.getRange(footerRow, 3, 1, 1).setFontWeight("bold");
    sheet.getRange(footerRow, 1, 1, this.columnCount).setBackground(COLORS.STATEMENT_FOOTER).setHorizontalAlignment("center");
  }

  /**
   * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
   * @param {number} footerRow
   */
  applyFinalStyling(sheet, footerRow) {
    const columnPadding = 40;
    sheet.getDataRange().setFontSize(12);
    sheet.getRange("A1").setFontSize(14);
    sheet.getRange(footerRow, 1, 1, 1).setFontSize(12);
    sheet.getRange(footerRow, 3, 1, 1).setFontSize(12);

    sheet.autoResizeColumns(1, this.columnCount);
    for (let column = 1; column <= this.columnCount; column++) {
      sheet.setColumnWidth(column, sheet.getColumnWidth(column) + columnPadding);
    }
  }
}

/** Exports client statement PDFs from reconciliation data. */
class StatementReportService {
  /**
   * @param {AppContext} context
   */
  constructor(context) {
    this.gateway = context.gateway;
    this.reconciliation = context.reconciliation;
    this.folders = context.folders;
    this.pdfExporter = context.pdfExporter;
  }

  /**
   * @param {string} clientName
   * @returns {StatementFileResult|null}
   */
  generateFor(clientName) {
    const records = this.reconciliation.findByClient(clientName);
    if (records.length === 0) return null;

    const sheet = new StatementSheet(this.gateway).build(clientName, records);
    this.gateway.flush();

    const folder = this.folders.forClientStatements(clientName);
    const file = this.pdfExporter.saveStatement(sheet, folder, clientName);
    this.gateway.deleteSheet(sheet);
    return { folder, file };
  }

  /**
   * @param {string[]} clientNames
   * @returns {GoogleAppsScript.Drive.File[]}
   */
  generateForAll(clientNames) {
    return clientNames
    .map(clientName => this.generateFor(clientName))
    .filter(statement => statement !== null)
    .map(statement => statement.file);
  }
}

/***
 * ========================================================================================================================================
 * Bank reconciliation
 * ========================================================================================================================================
 */
/** Matches bank-statement rows to pending invoices. */
class BankReconciliationService {
  /**
   * @param {AppContext} context
   */
  constructor(context) {
    this.clients = context.clients;
    this.reconciliation = context.reconciliation;
    this.bankStatement = context.bankStatement;
  }

  matchTransactionsToPendingInvoices() {
    const clients = this.clients.requireAll();
    const pendingInvoices = this.reconciliation.findPending();
    if (clients.length === 0 || pendingInvoices.length === 0) return;

    const invoicesWithClient = BankReconciliationService.attachClients(pendingInvoices, clients);
    const matchedInvoiceNumbers = new Set();

    this.bankStatement.findAll()
    .filter(transaction => transaction.description !== "")
    .forEach(transaction => {
      const fullMatch = invoicesWithClient.find(({ invoice, client }) =>
          !matchedInvoiceNumbers.has(invoice.invoiceNumber)
          && client.isMentionedIn(transaction.description)
          && transaction.amount === invoice.total
      );
      if (fullMatch) {
        matchedInvoiceNumbers.add(fullMatch.invoice.invoiceNumber);
        this.bankStatement.markFullMatch(transaction, fullMatch.invoice);
        return;
      }

      const clientMatch = invoicesWithClient.find(({ client }) => client.isMentionedIn(transaction.description));
      if (clientMatch) {
        this.bankStatement.markPartialMatch(transaction, clientMatch.invoice.client);
      }
    });
  }

  markMatchedInvoicesAsPaid() {
    const paymentDatesByInvoiceNumber = new Map(
        this.bankStatement.findAll()
        .filter(transaction => transaction.invoiceNumber !== "")
        .map(transaction => [transaction.invoiceNumber, transaction.paymentDate])
    );
    if (paymentDatesByInvoiceNumber.size === 0) return;

    this.reconciliation.markPaid(paymentDatesByInvoiceNumber);
  }

  /**
   * @param {ReconciliationRecord[]} invoices
   * @param {Client[]} clients
   * @returns {InvoiceWithClient[]}
   */
  static attachClients(invoices, clients) {
    const clientsByName = ClientRepository.indexByName(clients);
    return invoices
    .map(invoice => ({ invoice, client: clientsByName.get(invoice.client.toLowerCase()) }))
    .filter(({ client }) => client !== undefined);
  }
}

/***
 * ========================================================================================================================================
 * Client notifications (email drafts and WhatsApp)
 * ========================================================================================================================================
 */
/** Extracts emails and phone numbers from client contact text. */
class ContactParser {
  /**
   * @returns {RegExp}
   */
  static emailPattern() {
    return /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/gi;
  }

  /**
   * @param {string} contactDetails
   * @returns {string[]}
   */
  static recipientEmails(contactDetails) {
    const normalized = String(contactDetails || "").replace(/\uFF1B/g, ";");
    const allEmails = ContactParser.allEmails(normalized);
    const segments = normalized.split(";").map(segment => segment.trim()).filter(segment => segment !== "");
    if (segments.length <= 1) {
      return allEmails;
    }

    const preferredPerSegment = Text.uniqueIgnoringCase(
        segments.map(ContactParser.preferredEmailIn).filter(email => email !== "")
    );
    if (preferredPerSegment.length === 0 || allEmails.length > preferredPerSegment.length) {
      return allEmails;
    }
    return preferredPerSegment;
  }

  /**
   * @param {string} text
   * @returns {string[]}
   */
  static allEmails(text) {
    return Text.uniqueIgnoringCase(String(text || "").match(ContactParser.emailPattern()) || []);
  }

  /**
   * @param {string} segment
   * @returns {string}
   */
  static preferredEmailIn(segment) {
    const emails = String(segment || "").match(ContactParser.emailPattern()) || [];
    const irishEmail = emails.find(email => /\.ie$/i.test(email.split("@")[1] || ""));
    return irishEmail || emails[0] || "";
  }

  /**
   * @param {string} contactDetails
   * @returns {string}
   */
  static whatsAppPhone(contactDetails) {
    const withoutLabels = String(contactDetails || "").replace(/\([A-Za-z][^)]*\)/g, " ");
    const candidates = withoutLabels.match(/\+?\d[\d\s().-]{7,}\d/g) || [];

    const longest = candidates
    .map(candidate => ContactParser.toInternationalIrishNumber(candidate.replace(/\D/g, "")))
    .filter(digits => digits.length >= 10)
    .reduce((best, digits) => (digits.length > best.length ? digits : best), "");
    return longest;
  }

  /**
   * @param {string} digits
   * @returns {string}
   */
  static toInternationalIrishNumber(digits) {
    if (!digits) return "";

    const withoutPrefix = digits.startsWith("00") ? digits.slice(2) : digits;
    if (withoutPrefix.startsWith("353")) return withoutPrefix;
    if (withoutPrefix.startsWith("0") && withoutPrefix.length >= 10 && withoutPrefix.length <= 11) {
      return "353" + withoutPrefix.slice(1);
    }
    if (withoutPrefix.length === 9 && withoutPrefix.charAt(0) === "8") {
      return "353" + withoutPrefix;
    }
    return withoutPrefix;
  }
}

/** Fixed email and WhatsApp copy for invoice delivery. */
class InvoiceMessages {
  /**
   * @param {string} clientName
   * @param {string} invoiceNumber
   * @param {string} periodLabel
   * @returns {string}
   */
  static emailSubject(clientName, invoiceNumber, periodLabel) {
    return "INVOICE - " + invoiceNumber + " - " + clientName + " - " + periodLabel;
  }

  /**
   * @param {string} clientName
   * @returns {string}
   */
  static emailBody(clientName) {
    return "Dear " + clientName + ",\n\n"
        + "Please find your invoice and statement attached.\n\n"
        + "Payment Details:\n\n"
        + "ERNANDO REIS\n"
        + "BANK: PERMANENT TSB\n"
        + "SORT CODE:990658\n"
        + "ACCOUNT N: 26297494\n"
        + "IBAN: IE53IPBS99065826297494\n"
        + "BIC: IPBSIE2D\n"
        + "\n"
        + "REVOLUT: @nnandoreis"
        + "\n\n"
        + "If you have any questions, please don't hesitate to reach out.\n\n"
        + "Ernando Reis\n"
        + "T/A WINDOW CLEANING OBAMA\n\n"
        + "Dublin - Ireland\n"
        + "+353873560790\n"
        + "ernando.mabs2@gmail.com\n\n"
        + "Best regards\n";
  }

  /**
   * @param {string} clientName
   * @param {string} periodLabel
   * @returns {string}
   */
  static whatsApp(clientName, periodLabel) {
    return "Dear " + clientName + ",\n\n"
        + "Please find your invoice and report for the " + periodLabel + ".\n\n"
        + "If you have any questions, please don't hesitate to reach out.\n\n"
        + "Best regards,\n"
        + "Ernando Reis";
  }

  /**
   * @param {string} phone
   * @param {string} message
   * @returns {string}
   */
  static whatsAppLink(phone, message) {
    return "https://wa.me/" + phone + "?text=" + encodeURIComponent(message);
  }
}

/** Creates Gmail drafts and WhatsApp links after invoice generation. */
class InvoiceNotifier {
  /**
   * @param {AppContext} context
   */
  constructor(context) {
    this.clients = context.clients;
    this.statements = context.statements;
  }

  /**
   * @param {ClientInvoice[]} invoices
   * @param {string} periodLabel
   * @returns {string[]}
   */
  createEmailDrafts(invoices, periodLabel) {
    const drafted = [];
    this.withContactableClients(invoices, (invoice, client) => {
      const statement = this.statements.generateFor(invoice.clientName);
      const recipients = ContactParser.recipientEmails(client.contactDetails);
      if (recipients.length === 0) return;

      const attachments = [invoice.pdfFile, statement.file].map(file => file.getAs(MimeType.PDF));
      const options = { attachments };
      if (recipients.length > 1) {
        options.cc = recipients.slice(1).join(",");
      }
      GmailApp.createDraft(recipients[0], InvoiceMessages.emailSubject(client.name, invoice.number, periodLabel), InvoiceMessages.emailBody(client.name), options);
      drafted.push(client.name);
    });
    return drafted;
  }

  /**
   * @param {ClientInvoice[]} invoices
   * @param {string} periodLabel
   * @returns {WhatsAppLink[]}
   */
  buildWhatsAppLinks(invoices, periodLabel) {
    const links = [];
    this.withContactableClients(invoices, (invoice, client) => {
      const phone = ContactParser.whatsAppPhone(client.contactDetails);
      if (!phone) return;
      links.push({ name: client.name, url: InvoiceMessages.whatsAppLink(phone, InvoiceMessages.whatsApp(client.name, periodLabel)) });
    });
    return links;
  }

  /**
   * @param {ClientInvoice[]} invoices
   * @param {(invoice: ClientInvoice, client: Client) => void} action
   */
  withContactableClients(invoices, action) {
    const clientsByName = ClientRepository.indexByName(this.clients.findAll());
    invoices.forEach(invoice => {
      const client = clientsByName.get(invoice.clientName.toLowerCase());
      if (client && client.hasContactDetails) action(invoice, client);
    });
  }
}

/***
 * ========================================================================================================================================
 * Application wiring
 * ========================================================================================================================================
 */
/** Wires repositories and services for one script execution. */
class AppContext {
  constructor() {
    this.gateway = SpreadsheetGateway.active();
    this.clients = new ClientRepository(this.gateway);
    this.worksheet = new WorksheetRepository(this.gateway);
    this.reconciliation = new ReconciliationRepository(this.gateway);
    this.bankStatement = new BankStatementRepository(this.gateway);
    this.folders = new InvoiceFolders(this.gateway);
    this.pdfExporter = new PdfExporter(this.gateway);
    this.weeklyTotals = new WeeklyTotalsReport(this.gateway, this.worksheet);
    this.weeklySchedule = new WeeklyClientScheduleReport(this.gateway, this.clients, this.worksheet);
    this.statements = new StatementReportService(this);
    this.notifier = new InvoiceNotifier(this);
    this.invoiceGeneration = new InvoiceGenerationService(this);
    this.bankReconciliation = new BankReconciliationService(this);
  }
}

/** Runs a menu handler with shared error handling. */
class MenuAction {
  /**
   * @param {(context: AppContext) => *} action
   * @returns {*}
   */
  static run(action) {
    try {
      return action(new AppContext());
    } catch (err) {
      if (err instanceof UserFacingError) {
        SpreadsheetApp.getUi().alert(err.message);
        return undefined;
      }
      throw err;
    }
  }
}

/***
 * ========================================================================================================================================
 * Views
 * ========================================================================================================================================
 */
/** Small HTML fragments for dialog templates. */
class Html {
  /**
   * @param {string[]} clientNames
   * @returns {string}
   */
  static clientOptions(clientNames) {
    return clientNames
    .map(name => '<option value="' + Text.escapeHtml(name) + '">' + Text.escapeHtml(name) + '</option>')
    .join("");
  }

  /**
   * @param {GoogleAppsScript.Drive.File} file
   * @returns {string}
   */
  static fileLink(file) {
    return '<a href="' + file.getUrl() + '" target="_blank" style="text-decoration: none;">📄 ' + file.getName() + '</a>';
  }
}

/** Icons for the deployed web app (hosted in `webapp/icons` on GitHub). */
class WebAppFavicons {
  /**
   * @param {string} fileName
   * @returns {string}
   */
  static url(fileName) {
    return APP.ICONS_BASE + "/" + fileName;
  }

  /**
   * Browser tab and Android home-screen shortcut via {@link HtmlOutput#setFaviconUrl} (use ~192px PNG).
   * @returns {string}
   */
  static shortcutIconUrl() {
    return WebAppFavicons.url("icon-192.png");
  }
}

/** Invoice generation HTML for the modal dialog and web app. */
class InvoiceFormView {
  /**
   * @param {InvoiceFormRenderOptions} options
   * @returns {string}
   */
  static render({ inDialog, clientNames }) {
    const heading = inDialog ? "" : `<h1>Generate Invoice v1</h1>`;
    const closeButton = inDialog
        ? '<button type="button" class="btn-secondary" onclick="google.script.host.close()">Close</button>'
        : "";
    return `
    <style>
      body { font-family: Arial, sans-serif; margin: 0; padding: 16px; background: #f5f5f5; color: #222; }
      body.dialog { padding: 4px; background: #fff; }
      h1 { font-size: 20px; margin: 0 0 16px; }
      .card { background: #fff; border-radius: 8px; padding: 16px; box-shadow: 0 1px 3px rgba(0,0,0,0.12); margin-bottom: 16px; }
      body.dialog .card { box-shadow: none; padding: 8px; margin-bottom: 8px; }
      label { display: block; margin-bottom: 4px; font-weight: bold; font-size: 14px; }
      select, input[type="date"] { width: 100%; padding: 12px; margin-bottom: 16px; border: 1px solid #ccc; border-radius: 6px; font-size: 16px; box-sizing: border-box; background: #fff; }
      body.dialog select, body.dialog input[type="date"] { padding: 8px; margin-bottom: 12px; font-size: 14px; }
      .actions { display: flex; gap: 8px; }
      button { flex: 1; padding: 14px; font-size: 16px; border-radius: 6px; border: none; background: #4a86c8; color: #fff; cursor: pointer; }
      body.dialog button { padding: 10px; font-size: 14px; }
      button:disabled { background: #9bb8dc; }
      .btn-secondary { background: #fff; color: #222; border: 1px solid #ccc; }
      #message { font-size: 14px; margin-bottom: 12px; display: none; white-space: pre-wrap; word-break: break-word; }
      #message.error { color: #c00; display: block; }
      #message.success { color: #2e7d32; display: block; }
      #results ul { list-style: none; padding: 0; margin: 8px 0; }
      #results li { margin: 10px 0; }
      #results a { text-decoration: none; color: #1a5fb4; font-size: 15px; }
      #results h2 { font-size: 15px; margin: 16px 0 4px; }
    </style>

    ${heading}

    <div class="card">
      <label for="client">Client</label>
      <select id="client">
        <option value="">Select Client</option>
        <option value="${APP.ALL_CLIENTS}">All Clients</option>
        ${Html.clientOptions(clientNames)}
      </select>

      <label for="fromDate">From Date</label>
      <input type="date" id="fromDate" />

      <label for="toDate">To Date</label>
      <input type="date" id="toDate" />

      <label for="status">Status</label>
      <select id="status">
        <option value="${STATUS.PENDING}" selected>${STATUS.PENDING}</option>
        <option value="${STATUS.PAID}">${STATUS.PAID}</option>
      </select>

      <label for="paymentDate">Payment Date / Due date</label>
      <input type="date" id="paymentDate" />

      <div id="message"></div>
      <div class="actions">
        ${closeButton}
        <button type="button" id="btnGenerate" onclick="submitForm()">Generate Invoice</button>
      </div>
    </div>

    <div id="results" class="card" style="display: none;"></div>

    <script>
      if (${inDialog}) {
        document.body.className = 'dialog';
      }

      function todayIso() {
        var now = new Date();
        var month = String(now.getMonth() + 1).padStart(2, '0');
        var day = String(now.getDate()).padStart(2, '0');
        return now.getFullYear() + '-' + month + '-' + day;
      }

      ['fromDate', 'toDate', 'paymentDate'].forEach(function(id) {
        document.getElementById(id).value = todayIso();
      });

      function showMessage(text, type) {
        var el = document.getElementById('message');
        el.textContent = text;
        el.className = type;
      }

      function appendLinkList(container, title, links) {
        var heading = document.createElement('h2');
        heading.textContent = title;
        container.appendChild(heading);

        var list = document.createElement('ul');
        links.forEach(function(link) {
          var item = document.createElement('li');
          var anchor = document.createElement('a');
          anchor.href = link.url;
          anchor.target = '_blank';
          anchor.textContent = link.name;
          item.appendChild(anchor);
          list.appendChild(item);
        });
        container.appendChild(list);
      }

      function renderResults(result) {
        var container = document.getElementById('results');
        container.innerHTML = '';
        container.style.display = 'block';

        appendLinkList(container, 'Invoices folder', [{ name: '📁 Open folder', url: result.folderUrl }]);
        appendLinkList(container, result.files.length + ' invoice(s) generated', result.files.map(function(file) {
          return { name: '📄 ' + file.name, url: file.url };
        }));

        if (result.drafts.length > 0) {
          var drafts = document.createElement('p');
          drafts.textContent = '✉️ Draft emails created for: ' + result.drafts.join(', ');
          container.appendChild(drafts);
        }

        if (result.whatsappLinks.length > 0) {
          appendLinkList(container, 'WhatsApp', result.whatsappLinks.map(function(link) {
            return { name: '💬 ' + link.name, url: link.url };
          }));
        }
      }

      function resetButton() {
        var btn = document.getElementById('btnGenerate');
        btn.textContent = 'Generate Invoice';
        btn.disabled = false;
      }

      function submitForm() {
        var client = document.getElementById('client').value;
        var from = document.getElementById('fromDate').value;
        var to = document.getElementById('toDate').value;
        var status = document.getElementById('status').value;
        var paymentDate = document.getElementById('paymentDate').value;

        if (!client) {
          showMessage('Please select a client.', 'error');
          return;
        }
        if (!from || !to) {
          showMessage('Please select dates.', 'error');
          return;
        }
        if (!paymentDate) {
          showMessage('Please select a payment date.', 'error');
          return;
        }

        var btn = document.getElementById('btnGenerate');
        btn.textContent = 'Generating...';
        btn.disabled = true;
        showMessage('', '');
        document.getElementById('results').style.display = 'none';

        google.script.run
          .withSuccessHandler(function(result) {
            resetButton();
            if (result.error) {
              showMessage(result.error, 'error');
              return;
            }
            showMessage('Invoices generated.', 'success');
            renderResults(result);
          })
          .withFailureHandler(function(err) {
            resetButton();
            showMessage(err.message || String(err), 'error');
          })
          .generateInvoicesFromForm(client, from, to, status, paymentDate);
      }
    </script>
  `;
  }

  /**
   * @param {InvoiceGenerationResult} result
   * @returns {InvoiceClientResult}
   */
  static toClientResult(result) {
    return {
      folderUrl: result.folder.getUrl(),
      files: result.files.map(file => ({ name: file.getName(), url: file.getUrl() })),
      drafts: result.drafts,
      whatsappLinks: result.whatsappLinks,
    };
  }
}

/** Statement generation client picker dialog. */
class StatementFormView {
  /**
   * @param {string[]} clientNames
   * @returns {string}
   */
  static render(clientNames) {
    return `
    <style>
      body { font-family: Arial, sans-serif; padding: 16px; }
      label { display: block; margin-bottom: 4px; font-weight: bold; font-size: 13px; }
      select { width: 100%; padding: 8px; margin-bottom: 16px; border: 1px solid #ccc; border-radius: 4px; font-size: 14px; box-sizing: border-box; }
      .actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 8px; }
      button { padding: 8px 20px; font-size: 13px; border-radius: 4px; cursor: pointer; border: 1px solid #ccc; }
      .btn-primary { background: #4a86c8; color: #fff; border: none; }
      .btn-primary:hover { background: #3a6fa8; }
      #error { color: #c00; font-size: 12px; display: none; margin-bottom: 8px; }
    </style>

    <label for="client">Client</label>
    <select id="client">
      <option value="">Select Client</option>
      <option value="${APP.ALL_CLIENTS}">All Clients</option>
      ${Html.clientOptions(clientNames)}
    </select>

    <div id="error"></div>

    <div class="actions">
      <button onclick="google.script.host.close()">Cancel</button>
      <button id="btnGenerate" class="btn-primary" onclick="submitForm()">Generate</button>
    </div>

    <script>
      function submitForm() {
        var client = document.getElementById('client').value;
        if (!client) {
          var el = document.getElementById('error');
          el.textContent = 'Please select a client.';
          el.style.display = 'block';
          return;
        }
        var btn = document.getElementById('btnGenerate');
        btn.textContent = 'Generating..';
        btn.disabled = true;
        google.script.run
          .withSuccessHandler(function() { google.script.host.close(); })
          .withFailureHandler(function(e) {
            alert(e.message);
            btn.textContent = 'Generate';
            btn.disabled = false;
          })
          .processInvoiceReport(client);
      }
    </script>
  `;
  }
}

/** Spreadsheet UI dialogs for pipeline results. */
class ResultDialogs {
  /**
   * @param {string} html
   * @param {string} title
   * @param {number} width
   * @param {number} height
   */
  static show(html, title, width, height) {
    SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(width).setHeight(height), title);
  }

  /**
   * @param {StatementFileResult} result
   */
  static statementSaved({ folder, file }) {
    const html = '<div style="font-family: Arial, sans-serif; padding: 10px;">'
        + '<p>Report saved to <a href="' + folder.getUrl() + '" target="_blank">report</a> folder.</p>'
        + Html.fileLink(file)
        + '</div>';
    ResultDialogs.show(html, "Invoice Report Generated", 500, 150);
  }

  /**
   * @param {GoogleAppsScript.Drive.Folder} folder
   * @param {GoogleAppsScript.Drive.File[]} files
   */
  static statementsSaved(folder, files) {
    const items = files.map(file => '<li style="margin: 8px 0;">' + Html.fileLink(file) + '</li>').join("");
    const html = '<div style="font-family: Arial, sans-serif; padding: 10px;">'
        + '<p>' + files.length + ' statement(s) saved to <a href="' + folder.getUrl() + '" target="_blank">' + DRIVE_FOLDERS.INVOICES + '</a> folder.</p>'
        + '<ul style="list-style: none; padding: 0;">' + items + '</ul></div>';
    ResultDialogs.show(html, "Statements Generated", 600, Math.min(150 + files.length * 30, 500));
  }

  /**
   * @param {string} url
   */
  static mobileWebAppLink(url) {
    const html = '<div style="font-family: Arial, sans-serif; padding: 10px;">'
        + '<p>Open this link on your phone and add it to your home screen:</p>'
        + '<p><a href="' + Text.escapeHtml(url) + '" target="_blank">' + Text.escapeHtml(url) + '</a></p>'
        + '</div>';
    ResultDialogs.show(html, "Mobile web app", 480, 180);
  }

  static mobileWebAppNotDeployed() {
    const ui = SpreadsheetApp.getUi();
    ui.alert(
        "Mobile web app",
        "The web app is not deployed yet.\n\n"
        + "In the Apps Script editor: Deploy → New deployment → Web app\n"
        + "Execute as: Me\n"
        + "Who has access: Only myself\n\n"
        + "Then run this menu item again to get the link.",
        ui.ButtonSet.OK
    );
  }
}

/***
 * ========================================================================================================================================
 * Entry points (menu items, web app and google.script.run targets must stay global functions)
 * ========================================================================================================================================
 */
function onOpen() {
  SpreadsheetApp.getUi()
  .createMenu(APP.TITLE)
  .addItem('Invoice - Generate', 'generateInvoicesPrompt')
  .addSeparator()
  .addItem('Statement - Generate', 'generateInvoiceReport')
  .addSeparator()
  .addItem('Worksheet - Refresh report', 'refreshWeeklyTotalsSheet')
  .addItem('Schedule - Generate', 'generateWeeklySchedule')
  .addSeparator()
  .addItem('Reconcile - Update Statements', 'updateBankStatements')
  .addSeparator()
  .addItem('Reconcile - Update Paid Invoices', 'updatePaidInvoices')
  .addSeparator()
  .addItem('Script version', 'showScriptInstallVersion')
  .addToUi();
}

function doGet() {
  const clientNames = ClientRepository.sortedNames(new AppContext().clients.findAll());
  return HtmlService.createHtmlOutput(InvoiceFormView.render({ inDialog: false, clientNames }))
  .setTitle(APP.TITLE)
  .setFaviconUrl(WebAppFavicons.shortcutIconUrl())
  .addMetaTag("viewport", "width=device-width, initial-scale=1")
  .addMetaTag("mobile-web-app-capable", "yes")
  .addMetaTag("apple-mobile-web-app-capable", "yes")
  .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function generateInvoicesPrompt() {
  const clientNames = ClientRepository.sortedNames(new AppContext().clients.findAll());
  const html = HtmlService.createHtmlOutput(InvoiceFormView.render({ inDialog: true, clientNames }))
  .setWidth(INVOICE_FORM_DIALOG.WIDTH)
  .setHeight(INVOICE_FORM_DIALOG.HEIGHT);
  SpreadsheetApp.getUi().showModalDialog(html, "Generate Invoice");
}

/**
 * @param {string} client
 * @param {string} fromDate `yyyy-MM-dd`
 * @param {string} toDate `yyyy-MM-dd`
 * @param {string} status
 * @param {string} paymentDate `yyyy-MM-dd`
 * @returns {InvoiceClientResult}
 */
function generateInvoicesFromForm(client, fromDate, toDate, status, paymentDate) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(100)) {
    DebugLog.write("form.lock.failed");
    return { error: "Invoice generation already in progress." };
  }

  try {
    DebugLog.write("form.generate.start", { client, fromDate, toDate, status, paymentDate });
    const request = new InvoiceRequest({ client, fromDate, toDate, status, paymentDate });
    const result = new AppContext().invoiceGeneration.generate(request);
    return InvoiceFormView.toClientResult(result);
  } catch (err) {
    DebugLog.write("form.error", DebugLog.describeError(err));
    if (err instanceof UserFacingError) {
      return { error: err.message };
    }
    return { error: (err.message || String(err)) + (err.stack ? "\n\n" + err.stack : "") };
  } finally {
    lock.releaseLock();
  }
}

function generateInvoiceReport() {
  MenuAction.run(context => {
    const html = HtmlService.createHtmlOutput(StatementFormView.render(ClientRepository.sortedNames(context.clients.requireAll())))
    .setWidth(320)
    .setHeight(200);
    SpreadsheetApp.getUi().showModalDialog(html, "Invoice Report");
  });
}

function processInvoiceReport(selectedClient) {
  MenuAction.run(context => {
    if (selectedClient === APP.ALL_CLIENTS) {
      const files = context.statements.generateForAll(ClientRepository.sortedNames(context.clients.requireAll()));
      if (files.length === 0) {
        throw new UserFacingError("No invoices found for any client.");
      }
      ResultDialogs.statementsSaved(context.folders.root(), files);
      return;
    }

    const statement = context.statements.generateFor(selectedClient);
    if (!statement) {
      throw new UserFacingError(`No invoices found for client "${selectedClient}".`);
    }
    ResultDialogs.statementSaved(statement);
  });
}

function refreshWeeklyTotalsSheet() {
  MenuAction.run(context => context.weeklyTotals.refresh());
}

function generateWeeklySchedule() {
  MenuAction.run(context => context.weeklySchedule.refresh());
}

function updateBankStatements() {
  MenuAction.run(context => context.bankReconciliation.matchTransactionsToPendingInvoices());
}

function updatePaidInvoices() {
  MenuAction.run(context => context.bankReconciliation.markMatchedInvoicesAsPaid());
}

function showMobileWebAppLink() {
  ScriptApp.getProjectTriggers()
  .filter(trigger => trigger.getHandlerFunction() === APP.LEGACY_MOBILE_TRIGGER_HANDLER)
  .forEach(trigger => ScriptApp.deleteTrigger(trigger));

  const url = ScriptApp.getService().getUrl();
  if (url) {
    ResultDialogs.mobileWebAppLink(url);
  } else {
    ResultDialogs.mobileWebAppNotDeployed();
  }
}

function showScriptInstallVersion() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(APP.TITLE, APP.SCRIPT_INSTALL_VERSION, ui.ButtonSet.OK);
}
