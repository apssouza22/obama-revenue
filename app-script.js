const INVOICE_DEBUG_PREFIX = "[ObamaFinance:Invoice]";

function logInvoiceDebug(step, details) {
  const payload = details === undefined ? "" : " " + JSON.stringify(details);
  Logger.log(INVOICE_DEBUG_PREFIX + " " + step + payload);
}

function getSheetByNameCaseInsensitive(ss, sheetName) {
  const targetName = String(sheetName).toLowerCase();
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().toLowerCase() === targetName) {
      return sheets[i];
    }
  }
  return null;
}

function onOpen() {

  SpreadsheetApp.getUi()
  .createMenu('Obama Finance')
  .addItem('Invoice - Generate', 'generateInvoicesPrompt')
  .addSeparator()
  .addItem('Statement - Generate', 'generateInvoiceReport')
  .addSeparator()
  .addItem('Worksheet - Refresh report', 'refreshWeeklyTotalsSheet')
  .addSeparator()
  .addItem('Reconcile - Update Statements', 'updateBankStatements')
  .addSeparator()
  .addItem('Reconcile - Update Paid Invoices', 'updatePaidInvoices')
  .addSeparator()
  .addItem('Mobile - Web app link', 'showMobileWebAppLink')
  .addSeparator()
  .addItem('Script version', 'showScriptInstallVersion')
  .addToUi();
}

function userAlert(feedback, message) {
  if (feedback) {
    feedback.alert(message);
  } else {
    SpreadsheetApp.getUi().alert(message);
  }
}

function parseSheetDate(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return value;
  }

  if (typeof value === "number" && !isNaN(value)) {
    const serialDate = new Date(Math.round((value - 25569) * 86400000));
    return isNaN(serialDate.getTime()) ? null : serialDate;
  }

  const text = String(value || "").trim();
  if (!text) {
    return null;
  }

  const dmyMatch = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (dmyMatch) {
    const parsed = new Date(Number(dmyMatch[3]), Number(dmyMatch[2]) - 1, Number(dmyMatch[1]));
    return isNaN(parsed.getTime()) ? null : parsed;
  }

  const ymdMatch = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (ymdMatch) {
    const parsed = new Date(Number(ymdMatch[1]), Number(ymdMatch[2]) - 1, Number(ymdMatch[3]));
    return isNaN(parsed.getTime()) ? null : parsed;
  }

  const parsed = new Date(text);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function getClientsSilent() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetByNameCaseInsensitive(ss, CLIENTS_SHEET_NAME);
  if (!sheet) {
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

/***
 * ========================================================================================================================================
 * Mobile web app
 * ========================================================================================================================================
 */
const MOBILE_WEB_APP_TITLE = "Obama Finance";
const LEGACY_MOBILE_TRIGGER_HANDLER = "handleMobileSheetEdit";

function doGet() {
  return HtmlService.createHtmlOutput(buildMobileWebAppHtml())
  .setTitle(MOBILE_WEB_APP_TITLE)
  .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function escapeHtml(text) {
  return String(text)
  .replace(/&/g, "&amp;")
  .replace(/</g, "&lt;")
  .replace(/>/g, "&gt;")
  .replace(/"/g, "&quot;")
  .replace(/'/g, "&#39;");
}

function buildMobileClientOptions() {
  return getClientsSilent()
  .map(c => c.clientName)
  .sort((a, b) => a.localeCompare(b, undefined, { sensitivity: "base" }))
  .map(name => '<option value="' + escapeHtml(name) + '">' + escapeHtml(name) + '</option>')
  .join("");
}

function createWebAppFeedback(result) {
  return {
    alert: (message) => {
      result.error = String(message);
    },
    showInvoiceResults: (folder, files, drafts, whatsappLinks) => {
      result.folderUrl = folder.getUrl();
      result.files = files.map(file => ({ name: file.getName(), url: file.getUrl() }));
      result.drafts = drafts || [];
      result.whatsappLinks = (whatsappLinks || []).map(link => ({ name: link.name, url: link.url }));
    },
  };
}

function generateInvoicesFromWebApp(client, fromDate, toDate, status, paymentDate) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(100)) {
    logInvoiceDebug("webApp.lock.failed");
    return { error: "Invoice generation already in progress." };
  }

  const result = {};
  try {
    logInvoiceDebug("webApp.generate.start", { client, fromDate, toDate, status, paymentDate });
    generateInvoiceAndReport(client, fromDate, toDate, status, createWebAppFeedback(result), paymentDate);
    logInvoiceDebug("webApp.generate.finish", { client, error: result.error || "" });
  } catch (err) {
    const message = err.message || String(err);
    logInvoiceDebug("webApp.error", { message, stack: err.stack || "" });
    return { error: message + (err.stack ? "\n\n" + err.stack : "") };
  } finally {
    lock.releaseLock();
  }

  if (!result.error && !result.files) {
    result.error = "No invoices were generated.";
  }
  return result;
}

function removeLegacyMobileTriggers() {
  ScriptApp.getProjectTriggers()
  .filter(trigger => trigger.getHandlerFunction() === LEGACY_MOBILE_TRIGGER_HANDLER)
  .forEach(trigger => ScriptApp.deleteTrigger(trigger));
}

function showMobileWebAppLink() {
  removeLegacyMobileTriggers();

  const ui = SpreadsheetApp.getUi();
  const url = ScriptApp.getService().getUrl();
  if (!url) {
    ui.alert(
        "Mobile web app",
        "The web app is not deployed yet.\n\n"
        + "In the Apps Script editor: Deploy → New deployment → Web app\n"
        + "Execute as: Me\n"
        + "Who has access: Only myself\n\n"
        + "Then run this menu item again to get the link.",
        ui.ButtonSet.OK
    );
    return;
  }

  const html = '<div style="font-family: Arial, sans-serif; padding: 10px;">'
      + '<p>Open this link on your phone and add it to your home screen:</p>'
      + '<p><a href="' + escapeHtml(url) + '" target="_blank">' + escapeHtml(url) + '</a></p>'
      + '</div>';
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(480).setHeight(180), "Mobile web app");
}

function buildMobileWebAppHtml() {
  return `
    <style>
      body { font-family: Arial, sans-serif; margin: 0; padding: 16px; background: #f5f5f5; color: #222; }
      h1 { font-size: 20px; margin: 0 0 16px; }
      .card { background: #fff; border-radius: 8px; padding: 16px; box-shadow: 0 1px 3px rgba(0,0,0,0.12); margin-bottom: 16px; }
      label { display: block; margin-bottom: 4px; font-weight: bold; font-size: 14px; }
      select, input[type="date"] { width: 100%; padding: 12px; margin-bottom: 16px; border: 1px solid #ccc; border-radius: 6px; font-size: 16px; box-sizing: border-box; background: #fff; }
      button { width: 100%; padding: 14px; font-size: 16px; border-radius: 6px; border: none; background: #4a86c8; color: #fff; cursor: pointer; }
      button:disabled { background: #9bb8dc; }
      #message { font-size: 14px; margin-bottom: 12px; display: none; white-space: pre-wrap; word-break: break-word; }
      #message.error { color: #c00; display: block; }
      #message.success { color: #2e7d32; display: block; }
      #results ul { list-style: none; padding: 0; margin: 8px 0; }
      #results li { margin: 10px 0; }
      #results a { text-decoration: none; color: #1a5fb4; font-size: 15px; }
      #results h2 { font-size: 15px; margin: 16px 0 4px; }
    </style>

    <h1>${escapeHtml(MOBILE_WEB_APP_TITLE)}</h1>

    <div class="card">
      <label for="client">Client</label>
      <select id="client">
        <option value="">Select Client</option>
        <option value="all">All Clients</option>
        ${buildMobileClientOptions()}
      </select>

      <label for="fromDate">From Date</label>
      <input type="date" id="fromDate" />

      <label for="toDate">To Date</label>
      <input type="date" id="toDate" />

      <label for="status">Status</label>
      <select id="status">
        <option value="Pending" selected>Pending</option>
        <option value="Paid">Paid</option>
      </select>

      <label for="paymentDate">Payment Date / Due date</label>
      <input type="date" id="paymentDate" />

      <div id="message"></div>
      <button id="btnGenerate" onclick="submitForm()">Generate Invoice</button>
    </div>

    <div id="results" class="card" style="display: none;"></div>

    <script>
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
          .generateInvoicesFromWebApp(client, from, to, status, paymentDate);
      }
    </script>
  `;
}

/***
 * ========================================================================================================================================
 * End mobile web app
 * ========================================================================================================================================
 */

function showScriptInstallVersion() {
  SpreadsheetApp.getUi().alert("Obama Finance", SCRIPT_INSTALL_VERSION, SpreadsheetApp.getUi().ButtonSet.OK);
}

function buildClientOptions() {
  return getClients()
  .slice()
  .sort((a, b) => a.clientName.localeCompare(b.clientName, undefined, { sensitivity: "base" }))
  .map(c => '<option value="' + c.clientName + '">' + c.clientName + '</option>')
  .join("");
}

function generateInvoicesPrompt() {
  const clientOptions = buildClientOptions();
  const html = HtmlService.createHtmlOutput(`
    <style>
      body { font-family: Arial, sans-serif; padding: 16px; }
      label { display: block; margin-bottom: 4px; font-weight: bold; font-size: 13px; }
      select, input[type="date"] { width: 100%; padding: 8px; margin-bottom: 16px; border: 1px solid #ccc; border-radius: 4px; font-size: 14px; box-sizing: border-box; }
      .actions { display: flex; justify-content: flex-end; gap: 8px; margin-top: 8px; }
      button { padding: 8px 20px; font-size: 13px; border-radius: 4px; cursor: pointer; border: 1px solid #ccc; }
      .btn-primary { background: #4a86c8; color: #fff; border: none; }
      .btn-primary:hover { background: #3a6fa8; }
      #error { color: #c00; font-size: 12px; display: none; margin-bottom: 8px; }
    </style>

    <label for="client">Client</label>
    <select id="client">
      <option value="">Select Client</option>
      <option value="all">All Clients</option>
      ${clientOptions}
    </select>

    <label for="fromDate">From Date</label>
    <input type="date" id="fromDate" />

    <label for="toDate">To Date</label>
    <input type="date" id="toDate" />

    <label for="status">Status</label>
    <select id="status">
      <option value="Pending" selected>Pending</option>
      <option value="Paid">Paid</option>
    </select>

    <label for="paymentDate">Payment Date / Due date</label>
    <input type="date" id="paymentDate" />

    <div id="error"></div>

    <div class="actions">
      <button onclick="google.script.host.close()">Cancel</button>
      <button id="btnGenerate" class="btn-primary" onclick="submitForm()">Generate</button>
    </div>

    <script>
      document.getElementById('paymentDate').value = new Date().toISOString().split('T')[0];

      function submitForm() {
        var client = document.getElementById('client').value;
        var from = document.getElementById('fromDate').value;
        var to = document.getElementById('toDate').value;
        var status = document.getElementById('status').value;
        var paymentDate = document.getElementById('paymentDate').value;
        var el = document.getElementById('error');
        el.style.display = 'none';
        if (!client) {
          alert('Please select a client.');
          return;
        }
        if (!from || !to) {
          el.textContent = 'Please select dates.';
          el.style.display = 'block';
          return;
        }
        if (!paymentDate) {
          el.textContent = 'Please select a payment date.';
          el.style.display = 'block';
          return;
        }
        const btn = document.getElementById('btnGenerate');
        btn.textContent = 'Generating..';
        btn.disabled = true;
        google.script.run
          .withSuccessHandler(function() { google.script.host.close(); })
          .withFailureHandler(function(e) {
            alert(e.message);
            btn.textContent = 'Generate';
            btn.disabled = false;
          })
          .generateInvoiceAndReport(client, from, to, status, null, paymentDate);
      }
    </script>
  `)
  .setWidth(320)
  .setHeight(420);

  SpreadsheetApp.getUi().showModalDialog(html, "Generate Invoice");
}

const SOURCE_SHEET_NAME = "worksheet";
const TOTAL_REPORT_SHEET_NAME = "report";
const STATUS_EXECUTED = "executed";
const STATUS_SENT = "Sent";
const STATUS_COL_INDEX = 5; // 1-based column index for Status

const SCRIPT_INSTALL_VERSION = "2026.11.14-mobile-web-app-draft-fix";

const COL = {
  CLIENT: 0,
  PAYMENT_FREQUENCY: 1,
  DESCRIPTION: 2,
  PRICE: 3,
  STATUS: 4,
  EXECUTION_DATE: 5,
};

function formatPeriod(fromDate, toDate) {
  const tz = Session.getScriptTimeZone();
  const fromStr = Utilities.formatDate(fromDate, tz, "dd/MM/yyyy");
  const toStr = Utilities.formatDate(toDate, tz, "dd/MM/yyyy");
  if (fromStr === toStr) {
    return "EXECUTION DATE: " + fromStr;
  }
  return "PERIOD:" + fromStr + " – " + toStr;
}

/**
 * Checks if there are existing invoices for the same clients and period in the reconciliation sheet.
 * @param grouped
 * @param fromDate
 * @param toDate
 * @returns {boolean}
 */
function checkExistingInvoices(grouped, fromDate, toDate, feedback) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const reconSheet = getSheetByNameCaseInsensitive(ss, RECONCILIATION_SHEET_NAME);
  if (!reconSheet) return false;

  const data = reconSheet.getDataRange().getValues();
  const periodStr = formatPeriod(fromDate, toDate);
  const clientNames = new Set(Object.keys(grouped).map(c => c.toLowerCase()));

  const duplicates = [];
  for (let i = 1; i < data.length; i++) {
    const client = String(data[i][RECONCILIATION_COL.CLIENT]).trim();
    const period = String(data[i][RECONCILIATION_COL.PERIOD]).trim();

    if (clientNames.has(client.toLowerCase()) && period === periodStr) {
      duplicates.push(client);
    }
  }

  if (duplicates.length === 0) return false;

  const uniqueClients = [...new Set(duplicates)];
  logInvoiceDebug("duplicateCheck.blocked", { period: periodStr, clients: uniqueClients });
  userAlert(
      feedback,
      "Invoices already exist for the following clients in period " + periodStr + ":\n\n" +
      uniqueClients.join("\n")
  );
  return true;
}

/**
 * Main function to generate invoices from executed worksheet rows for the selected client and date range.
 * It groups rows, updates the status to "Sent", and triggers invoice PDF generation.
 */
function generateInvoiceAndReport(selectedClient, fromDateStr, toDateStr, invoiceStatus, feedback, paymentDateStr) {
  logInvoiceDebug("pipeline.start", {
    selectedClient,
    fromDateStr,
    toDateStr,
    invoiceStatus,
    paymentDateStr,
    hasFeedback: Boolean(feedback),
  });

  const fromDate = new Date(fromDateStr + "T00:00:00");
  const toDate = new Date(toDateStr + "T23:59:59");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const source = getSheetByNameCaseInsensitive(ss, SOURCE_SHEET_NAME);
  if (!source) {
    logInvoiceDebug("pipeline.exit", { reason: "source_sheet_missing", sheet: SOURCE_SHEET_NAME });
    userAlert(feedback, `Sheet "${SOURCE_SHEET_NAME}" not found.`);
    return;
  }

  const data = source.getDataRange().getValues();
  const rows = data.slice(1);
  const filterAllClients = selectedClient === "all";

  const executedRows = rows.filter((r) => {
    const statusMatch = String(r[COL.STATUS]).trim().toLowerCase() === STATUS_EXECUTED;
    const clientMatch = filterAllClients || String(r[COL.CLIENT]).trim().toLowerCase() === selectedClient.trim().toLowerCase();

    if (!statusMatch || !clientMatch) return false;

    const execDate = parseSheetDate(r[COL.EXECUTION_DATE]);
    if (!execDate) return false;
    return execDate >= fromDate && execDate <= toDate;
  });

  logInvoiceDebug("pipeline.rows", {
    totalRows: rows.length,
    executedRows: executedRows.length,
    clients: [...new Set(executedRows.map(r => String(r[COL.CLIENT]).trim()))],
  });

  if (executedRows.length === 0) {
    const periodMsg = ` within period ${fromDate.toLocaleDateString()} – ${toDate.toLocaleDateString()}`;
    const clientMsg = filterAllClients ? "" : ` for client "${selectedClient}"`;
    logInvoiceDebug("pipeline.exit", { reason: "no_executed_rows", selectedClient, fromDateStr, toDateStr });
    userAlert(feedback, `No executed records found${clientMsg}${periodMsg}.`);
    return;
  }

  const groupedByClient = groupByClient(executedRows);
  if (checkExistingInvoices(groupedByClient, fromDate, toDate, feedback)) {
    logInvoiceDebug("pipeline.exit", { reason: "duplicate_invoices", clients: Object.keys(groupedByClient) });
    return;
  }
  const clientInvoiceData = getClientInvoiceData(groupedByClient);
  const periodStr = formatPeriod(fromDate, toDate);
  const saveResult = generateAndSaveInvoices(clientInvoiceData, periodStr, invoiceStatus, feedback, paymentDateStr);
  if (!saveResult) {
    logInvoiceDebug("pipeline.exit", { reason: "save_failed" });
    return;
  }

  const {rootFolder, generatedFiles, clientInvoiceFiles, clientInvoiceNumbers} = saveResult;
  logInvoiceDebug("pipeline.saved", {
    folderUrl: rootFolder.getUrl(),
    generatedFileCount: generatedFiles.length,
    generatedFiles: generatedFiles.map(f => ({ name: f.getName(), id: f.getId(), url: f.getUrl(), size: f.getSize() })),
    invoiceNumbers: clientInvoiceNumbers,
  });

  const sentCount = updateInvoiceStatusToSent(source, data, selectedClient, fromDate, toDate);
  logInvoiceDebug("pipeline.statusUpdated", { sentCount });

  refreshWeeklyTotalsSheet(feedback);

  const clientEmailMap = buildClientEmailMap();
  const drafts = createDraftEmailsForClients(ss, clientInvoiceFiles, clientInvoiceNumbers, periodStr, clientEmailMap);
  const whatsappLinks = buildWhatsAppLinksForClients(clientInvoiceFiles, periodStr, clientEmailMap);
  logInvoiceDebug("pipeline.complete", { draftCount: drafts.length, whatsappCount: whatsappLinks.length });
  showInvoiceResults(rootFolder, generatedFiles, drafts, whatsappLinks, feedback);
}

/**
 * Groups the executed rows by client and description, calculating total price and units for each combination.
 * @param rows
 * @returns {Object}
 */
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

function getClientInvoiceData(groupedByClient) {
  const clients = {};
  for (const [client, itemsByDesc] of Object.entries(groupedByClient)) {
    const items = [];
    let total = 0;
    for (const [description, { units, price }] of Object.entries(itemsByDesc)) {
      const lineTotal = units * price;
      total += lineTotal;
      items.push({ description, units, price, total: lineTotal });
    }
    clients[client] = { items, total };
  }
  return clients;
}

/**
 * Updates the status of the executed records to "Sent" in the source sheet after generating the invoices.
 * It matches records based on client, execution date, and current status.
 */
function updateInvoiceStatusToSent(source, data, selectedClient, fromDate, toDate) {
  const filterAllClients = selectedClient === "all";
  let sentCount = 0;

  for (let i = 1; i < data.length; i++) {
    const statusMatch = String(data[i][COL.STATUS]).trim().toLowerCase() === STATUS_EXECUTED;
    const clientMatch = filterAllClients || String(data[i][COL.CLIENT]).trim().toLowerCase() === selectedClient.trim().toLowerCase();
    const execDate = parseSheetDate(data[i][COL.EXECUTION_DATE]);
    const dateMatch = execDate && execDate >= fromDate && execDate <= toDate;

    if (statusMatch && clientMatch && dateMatch) {
      source.getRange(i + 1, STATUS_COL_INDEX).setValue(STATUS_SENT);
      sentCount += 1;
    }
  }

  return sentCount;
}

function thursdayOfWeekContaining(date) {
  const d = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  const isoDow = d.getDay() === 0 ? 7 : d.getDay();
  d.setDate(d.getDate() + 4 - isoDow);
  return d;
}

function isoWeekYearNumberAndBounds(date) {
  const th = thursdayOfWeekContaining(date);
  const isoYear = th.getFullYear();
  const weekOneThursday = thursdayOfWeekContaining(new Date(isoYear, 0, 4));
  const week = 1 + Math.floor((th - weekOneThursday) / 86400000 / 7);
  const monday = new Date(th.getFullYear(), th.getMonth(), th.getDate() - 3);
  const sunday = new Date(th.getFullYear(), th.getMonth(), th.getDate() + 3);
  return { isoYear, week, monday, sunday };
}

function writeReportInvoiceTotalsSummary(sheet) {
  const recon = RECONCILIATION_SHEET_NAME;
  const statusRange = "'" + recon + "'!F2:F";
  const totalRange = "'" + recon + "'!D2:D";

  sheet.getRange("E1").setValue("Total pending").setFontWeight("bold");
  sheet.getRange("G1").setValue("Total paid").setFontWeight("bold");
  sheet.getRange("F1").setFormula("=SUMIF(" + statusRange + ', "Pending", ' + totalRange + ")");
  sheet.getRange("H1").setFormula("=SUMIF(" + statusRange + ', "Paid", ' + totalRange + ")");
  sheet.getRange("F1").setNumberFormat("$#,##0.00");
  sheet.getRange("H1").setNumberFormat("$#,##0.00");
}

function refreshWeeklyTotalsSheet(feedback) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const source = getSheetByNameCaseInsensitive(ss, SOURCE_SHEET_NAME);
  if (!source) {
    userAlert(feedback, `Sheet "${SOURCE_SHEET_NAME}" not found.`);
    return;
  }

  const tz = Session.getScriptTimeZone();
  const data = source.getDataRange().getValues();
  const rows = data.slice(1);
  const byKey = {};

  for (const row of rows) {
    const execDate = row[COL.EXECUTION_DATE];
    if (!(execDate instanceof Date) || isNaN(execDate.getTime())) continue;

    const { isoYear, week, monday, sunday } = isoWeekYearNumberAndBounds(execDate);
    const key = isoYear + "-W" + String(week).padStart(2, "0");
    if (!byKey[key]) {
      byKey[key] = {
        sortKey: isoYear * 100 + week,
        weekLabel: isoYear + "-W" + String(week).padStart(2, "0"),
        periodLabel:
            Utilities.formatDate(monday, tz, "dd/MM/yyyy") + " – " + Utilities.formatDate(sunday, tz, "dd/MM/yyyy"),
        total: 0,
      };
    }
    byKey[key].total += Number(row[COL.PRICE]) || 0;
  }

  const entries = Object.keys(byKey)
  .map(k => byKey[k])
  .sort((a, b) => a.sortKey - b.sortKey);

  let dest = getSheetByNameCaseInsensitive(ss, TOTAL_REPORT_SHEET_NAME);
  if (!dest) {
    dest = ss.insertSheet(TOTAL_REPORT_SHEET_NAME);
  } else {
    dest.clearContents();
  }

  const headers = ["Week of the year", "Date from – Date to", "Total"];
  dest.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
  dest.setFrozenRows(1);

  if (entries.length > 0) {
    const body = entries.map(e => [e.weekLabel, e.periodLabel, e.total]);
    dest.getRange(2, 1, body.length, headers.length).setValues(body);
    dest.getRange(2, 3, body.length, 1).setNumberFormat("$#,##0.00");
  }

  writeReportInvoiceTotalsSummary(dest);
  dest.autoResizeColumns(1, headers.length);
  dest.autoResizeColumns(5, 4);
}



/***
 * ========================================================================================================================================
 * Invoice generation
 * ========================================================================================================================================
 */
const TEMPLATE_SHEET_NAME = "invoice-template";
const INVOICE_FOLDER_NAME = "Invoices";
const RECONCILIATION_SHEET_NAME = "invoice-reconciliation";

/**
 * Generates invoices from in-memory client line items, saves PDFs in Google Drive, and updates the reconciliation sheet.
 */
function generateAndSaveInvoices(invoiceData, periodStr, invoiceStatus, feedback, paymentDateStr) {
  const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const templateSheet = getSheetByNameCaseInsensitive(activeSpreadsheet, TEMPLATE_SHEET_NAME);

  if (!templateSheet) {
    userAlert(feedback, `Sheet "${TEMPLATE_SHEET_NAME}" not found.`);
    return;
  }

  const clientNames = Object.keys(invoiceData);

  if (clientNames.length === 0) {
    userAlert(feedback, "No client data to invoice.");
    return;
  }

  const rootFolder = getOrCreateInvoiceFolder(activeSpreadsheet);
  const generatedFiles = [];
  const clientInvoiceFiles = {};
  const clientInvoiceNumbers = {};
  const invoiceRecords = [];

  const dueDate = resolveInvoiceDueDate(invoiceStatus, paymentDateStr);

  logInvoiceDebug("save.start", {
    clientCount: clientNames.length,
    clients: clientNames,
    period: periodStr,
    rootFolderUrl: rootFolder.getUrl(),
  });

  for (const clientName of clientNames) {
    const clientData = invoiceData[clientName];
    const clientFolder = getOrCreateSubFolder(rootFolder, clientName);
    let invoiceSheet = null;

    logInvoiceDebug("save.client.start", {
      client: clientName,
      itemCount: clientData.items.length,
      total: clientData.total,
      clientFolderUrl: clientFolder.getUrl(),
    });

    try {
      const created = createInvoiceFromTemplate(activeSpreadsheet, templateSheet, clientName, clientData, periodStr, dueDate, invoiceStatus);
      invoiceSheet = created.sheet;
      const invoiceNumber = created.invoiceNumber;
      const invoiceDueDate = created.dueDate;
      logInvoiceDebug("save.client.templateReady", {
        client: clientName,
        invoiceNumber,
        sheetName: invoiceSheet.getName(),
        sheetId: invoiceSheet.getSheetId(),
      });
      SpreadsheetApp.flush();

      const file = exportInvoiceSheetAsPdf(activeSpreadsheet, invoiceSheet, clientFolder, clientName, invoiceNumber);
      generatedFiles.push(file);
      clientInvoiceFiles[clientName] = file;
      clientInvoiceNumbers[clientName] = invoiceNumber;

      invoiceRecords.push({
        client: clientName,
        invoiceNumber: invoiceNumber,
        total: clientData.total,
        dueDate: invoiceDueDate,
      });

      logInvoiceDebug("save.client.pdfSaved", {
        client: clientName,
        invoiceNumber,
        fileName: file.getName(),
        fileId: file.getId(),
        fileUrl: file.getUrl(),
        fileSize: file.getSize(),
      });
    } catch (err) {
      logInvoiceDebug("save.client.error", {
        client: clientName,
        message: err.message || String(err),
        stack: err.stack || "",
      });
      throw err;
    } finally {
      if (invoiceSheet) {
        const tempSheetName = invoiceSheet.getName();
        activeSpreadsheet.deleteSheet(invoiceSheet);
        SpreadsheetApp.flush();
        logInvoiceDebug("save.client.tempSheetDeleted", { client: clientName, sheetName: tempSheetName });
      }
    }
  }

  updateInvoiceHistorySheet(activeSpreadsheet, invoiceRecords, periodStr, invoiceStatus);
  logInvoiceDebug("save.reconciliationUpdated", {
    recordCount: invoiceRecords.length,
    records: invoiceRecords.map(r => ({ client: r.client, invoiceNumber: r.invoiceNumber, total: r.total })),
  });
  return { rootFolder, generatedFiles, clientInvoiceFiles, clientInvoiceNumbers };
}

function resolveInvoiceDueDate(invoiceStatus, paymentDateStr) {
  if (paymentDateStr) {
    const parsed = parseSheetDate(paymentDateStr) || new Date(paymentDateStr + "T00:00:00");
    if (!isNaN(parsed.getTime())) {
      return parsed;
    }
  }

  return new Date();
}

function formatInvoiceDueDateLabel(invoiceStatus, dueDate) {
  const tz = Session.getScriptTimeZone();
  const formattedDate = Utilities.formatDate(dueDate, tz, "dd/MM/yyyy");
  const isPaid = String(invoiceStatus).trim().toLowerCase() === STATUS_PAID.toLowerCase();
  return isPaid ? "PAID ON: " + formattedDate : "DUE DATE: " + formattedDate;
}

/**
 * Creates a new invoice sheet by copying the template, replacing placeholders with client data, and populating line items.
 * It generates a unique invoice number based on the current date and a random suffix.
 */
function deleteSheetsByNameCaseInsensitive(ss, sheetName) {
  const targetName = sheetName.toLowerCase();
  ss.getSheets()
  .filter(sheet => sheet.getName().toLowerCase() === targetName)
  .forEach(sheet => ss.deleteSheet(sheet));
}

function createInvoiceFromTemplate(ss, templateSheet, clientName, clientData, period, dueDate, invoiceStatus) {
  const sheetName = sanitizeSheetName(`Invoice-${clientName}`);
  deleteSheetsByNameCaseInsensitive(ss, sheetName);
  SpreadsheetApp.flush();

  const invoiceSheet = templateSheet.copyTo(ss);
  invoiceSheet.setName(`__invoice_${Utilities.getUuid().slice(0, 8)}`);
  SpreadsheetApp.flush();
  deleteSheetsByNameCaseInsensitive(ss, sheetName);
  SpreadsheetApp.flush();
  invoiceSheet.setName(sheetName);

  const now = new Date();
  const tz = Session.getScriptTimeZone();
  const invoiceNumber = Utilities.formatDate(now, tz, "yyyyMMdd") + String(Math.floor(Math.random() * 100) + 1);

  invoiceSheet.createTextFinder("{{CLIENT_NAME}}").replaceAllWith(clientName);
  invoiceSheet.createTextFinder("{{DUE_DATE}}").replaceAllWith(formatInvoiceDueDateLabel(invoiceStatus, dueDate));
  invoiceSheet.createTextFinder("{{INVOICE_NUMBER}}").replaceAllWith(invoiceNumber);
  invoiceSheet.createTextFinder("{{PERIOD}}").replaceAllWith(period || "");

  populateInvoiceLineItems(invoiceSheet, clientData);

  return { sheet: invoiceSheet, invoiceNumber, dueDate };
}

/**
 * Finds the header row, total due row, and column mappings in the invoice sheet to determine where to populate line items and total due amount.
 * It looks for specific keywords in the cells to identify the structure of the invoice template.
 */
function findTableBoundaries(sheet) {
  const data = sheet.getDataRange().getValues();
  let headerRow = -1;
  let totalDueRow = -1;
  const colMap = {};

  for (let i = 0; i < data.length; i++) {
    const cellTexts = data[i].map(c => String(c).trim().toUpperCase());

    if (headerRow === -1 && (cellTexts.includes("ITEM"))) {
      headerRow = i + 1;
      for (let c = 0; c < cellTexts.length; c++) {
        if (cellTexts[c] === "ITEM") colMap.item = c + 1;
        if (cellTexts[c] === "JOB DESCRIPTION") colMap.description = c + 1;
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

/** Populates the invoice sheet with line items for the client. It adjusts the number of rows as needed and fills in the item details based on the column mappings.
 * It also updates the total due amount at the bottom of the invoice.
 */
function populateInvoiceLineItems(sheet, clientData) {
  const { headerRow, totalDueRow, colMap } = findTableBoundaries(sheet);
  if (headerRow === -1 || totalDueRow === -1) {
    logInvoiceDebug("template.lineItemsSkipped", {
      sheetName: sheet.getName(),
      headerRow,
      totalDueRow,
      itemCount: clientData.items.length,
    });
    return;
  }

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

  updateInvoiceTotalDue(sheet, colMap, clientData.total);
}

function updateInvoiceTotalDue(sheet, colMap, totalValue) {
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

function updateInvoiceHistorySheet(activeSpreadsheet, invoiceRecords, period, invoiceStatus) {
  let reconSheet = getSheetByNameCaseInsensitive(activeSpreadsheet, RECONCILIATION_SHEET_NAME);
  const tz = Session.getScriptTimeZone();

  if (!reconSheet) {
    reconSheet = activeSpreadsheet.insertSheet(RECONCILIATION_SHEET_NAME);
    const headers = ["Client", "Invoice Number", "Period", "Total", "Due Date", "Status", "Paid Date"];
    reconSheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
    reconSheet.setFrozenRows(1);
  }

  const isPaid = String(invoiceStatus).trim().toLowerCase() === STATUS_PAID.toLowerCase();

  const newRows = invoiceRecords.map(record => [
    record.client,
    record.invoiceNumber,
    period,
    record.total,
    Utilities.formatDate(record.dueDate, tz, "dd/MM/yyyy"),
    invoiceStatus,
    isPaid ? Utilities.formatDate(record.dueDate, tz, "dd/MM/yyyy") : "",
  ]);

  const lastRow = Math.max(reconSheet.getLastRow(), 1);
  reconSheet.getRange(lastRow + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
}

function exportInvoiceSheetAsPdf(activeSpreadsheet, sheet, folder, clientName, fileSuffix, filePrefix, replaceExisting) {
  const url = "https://docs.google.com/spreadsheets/d/" + activeSpreadsheet.getId() + "/export?" +
      "format=pdf&gid=" + sheet.getSheetId() +
      "&size=A4&portrait=true&fitw=true&gridlines=false" +
      "&printtitle=false&sheetnames=false&pagenum=UNDEFINED&fzr=false";

  logInvoiceDebug("pdf.export.start", {
    client: clientName,
    sheetName: sheet.getName(),
    sheetId: sheet.getSheetId(),
    folderName: folder.getName(),
    folderUrl: folder.getUrl(),
    fileSuffix,
  });

  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true,
  });

  const statusCode = response.getResponseCode();
  const blob = response.getBlob();
  const blobBytes = blob.getBytes().length;
  const contentType = blob.getContentType();

  logInvoiceDebug("pdf.export.response", {
    client: clientName,
    statusCode,
    contentType,
    blobBytes,
  });

  if (statusCode !== 200) {
    const preview = blob.getDataAsString().slice(0, 200);
    logInvoiceDebug("pdf.export.failed", { client: clientName, statusCode, preview });
    throw new Error("PDF export failed for " + clientName + " (HTTP " + statusCode + ").");
  }

  if (blobBytes < 500) {
    logInvoiceDebug("pdf.export.tooSmall", { client: clientName, blobBytes });
    throw new Error("PDF export for " + clientName + " returned an empty file (" + blobBytes + " bytes).");
  }

  const prefix = filePrefix || "Invoice";
  const sanitizedClient = sanitizeSheetName(clientName);
  const fileName = replaceExisting
      ? prefix + "_" + sanitizedClient + ".pdf"
      : prefix + "_" + sanitizedClient + "_" + fileSuffix + ".pdf";
  blob.setName(fileName);

  if (replaceExisting) {
    const existing = folder.getFilesByName(fileName);
    while (existing.hasNext()) {
      existing.next().setTrashed(true);
    }
  }

  const file = folder.createFile(blob);
  logInvoiceDebug("pdf.export.saved", {
    client: clientName,
    fileName: file.getName(),
    fileId: file.getId(),
    fileUrl: file.getUrl(),
    fileSize: file.getSize(),
  });
  return file;
}

function getOrCreateInvoiceFolder(ss) {
  const parents = DriveApp.getFileById(ss.getId()).getParents();
  const parentFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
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

function showInvoiceResults(folder, files, drafts, whatsappLinks, feedback) {
  if (feedback) {
    feedback.showInvoiceResults(folder, files, drafts, whatsappLinks);
    return;
  }

  let html = '<div style="font-family: Arial, sans-serif; padding: 10px;">';
  html += '<p>Invoices saved to <a href="' + folder.getUrl() + '" target="_blank">' + INVOICE_FOLDER_NAME + '</a> folder.</p>';
  html += '<ul style="list-style: none; padding: 0;">';

  for (const file of files) {
    html += '<li style="margin: 8px 0;">';
    html += '<a href="' + file.getUrl() + '" target="_blank" style="text-decoration: none;">';
    html += '📄 ' + file.getName() + '</a></li>';
  }

  html += '</ul>';

  if (drafts && drafts.length > 0) {
    html += '<hr style="border: none; border-top: 1px solid #ddd; margin: 12px 0;">';
    html += '<p style="color: #2e7d32;">✉️ Draft emails created for ' + drafts.length + ' client(s): <strong>' + drafts.join(', ') + '</strong></p>';
    html += '<p style="font-size: 12px; color: #666;">Check your Gmail Drafts folder to review and send.</p>';
  }

  if (whatsappLinks && whatsappLinks.length > 0) {
    html += '<hr style="border: none; border-top: 1px solid #ddd; margin: 12px 0;">';
    html += '<p style="font-weight: bold; margin-bottom: 8px;">WhatsApp contacts</p>';
    html += '<ul style="list-style: none; padding: 0;">';
    for (const link of whatsappLinks) {
      html += '<li style="margin: 8px 0;">';
      html += '<a href="' + link.url + '" target="_blank" style="text-decoration: none;">';
      html += '💬 ' + link.name + '</a></li>';
    }
    html += '</ul>';
  }

  html += '</div>';

  const dialogHeight = whatsappLinks && whatsappLinks.length > 0 ? 450 : 350;
  SpreadsheetApp.getUi().showModalDialog(
      HtmlService.createHtmlOutput(html).setWidth(600).setHeight(dialogHeight),
      "Invoices Generated"
  );
}

function sanitizeSheetName(name) {
  return name.replace(/[\\\/\?\*\[\]]/g, "_").substring(0, 100);
}


/***
 * =======================================================================================
 * Reconciliation
 * =======================================================================================
 */

const CLIENTS_SHEET_NAME = "Clients";

const CLIENTS_COL = {
  CLIENT_NAME: 0,
  PAYMENT_IDENTIFICATION: 1,
  CONTACT_EMAIL: 2,
};

const BANK_STATEMENT_SHEET_NAME = "bank-statement";

const BANK_STATEMENT_COL = {
  DATE: 0,
  DESCRIPTION: 1,
  AMOUNT: 2,
  INVOICE_NUMBER: 3,
  CLIENT: 4,
};


const STATUS_PENDING = "pending";
const STATUS_PAID = "Paid";

const RECONCILIATION_COL = {
  CLIENT: 0,
  INVOICE_NUMBER: 1,
  PERIOD: 2,
  TOTAL: 3,
  DUE_DATE: 4,
  STATUS: 5,
  DATE: 6,
};

const COLOR_FULL_MATCH = "#b6d7a8";
const COLOR_PARTIAL_MATCH = "#ffe599";

function getClients() {
  const clients = getClientsSilent();
  if (clients.length === 0 && !getSheetByNameCaseInsensitive(SpreadsheetApp.getActiveSpreadsheet(), CLIENTS_SHEET_NAME)) {
    SpreadsheetApp.getUi().alert(`Sheet "${CLIENTS_SHEET_NAME}" not found.`);
  }
  return clients;
}

function getPendingInvoices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetByNameCaseInsensitive(ss, RECONCILIATION_SHEET_NAME);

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

/**
 * Updates the bank statement sheet by matching transactions with pending invoices based on payment identification and amount.
 */
function updateStatementWithInvoice(bankData, invoicesWithPaymentId, bankSheet) {
  const totalCols = Object.keys(BANK_STATEMENT_COL).length;
  const matchedInvoices = new Set();

  for (let i = 1; i < bankData.length; i++) {
    const description = String(bankData[i][BANK_STATEMENT_COL.DESCRIPTION]).trim();
    const amount = Number(bankData[i][BANK_STATEMENT_COL.AMOUNT]) || 0;

    if (!description) continue;

    const fullMatch = invoicesWithPaymentId.find(inv =>
        !matchedInvoices.has(inv.invoiceNumber) &&
        inv.paymentIdentification &&
        description.toLowerCase().includes(inv.paymentIdentification.toLowerCase()) &&
        amount === inv.total
    );

    if (fullMatch) {
      matchedInvoices.add(fullMatch.invoiceNumber);
      bankSheet.getRange(i + 1, BANK_STATEMENT_COL.INVOICE_NUMBER + 1).setValue(fullMatch.invoiceNumber);
      bankSheet.getRange(i + 1, BANK_STATEMENT_COL.CLIENT + 1).setValue(fullMatch.client);
      bankSheet.getRange(i + 1, 1, 1, totalCols).setBackground(COLOR_FULL_MATCH);
      continue;
    }


    const descriptionMatch = invoicesWithPaymentId.find(inv =>
        inv.paymentIdentification &&
        description.toLowerCase().includes(inv.paymentIdentification.toLowerCase())
    );

    if (descriptionMatch) {
      bankSheet.getRange(i + 1, BANK_STATEMENT_COL.CLIENT + 1).setValue(descriptionMatch.client);
      bankSheet.getRange(i + 1, 1, 1, totalCols).setBackground(COLOR_PARTIAL_MATCH);
    }
  }
}

/**
 * Main function to update bank statements by matching transactions with pending invoices and marking them accordingly in the bank statement sheet.
 * It retrieves clients and pending invoices, enriches the bank statement sheet with payment identification, and applies color coding for matches.
 */
function updateBankStatements() {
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
  const bankSheet = getSheetByNameCaseInsensitive(ss, BANK_STATEMENT_SHEET_NAME);

  if (!bankSheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${BANK_STATEMENT_SHEET_NAME}" not found.`);
    return;
  }

  const bankData = bankSheet.getDataRange().getValues();

  updateStatementWithInvoice(bankData, invoicesWithPaymentId, bankSheet);
}



function updatePaidInvoices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bankSheet = getSheetByNameCaseInsensitive(ss, BANK_STATEMENT_SHEET_NAME);

  if (!bankSheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${BANK_STATEMENT_SHEET_NAME}" not found.`);
    return;
  }

  const bankData = bankSheet.getDataRange().getValues();
  const paidInvoiceNumbers = new Set();
  const invoicesPayment = new Map()

  for (let i = 1; i < bankData.length; i++) {
    const invoiceNumber = String(bankData[i][BANK_STATEMENT_COL.INVOICE_NUMBER]).trim();
    const payDate = String(bankData[i][BANK_STATEMENT_COL.DATE]).trim();
    if (invoiceNumber) {
      paidInvoiceNumbers.add(invoiceNumber);
      invoicesPayment.set(invoiceNumber, payDate)
    }
  }

  if (paidInvoiceNumbers.size === 0) return;

  const reconSheet = getSheetByNameCaseInsensitive(ss, RECONCILIATION_SHEET_NAME);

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
      reconSheet.getRange(i + 1, RECONCILIATION_COL.DATE + 1).setValue(invoicesPayment.get(invoiceNumber));
    }
  }
}


/***
 * =======================================================================================
 * Invoice Report
 * =======================================================================================
 */

function generateInvoiceReport() {
  const clientOptions = buildClientOptions();
  const html = HtmlService.createHtmlOutput(`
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
      <option value="all">All Clients</option>
      ${clientOptions}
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
  `)
  .setWidth(320)
  .setHeight(200);

  SpreadsheetApp.getUi().showModalDialog(html, "Invoice Report");
}


const REPORT_SHEET_NAME = "invoice-report-temp";

function generateAndSaveInvoiceReport(activeSpreadsheet, selectedClient, invoices) {
  const reportSheet = buildReportSheet(activeSpreadsheet, selectedClient, invoices);
  SpreadsheetApp.flush();

  const rootFolder = getOrCreateInvoiceFolder(activeSpreadsheet);
  const clientFolder = getOrCreateSubFolder(rootFolder, selectedClient);
  const reportFolder = getOrCreateSubFolder(clientFolder, "report");
  const file = exportInvoiceSheetAsPdf(activeSpreadsheet, reportSheet, reportFolder, selectedClient, null, "Statement", true);

  activeSpreadsheet.deleteSheet(reportSheet);
  return {reportFolder, file};
}

function processInvoiceReport(selectedClient) {
  const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  if (selectedClient === "all") {
    const clients = getClients()
    .map(c => c.clientName)
    .sort((a, b) => a.localeCompare(b, undefined, { sensitivity: "base" }));
    const generatedFiles = [];
    const rootFolder = getOrCreateInvoiceFolder(activeSpreadsheet);

    for (const clientName of clients) {
      const invoices = getClientInvoices(activeSpreadsheet, clientName);
      if (invoices.length === 0) continue;
      const { file } = generateAndSaveInvoiceReport(activeSpreadsheet, clientName, invoices);
      generatedFiles.push(file);
    }

    if (generatedFiles.length === 0) {
      ui.alert("No invoices found for any client.");
      return;
    }
    showAllReportResults(rootFolder, generatedFiles);
    return;
  }

  const invoices = getClientInvoices(activeSpreadsheet, selectedClient);
  if (invoices.length === 0) {
    ui.alert(`No invoices found for client "${selectedClient}".`);
    return;
  }
  const {reportFolder, file} = generateAndSaveInvoiceReport(activeSpreadsheet, selectedClient, invoices);
  showReportDownloadLink(reportFolder, file);
}

function getClientInvoices(activeSpreadsheet, clientName) {
  const reconSheet = getSheetByNameCaseInsensitive(activeSpreadsheet, RECONCILIATION_SHEET_NAME);

  if (!reconSheet) {
    SpreadsheetApp.getUi().alert(`Sheet "${RECONCILIATION_SHEET_NAME}" not found.`);
    return [];
  }

  const data = reconSheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();
  const invoices = [];

  for (let i = 1; i < data.length; i++) {
    const client = String(data[i][RECONCILIATION_COL.CLIENT]).trim();
    if (client.toLowerCase() !== clientName.toLowerCase()) continue;

    const status = String(data[i][RECONCILIATION_COL.STATUS]).trim();
    const rawDueDate = data[i][RECONCILIATION_COL.DUE_DATE];
    const rawPaidDate = data[i][RECONCILIATION_COL.DATE];

    invoices.push({
      invoiceNumber: String(data[i][RECONCILIATION_COL.INVOICE_NUMBER]).trim(),
      amount: Number(data[i][RECONCILIATION_COL.TOTAL]) || 0,
      dueDate: rawDueDate instanceof Date
          ? Utilities.formatDate(rawDueDate, tz, "dd/MM/yyyy")
          : String(rawDueDate || "").trim(),
      status: status,
      paidDate: rawPaidDate instanceof Date
          ? Utilities.formatDate(rawPaidDate, tz, "dd/MM/yyyy")
          : String(rawPaidDate || "").trim(),
    });
  }

  return invoices;
}

function buildReportSheet(activeSpreadsheet, clientName, invoices) {
  let sheet = getSheetByNameCaseInsensitive(activeSpreadsheet, REPORT_SHEET_NAME);
  if (sheet) activeSpreadsheet.deleteSheet(sheet);
  sheet = activeSpreadsheet.insertSheet(REPORT_SHEET_NAME);

  const tz = Session.getScriptTimeZone();
  const reportDate = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy");

  const totalCols = 5;

  sheet.getRange("A1").setValue(clientName);
  sheet.getRange("A1").setFontWeight("bold").setFontSize(14);
  sheet.getRange(1, 1, 1, totalCols).merge().setHorizontalAlignment("center");

  sheet.getRange("A2").setValue("Report Date: " + reportDate);
  sheet.getRange("A2").setFontColor("#666666");
  sheet.getRange(2, 1, 1, totalCols).merge().setHorizontalAlignment("center");

  const headerRow = 4;
  const headers = ["Invoice", "Amount", "Due Date", "Status", "Paid Date"];
  const headerRange = sheet.getRange(headerRow, 1, 1, totalCols);
  headerRange.setValues([headers]);
  headerRange.setFontWeight("bold");
  headerRange.setBackground("#4a86c8");
  headerRange.setFontColor("#ffffff");
  headerRange.setHorizontalAlignment("center");

  let outstandingTotal = 0;
  const tableRows = invoices.map(inv => {
    if (inv.status.toLowerCase() !== STATUS_PAID.toLowerCase()) {
      outstandingTotal += inv.amount;
    }
    return [inv.invoiceNumber, inv.amount, inv.dueDate, inv.status, inv.paidDate];
  });

  const dataStartRow = headerRow + 1;
  if (tableRows.length > 0) {
    const dataRange = sheet.getRange(dataStartRow, 1, tableRows.length, totalCols);
    dataRange.setValues(tableRows);
    dataRange.setHorizontalAlignment("center");
    sheet.getRange(dataStartRow, 2, tableRows.length, 1).setNumberFormat("€#,##0.00");
  }

  const footerRow = dataStartRow + tableRows.length + 1;
  sheet.getRange(footerRow, 1).setValue("Outstanding Amount:");
  sheet.getRange(footerRow, 2).setValue(outstandingTotal);
  sheet.getRange(footerRow, 1, 1, 2).setFontWeight("bold");
  sheet.getRange(footerRow, 2).setNumberFormat("€#,##0.00");
  sheet.getRange(footerRow, 1, 1, totalCols).setBackground("#f3f3f3").setHorizontalAlignment("center");

  sheet.getDataRange().setFontSize(12);
  sheet.getRange("A1").setFontSize(14);
  sheet.getRange(footerRow, 1, 1, 2).setFontSize(12);

  sheet.autoResizeColumns(1, totalCols);
  var padding = 40;
  for (var col = 1; col <= totalCols; col++) {
    sheet.setColumnWidth(col, sheet.getColumnWidth(col) + padding);
  }

  return sheet;
}

/***
 * =======================================================================================
 * Emailing invoices
 * =======================================================================================
 */
function buildClientEmailMap() {
  const clients = getClientsSilent();
  const emailMap = {};
  for (const client of clients) {
    if (client.contactEmail) {
      emailMap[client.clientName.toLowerCase()] = {
        email: client.contactEmail,
        name: client.clientName,
      };
    }
  }
  return emailMap;
}

function createDraftEmail(clientName, recipientEmails, invoiceNumber, period, attachments) {
  const emails = Array.isArray(recipientEmails)
      ? recipientEmails
      : extractInvoiceRecipientEmails(recipientEmails);
  if (emails.length === 0) {
    return null;
  }

  const subject = "INVOICE - " + invoiceNumber + " - "  + clientName + " - " + period;
  const body = "Dear " + clientName + ",\n\n"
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

  const options = {
    attachments: attachments.map(function(f) { return f.getAs(MimeType.PDF); }),
  };
  if (emails.length > 1) {
    options.cc = emails.slice(1).join(",");
  }

  return GmailApp.createDraft(emails[0], subject, body, options);
}

function extractEmailFromSegment(segment) {
  const s = String(segment || "");
  const re = /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/gi;
  const matches = [];
  let m;
  while ((m = re.exec(s)) !== null) {
    matches.push(m[0]);
  }
  for (const addr of matches) {
    const domain = addr.split("@")[1] || "";
    if (/\.ie$/i.test(domain)) {
      return addr;
    }
  }
  return matches[0] || "";
}

function extractAllEmails(raw) {
  const s = String(raw || "");
  const re = /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/gi;
  const seen = {};
  const emails = [];
  let m;
  while ((m = re.exec(s)) !== null) {
    const key = m[0].toLowerCase();
    if (seen[key]) {
      continue;
    }
    seen[key] = true;
    emails.push(m[0]);
  }
  return emails;
}

function splitContactEmailSegments(raw) {
  return String(raw || "")
      .replace(/\uFF1B/g, ";")
      .split(";")
      .map(function(segment) { return segment.trim(); })
      .filter(function(segment) { return segment !== ""; });
}

function extractInvoiceRecipientEmails(raw) {
  const normalized = String(raw || "").replace(/\uFF1B/g, ";");
  const segments = splitContactEmailSegments(normalized);
  if (segments.length <= 1) {
    return extractAllEmails(normalized);
  }

  const seen = {};
  const emails = [];

  for (const segment of segments) {
    const email = extractEmailFromSegment(segment);
    if (!email) {
      continue;
    }
    const key = email.toLowerCase();
    if (seen[key]) {
      continue;
    }
    seen[key] = true;
    emails.push(email);
  }

  if (emails.length === 0) {
    return extractAllEmails(normalized);
  }

  const allEmails = extractAllEmails(normalized);
  if (allEmails.length > emails.length) {
    return allEmails;
  }

  return emails;
}

function normalizeIrishPhoneDigits(digits) {
  if (!digits) {
    return "";
  }
  if (digits.startsWith("00")) {
    digits = digits.slice(2);
  }
  if (digits.startsWith("353")) {
    return digits;
  }
  if (digits.startsWith("0") && digits.length >= 10 && digits.length <= 11) {
    return "353" + digits.slice(1);
  }
  if (digits.length === 9 && digits.charAt(0) === "8") {
    return "353" + digits;
  }
  return digits;
}

function extractPhoneFromContact(raw) {
  const s = String(raw || "").replace(/\([A-Za-z][^)]*\)/g, " ");
  const re = /\+?\d[\d\s().-]{7,}\d/g;
  const matches = s.match(re) || [];
  let best = "";

  for (const match of matches) {
    const digits = normalizeIrishPhoneDigits(match.replace(/\D/g, ""));
    if (digits.length < 10) {
      continue;
    }
    if (digits.length > best.length) {
      best = digits;
    }
  }

  return best.length >= 10 ? best : "";
}

function createWhatsupContactLink(phone, message) {
  const digits = String(phone || "").replace(/\D/g, "");
  if (digits.length < 10) {
    return "";
  }
  const base = "https://wa.me/" + digits;
  if (!message) {
    return base;
  }
  return base + "?text=" + encodeURIComponent(message);
}

function buildInvoiceWhatsAppMessage(clientName, period) {
  return "Dear " + clientName + ",\n\n"
      + "Please find your invoice and report for the " + period + ".\n\n"
      + "If you have any questions, please don't hesitate to reach out.\n\n"
      + "Best regards,\n"
      + "Ernando Reis";
}

function buildWhatsAppLinksForClients(clientInvoiceFiles, period, clientEmailMap) {
  const links = [];

  for (const clientName of Object.keys(clientInvoiceFiles)) {
    const clientInfo = clientEmailMap[clientName.toLowerCase()];
    if (!clientInfo || !clientInfo.email) {
      continue;
    }

    const phone = extractPhoneFromContact(clientInfo.email);
    if (!phone) {
      continue;
    }

    const message = buildInvoiceWhatsAppMessage(clientInfo.name, period);
    const url = createWhatsupContactLink(phone, message);
    if (!url) {
      continue;
    }

    links.push({ name: clientInfo.name, url: url });
  }

  return links;
}

function createDraftEmailsForClients(ss, clientInvoiceFiles, clientInvoiceNumbers, period, clientEmailMap) {
  const drafts = [];

  for (const clientName of Object.keys(clientInvoiceFiles)) {
    const clientInfo = clientEmailMap[clientName.toLowerCase()];
    if (!clientInfo || !clientInfo.email) continue;

    const invoiceFile = clientInvoiceFiles[clientName];
    const invoiceNumber = clientInvoiceNumbers[clientName];
    const invoices = getClientInvoices(ss, clientName);
    const { file: reportFile } = generateAndSaveInvoiceReport(ss, clientName, invoices);
    const toEmails = extractInvoiceRecipientEmails(clientInfo.email);
    if (toEmails.length === 0) continue;
    createDraftEmail(clientInfo.name, toEmails, invoiceNumber, period, [invoiceFile, reportFile]);
    drafts.push(clientInfo.name);
  }

  return drafts;
}

function showReportDownloadLink(folder, file) {
  const html = '<div style="font-family: Arial, sans-serif; padding: 10px;">'
      + '<p>Report saved to <a href="' + folder.getUrl() + '" target="_blank">report</a> folder.</p>'
      + '<a href="' + file.getUrl() + '" target="_blank" style="text-decoration: none;">'
      + '📄 ' + file.getName() + '</a>'
      + '</div>';

  SpreadsheetApp.getUi().showModalDialog(
      HtmlService.createHtmlOutput(html).setWidth(500).setHeight(150),
      "Invoice Report Generated"
  );
}

function showAllReportResults(folder, files) {
  let html = '<div style="font-family: Arial, sans-serif; padding: 10px;">';
  html += '<p>' + files.length + ' statement(s) saved to <a href="' + folder.getUrl() + '" target="_blank">' + INVOICE_FOLDER_NAME + '</a> folder.</p>';
  html += '<ul style="list-style: none; padding: 0;">';

  for (const file of files) {
    html += '<li style="margin: 8px 0;">';
    html += '<a href="' + file.getUrl() + '" target="_blank" style="text-decoration: none;">';
    html += '📄 ' + file.getName() + '</a></li>';
  }

  html += '</ul></div>';

  const dialogHeight = Math.min(150 + files.length * 30, 500);
  SpreadsheetApp.getUi().showModalDialog(
      HtmlService.createHtmlOutput(html).setWidth(600).setHeight(dialogHeight),
      "Statements Generated"
  );
}

