// ============================================================
// SUPABASE → GOOGLE SHEETS AUTO-SYNC SCRIPT v28
// FIXED: uses record_type for sign detection
// ============================================================

var SUPABASE_URL  = "https://gqbtvvnemeavptfwmtlg.supabase.co";
var SUPABASE_KEY  = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImdxYnR2dm5lbWVhdnB0ZndtdGxnIiwicm9sZSI6ImFub24iLCJpYXQiOjE3NjY0NTAwMTAsImV4cCI6MjA4MjAyNjAxMH0.npW5xRi-5JmIy2gjEbE1Hqe47xpNE2i4O3S-f_zAgIc";

var TABLE_MAP = {
  "consolidated_financials" : "NEW Consolidated QBO Transactions",
  "bill_payments"           : "bill_payments",
  "bills"                   : "bills",
  "accounts"                : "accounts",
  "invoices"                : "Invoices"
};

var EXCLUDE_COLUMNS = [
  "sync_token", "currency_ref", "exchange_rate", "department_ref",
  "ap_account_ref", "domain", "sparse", "doc_number", "private_note",
  "line_items", "customer_ref", "vendor_ref", "credit_card_payment",
  "check_payment", "SyncToken", "AccountRef", "DepositToAccountRef",
  "PaymentMethodRef", "Line"
];

var PAGE_SIZE = 1000;

var TXNTYPE_TO_TABLE = {
  "bill"          : "bills",
  "invoice"       : "invoices",
  "payment"       : "payments",
  "salesreceipt"  : "sales_receipts",
  "refundreceipt" : "refund_receipts",
  "deposit"       : "deposits",
  "purchase"      : "purchases",
  "journalentry"  : "journal_entries",
  "creditmemo"    : "credit_memos",
  "estimate"      : "estimates",
  "billpayment"   : "bill_payments"
};

var NEGATIVE_TYPES = ["billpayment", "purchase", "refundreceipt"];
var POSITIVE_TYPES = ["deposit", "payment", "salesreceipt", "payments"];

// ============================================================
// SETUP
// ============================================================
function setupAutoSync() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger("syncAllTables").timeBased().everyMinutes(5).create();
  syncAllTables();
  Logger.log("✅ Auto-sync set up!");
  SpreadsheetApp.getActiveSpreadsheet().toast(
    "Auto-sync enabled! Updates every 5 minutes.", "✅ Setup Complete", 10
  );
}

// ============================================================
// MAIN SYNC
// ============================================================
function syncAllTables() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var results = [];
  var tables = Object.keys(TABLE_MAP);
  for (var i = 0; i < tables.length; i++) {
    var table = tables[i];
    var sheetName = TABLE_MAP[table];
    try {
      Logger.log("Syncing: " + table + " → " + sheetName);
      var rowCount = syncTable(ss, table, sheetName);
      results.push("OK " + table + ": " + rowCount + " rows");
    } catch(e) {
      results.push("ERROR " + table + ": " + e.message);
      Logger.log("ERROR: " + e.message);
    }
  }
  Logger.log("=== DONE === " + new Date().toLocaleString());
  results.forEach(function(r) { Logger.log(r); });
}

// ============================================================
// APPLY SIGN — checks ALL possible type fields
// ============================================================
function applySign(num, row) {
  if (isNaN(num)) return num;

  var txnType = String(
    row["record_type"]  ||
    row["txn_type"]     ||
    row["second_type"]  ||
    row["PayType"]      ||
    row["pay_type"]     ||
    ""
  ).toLowerCase().trim().replace(/\s/g, "");

  if (NEGATIVE_TYPES.indexOf(txnType) !== -1) return -Math.abs(num);
  if (POSITIVE_TYPES.indexOf(txnType) !== -1) return  Math.abs(num);
  return num;
}

// ============================================================
// BUILD MASTER LINE MAP
// ============================================================
function buildMasterLineMap() {
  var map = {};
  var sources = [
    "bills", "invoices", "payments", "deposits", "purchases",
    "sales_receipts", "refund_receipts", "journal_entries",
    "credit_memos", "estimates", "bill_payments"
  ];

  for (var s = 0; s < sources.length; s++) {
    var tableName = sources[s];
    try {
      var url = SUPABASE_URL + "/rest/v1/" + tableName +
                "?select=Id,Line&limit=5000";
      var resp = UrlFetchApp.fetch(url, {
        method: "GET",
        headers: {
          "apikey"        : SUPABASE_KEY,
          "Authorization" : "Bearer " + SUPABASE_KEY,
          "Content-Type"  : "application/json"
        },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) continue;
      var rows = JSON.parse(resp.getContentText());
      for (var r = 0; r < rows.length; r++) {
        var id = String(rows[r]["Id"] || rows[r]["id"] || "").trim();
        if (!id) continue;
        map[tableName + ":" + id] = {
          accountref  : extractAccountRefFromLine(rows[r]["Line"]),
          description : extractDescriptionFromLine(rows[r]["Line"])
        };
      }
    } catch(e) {
      Logger.log("WARN master " + tableName + ": " + e.message);
    }
  }
  Logger.log("Master map: " + Object.keys(map).length);
  return map;
}

// ============================================================
// GET LINKED TXNS
// ============================================================
function getLinkedTxns(lineVal) {
  if (!lineVal) return [];
  var arr = lineVal;
  if (typeof lineVal === "string") {
    try { arr = JSON.parse(lineVal); } catch(e) { return []; }
  }
  if (!Array.isArray(arr)) arr = [arr];
  var linked = [];
  for (var i = 0; i < arr.length; i++) {
    var line = arr[i];
    if (!line || typeof line !== "object") continue;
    var lnkArr = line.LinkedTxn;
    if (!Array.isArray(lnkArr)) continue;
    for (var j = 0; j < lnkArr.length; j++) {
      var lnk = lnkArr[j];
      if (!lnk || !lnk.TxnId || !lnk.TxnType) continue;
      var txnType = String(lnk.TxnType).toLowerCase().replace(/\s/g, "");
      var table   = TXNTYPE_TO_TABLE[txnType] || null;
      linked.push({
        txnId    : String(lnk.TxnId).trim(),
        txnType  : txnType,
        tableKey : table ? (table + ":" + String(lnk.TxnId).trim()) : null
      });
    }
  }
  return linked;
}

// ============================================================
// RESOLVE VIA LINKED TXN
// ============================================================
function resolveViaLinkedTxn(lineVal, masterMap) {
  var result = { accountref: "", description: "" };
  if (!lineVal || !masterMap) return result;
  var linkedTxns = getLinkedTxns(lineVal);
  var acctRefs = [], descs = [];
  for (var i = 0; i < linkedTxns.length; i++) {
    var lnk = linkedTxns[i];
    if (!lnk.tableKey) continue;
    var data = masterMap[lnk.tableKey];
    if (!data) continue;
    if (data.accountref  && acctRefs.indexOf(data.accountref)  === -1) acctRefs.push(data.accountref);
    if (data.description && descs.indexOf(data.description)    === -1) descs.push(data.description);
  }
  result.accountref  = acctRefs.join("; ");
  result.description = descs.join("; ");
  return result;
}

// ============================================================
// SYNC ONE TABLE
// ============================================================
function syncTable(ss, tableName, sheetName) {
  var rows = fetchAllRows(tableName);
  if (!rows || rows.length === 0) {
    Logger.log("No rows for " + tableName);
    return 0;
  }

  var accountsMap       = {};
  var paymentAccountMap = {};
  var lineAccountRefMap = {};
  var lineDescMap       = {};
  var masterMap         = {};

  if (tableName === "consolidated_financials") {
    accountsMap       = buildAccountsMap();
    paymentAccountMap = buildPaymentAccountMap(accountsMap);
    lineAccountRefMap = buildLineMap("accountref");
    lineDescMap       = buildLineMap("description");
    masterMap         = buildMasterLineMap();
  }

  if (tableName === "bill_payments" || tableName === "bills" || tableName === "invoices") {
    masterMap = buildMasterLineMap();
  }

  var allHeaders = Object.keys(rows[0]);
  var headers = [];
  for (var i = 0; i < allHeaders.length; i++) {
    if (EXCLUDE_COLUMNS.indexOf(allHeaders[i]) === -1) {
      headers.push(allHeaders[i]);
    }
  }

  headers.splice(1, 0, "Pay Name");
  headers.push("Payment Account");
  headers.push("Accountref");
  headers.push("Description");

  var dataRows = [];
  for (var r = 0; r < rows.length; r++) {
    var row   = rows[r];
    var txnId = String(row["txn_id"] || row["Id"] || row["id"] || "").trim();
    var rowData = [];

    var lineVal    = row["Line"] || row["line"] || row["line_items"];
    var directAcct = extractAccountRefFromLine(lineVal);
    var directDesc = extractDescriptionFromLine(lineVal);
    var linkedData = resolveViaLinkedTxn(lineVal, masterMap);
    var finalAcct  = directAcct || linkedData.accountref  || "";
    var finalDesc  = directDesc || linkedData.description || "";

    for (var c = 0; c < headers.length; c++) {
      var h = headers[c];

      if (h === "Pay Name") {
        var custName = extractNameFromRaw(row["customer_ref"]);
        var vendName = extractNameFromRaw(row["vendor_ref"]);
        rowData.push(custName || vendName || "");

      } else if (h === "Payment Account") {
        if (tableName === "consolidated_financials") {
          rowData.push(resolvePaymentAccount(row, paymentAccountMap, accountsMap));
        } else {
          rowData.push("");
        }

      } else if (h === "Accountref") {
        if (tableName === "consolidated_financials") {
          var cfAcct = lineAccountRefMap[txnId] || "";
          if (!cfAcct) {
            var cfL = resolveViaLinkedTxn(row["line_items"], masterMap);
            cfAcct = cfL.accountref || "";
          }
          rowData.push(cfAcct);
        } else {
          rowData.push(finalAcct);
        }

      } else if (h === "Description") {
        if (tableName === "consolidated_financials") {
          var cfDesc = lineDescMap[txnId] || "";
          if (!cfDesc) {
            var cfL2 = resolveViaLinkedTxn(row["line_items"], masterMap);
            cfDesc = cfL2.description || "";
          }
          rowData.push(cfDesc);
        } else {
          rowData.push(finalDesc);
        }

      } else {
        rowData.push(formatValue(h, row[h]));
      }
    }
    dataRows.push(rowData);
  }

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    Logger.log("Created sheet: " + sheetName);
  }

  sheet.clearContents();
  sheet.clearFormats();

  var totalRows = dataRows.length + 1;
  var totalCols = headers.length;
  var allData   = [headers].concat(dataRows);

  var range = sheet.getRange(1, 1, totalRows, totalCols);
  range.setNumberFormat("@");
  range.setValues(allData);

  // Re-write total_amt with correct sign
  var amtColIdx = headers.indexOf("total_amt");
  if (amtColIdx >= 0 && dataRows.length > 0) {
    var amtCol    = amtColIdx + 1;
    var amtValues = [];
    for (var i = 0; i < dataRows.length; i++) {
      var raw = rows[i]["total_amt"];
      var num = parseFloat(raw);
      if (isNaN(num)) {
        amtValues.push([""]);
        continue;
      }
      amtValues.push([applySign(num, rows[i])]);
    }
    var amtRange = sheet.getRange(2, amtCol, dataRows.length, 1);
    amtRange.setNumberFormat("0.00");
    amtRange.setValues(amtValues);
  }

  var headerRange = sheet.getRange(1, 1, 1, totalCols);
  headerRange.setFontWeight("bold");
  headerRange.setBackground("#4A90D9");
  headerRange.setFontColor("#FFFFFF");
  headerRange.setNumberFormat("@");
  sheet.setFrozenRows(1);

  for (var col = 1; col <= totalCols; col++) {
    sheet.autoResizeColumn(col);
  }

  sheet.getRange(1, 1).setNote("Last synced: " + new Date().toLocaleString());
  Logger.log("Written " + rows.length + " rows to: " + sheetName);
  return rows.length;
}

// ============================================================
// BUILD LINE MAP
// ============================================================
function buildLineMap(type) {
  var map = {};
  var sources = [
    { table: "deposits",        lineField: "Line" },
    { table: "payments",        lineField: "Line" },
    { table: "purchases",       lineField: "Line" },
    { table: "bills",           lineField: "Line" },
    { table: "bill_payments",   lineField: "Line" },
    { table: "sales_receipts",  lineField: "Line" },
    { table: "refund_receipts", lineField: "Line" },
    { table: "invoices",        lineField: "Line" }
  ];

  for (var s = 0; s < sources.length; s++) {
    var src = sources[s];
    try {
      var url = SUPABASE_URL + "/rest/v1/" + src.table +
                "?select=Id," + src.lineField + "&limit=5000";
      var resp = UrlFetchApp.fetch(url, {
        method: "GET",
        headers: {
          "apikey"        : SUPABASE_KEY,
          "Authorization" : "Bearer " + SUPABASE_KEY,
          "Content-Type"  : "application/json"
        },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) continue;
      var rows = JSON.parse(resp.getContentText());
      for (var r = 0; r < rows.length; r++) {
        var id  = String(rows[r]["Id"] || rows[r]["id"] || "").trim();
        if (!id) continue;
        var val = type === "accountref"
                  ? extractAccountRefFromLine(rows[r][src.lineField])
                  : extractDescriptionFromLine(rows[r][src.lineField]);
        if (val && !map[id]) map[id] = val;
      }
    } catch(e) {
      Logger.log("WARN: " + type + " " + src.table + ": " + e.message);
    }
  }

  try {
    var url2 = SUPABASE_URL + "/rest/v1/consolidated_financials?select=txn_id,line_items&limit=5000";
    var resp2 = UrlFetchApp.fetch(url2, {
      method: "GET",
      headers: {
        "apikey"        : SUPABASE_KEY,
        "Authorization" : "Bearer " + SUPABASE_KEY,
        "Content-Type"  : "application/json"
      },
      muteHttpExceptions: true
    });
    if (resp2.getResponseCode() === 200) {
      var rows2 = JSON.parse(resp2.getContentText());
      for (var i = 0; i < rows2.length; i++) {
        var id2  = String(rows2[i]["txn_id"] || "").trim();
        if (!id2) continue;
        var val2 = type === "accountref"
                   ? extractAccountRefFromLine(rows2[i]["line_items"])
                   : extractDescriptionFromLine(rows2[i]["line_items"]);
        if (val2 && !map[id2]) map[id2] = val2;
      }
    }
  } catch(e) {
    Logger.log("WARN: consolidated " + type + ": " + e.message);
  }

  Logger.log(type + " map: " + Object.keys(map).length);
  return map;
}

// ============================================================
// EXTRACT ACCOUNTREF FROM LINE JSON
// ============================================================
function extractAccountRefFromLine(lineVal) {
  if (!lineVal) return "";
  var arr = lineVal;
  if (typeof lineVal === "string") {
    var t = lineVal.trim();
    if (!t.startsWith("[") && !t.startsWith("{")) return "";
    try { arr = JSON.parse(lineVal); } catch(e) { return ""; }
  }
  if (typeof arr === "object" && !Array.isArray(arr)) arr = [arr];
  if (!Array.isArray(arr)) return "";

  var names = [];
  for (var i = 0; i < arr.length; i++) {
    var line = arr[i];
    if (!line || typeof line !== "object") continue;
    if (line.DetailType === "SubTotalLineDetail") continue;
    if (line.DepositLineDetail && line.DepositLineDetail.AccountRef && line.DepositLineDetail.AccountRef.name) {
      names.push(String(line.DepositLineDetail.AccountRef.name)); continue;
    }
    if (line.AccountBasedExpenseLineDetail && line.AccountBasedExpenseLineDetail.AccountRef && line.AccountBasedExpenseLineDetail.AccountRef.name) {
      names.push(String(line.AccountBasedExpenseLineDetail.AccountRef.name)); continue;
    }
    if (line.ItemBasedExpenseLineDetail && line.ItemBasedExpenseLineDetail.ItemRef && line.ItemBasedExpenseLineDetail.ItemRef.name) {
      names.push(String(line.ItemBasedExpenseLineDetail.ItemRef.name)); continue;
    }
    if (line.SalesItemLineDetail && line.SalesItemLineDetail.ItemRef && line.SalesItemLineDetail.ItemRef.name) {
      names.push(String(line.SalesItemLineDetail.ItemRef.name)); continue;
    }
    if (line.JournalEntryLineDetail && line.JournalEntryLineDetail.AccountRef && line.JournalEntryLineDetail.AccountRef.name) {
      names.push(String(line.JournalEntryLineDetail.AccountRef.name)); continue;
    }
    var keys = Object.keys(line);
    for (var k = 0; k < keys.length; k++) {
      var detail = line[keys[k]];
      if (detail && typeof detail === "object") {
        if (detail.AccountRef && detail.AccountRef.name) { names.push(String(detail.AccountRef.name)); break; }
        if (detail.ItemRef    && detail.ItemRef.name)    { names.push(String(detail.ItemRef.name));    break; }
      }
    }
  }
  var unique = [];
  for (var n = 0; n < names.length; n++) {
    if (unique.indexOf(names[n]) === -1) unique.push(names[n]);
  }
  return unique.join("; ");
}

// ============================================================
// EXTRACT DESCRIPTION FROM LINE JSON
// ============================================================
function extractDescriptionFromLine(lineVal) {
  if (!lineVal) return "";
  var arr = lineVal;
  if (typeof lineVal === "string") {
    var t = lineVal.trim();
    if (!t.startsWith("[") && !t.startsWith("{")) return "";
    try { arr = JSON.parse(lineVal); } catch(e) { return ""; }
  }
  if (typeof arr === "object" && !Array.isArray(arr)) arr = [arr];
  if (!Array.isArray(arr)) return "";

  var descs = [];
  for (var i = 0; i < arr.length; i++) {
    var line = arr[i];
    if (!line || typeof line !== "object") continue;
    if (line.DetailType === "SubTotalLineDetail") continue;
    if (line.Description && String(line.Description).trim() !== "") {
      descs.push(String(line.Description).trim());
    }
  }
  var unique = [];
  for (var d = 0; d < descs.length; d++) {
    if (unique.indexOf(descs[d]) === -1) unique.push(descs[d]);
  }
  return unique.join("; ");
}

// ============================================================
// BUILD ACCOUNTS MAP
// ============================================================
function buildAccountsMap() {
  var map = {};
  try {
    var url = SUPABASE_URL + "/rest/v1/accounts?select=Id,Name&limit=5000";
    var resp = UrlFetchApp.fetch(url, {
      method: "GET",
      headers: {
        "apikey"        : SUPABASE_KEY,
        "Authorization" : "Bearer " + SUPABASE_KEY,
        "Content-Type"  : "application/json"
      },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() === 200) {
      var rows = JSON.parse(resp.getContentText());
      for (var i = 0; i < rows.length; i++) {
        var id   = String(rows[i]["Id"]   || rows[i]["id"]   || "").trim();
        var name = String(rows[i]["Name"] || rows[i]["name"] || "").trim();
        if (id && name) map[id] = name;
      }
    }
  } catch(e) { Logger.log("WARN accounts: " + e.message); }
  return map;
}

// ============================================================
// BUILD PAYMENT ACCOUNT MAP
// ============================================================
function buildPaymentAccountMap(accountsMap) {
  var map = {};
  var sources = [
    { table: "deposits",        field: "DepositToAccountRef" },
    { table: "payments",        field: "DepositToAccountRef" },
    { table: "purchases",       field: "AccountRef"          },
    { table: "sales_receipts",  field: "DepositToAccountRef" },
    { table: "refund_receipts", field: "DepositToAccountRef" }
  ];
  for (var s = 0; s < sources.length; s++) {
    var src = sources[s];
    try {
      var url = SUPABASE_URL + "/rest/v1/" + src.table +
                "?select=Id," + src.field + "&limit=5000";
      var resp = UrlFetchApp.fetch(url, {
        method: "GET",
        headers: {
          "apikey"        : SUPABASE_KEY,
          "Authorization" : "Bearer " + SUPABASE_KEY,
          "Content-Type"  : "application/json"
        },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) continue;
      var rows = JSON.parse(resp.getContentText());
      for (var r = 0; r < rows.length; r++) {
        var id = String(rows[r]["Id"] || rows[r]["id"] || "").trim();
        if (!id) continue;
        var name = resolveRefName(rows[r][src.field], accountsMap);
        if (name) map[id] = name;
      }
    } catch(e) { Logger.log("WARN payment " + src.table + ": " + e.message); }
  }
  return map;
}

// ============================================================
// RESOLVE REF NAME
// ============================================================
function resolveRefName(val, accountsMap) {
  if (!val) return "";
  var obj = val;
  if (typeof val === "string" && val.trim().startsWith("{")) {
    try { obj = JSON.parse(val); } catch(e) { return String(val); }
  }
  if (typeof obj === "object" && obj !== null) {
    if (obj.name && String(obj.name).trim() !== "") return String(obj.name).trim();
    if (obj.value && accountsMap) {
      var id = String(obj.value).trim();
      return accountsMap[id] || id;
    }
  }
  return String(val);
}

// ============================================================
// RESOLVE PAYMENT ACCOUNT
// ============================================================
function resolvePaymentAccount(row, paymentAccountMap, accountsMap) {
  var txnType = String(
    row["record_type"] || row["txn_type"] || row["second_type"] || ""
  ).toLowerCase().trim();
  var txnId = String(row["txn_id"] || row["id"] || "").trim();

  if (txnType === "billpayment") {
    return extractPaymentAccountName(row["credit_card_payment"]) ||
           extractPaymentAccountName(row["check_payment"]) || "";
  }
  if (paymentAccountMap && txnId && paymentAccountMap[txnId]) {
    return paymentAccountMap[txnId];
  }
  return resolveRefName(row["DepositToAccountRef"], accountsMap)    ||
         resolveRefName(row["deposit_to_account_ref"], accountsMap) ||
         resolveRefName(row["AccountRef"], accountsMap)             ||
         resolveRefName(row["account_ref"], accountsMap)            ||
         extractPaymentAccountName(row["credit_card_payment"])      ||
         extractPaymentAccountName(row["check_payment"])            || "";
}

// ============================================================
// HELPERS
// ============================================================
function extractPaymentAccountName(val) {
  if (!val) return "";
  var obj = val;
  if (typeof val === "string" && val.trim().startsWith("{")) {
    try { obj = JSON.parse(val); } catch(e) { return ""; }
  }
  if (typeof obj !== "object" || obj === null) return "";
  if (obj.CCAccountRef   && obj.CCAccountRef.name)   return String(obj.CCAccountRef.name);
  if (obj.BankAccountRef && obj.BankAccountRef.name) return String(obj.BankAccountRef.name);
  var keys = Object.keys(obj);
  for (var i = 0; i < keys.length; i++) {
    var nested = obj[keys[i]];
    if (typeof nested === "object" && nested !== null && nested.name) {
      return String(nested.name);
    }
  }
  return "";
}

function extractNameFromRaw(val) {
  if (!val) return "";
  if (typeof val === "object" && !Array.isArray(val)) return extractName(val);
  if (typeof val === "string" && val.trim().startsWith("{")) {
    try { return extractName(JSON.parse(val)); } catch(e) { return val; }
  }
  return String(val);
}

function formatValue(colName, val) {
  if (val === null || val === undefined) return "";
  if (colName === "total_amt") {
    if (typeof val === "number") return String(val);
    return String(parseFloat(val) || "");
  }
  if (typeof val === "object" && !Array.isArray(val)) return extractName(val);
  if (Array.isArray(val)) return extractAmounts(val);
  if (typeof val === "string" && (val.trim().startsWith("{") || val.trim().startsWith("["))) {
    try {
      var parsed = JSON.parse(val);
      if (typeof parsed === "object" && !Array.isArray(parsed)) return extractName(parsed);
      if (Array.isArray(parsed)) return extractAmounts(parsed);
    } catch(e) { return val; }
  }
  return val;
}

function extractName(obj) {
  if (!obj) return "";
  if (obj.name  !== undefined && obj.name  !== null) return String(obj.name);
  if (obj.value !== undefined && obj.value !== null) return String(obj.value);
  return JSON.stringify(obj);
}

function extractAmounts(arr) {
  var amounts = [];
  for (var i = 0; i < arr.length; i++) {
    var item = arr[i];
    if (typeof item === "object" && item !== null) {
      if (item.Amount !== undefined) amounts.push(item.Amount);
      else if (item.amount !== undefined) amounts.push(item.amount);
    }
  }
  if (amounts.length > 0) return amounts.join(", ");
  return JSON.stringify(arr);
}

// ============================================================
// FETCH ALL ROWS WITH PAGINATION
// ============================================================
function fetchAllRows(tableName) {
  var allRows = [];
  var offset  = 0;
  var hasMore = true;
  while (hasMore) {
    var url = SUPABASE_URL + "/rest/v1/" + tableName +
              "?select=*&limit=" + PAGE_SIZE + "&offset=" + offset;
    var response = UrlFetchApp.fetch(url, {
      method: "GET",
      headers: {
        "apikey"        : SUPABASE_KEY,
        "Authorization" : "Bearer " + SUPABASE_KEY,
        "Content-Type"  : "application/json"
      },
      muteHttpExceptions: true
    });
    var code = response.getResponseCode();
    if (code !== 200) throw new Error("HTTP " + code + ": " + response.getContentText());
    var batch = JSON.parse(response.getContentText());
    allRows = allRows.concat(batch);
    if (batch.length < PAGE_SIZE) { hasMore = false; } else { offset += PAGE_SIZE; }
  }
  return allRows;
}
