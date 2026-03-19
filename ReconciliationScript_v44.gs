// ============================================================
// SUPABASE → GOOGLE SHEETS + RECONCILIATION DASHBOARD v44
// FIXES: 1) No dropdowns on G/H columns
//        2) Txn No. fixed (reads col A even if header is blank)
//        3) Yellow blank row removed from Missing in Books
// ============================================================

var SUPABASE_URL  = "https://gqbtvvnemeavptfwmtlg.supabase.co";
var SUPABASE_KEY  = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImdxYnR2dm5lbWVhdnB0ZndtdGxnIiwicm9sZSI6ImFub24iLCJpYXQiOjE3NjY0NTAwMTAsImV4cCI6MjA4MjAyNjAxMH0.npW5xRi-5JmIy2gjEbE1Hqe47xpNE2i4O3S-f_zAgIc";
var QBO_CLIENT_ID     = "ABc5f7bTu6nkWodf2Rm0DTf9kdhCjNJDxOy5Joyws7e54fo1A";
var QBO_CLIENT_SECRET = "wfJt1g81RNyP8sceaKgKV1qxqf1eFntCnUyNr1vj";
var QBO_REALM_ID      = "123146344350169";
var QBO_REFRESH_TOKEN = "RT1-220-H0-1782622644f2k69kjqausfdxjo5sbf";
var QBO_BASE_URL      = "https://sandbox-quickbooks.api.intuit.com/v3/company/" + QBO_REALM_ID;
var QBO_TOKEN_URL     = "https://oauth.platform.intuit.com/oauth2/v1/tokens/bearer";
var BANK_SHEET = "Bank And CC DB";
var QBO_SHEET  = "NEW Consolidated QBO Transactions";
var DASH_SHEET = "Reconciliation Dashboard";
var TABLE_MAP = {
  "consolidated_financials":"NEW Consolidated QBO Transactions",
  "bill_payments":"bill_payments","bills":"bills",
  "accounts":"accounts","invoices":"Invoices"
};
var EXCLUDE_COLUMNS = [
  "sync_token","currency_ref","exchange_rate","department_ref","ap_account_ref",
  "domain","sparse","doc_number","private_note","line_items","customer_ref",
  "vendor_ref","credit_card_payment","check_payment","SyncToken","AccountRef",
  "DepositToAccountRef","PaymentMethodRef","Line"
];
var PAGE_SIZE=1000;
var NEGATIVE_TYPES=["billpayment","purchase","refundreceipt"];
var POSITIVE_TYPES=["deposit","payment","salesreceipt","payments"];
var TXNTYPE_TO_TABLE={
  "bill":"bills","invoice":"invoices","payment":"payments",
  "salesreceipt":"sales_receipts","refundreceipt":"refund_receipts",
  "deposit":"deposits","purchase":"purchases","journalentry":"journal_entries",
  "creditmemo":"credit_memos","estimate":"estimates","billpayment":"bill_payments"
};
var CACHE_6HR = 6*60*60*1000;

// ============================================================
// MENU
// ============================================================
function onOpen(){
  SpreadsheetApp.getActiveSpreadsheet().addMenu("🔄 Reconciliation",[
    {name:"1. Setup Dashboard",        functionName:"setupDashboard"},
    {name:"2. Refresh Dashboard",      functionName:"refreshDashboard"},
    {name:"3. Edit Selected → QBO",    functionName:"editSelectedTransaction"},
    {name:"4. Sync Supabase Tables",   functionName:"syncAllTables"},
    {name:"5. Install Triggers",       functionName:"installEditTrigger"},
    {name:"6. Setup QBO Token (ONCE)", functionName:"setupInitialToken"},
    {name:"7. Test QBO Token",         functionName:"testToken"},
    {name:"8. Clear Dropdown Cache",   functionName:"clearDropdownCache"}
  ]);
}

function refreshDashboard(){buildReconciliationDashboard();}

// ============================================================
// INSTALL TRIGGERS
// ============================================================
function installEditTrigger(){
  var triggers=ScriptApp.getProjectTriggers();
  for(var i=0;i<triggers.length;i++){
    var fn=triggers[i].getHandlerFunction();
    if(fn==="onEdit"||fn==="onEditInstallable"||fn==="syncAllTables")
      ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger("onEditInstallable")
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit().create();
  ScriptApp.newTrigger("syncAllTables")
    .timeBased().everyHours(6).create();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    "✅ Triggers installed! Edit→QBO + 6hr sync","Done",8
  );
}

// ============================================================
// CLEAR CACHE
// ============================================================
function clearDropdownCache(){
  var props=PropertiesService.getScriptProperties();
  props.deleteProperty("CACHE_PAY_NAMES");
  props.deleteProperty("CACHE_PAY_NAMES_TIME");
  props.deleteProperty("CACHE_ACCOUNT_NAMES");
  props.deleteProperty("CACHE_ACCOUNT_NAMES_TIME");
  SpreadsheetApp.getActiveSpreadsheet().toast("✅ Cache cleared!","Done",8);
}

// ============================================================
// AUTO TOKEN MANAGEMENT
// ============================================================
function getAccessToken(){
  var props=PropertiesService.getScriptProperties();
  var storedToken=props.getProperty("QBO_ACCESS_TOKEN");
  var tokenExpiry=props.getProperty("QBO_TOKEN_EXPIRY");
  var currentTime=new Date().getTime();
  if(storedToken&&tokenExpiry&&currentTime<(parseInt(tokenExpiry)-300000)){
    return storedToken;
  }
  var refreshToken=props.getProperty("QBO_REFRESH_TOKEN_STORED")||QBO_REFRESH_TOKEN;
  var creds=Utilities.base64Encode(QBO_CLIENT_ID.trim()+":"+QBO_CLIENT_SECRET.trim());
  var resp=UrlFetchApp.fetch(QBO_TOKEN_URL,{
    method:"POST",
    headers:{"Authorization":"Basic "+creds,"Content-Type":"application/x-www-form-urlencoded","Accept":"application/json"},
    payload:"grant_type=refresh_token&refresh_token="+refreshToken.trim(),
    muteHttpExceptions:true
  });
  var data=JSON.parse(resp.getContentText());
  if(data.access_token){
    var expiryTime=new Date().getTime()+(data.expires_in*1000);
    props.setProperty("QBO_ACCESS_TOKEN",data.access_token);
    props.setProperty("QBO_TOKEN_EXPIRY",String(expiryTime));
    if(data.refresh_token)props.setProperty("QBO_REFRESH_TOKEN_STORED",data.refresh_token);
    return data.access_token;
  }
  throw new Error("Token error: "+resp.getContentText());
}

function setupInitialToken(){
  var props=PropertiesService.getScriptProperties();
  props.setProperty("QBO_REFRESH_TOKEN_STORED",QBO_REFRESH_TOKEN);
  props.deleteProperty("QBO_ACCESS_TOKEN");
  props.deleteProperty("QBO_TOKEN_EXPIRY");
  try{
    getAccessToken();
    SpreadsheetApp.getActiveSpreadsheet().toast("✅ Token setup done!","Success",10);
  }catch(e){
    SpreadsheetApp.getActiveSpreadsheet().toast("❌ "+e.message,"Error",10);
  }
}

function testToken(){
  try{
    getAccessToken();
    SpreadsheetApp.getActiveSpreadsheet().toast("✅ Token OK!","QBO Auth",8);
  }catch(e){
    SpreadsheetApp.getActiveSpreadsheet().toast("❌ "+e.message,"Token Error",10);
  }
}

// ============================================================
// ON EDIT INSTALLABLE
// ============================================================
function onEditInstallable(e){
  try{
    var sheet=e.range.getSheet();
    if(sheet.getName()!==DASH_SHEET)return;
    var cellA1=e.range.getA1Notation();
    var row=e.range.getRow();
    var col=e.range.getColumn();
    if(cellA1==="B2"||cellA1==="B3"||
       cellA1==="D1"||cellA1==="D2"||cellA1==="D3"){
      Utilities.sleep(300);
      SpreadsheetApp.getActiveSpreadsheet().toast("🔄 Refreshing...","Filter Changed",3);
      buildReconciliationDashboard();return;
    }
    if(row<9)return;
    var txnId=String(sheet.getRange(row,1).getValue()).trim();
    if(!txnId||isNaN(txnId))return;
    var updates={};
    if(col===2)updates.date=e.value;
    else if(col===3)updates.description=e.value;
    else if(col===4){var n=parseFloat(e.value);if(!isNaN(n))updates.amount=n;}
    else if(col===5)updates.payeeName=e.value;
    else if(col===6)updates.account=e.value;
    else return;
    if(Object.keys(updates).length===0)return;
    SpreadsheetApp.getActiveSpreadsheet().toast("🔄 Updating QBO Txn #"+txnId+"...","Syncing",5);
    var success=updateQBOTransaction(txnId,getTxnTypeById(txnId),updates);
    if(success){
      SpreadsheetApp.getActiveSpreadsheet().toast("✅ QBO updated! Txn #"+txnId,"Success",5);
      e.range.setBackground("#C8E6C9");Utilities.sleep(600);e.range.setBackground(null);
    }else{
      SpreadsheetApp.getActiveSpreadsheet().toast("❌ Failed Txn #"+txnId,"Error",8);
      if(e.oldValue!==undefined)e.range.setValue(e.oldValue);
      e.range.setBackground("#FFCDD2");
    }
  }catch(err){Logger.log("onEditInstallable error: "+err.message);}
}

// ============================================================
// UPDATE QBO TRANSACTION
// ============================================================
function updateQBOTransaction(txnId,txnType,fields){
  var token=getAccessToken();
  var typeLow=String(txnType).toLowerCase().replace(/\s/g,"");
  var getResp=UrlFetchApp.fetch(QBO_BASE_URL+"/"+typeLow+"/"+txnId+"?minorversion=65",{
    method:"GET",headers:{"Authorization":"Bearer "+token,"Accept":"application/json"},muteHttpExceptions:true
  });
  if(getResp.getResponseCode()!==200){Logger.log("GET failed: "+getResp.getResponseCode());return false;}
  var txnData=JSON.parse(getResp.getContentText());
  var txnObj=txnData[txnType]||txnData[typeLow]||txnData[typeLow.charAt(0).toUpperCase()+typeLow.slice(1)];
  if(!txnObj){Logger.log("txn not found");return false;}
  if(typeLow==="deposit"){
    if(fields.amount!==undefined){txnObj.TotalAmt=fields.amount;if(txnObj.Line)for(var dl=0;dl<txnObj.Line.length;dl++)if(txnObj.Line[dl].Amount!==undefined)txnObj.Line[dl].Amount=fields.amount;}
    if(fields.description!==undefined&&txnObj.Line&&txnObj.Line.length>0)txnObj.Line[0].Description=fields.description;
    if(fields.date!==undefined)txnObj.TxnDate=Utilities.formatDate(new Date(fields.date),Session.getScriptTimeZone(),"yyyy-MM-dd");
    if(fields.account!==undefined&&txnObj.Line)for(var dl2=0;dl2<txnObj.Line.length;dl2++)if(txnObj.Line[dl2].DepositLineDetail)txnObj.Line[dl2].DepositLineDetail.AccountRef={name:fields.account};
  }else if(typeLow==="purchase"){
    if(fields.amount!==undefined){txnObj.TotalAmt=fields.amount;if(txnObj.Line&&txnObj.Line[0])txnObj.Line[0].Amount=fields.amount;}
    if(fields.description!==undefined){txnObj.PrivateNote=fields.description;if(txnObj.Line&&txnObj.Line[0])txnObj.Line[0].Description=fields.description;}
    if(fields.date!==undefined)txnObj.TxnDate=Utilities.formatDate(new Date(fields.date),Session.getScriptTimeZone(),"yyyy-MM-dd");
    if(fields.payeeName!==undefined&&txnObj.EntityRef)txnObj.EntityRef.name=fields.payeeName;
    if(fields.account!==undefined&&txnObj.Line)for(var pl=0;pl<txnObj.Line.length;pl++){if(txnObj.Line[pl].AccountBasedExpenseLineDetail)txnObj.Line[pl].AccountBasedExpenseLineDetail.AccountRef={name:fields.account};if(txnObj.Line[pl].ItemBasedExpenseLineDetail)txnObj.Line[pl].ItemBasedExpenseLineDetail.ItemRef={name:fields.account};}
  }else if(typeLow==="payment"){
    if(fields.amount!==undefined)txnObj.TotalAmt=fields.amount;
    if(fields.date!==undefined)txnObj.TxnDate=Utilities.formatDate(new Date(fields.date),Session.getScriptTimeZone(),"yyyy-MM-dd");
    if(fields.payeeName!==undefined&&txnObj.CustomerRef)txnObj.CustomerRef.name=fields.payeeName;
    if(fields.description!==undefined)txnObj.PrivateNote=fields.description;
    if(fields.account!==undefined&&txnObj.DepositToAccountRef)txnObj.DepositToAccountRef.name=fields.account;
  }else if(typeLow==="salesreceipt"){
    if(fields.amount!==undefined){txnObj.TotalAmt=fields.amount;if(txnObj.Line&&txnObj.Line[0])txnObj.Line[0].Amount=fields.amount;}
    if(fields.description!==undefined)txnObj.PrivateNote=fields.description;
    if(fields.date!==undefined)txnObj.TxnDate=Utilities.formatDate(new Date(fields.date),Session.getScriptTimeZone(),"yyyy-MM-dd");
    if(fields.payeeName!==undefined&&txnObj.CustomerRef)txnObj.CustomerRef.name=fields.payeeName;
    if(fields.account!==undefined&&txnObj.DepositToAccountRef)txnObj.DepositToAccountRef.name=fields.account;
  }else if(typeLow==="billpayment"){
    if(fields.amount!==undefined)txnObj.TotalAmt=fields.amount;
    if(fields.date!==undefined)txnObj.TxnDate=Utilities.formatDate(new Date(fields.date),Session.getScriptTimeZone(),"yyyy-MM-dd");
    if(fields.payeeName!==undefined&&txnObj.VendorRef)txnObj.VendorRef.name=fields.payeeName;
    if(fields.description!==undefined)txnObj.PrivateNote=fields.description;
  }else{
    if(fields.amount!==undefined){txnObj.TotalAmt=fields.amount;if(txnObj.Line&&txnObj.Line[0])txnObj.Line[0].Amount=fields.amount;}
    if(fields.description!==undefined){txnObj.PrivateNote=fields.description;if(txnObj.Line&&txnObj.Line[0])txnObj.Line[0].Description=fields.description;}
    if(fields.payeeName!==undefined){if(txnObj.VendorRef)txnObj.VendorRef.name=fields.payeeName;if(txnObj.CustomerRef)txnObj.CustomerRef.name=fields.payeeName;}
    if(fields.date!==undefined)txnObj.TxnDate=Utilities.formatDate(new Date(fields.date),Session.getScriptTimeZone(),"yyyy-MM-dd");
    if(fields.account!==undefined&&txnObj.Line)for(var l=0;l<txnObj.Line.length;l++){var ld=txnObj.Line[l];if(ld.AccountBasedExpenseLineDetail)ld.AccountBasedExpenseLineDetail.AccountRef={name:fields.account};if(ld.DepositLineDetail)ld.DepositLineDetail.AccountRef={name:fields.account};if(ld.SalesItemLineDetail)ld.SalesItemLineDetail.ItemRef={name:fields.account};}
  }
  var postResp=UrlFetchApp.fetch(QBO_BASE_URL+"/"+typeLow+"?minorversion=65",{
    method:"POST",headers:{"Authorization":"Bearer "+token,"Accept":"application/json","Content-Type":"application/json"},
    payload:JSON.stringify(txnObj),muteHttpExceptions:true
  });
  if(postResp.getResponseCode()===200){Logger.log("✅ QBO updated: "+typeLow+" #"+txnId);return true;}
  Logger.log("POST failed: "+postResp.getResponseCode()+" "+postResp.getContentText().substring(0,300));
  return false;
}

// ============================================================
// GET TXN TYPE
// ============================================================
function getTxnTypeById(txnId){
  var qboSheet=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(QBO_SHEET);
  if(!qboSheet)return "Purchase";
  var data=qboSheet.getDataRange().getValues();
  var headers=data[0];var txnIdCol=-1,recTypeCol=-1;
  for(var c=0;c<headers.length;c++){
    var h=String(headers[c]).toLowerCase().trim();
    // FIX: treat blank col A as txn_id
    if(h==="txn_id"||(h===""&&c===0))txnIdCol=c;
    if(h==="record_type")recTypeCol=c;
  }
  for(var r=1;r<data.length;r++){
    if(String(data[r][txnIdCol]).trim()===String(txnId).trim())
      return recTypeCol!==-1?String(data[r][recTypeCol]).trim()||"Purchase":"Purchase";
  }
  return "Purchase";
}

// ============================================================
// EDIT SELECTED
// ============================================================
function editSelectedTransaction(){
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var dashSheet=ss.getSheetByName(DASH_SHEET);
  var ui=SpreadsheetApp.getUi();
  var activeRow=dashSheet.getActiveCell().getRow();
  var values=dashSheet.getRange(activeRow,1,1,8).getValues()[0];
  var txnId=String(values[0]).trim();
  if(!txnId||isNaN(txnId)){ui.alert("Select a valid transaction row.");return;}
  var result=ui.prompt("Edit Txn #"+txnId,"Format: amount|description|payee|date(YYYY-MM-DD)",ui.ButtonSet.OK_CANCEL);
  if(result.getSelectedButton()!==ui.Button.OK)return;
  var parts=result.getResponseText().split("|");var updates={};
  if(parts[0]&&parts[0].trim())updates.amount=parseFloat(parts[0]);
  if(parts[1]&&parts[1].trim())updates.description=parts[1].trim();
  if(parts[2]&&parts[2].trim())updates.payeeName=parts[2].trim();
  if(parts[3]&&parts[3].trim())updates.date=parts[3].trim();
  if(Object.keys(updates).length===0){ui.alert("No changes.");return;}
  var success=updateQBOTransaction(txnId,getTxnTypeById(txnId),updates);
  ui.alert(success?"✅ QBO updated!":"❌ Update failed.");
  if(success)buildReconciliationDashboard();
}

// ============================================================
// FETCH PAY NAMES — 6hr cache
// ============================================================
function fetchPayNames(){
  var props=PropertiesService.getScriptProperties();
  var cached=props.getProperty("CACHE_PAY_NAMES");
  var cacheTime=props.getProperty("CACHE_PAY_NAMES_TIME");
  var now=new Date().getTime();
  if(cached&&cacheTime&&(now-parseInt(cacheTime))<CACHE_6HR){try{return JSON.parse(cached);}catch(e){}}
  var names=[];
  try{
    var resp=UrlFetchApp.fetch(SUPABASE_URL+"/rest/v1/vendors?select=PrintOnCheckName&limit=5000",{method:"GET",headers:{"apikey":SUPABASE_KEY,"Authorization":"Bearer "+SUPABASE_KEY},muteHttpExceptions:true});
    if(resp.getResponseCode()===200){var rows=JSON.parse(resp.getContentText());for(var i=0;i<rows.length;i++){var n=String(rows[i]["PrintOnCheckName"]||"").trim();if(n&&names.indexOf(n)===-1)names.push(n);}}
  }catch(e){}
  try{
    var resp2=UrlFetchApp.fetch(SUPABASE_URL+"/rest/v1/customers?select=FullyQualifiedName&limit=5000",{method:"GET",headers:{"apikey":SUPABASE_KEY,"Authorization":"Bearer "+SUPABASE_KEY},muteHttpExceptions:true});
    if(resp2.getResponseCode()===200){var rows2=JSON.parse(resp2.getContentText());for(var j=0;j<rows2.length;j++){var n2=String(rows2[j]["FullyQualifiedName"]||"").trim();if(n2&&names.indexOf(n2)===-1)names.push(n2);}}
  }catch(e){}
  names.sort();
  props.setProperty("CACHE_PAY_NAMES",JSON.stringify(names));
  props.setProperty("CACHE_PAY_NAMES_TIME",String(now));
  return names;
}

// ============================================================
// FETCH ACCOUNT NAMES — 6hr cache
// ============================================================
function fetchFullyQualifiedNames(){
  var props=PropertiesService.getScriptProperties();
  var cached=props.getProperty("CACHE_ACCOUNT_NAMES");
  var cacheTime=props.getProperty("CACHE_ACCOUNT_NAMES_TIME");
  var now=new Date().getTime();
  if(cached&&cacheTime&&(now-parseInt(cacheTime))<CACHE_6HR){try{return JSON.parse(cached);}catch(e){}}
  var names=[];
  try{
    var resp=UrlFetchApp.fetch(SUPABASE_URL+"/rest/v1/accounts?select=FullyQualifiedName&limit=5000",{method:"GET",headers:{"apikey":SUPABASE_KEY,"Authorization":"Bearer "+SUPABASE_KEY},muteHttpExceptions:true});
    if(resp.getResponseCode()===200){var rows=JSON.parse(resp.getContentText());for(var i=0;i<rows.length;i++){var n=String(rows[i]["FullyQualifiedName"]||"").trim();if(n&&names.indexOf(n)===-1)names.push(n);}names.sort();}
  }catch(e){}
  props.setProperty("CACHE_ACCOUNT_NAMES",JSON.stringify(names));
  props.setProperty("CACHE_ACCOUNT_NAMES_TIME",String(now));
  return names;
}

// ============================================================
// SETUP DASHBOARD
// ============================================================
function setupDashboard(){
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var dashSheet=ss.getSheetByName(DASH_SHEET);
  if(!dashSheet)dashSheet=ss.insertSheet(DASH_SHEET);
  dashSheet.clearContents();dashSheet.clearFormats();
  dashSheet.getRange(1,1,dashSheet.getMaxRows(),dashSheet.getMaxColumns()).clearDataValidations();
  dashSheet.getRange("A1").setValue("Date");dashSheet.getRange("A2").setValue("From");dashSheet.getRange("A3").setValue("To");
  dashSheet.getRange("C1").setValue("Accounts");dashSheet.getRange("C2").setValue("Filter by Txn Type");dashSheet.getRange("C3").setValue("Sort By");
  dashSheet.getRange("B2").setValue(new Date("2020-01-01")).setNumberFormat("M/d/yyyy");
  dashSheet.getRange("B3").setValue(new Date("2020-12-31")).setNumberFormat("M/d/yyyy");
  dashSheet.getRange("D1").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["All","Checking","Mastercard","Savings","Visa"],true).build()).setValue("All");
  dashSheet.getRange("D2").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["All","BillPayment","Deposit","Payments","Purchase","RefundReceipt","SalesReceipt"],true).build()).setValue("All");
  dashSheet.getRange("D3").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Date","Amount","Description / Memo","A-Z"],true).build()).setValue("Date");
  dashSheet.getRange("A1:C3").setBackground("#1565C0").setFontColor("#FFFFFF").setFontWeight("bold");
  dashSheet.getRange("B2:B3").setBackground("#FFFFFF").setFontColor("#000000").setFontWeight("normal");
  dashSheet.getRange("D1:D3").setBackground("#FFFFFF").setFontColor("#000000").setFontWeight("normal");
  dashSheet.setRowHeight(1,30);dashSheet.setRowHeight(2,30);dashSheet.setRowHeight(3,30);dashSheet.setColumnWidth(4,140);
  SpreadsheetApp.getActiveSpreadsheet().toast("✅ Setup done!","Setup Complete",10);
  buildReconciliationDashboard();
}

// ============================================================
// BUILD RECONCILIATION DASHBOARD
// ============================================================
function buildReconciliationDashboard(){
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var bankSheet=ss.getSheetByName(BANK_SHEET);
  var qboSheet=ss.getSheetByName(QBO_SHEET);
  var dashSheet=ss.getSheetByName(DASH_SHEET);
  if(!bankSheet||!qboSheet||!dashSheet){Logger.log("Sheet not found!");return;}
  var tz=Session.getScriptTimeZone();
  var fromDate=dashSheet.getRange("B2").getValue();
  var toDate=dashSheet.getRange("B3").getValue();
  var accountFilt=String(dashSheet.getRange("D1").getValue()||"All").trim();
  var txnTypeFilt=String(dashSheet.getRange("D2").getValue()||"All").trim();
  var sortBy=String(dashSheet.getRange("D3").getValue()||"Date").trim();
  fromDate=fromDate?new Date(fromDate):null;
  toDate=toDate?new Date(toDate):null;
  if(toDate)toDate.setHours(23,59,59);

  // Cached dropdowns
  var payNames    =fetchPayNames();
  var accountNames=fetchFullyQualifiedNames();
  var payNameRule =payNames.length>0?SpreadsheetApp.newDataValidation().requireValueInList(payNames,true).setAllowInvalid(true).build():null;
  var accountRule =accountNames.length>0?SpreadsheetApp.newDataValidation().requireValueInList(accountNames,true).setAllowInvalid(true).build():null;
  var actionRuleExtra=SpreadsheetApp.newDataValidation().requireValueInList(["Edit","Delete"],true).setAllowInvalid(true).build();
  var actionRuleMiss =SpreadsheetApp.newDataValidation().requireValueInList(["Find Match & Categorise & Transfer","Delete & Edit"],true).setAllowInvalid(true).build();
  var actionRuleMatch=SpreadsheetApp.newDataValidation().requireValueInList(["Edit","Delete"],true).setAllowInvalid(true).build();

  // Bank Data
  var bankData=bankSheet.getDataRange().getValues();
  var bankTxns=[];
  for(var i=1;i<bankData.length;i++){
    var br=bankData[i];var acct=String(br[0]||"").trim();var d=br[1]?new Date(br[1]):null;
    var memo=String(br[2]||"").trim();var amt=parseFloat(br[3])||0;
    if(!acct||!d||isNaN(d.getTime()))continue;
    if(fromDate&&d<fromDate)continue;if(toDate&&d>toDate)continue;
    if(accountFilt!=="All"&&acct.toLowerCase()!==accountFilt.toLowerCase())continue;
    bankTxns.push({account:acct,date:d,dateStr:Utilities.formatDate(d,tz,"yyyy-MM-dd"),memo:memo,amount:amt});
  }

  // QBO Data
  var qboData=qboSheet.getDataRange().getValues();
  var qboHeaders=qboData[0];
  var colIdx={};
  for(var c=0;c<qboHeaders.length;c++){
    var h=String(qboHeaders[c]).toLowerCase().trim();
    colIdx[h]=c;
  }
  // FIX: If col A header is blank, treat it as txn_id
  if(String(qboHeaders[0]).trim()===""){colIdx["txn_id"]=0;}

  var qboTxns=[];
  for(var j=1;j<qboData.length;j++){
    var qr=qboData[j];
    // FIX: fallback to col 0 if txn_id header is blank
    var txnIdVal=(colIdx["txn_id"]!==undefined)?qr[colIdx["txn_id"]]:qr[0];
    var txnId=String(txnIdVal||"").trim();
    var payName=String(qr[colIdx["pay name"]]||"").trim();
    var txnDate=qr[colIdx["txn_date"]];
    var totalAmt=parseFloat(qr[colIdx["total_amt"]])||0;
    var recordType=String(qr[colIdx["record_type"]]||"").trim();
    var payAcct=String(qr[colIdx["payment account"]]||"").trim();
    var acctRef=String(qr[colIdx["account"]]||"").trim();
    var descr=String(qr[colIdx["description"]]||"").trim();
    if(!txnDate)continue;var qd=new Date(txnDate);if(isNaN(qd.getTime()))continue;
    if(fromDate&&qd<fromDate)continue;if(toDate&&qd>toDate)continue;
    if(accountFilt!=="All"&&payAcct.toLowerCase()!==accountFilt.toLowerCase())continue;
    if(txnTypeFilt!=="All"&&recordType.toLowerCase()!==txnTypeFilt.toLowerCase())continue;
    qboTxns.push({txnId:txnId,payName:payName,date:qd,dateStr:Utilities.formatDate(qd,tz,"yyyy-MM-dd"),amount:totalAmt,recordType:recordType,payAcct:payAcct,acctRef:acctRef,description:descr});
  }

  qboTxns.sort(function(a,b){
    if(sortBy==="Amount")return Math.abs(b.amount)-Math.abs(a.amount);
    if(sortBy==="Description / Memo")return(a.description||"").localeCompare(b.description||"");
    if(sortBy==="A-Z")return(a.payName||"").localeCompare(b.payName||"");
    return a.date-b.date;
  });

  var matched=[],extraInBooks=[],missingInBooks=[],bankMatched=[];
  for(var q=0;q<qboTxns.length;q++){
    var qt=qboTxns[q];var foundIdx=-1;
    for(var b=0;b<bankTxns.length;b++){
      if(bankMatched.indexOf(b)!==-1)continue;var bt=bankTxns[b];
      if(qt.dateStr===bt.dateStr&&Math.abs(Math.abs(qt.amount)-Math.abs(bt.amount))<0.02&&qt.payAcct.toLowerCase()===bt.account.toLowerCase()){foundIdx=b;break;}
    }
    if(foundIdx!==-1){bankMatched.push(foundIdx);matched.push({qbo:qt,bank:bankTxns[foundIdx]});}
    else extraInBooks.push(qt);
  }
  for(var bk=0;bk<bankTxns.length;bk++){if(bankMatched.indexOf(bk)===-1)missingInBooks.push(bankTxns[bk]);}

  var maxRow=dashSheet.getMaxRows();
  if(maxRow>8)dashSheet.getRange(9,1,maxRow-8,20).clearContent().clearFormat().clearDataValidations();
  var row=9;

  // Summary
  dashSheet.getRange(row,1,1,5).setValues([["✅ Matched: "+matched.length,"⚠️ Extra: "+extraInBooks.length,"❌ Missing: "+missingInBooks.length,"QBO: "+qboTxns.length,"Bank: "+bankTxns.length]])
    .setBackground("#263238").setFontColor("#FFFFFF").setFontWeight("bold");
  row+=2;

  // ── EXTRA IN BOOKS ──────────────────────────────────────
  dashSheet.getRange(row,1,1,9).merge().setValue("⚠️ EXTRA IN BOOKS — QBO has entry, Bank does not")
    .setBackground("#B71C1C").setFontColor("#FFFFFF").setFontWeight("bold");
  row++;
  dashSheet.getRange(row,1,1,9).setValues([[
    "Txn No.","Date","Description / Memo","Amount","Payee Name","Account",
    "Proposed Payee","Proposed Account Name","Action"
  ]]).setBackground("#1565C0").setFontColor("#FFFFFF").setFontWeight("bold");
  row++;
  if(extraInBooks.length>0){
    var eRows=[];
    for(var e=0;e<extraInBooks.length;e++){
      var et=extraInBooks[e];
      eRows.push([et.txnId,Utilities.formatDate(et.date,tz,"M/d/yyyy"),
        et.description,et.amount,et.payName,et.acctRef,"",""," "]);
    }
    var eRange=dashSheet.getRange(row,1,eRows.length,9);
    eRange.setValues(eRows).setBackground("#FFFFFF").setFontColor("#000000");
    dashSheet.getRange(row,4,eRows.length,1).setNumberFormat("0.00");
    // E - Payee Name dropdown
    if(payNameRule)dashSheet.getRange(row,5,eRows.length,1).setDataValidation(payNameRule);
    // F - Account dropdown
    if(accountRule)dashSheet.getRange(row,6,eRows.length,1).setDataValidation(accountRule);
    // G & H - NO dropdown (plain text, no validation)
    // I - Action dropdown
    dashSheet.getRange(row,9,eRows.length,1).setDataValidation(actionRuleExtra)
      .setBackground("#FF9800").setFontWeight("bold").setHorizontalAlignment("center");
    row+=eRows.length;
  }else{
    dashSheet.getRange(row,1).setValue("✅ No extra entries").setFontColor("#2E7D32").setFontWeight("bold");row++;
  }
  row++;

  // ── MISSING IN BOOKS ─────────────────────────────────────
  dashSheet.getRange(row,1,1,9).merge().setValue("❌ MISSING IN BOOKS — Bank has entry, QBO does not")
    .setBackground("#E65100").setFontColor("#FFFFFF").setFontWeight("bold");
  row++;
  dashSheet.getRange(row,1,1,9).setValues([[
    "Txn No.","Date","Description / Memo","Amount","Payee Name","Account",
    "Proposed Payee","Proposed Account Name","Action"
  ]]).setBackground("#1565C0").setFontColor("#FFFFFF").setFontWeight("bold");
  row++;
  // FIX: Blank yellow row REMOVED — data starts directly after header
  if(missingInBooks.length>0){
    var mRows=[];
    for(var m=0;m<missingInBooks.length;m++){
      var mt=missingInBooks[m];
      mRows.push([
        "",                                           // Txn No. blank (bank only, no QBO ID)
        Utilities.formatDate(mt.date,tz,"M/d/yyyy"),
        mt.memo,
        mt.amount,
        "","","",""," "
      ]);
    }
    var mRange=dashSheet.getRange(row,1,mRows.length,9);
    mRange.setValues(mRows).setBackground("#FFFFFF").setFontColor("#000000").setFontWeight("normal");
    dashSheet.getRange(row,4,mRows.length,1).setNumberFormat("0.00");
    // E - Payee Name dropdown
    if(payNameRule)dashSheet.getRange(row,5,mRows.length,1).setDataValidation(payNameRule);
    // F - Account dropdown
    if(accountRule)dashSheet.getRange(row,6,mRows.length,1).setDataValidation(accountRule);
    // G & H - NO dropdown (plain text, no validation)
    // I - Action dropdown
    dashSheet.getRange(row,9,mRows.length,1).setDataValidation(actionRuleMiss)
      .setBackground("#FF6D00").setFontColor("#FFFFFF").setFontWeight("bold").setHorizontalAlignment("center");
    row+=mRows.length;
  }else{
    dashSheet.getRange(row,1).setValue("✅ No missing entries").setFontColor("#2E7D32").setFontWeight("bold");row++;
  }
  row++;

  // ── MATCHED ──────────────────────────────────────────────
  dashSheet.getRange(row,1,1,13).merge().setValue("✅ MATCHED TRANSACTIONS")
    .setBackground("#1B5E20").setFontColor("#FFFFFF").setFontWeight("bold");
  row++;
  dashSheet.getRange(row,1,1,13).setValues([[
    "Txn No.","Date","Description / Memo","Amount","Payee Name","Account",
    "Proposed Payee","Proposed Account Name","Action",
    "Bank Date","Bank Memo","Bank Amount","Match"
  ]]).setBackground("#1565C0").setFontColor("#FFFFFF").setFontWeight("bold");
  row++;
  if(matched.length>0){
    var mcRows=[];
    for(var mc=0;mc<matched.length;mc++){
      var mq=matched[mc].qbo;var mb=matched[mc].bank;
      mcRows.push([
        mq.txnId,
        Utilities.formatDate(mq.date,tz,"M/d/yyyy"),
        mq.description,
        mq.amount,
        mq.payName,
        mq.acctRef,
        "","","",
        Utilities.formatDate(mb.date,tz,"M/d/yyyy"),
        mb.memo,
        mb.amount,
        "✅ Matched"
      ]);
    }
    var mcRange=dashSheet.getRange(row,1,mcRows.length,13);
    mcRange.setValues(mcRows).setBackground("#FFFFFF").setFontColor("#000000");
    dashSheet.getRange(row,4,mcRows.length,1).setNumberFormat("0.00");
    dashSheet.getRange(row,12,mcRows.length,1).setNumberFormat("0.00");
    // E - Payee Name dropdown
    if(payNameRule)dashSheet.getRange(row,5,mcRows.length,1).setDataValidation(payNameRule);
    // F - Account dropdown
    if(accountRule)dashSheet.getRange(row,6,mcRows.length,1).setDataValidation(accountRule);
    // G & H - NO dropdown (plain text, no validation)
    // I - Action dropdown
    dashSheet.getRange(row,9,mcRows.length,1).setDataValidation(actionRuleMatch)
      .setHorizontalAlignment("center");
    // Match column green
    dashSheet.getRange(row,13,mcRows.length,1).setBackground("#C8E6C9").setFontWeight("bold").setHorizontalAlignment("center");
  }else{
    dashSheet.getRange(row,1).setValue("No matched transactions yet.");
  }

  for(var col=1;col<=14;col++)dashSheet.autoResizeColumn(col);
  SpreadsheetApp.getActiveSpreadsheet().toast(
    "✅ Matched: "+matched.length+" | Extra: "+extraInBooks.length+" | Missing: "+missingInBooks.length,
    "Reconciliation Done",8
  );
}

// ============================================================
// SUPABASE SYNC
// ============================================================
function setupAutoSync(){
  var triggers=ScriptApp.getProjectTriggers();
  for(var i=0;i<triggers.length;i++)ScriptApp.deleteTrigger(triggers[i]);
  ScriptApp.newTrigger("syncAllTables").timeBased().everyHours(6).create();
  syncAllTables();
  SpreadsheetApp.getActiveSpreadsheet().toast("✅ Auto-sync 6hr enabled!","Done",10);
}

function syncAllTables(){
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var tables=Object.keys(TABLE_MAP);
  for(var i=0;i<tables.length;i++){
    try{syncTable(ss,tables[i],TABLE_MAP[tables[i]]);}
    catch(e){Logger.log("ERROR "+tables[i]+": "+e.message);}
  }
  Logger.log("=== SYNC DONE === "+new Date().toLocaleString());
}

function applySign(num,row){
  if(isNaN(num))return num;
  var t=String(row["record_type"]||row["txn_type"]||row["second_type"]||"").toLowerCase().trim().replace(/\s/g,"");
  if(NEGATIVE_TYPES.indexOf(t)!==-1)return -Math.abs(num);
  if(POSITIVE_TYPES.indexOf(t)!==-1)return Math.abs(num);
  return num;
}

function syncTable(ss,tableName,sheetName){
  var rows=fetchAllRows(tableName);
  if(!rows||rows.length===0)return 0;
  var am={},pm={},lam={},ldm={},mm={};
  if(tableName==="consolidated_financials"){am=buildAccountsMap();pm=buildPaymentAccountMap(am);lam=buildLineMap("accountref");ldm=buildLineMap("description");mm=buildMasterLineMap();}
  if(tableName==="bill_payments"||tableName==="bills"||tableName==="invoices")mm=buildMasterLineMap();
  var ah=Object.keys(rows[0]);var headers=[];
  for(var i=0;i<ah.length;i++){if(EXCLUDE_COLUMNS.indexOf(ah[i])===-1)headers.push(ah[i]);}
  headers.splice(1,0,"Pay Name");headers.push("Payment Account","Account","Description");
  var dataRows=[];
  for(var r=0;r<rows.length;r++){
    var row=rows[r];
    var txnId=String(row["txn_id"]||row["Id"]||row["id"]||"").trim();
    var lv=row["Line"]||row["line"]||row["line_items"];
    var dA=extractAccountRefFromLine(lv),dD=extractDescriptionFromLine(lv);
    var lD=resolveViaLinkedTxn(lv,mm);
    var fA=dA||lD.accountref||"",fD=dD||lD.description||"";
    var rd=[];
    for(var c=0;c<headers.length;c++){
      var h=headers[c];
      if(h==="Pay Name")rd.push(extractNameFromRaw(row["customer_ref"])||extractNameFromRaw(row["vendor_ref"])||"");
      else if(h==="Payment Account")rd.push(tableName==="consolidated_financials"?resolvePaymentAccount(row,pm,am):"");
      else if(h==="Account"){if(tableName==="consolidated_financials"){var ca=lam[txnId]||"";if(!ca){var cl=resolveViaLinkedTxn(row["line_items"],mm);ca=cl.accountref||"";}rd.push(ca);}else rd.push(fA);}
      else if(h==="Description"){if(tableName==="consolidated_financials"){var cd=ldm[txnId]||"";if(!cd){var cl2=resolveViaLinkedTxn(row["line_items"],mm);cd=cl2.description||"";}rd.push(cd);}else rd.push(fD);}
      else rd.push(formatValue(h,row[h]));
    }
    dataRows.push(rd);
  }
  var sheet=ss.getSheetByName(sheetName)||ss.insertSheet(sheetName);
  sheet.clearContents();sheet.clearFormats();
  sheet.getRange(1,1,dataRows.length+1,headers.length).setNumberFormat("@").setValues([headers].concat(dataRows));
  var ai=headers.indexOf("total_amt");
  if(ai>=0&&dataRows.length>0){
    var av=[];for(var i=0;i<dataRows.length;i++){var n=parseFloat(rows[i]["total_amt"]);av.push([isNaN(n)?"":applySign(n,rows[i])]);}
    sheet.getRange(2,ai+1,dataRows.length,1).setNumberFormat("0.00").setValues(av);
  }
  sheet.getRange(1,1,1,headers.length).setFontWeight("bold").setBackground("#4A90D9").setFontColor("#FFFFFF").setNumberFormat("@");
  sheet.setFrozenRows(1);
  for(var col=1;col<=headers.length;col++)sheet.autoResizeColumn(col);
  sheet.getRange(1,1).setNote("Last synced: "+new Date().toLocaleString());
  return rows.length;
}

function buildMasterLineMap(){
  var map={};
  var src=["bills","invoices","payments","deposits","purchases","sales_receipts","refund_receipts","journal_entries","credit_memos","estimates","bill_payments"];
  for(var s=0;s<src.length;s++){
    try{
      var resp=UrlFetchApp.fetch(SUPABASE_URL+"/rest/v1/"+src[s]+"?select=Id,Line&limit=5000",{method:"GET",headers:{"apikey":SUPABASE_KEY,"Authorization":"Bearer "+SUPABASE_KEY},muteHttpExceptions:true});
      if(resp.getResponseCode()!==200)continue;
      var rows=JSON.parse(resp.getContentText());
      for(var r=0;r<rows.length;r++){var id=String(rows[r]["Id"]||rows[r]["id"]||"").trim();if(!id)continue;map[src[s]+":"+id]={accountref:extractAccountRefFromLine(rows[r]["Line"]),description:extractDescriptionFromLine(rows[r]["Line"])};}
    }catch(e){Logger.log("WARN master "+src[s]+": "+e.message);}
  }
  return map;
}

function getLinkedTxns(lv){
  if(!lv)return[];var arr=lv;
  if(typeof lv==="string"){try{arr=JSON.parse(lv);}catch(e){return[];}}
  if(!Array.isArray(arr))arr=[arr];
  var linked=[];
  for(var i=0;i<arr.length;i++){var line=arr[i];if(!line||typeof line!=="object")continue;var la=line.LinkedTxn;if(!Array.isArray(la))continue;for(var j=0;j<la.length;j++){var lnk=la[j];if(!lnk||!lnk.TxnId||!lnk.TxnType)continue;var t=String(lnk.TxnType).toLowerCase().replace(/\s/g,"");var tbl=TXNTYPE_TO_TABLE[t]||null;linked.push({txnId:String(lnk.TxnId).trim(),tableKey:tbl?(tbl+":"+String(lnk.TxnId).trim()):null});}}
  return linked;
}

function resolveViaLinkedTxn(lv,mm){
  var res={accountref:"",description:""};if(!lv||!mm)return res;
  var lt=getLinkedTxns(lv);var ar=[],ds=[];
  for(var i=0;i<lt.length;i++){var lnk=lt[i];if(!lnk.tableKey)continue;var data=mm[lnk.tableKey];if(!data)continue;if(data.accountref&&ar.indexOf(data.accountref)===-1)ar.push(data.accountref);if(data.description&&ds.indexOf(data.description)===-1)ds.push(data.description);}
  res.accountref=ar.join("; ");res.description=ds.join("; ");return res;
}

function buildLineMap(type){
  var map={};
  var src=[{table:"deposits",lf:"Line"},{table:"payments",lf:"Line"},{table:"purchases",lf:"Line"},{table:"bills",lf:"Line"},{table:"bill_payments",lf:"Line"},{table:"sales_receipts",lf:"Line"},{table:"refund_receipts",lf:"Line"},{table:"invoices",lf:"Line"}];
  for(var s=0;s<src.length;s++){try{var resp=UrlFetchApp.fetch(SUPABASE_URL+"/rest/v1/"+src[s].table+"?select=Id,"+src[s].lf+"&limit=5000",{method:"GET",headers:{"apikey":SUPABASE_KEY,"Authorization":"Bearer "+SUPABASE_KEY},muteHttpExceptions:true});if(resp.getResponseCode()!==200)continue;var rows=JSON.parse(resp.getContentText());for(var r=0;r<rows.length;r++){var id=String(rows[r]["Id"]||rows[r]["id"]||"").trim();if(!id)continue;var val=type==="accountref"?extractAccountRefFromLine(rows[r][src[s].lf]):extractDescriptionFromLine(rows[r][src[s].lf]);if(val&&!map[id])map[id]=val;}}catch(e){}}
  try{var r2=UrlFetchApp.fetch(SUPABASE_URL+"/rest/v1/consolidated_financials?select=txn_id,line_items&limit=5000",{method:"GET",headers:{"apikey":SUPABASE_KEY,"Authorization":"Bearer "+SUPABASE_KEY},muteHttpExceptions:true});if(r2.getResponseCode()===200){var rw=JSON.parse(r2.getContentText());for(var i=0;i<rw.length;i++){var id2=String(rw[i]["txn_id"]||"").trim();if(!id2)continue;var v2=type==="accountref"?extractAccountRefFromLine(rw[i]["line_items"]):extractDescriptionFromLine(rw[i]["line_items"]);if(v2&&!map[id2])map[id2]=v2;}}}catch(e){}
  return map;
}

function extractAccountRefFromLine(lv){
  if(!lv)return"";var arr=lv;
  if(typeof lv==="string"){var t=lv.trim();if(!t.startsWith("[")&&!t.startsWith("{"))return"";try{arr=JSON.parse(lv);}catch(e){return"";}}
  if(typeof arr==="object"&&!Array.isArray(arr))arr=[arr];if(!Array.isArray(arr))return"";
  var names=[];
  for(var i=0;i<arr.length;i++){
    var line=arr[i];if(!line||typeof line!=="object")continue;if(line.DetailType==="SubTotalLineDetail")continue;
    if(line.DepositLineDetail&&line.DepositLineDetail.AccountRef&&line.DepositLineDetail.AccountRef.name){names.push(String(line.DepositLineDetail.AccountRef.name));continue;}
    if(line.AccountBasedExpenseLineDetail&&line.AccountBasedExpenseLineDetail.AccountRef&&line.AccountBasedExpenseLineDetail.AccountRef.name){names.push(String(line.AccountBasedExpenseLineDetail.AccountRef.name));continue;}
    if(line.ItemBasedExpenseLineDetail&&line.ItemBasedExpenseLineDetail.ItemRef&&line.ItemBasedExpenseLineDetail.ItemRef.name){names.push(String(line.ItemBasedExpenseLineDetail.ItemRef.name));continue;}
    if(line.SalesItemLineDetail&&line.SalesItemLineDetail.ItemRef&&line.SalesItemLineDetail.ItemRef.name){names.push(String(line.SalesItemLineDetail.ItemRef.name));continue;}
    if(line.JournalEntryLineDetail&&line.JournalEntryLineDetail.AccountRef&&line.JournalEntryLineDetail.AccountRef.name){names.push(String(line.JournalEntryLineDetail.AccountRef.name));continue;}
    var keys=Object.keys(line);for(var k=0;k<keys.length;k++){var det=line[keys[k]];if(det&&typeof det==="object"){if(det.AccountRef&&det.AccountRef.name){names.push(String(det.AccountRef.name));break;}if(det.ItemRef&&det.ItemRef.name){names.push(String(det.ItemRef.name));break;}}}
  }
  var u=[];for(var n=0;n<names.length;n++){if(u.indexOf(names[n])===-1)u.push(names[n]);}return u.join("; ");
}

function extractDescriptionFromLine(lv){
  if(!lv)return"";var arr=lv;
  if(typeof lv==="string"){var t=lv.trim();if(!t.startsWith("[")&&!t.startsWith("{"))return"";try{arr=JSON.parse(lv);}catch(e){return"";}}
  if(typeof arr==="object"&&!Array.isArray(arr))arr=[arr];if(!Array.isArray(arr))return"";
  var ds=[];for(var i=0;i<arr.length;i++){var line=arr[i];if(!line||typeof line!=="object")continue;if(line.DetailType==="SubTotalLineDetail")continue;if(line.Description&&String(line.Description).trim()!=="")ds.push(String(line.Description).trim());}
  var u=[];for(var d=0;d<ds.length;d++){if(u.indexOf(ds[d])===-1)u.push(ds[d]);}return u.join("; ");
}

function buildAccountsMap(){
  var map={};
  try{var resp=UrlFetchApp.fetch(SUPABASE_URL+"/rest/v1/accounts?select=Id,Name&limit=5000",{method:"GET",headers:{"apikey":SUPABASE_KEY,"Authorization":"Bearer "+SUPABASE_KEY},muteHttpExceptions:true});if(resp.getResponseCode()===200){var rows=JSON.parse(resp.getContentText());for(var i=0;i<rows.length;i++){var id=String(rows[i]["Id"]||rows[i]["id"]||"").trim();var name=String(rows[i]["Name"]||rows[i]["name"]||"").trim();if(id&&name)map[id]=name;}}}catch(e){}
  return map;
}

function buildPaymentAccountMap(am){
  var map={};
  var src=[{table:"deposits",field:"DepositToAccountRef"},{table:"payments",field:"DepositToAccountRef"},{table:"purchases",field:"AccountRef"},{table:"sales_receipts",field:"DepositToAccountRef"},{table:"refund_receipts",field:"DepositToAccountRef"}];
  for(var s=0;s<src.length;s++){try{var resp=UrlFetchApp.fetch(SUPABASE_URL+"/rest/v1/"+src[s].table+"?select=Id,"+src[s].field+"&limit=5000",{method:"GET",headers:{"apikey":SUPABASE_KEY,"Authorization":"Bearer "+SUPABASE_KEY},muteHttpExceptions:true});if(resp.getResponseCode()!==200)continue;var rows=JSON.parse(resp.getContentText());for(var r=0;r<rows.length;r++){var id=String(rows[r]["Id"]||rows[r]["id"]||"").trim();if(!id)continue;var name=resolveRefName(rows[r][src[s].field],am);if(name)map[id]=name;}}catch(e){}}
  return map;
}

function resolveRefName(val,am){
  if(!val)return"";var obj=val;
  if(typeof val==="string"&&val.trim().startsWith("{")){try{obj=JSON.parse(val);}catch(e){return String(val);}}
  if(typeof obj==="object"&&obj!==null){if(obj.name&&String(obj.name).trim()!=="")return String(obj.name).trim();if(obj.value&&am){var id=String(obj.value).trim();return am[id]||id;}}
  return String(val);
}

function resolvePaymentAccount(row,pm,am){
  var t=String(row["record_type"]||row["txn_type"]||row["second_type"]||"").toLowerCase().trim();
  var id=String(row["txn_id"]||row["id"]||"").trim();
  if(t==="billpayment")return extractPaymentAccountName(row["credit_card_payment"])||extractPaymentAccountName(row["check_payment"])||"";
  if(pm&&id&&pm[id])return pm[id];
  return resolveRefName(row["DepositToAccountRef"],am)||resolveRefName(row["deposit_to_account_ref"],am)||resolveRefName(row["AccountRef"],am)||resolveRefName(row["account_ref"],am)||extractPaymentAccountName(row["credit_card_payment"])||extractPaymentAccountName(row["check_payment"])||"";
}

function extractPaymentAccountName(val){
  if(!val)return"";var obj=val;
  if(typeof val==="string"&&val.trim().startsWith("{")){try{obj=JSON.parse(val);}catch(e){return"";}}
  if(typeof obj!=="object"||obj===null)return"";
  if(obj.CCAccountRef&&obj.CCAccountRef.name)return String(obj.CCAccountRef.name);
  if(obj.BankAccountRef&&obj.BankAccountRef.name)return String(obj.BankAccountRef.name);
  var keys=Object.keys(obj);for(var i=0;i<keys.length;i++){var n=obj[keys[i]];if(typeof n==="object"&&n!==null&&n.name)return String(n.name);}
  return"";
}

function extractNameFromRaw(val){
  if(!val)return"";
  if(typeof val==="object"&&!Array.isArray(val))return extractName(val);
  if(typeof val==="string"&&val.trim().startsWith("{")){try{return extractName(JSON.parse(val));}catch(e){return val;}}
  return String(val);
}

function formatValue(col,val){
  if(val===null||val===undefined)return"";
  if(col==="total_amt"){if(typeof val==="number")return String(val);return String(parseFloat(val)||"");}
  if(typeof val==="object"&&!Array.isArray(val))return extractName(val);
  if(Array.isArray(val))return extractAmounts(val);
  if(typeof val==="string"&&(val.trim().startsWith("{")||val.trim().startsWith("["))){try{var p=JSON.parse(val);if(typeof p==="object"&&!Array.isArray(p))return extractName(p);if(Array.isArray(p))return extractAmounts(p);}catch(e){return val;}}
  return val;
}

function extractName(obj){
  if(!obj)return"";
  if(obj.name!==undefined&&obj.name!==null)return String(obj.name);
  if(obj.value!==undefined&&obj.value!==null)return String(obj.value);
  return JSON.stringify(obj);
}

function extractAmounts(arr){
  var amounts=[];
  for(var i=0;i<arr.length;i++){var item=arr[i];if(typeof item==="object"&&item!==null){if(item.Amount!==undefined)amounts.push(item.Amount);else if(item.amount!==undefined)amounts.push(item.amount);}}
  return amounts.length>0?amounts.join(", "):JSON.stringify(arr);
}

function fetchAllRows(tableName){
  var allRows=[],offset=0,hasMore=true;
  while(hasMore){
    var url=SUPABASE_URL+"/rest/v1/"+tableName+"?select=*&limit="+PAGE_SIZE+"&offset="+offset;
    var resp=UrlFetchApp.fetch(url,{method:"GET",headers:{"apikey":SUPABASE_KEY,"Authorization":"Bearer "+SUPABASE_KEY,"Content-Type":"application/json"},muteHttpExceptions:true});
    var code=resp.getResponseCode();if(code!==200)throw new Error("HTTP "+code);
    var batch=JSON.parse(resp.getContentText());
    allRows=allRows.concat(batch);
    if(batch.length<PAGE_SIZE){hasMore=false;}else{offset+=PAGE_SIZE;}
  }
  return allRows;
}
