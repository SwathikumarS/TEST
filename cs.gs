// === CONFIG ===
const SPREADSHEET_ID    = '1YeKz2a7Q2BugIzMljA2f1hfiZ0f0FkXrkiaDRAj0La4';
const SHEET_NAME        = 'Couriers';
const TRACKING_SHEET    = 'Tracking';
const STATUS_LOG_SHEET  = 'Status Log';
const MERCHANT_KEY      = 'oFsOGp';
const SALT              = 'MriTXv7syPM4IH6zCy4KvR2nuewkHXr9';
const BLOGGER_FORM_URL  = 'https://mmorder.blogspot.com/p/pay.html';
// Update this with your latest Deployment URL if needed
// Update this with your latest Deployment URL if needed
const SCRIPT_WEBAPP_URL = ScriptApp.getService().getUrl();


/** JSON / JSONP helper */
function _serve(data, callback) {
  const payload = JSON.stringify(data);
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + payload + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(payload)
    .setMimeType(ContentService.MimeType.JSON);
}

/** ===== Robust Date Parsers ===== */
function _parseSheetTimestampToDate(ts) {
  if (!ts) return null;
  if (ts instanceof Date && !isNaN(ts)) return ts;
  if (typeof ts === 'number') {
    var ms = Math.round((ts - 25569) * 86400 * 1000);
    var d  = new Date(ms);
    return isNaN(d) ? null : d;
  }
  ts = String(ts).trim();
  // Support DD/MM/YYYY HH:mm:ss, DD-MM-YYYY, YYYY-MM-DD
  // Regex for DD/MM/YYYY or DD-MM-YYYY
  var m = ts.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) {
    var d  = +m[1], mo = +m[2]-1, y = +m[3]; if (y < 100) y += 2000;
    var hh = +(m[4]||0), mm = +(m[5]||0), ss = +(m[6]||0);
    var out = new Date(y, mo, d, hh, mm, ss);
    return isNaN(out) ? null : out;
  }
  // Fallback for ISO YYYY-MM-DD
  var iso = ts.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$/);
  if (iso) {
     var y = +iso[1], mo = +iso[2]-1, d = +iso[3];
     var hh = +(iso[4]||0), mm = +(iso[5]||0), ss = +(iso[6]||0);
     return new Date(y, mo, d, hh, mm, ss);
  }
  
  var d2 = new Date(ts);
  return isNaN(d2) ? null : d2;
}

function _parseDispatchCell(v) {
  if (v === '' || v === null || v === undefined) return null;
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number') {
    if (v > 10000000000) { 
      var dEpoch = new Date(v);
      return isNaN(dEpoch) ? null : dEpoch;
    }
    var ms = Math.round((v - 25569) * 86400 * 1000); 
    var d  = new Date(ms);
    return isNaN(d) ? null : d;
  }
  var s = String(v).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/); 
  if (m) {
    var d1 = new Date(+m[1], +m[2]-1, +m[3], 0, 0, 0);
    return isNaN(d1) ? null : d1;
  }
  m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/); 
  if (m) {
    var d2 = new Date(+m[3], +m[2]-1, +m[1], 0, 0, 0);
    return isNaN(d2) ? null : d2;
  }
  var d3 = new Date(s); 
  return isNaN(d3) ? null : d3;
}

/** 
 * SETUP FUNCTION: Run this ONCE manually to create the Mapping Sheet 
 */
function setupUPIMapping() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('UPI Mapping');
  if (!sheet) {
    sheet = ss.insertSheet('UPI Mapping');
  } else {
    sheet.clear();
  }
  
  var headers = [['UPI Handle (vpa suffix)', 'App Name']];
  var data = [
    // GPay
    ['okaxis', 'GPay (UPI)'], ['okicici', 'GPay (UPI)'], ['oksbi', 'GPay (UPI)'], ['okhdfc', 'GPay (UPI)'],
    ['okhdfcbank', 'GPay (UPI)'], ['okbank', 'GPay (UPI)'],
    // PhonePe
    ['ybl', 'PhonePe (UPI)'], ['ibl', 'PhonePe (UPI)'], ['axl', 'PhonePe (UPI)'], 
    // Paytm
    ['paytm', 'Paytm (UPI)'], ['ptyes', 'Paytm (UPI)'], ['ptaxis', 'Paytm (UPI)'], 
    ['pticici', 'Paytm (UPI)'], ['pthdfc', 'Paytm (UPI)'], ['ptsbi', 'Paytm (UPI)'],
    // Amazon Pay
    ['apl', 'Amazon Pay (UPI)'], ['yapl', 'Amazon Pay (UPI)'], ['rapl', 'Amazon Pay (UPI)'],
    // WhatsApp Pay
    ['waaxis', 'WhatsApp (UPI)'], ['wahdfc', 'WhatsApp (UPI)'], ['waicici', 'WhatsApp (UPI)'], ['wasbi', 'WhatsApp (UPI)'],
    // BHIM
    ['upi', 'BHIM (UPI)'], ['bhim', 'BHIM (UPI)'],
    // Fintech Apps
    ['cred', 'Cred (UPI)'], ['yescred', 'Cred (UPI)'], ['yescurie', 'Cred (UPI)'],
    ['sliceaxis', 'Slice (UPI)'], ['slicepay', 'Slice (UPI)'], ['slc', 'Slice (UPI)'],
    ['fam', 'Fampay (UPI)'], ['yesfam', 'Fampay (UPI)'],
    ['jupiteraxis', 'Jupiter (UPI)'],
    ['bpunity', 'BharatPe (UPI)'],
    ['pz', 'Payzapp (UPI)'],
    ['zoicici', 'Zomato (UPI)'],
    ['trans', 'Cheq (UPI)'],
    ['payu', 'Citrus (UPI)'],
    ['yespay', 'YesPay (UPI)'],
    ['yespop', 'POPClub (UPI)'],
    ['shriramhdfcbank', 'Shriram One (UPI)'],
    ['inhdfc', 'IND Money (UPI)'],
    ['seyes', 'Salary Se (UPI)'],
    ['timecosmos', 'Timepay (UPI)'],
    ['abcdicici', 'Aditya Birla (UPI)'],
    ['mboi', 'BOI Neo (UPI)'],
    ['freecharge', 'Freecharge (UPI)'],
    ['ikwik', 'MobiKwik (UPI)'],
    ['pingpay', 'Samsung Pay (UPI)'],
    // Major Banks
    ['icici', 'ICICI Bank (UPI)'], ['axis', 'Axis Bank (UPI)'], ['axisbank', 'Axis Bank (UPI)'],
    ['hdfc', 'HDFC Bank (UPI)'], ['hdfcbank', 'HDFC Bank (UPI)'],
    ['sbi', 'SBI (UPI)'], 
    ['kotak', 'Kotak Bank (UPI)'], ['kmbl', 'Kotak Bank (UPI)'], ['kotak811', 'Kotak 811 (UPI)'],
    ['pnb', 'Punjab National Bank (UPI)'],
    ['boi', 'Bank of India (UPI)'],
    ['cnrb', 'Canara Bank (UPI)'],
    ['barodampay', 'Bank of Baroda (UPI)'], ['barodapay', 'Bank of Baroda (UPI)'],
    ['centralbank', 'Central Bank of India (UPI)'],
    ['mahab', 'Maharashtra Bank (UPI)'],
    ['indus', 'IndusInd Bank (UPI)'],
    ['jkb', 'Jammu & Kashmir Bank (UPI)'],
    ['dlb', 'Delhi Bank (UPI)'],
    // Payment Banks
    ['airtel', 'Airtel Payments Bank (UPI)'],
    ['jio', 'Jio Payments Bank (UPI)']
  ];
  
  sheet.getRange(1, 1, 1, 2).setValues(headers).setFontWeight('bold');
  sheet.getRange(2, 1, data.length, 2).setValues(data);
  sheet.autoResizeColumns(1, 2);
}

/** Helper: Identify App from VPA Handle using Sheet Lookup (Optimized) */
function _inferUPIApp(vpa, mappingData) {
  if (!vpa || !vpa.includes('@')) return '';
  var handle = (vpa.split('@')[1] || '').toLowerCase();
  
  // Use provided mapping data if available to avoid opening sheet
  if (mappingData && mappingData.length) {
      for (var i = 0; i < mappingData.length; i++) {
            var rowHandle = String(mappingData[i][0]).toLowerCase().trim();
            if (rowHandle === handle) return String(mappingData[i][1]);
      }
  } else {
      // Fallback: Open Sheet (Slow)
      try {
        var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        var sheet = ss.getSheetByName('UPI Mapping');
        if (sheet) {
            var data = sheet.getDataRange().getValues();
            for (var i = 1; i < data.length; i++) {
                var rowHandle = String(data[i][0]).toLowerCase().trim();
                if (rowHandle === handle) return String(data[i][1]);
            }
        }
      } catch(e) { }
  }

  // Fallback Hardcoded
  if (['okaxis','okicici','oksbi','okhdfc'].indexOf(handle) > -1) return 'GPay (UPI)';
  if (['ybl','ibl','axl'].indexOf(handle) > -1) return 'PhonePe (UPI)';
  if (handle.indexOf('paytm') > -1 || ['ptyes','ptaxis','pticici'].indexOf(handle) > -1) return 'Paytm (UPI)';
  if (['apl','yapl','rapl'].indexOf(handle) > -1) return 'Amazon Pay (UPI)';
  return null;
}

function _getAppName(mode, vpa, mappingData) {
  var m = (mode || '').toUpperCase();
  if (m === 'CC' || m === 'CREDITCARD') return 'Credit Card';
  if (m === 'DC' || m === 'DEBITCARD')  return 'Debit Card';
  if (m === 'NB' || m === 'NETBANKING') return 'Net Banking';
  if (m === 'WALLET') return 'Wallet';
  if (m === 'CASH')   return 'Cash Card';
  if (m === 'EMI')    return 'EMI';
  if (m === 'UPI') {
    if (vpa && vpa.includes('@')) {
      var detected = _inferUPIApp(vpa, mappingData);
      if (detected) return detected;
      return 'UPI (@' + (vpa.split('@')[1] || '').toLowerCase() + ')';
    }
    return 'UPI';
  }
  return m;
}

function _getUPILogo(vpa, mappingData) {
  if (!vpa || !vpa.includes('@')) return '';
  var handle = (vpa.split('@')[1] || '').toLowerCase();
  
  if (mappingData && mappingData.length) {
      for (var i = 0; i < mappingData.length; i++) {
            var rowHandle = String(mappingData[i][0]).toLowerCase().trim();
            if (rowHandle === handle) return String(mappingData[i][2] || ''); // Col 3 is Logo
      }
  }
  return '';
}

/** HELPER: Log Transaction to Sheets (Extracted to fix braces/syntax error) */
function _logTransaction(txnid, status, ts, payAppRaw, vpa, appName, payuApp, bankRef, e) {
  var ss        = SpreadsheetApp.openById(SPREADSHEET_ID);
  var mainSheet = ss.getSheetByName(SHEET_NAME);
  var logSheet  = ss.getSheetByName(STATUS_LOG_SHEET);
  var data      = mainSheet.getDataRange().getValues();
  var recName = '', orderAmt = '';
  var rowToUpdate = 0;

  for (var i = 1; i < data.length; i++) {
    if ((data[i][14]||'').toString().trim() === txnid) {
      rowToUpdate = i + 1;
      recName  = data[i][1];
      orderAmt = data[i][10];
      break;
    }
  }

  // Update Main Sheet
  if (rowToUpdate > 0) {
    mainSheet.getRange(rowToUpdate, 14).setValue('Paid');
    mainSheet.getRange(rowToUpdate, 17).setValue('success');
    mainSheet.getRange(rowToUpdate, 18).setValue(appName);
  }

  // --- Status Log Logic ---
  var existingTxns = logSheet.getRange("B2:B" + (logSheet.getLastRow()||2)).getValues().flat();
  var dupIndex = existingTxns.indexOf(txnid);

  // FETCH LOGO
  var logoUrl = '';
  try {
     var upiSheet = ss.getSheetByName('UPI Mapping');
     if(upiSheet) {
         var mapData = upiSheet.getDataRange().getValues(); // Read A:C
         logoUrl = _getUPILogo(vpa, mapData);
     }
  } catch(e) {}


  if (dupIndex !== -1) {
      // DUPLICATE FOUND. Backfill missing PayU App OR Logo
      var rowNum = dupIndex + 2; 
      if (payuApp) {
         var currentVal = logSheet.getRange(rowNum, 10).getValue();
         if (!currentVal) logSheet.getRange(rowNum, 10).setValue(payuApp);
      }
      // Update Logo if missing
      if (logoUrl) {
          var currentLogo = logSheet.getRange(rowNum, 11).getValue();
          if (!currentLogo) logSheet.getRange(rowNum, 11).setValue(logoUrl);
      }
  } else {
      // NEW ENTRY
      // Ensure 11 columns
      if (logSheet.getMaxColumns() < 11) {
        logSheet.insertColumnsAfter(logSheet.getMaxColumns(), 11 - logSheet.getMaxColumns());
        var currentHeaders = logSheet.getRange(1,1,1,logSheet.getLastColumn()).getValues()[0];
        if (currentHeaders.length < 11 || currentHeaders[10] === '') {
             logSheet.getRange(1,1,1,11).setValues([["Time","TxnID","Status","Name","Amount","Mode","UPI ID","Bank Ref","App Name","PayU App", "App Logo"]]);
        }
      }
      logSheet.insertRowBefore(2);
      logSheet.getRange(2,1,1,11).setValues([[ ts, txnid, status, recName, orderAmt, payAppRaw, vpa, bankRef, appName, payuApp, logoUrl ]]);
      logSheet.getRange("A2:A").setNumberFormat("@");
      logSheet.getRange("E2:E").setNumberFormat("0.00");
  }
} // End _logTransaction

/** BACKFILL SCRIPT */
function backfillLogos() {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var logSheet = ss.getSheetByName(STATUS_LOG_SHEET);
    var upiSheet = ss.getSheetByName('UPI Mapping');
    
    if(!logSheet || !upiSheet) return "Sheets not found";
    
    // Read Mappings
    var mapData = upiSheet.getDataRange().getValues(); // A:C
    
    // Read Logs
    var lastRow = logSheet.getLastRow();
    if(lastRow < 2) return "No logs";
    
    // Ensure Col K exists
    if (logSheet.getMaxColumns() < 11) {
        logSheet.insertColumnsAfter(logSheet.getMaxColumns(), 11 - logSheet.getMaxColumns());
        logSheet.getRange(1, 11).setValue("App Logo");
    }
    
    var data = logSheet.getRange(2, 1, lastRow - 1, 11).getValues(); // Read A:K
    var updates = [];
    
    for(var i=0; i<data.length; i++) {
        var row = data[i];
        var vpa = String(row[6] || ''); // Col G
        var currentLogo = row[10]; // Col K (Index 10)
        
        if(!currentLogo && vpa && vpa.includes('@')) {
            var logo = _getUPILogo(vpa, mapData);
            if(logo) {
                updates.push({row: i+2, col: 11, val: logo});
            }
        }
    }
    
    // Apply updates
    updates.forEach(function(u) {
        logSheet.getRange(u.row, u.col).setValue(u.val);
    });
    
    return "Updated " + updates.length + " rows.";
}

/** GET entrypoint */
function doGet(e) {
  try {
    if (e.parameter.action === 'payu') return handlePayURedirect(e);
    if (e.parameter.txnid && e.parameter.status) return handlePayUResponse(e);
    if (e.parameter.txnid && !e.parameter.status) return lookupLink(e);
    
    // Serve Notification Page
    if (e.parameter.page === 'notification') {
      return HtmlService.createHtmlOutputFromFile('Notification')
          .setTitle('CMS VOICE')
          .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
          .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }

    // One-click Setup
    if (e.parameter.action === 'setupMapping') {
      setupUPIMapping();
      return _serve({ success: true, message: "UPI Mapping Sheet Created with 40+ Handles!" });
    }

    if (e.parameter.action === 'txnDetails') {
      const txnId = (e.parameter.txnId || '').trim();
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName('Status Log');
      if (!sheet) return ContentService.createTextOutput(JSON.stringify({error: "Sheet 'Status Log' not found"})).setMimeType(ContentService.MimeType.JSON);
    
      const data = sheet.getDataRange().getValues();
      if (data.length < 2) return ContentService.createTextOutput(JSON.stringify({error: "Log is empty"})).setMimeType(ContentService.MimeType.JSON);

      const headers = data[0].map(function(h) { return String(h).toLowerCase().trim(); });
      let txnCol = headers.indexOf('txnid');
      if (txnCol === -1) txnCol = headers.indexOf('txn id');
      if (txnCol === -1) txnCol = 1; // Fallback to Index 1
      
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][txnCol]).trim() === txnId) {
          const row = data[i];
          const obj = {
            'Payment Time': row[0],
            'Txn ID':       row[1],
            'Status':       row[2],
            'Payer Name':   row[3],
            'Amount':       row[4],
            'Payment mode': row[5],
            'UPI ID (VPA)': row[6],
            'Bank Ref No.': row[7],
            'APP used':     row[8],
            'PayU App':     row[9] || '',
            'App Logo':     row[10] || ''
          };
          return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
        }
      }
      return ContentService.createTextOutput(JSON.stringify({error: 'Transaction ID not found: ' + txnId})).setMimeType(ContentService.MimeType.JSON);
    }

    switch (e.parameter.action) {
      case 'tracking':        return handleTracking(e);
      case 'getTrackingMap':  return handleTrackingMap(e);
      case 'getUPIMap':       return handleUPIMap(e);
      case 'search':          return handleSearch(e);
      case 'edit':            return handleEdit(e.parameter);
      case 'delete':          return handleDelete(e.parameter);
      case 'metrics':         return handleMetrics(e);
      case 'getLatestPayments': return handleLatestPayments(e);
      case 'saveSubscription': return handleSaveSubscription(e);
      case 'saveNtfyTopic':    return handleSaveNtfyTopic(e);
      case 'testPushNotification': return handleTestPushNotification(e);
      case 'sendOtp':          return handleSendOtp(e);
      case 'verifyOtp':        return handleVerifyOtp(e);
    }
    return ContentService.createTextOutput("No valid parameters.").setMimeType(ContentService.MimeType.TEXT);
  } catch (err) {
    return _serve({ error: 'doGet error: ' + err.message, stack: String(err.stack || '') });
  }
}

/** POST entrypoint */
function doPost(e) {
  try {
    var payload = {};
    if (e.parameter && e.parameter.txnid) payload = e.parameter;
    else { try { payload = JSON.parse(e.postData.contents); } catch(ex){} }
    
    if (payload.txnid && (payload.status || payload.command)) {
       var verified = checkPayUStatus(payload.txnid);
       if (verified && verified.status) {
         e.parameter = e.parameter || {};
         e.parameter.txnid = payload.txnid;
         e.parameter.status = verified.status;
         e.parameter.addedon = verified.addedon;
         e.parameter.amount = payload.amount || verified.amt;
         e.parameter.mode = verified.mode;
         e.parameter.field3 = verified.field3;
         e.parameter.bank_ref_num = verified.bank_ref_num;
       }
       return handlePayUResponse(e);
    }
    if (payload.action === 'edit') return handleEdit(payload);
    if (payload.action === 'saveSubscription' || (e.postData && e.postData.contents.includes('endpoint'))) {
      return handleSaveSubscription({parameter: {action: 'saveSubscription'}, postData: e.postData});
    }
    // Specific check for ntfy topic save
    if (payload.action === 'saveNtfyTopic' || (e.postData && e.postData.contents.includes('"topic"'))) {
      return handleSaveNtfyTopic({postData: e.postData});
    }
    if (payload.action === 'testPushNotification') {
      return handleTestPushNotification({postData: e.postData});
    }
    if (payload.action === 'testPushNotification') {
      return handleTestPushNotification({postData: e.postData});
    }
    if (payload.action === 'sendOtp') return handleSendOtp(payload);
    if (payload.action === 'verifyOtp') return handleVerifyOtp(payload);
    return handleInsert(payload);
  } catch (err) {
    return _serve({ error: 'doPost error: ' + err.message, stack: String(err.stack || '') });
  }
}

/** 0) PayU redirect */
function handlePayURedirect(e) {
  var txnid = e.parameter.txnid, amount = e.parameter.amount, name = e.parameter.name,
      hash = e.parameter.hash, surl = e.parameter.surl, furl = e.parameter.furl;
  return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html><head><meta charset="utf-8"><title>Redirecting…</title></head><body>' +
      '<form id="payuForm" method="post" action="https://secure.payu.in/_payment" style="display:none">' +
      '<input type="hidden" name="key" value="'+MERCHANT_KEY+'">' +
      '<input type="hidden" name="txnid" value="'+txnid+'">' +
      '<input type="hidden" name="amount" value="'+amount+'">' +
      '<input type="hidden" name="productinfo" value="Order Payment">' +
      '<input type="hidden" name="firstname" value="'+name+'">' +
      '<input type="hidden" name="email" value="test@example.com">' +
      '<input type="hidden" name="phone" value="9999999999">' +
      '<input type="hidden" name="surl" value="'+surl+'">' +
      '<input type="hidden" name="furl" value="'+furl+'">' +
      '<input type="hidden" name="hash" value="'+hash+'">' +
      '<input type="hidden" name="service_provider" value="payu_paisa">' +
      '</form><script>document.getElementById("payuForm").submit();</script></body></html>'
  ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 1) PayU response (Refactored) */
function handlePayUResponse(e) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { Logger.log('Lock timeout'); }

  var status = (e.parameter.status || '').toLowerCase();
  var txnid  = (e.parameter.txnid  || '').trim();
  var amount = (e.parameter.amount || '').trim();
  var addedon= (e.parameter.addedon|| '').trim(); 
  var tz     = Session.getScriptTimeZone();
  var props  = PropertiesService.getScriptProperties();
  var ts     = props.getProperty(txnid);

  try {
     // Setup
     try {
       var upiSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('UPI Mapping');
       if (!upiSheet) setupUPIMapping();
     } catch(e) {}
     
     // Verification if needed
     if (status === 'success' && (!addedon || !e.parameter.field3)) {
        var verified = checkPayUStatus(txnid);
        if (verified && verified.status === 'success') {
           status = 'success';
           addedon = verified.addedon;
           e.parameter.mode = verified.mode;
           e.parameter.field3 = verified.field3;
           e.parameter.bank_ref_num = verified.bank_ref_num;
        }
     }

     // TS Parsing
     if (addedon) {
       ts = addedon;
       var m = addedon.match(/^(\d{4})-(\d{2})-(\d{2})\s+(\d{2}:\d{2}:\d{2})$/);
       if (m) ts = m[3] + '/' + m[2] + '/' + m[1] + ' ' + m[4];
     } else {
       if (!ts) ts = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm:ss");
     }
     if (!props.getProperty(txnid)) props.setProperty(txnid, ts);

     // Log if Success
     var logMsg = '';
     if (status === 'success') {
        try {
            var payAppRaw = (e.parameter.mode || '').toUpperCase();
            var vpa       = e.parameter.field3 || ''; 
            var appName   = _getAppName(payAppRaw, vpa);
            var bankRef   = e.parameter.bank_ref_num || '';
            var payuApp   = e.parameter.field8 || e.parameter.Field8 || e.parameter.udf8 || ''; 
            
            _logTransaction(txnid, status, ts, payAppRaw, vpa, appName, payuApp, bankRef, e);
            
            // Trigger Push Notification
            try {
               var recName = 'Customer';
               try {
                 var lookupSs = SpreadsheetApp.openById(SPREADSHEET_ID);
                 var lookupSheet = lookupSs.getSheetByName(SHEET_NAME);
                 var lookupData = lookupSheet.getRange(2, 1, Math.min(lookupSheet.getLastRow(), 150), 16).getValues();
                 for (var i=0; i<lookupData.length; i++) {
                   if (String(lookupData[i][14]) === String(txnid)) {
                     recName = lookupData[i][1] || 'Customer';
                     break;
                   }
                 }
               } catch(ex) {}
               triggerPushNotifications(txnid, amount, recName);
            } catch(pushErr) {
               Logger.log('Push trigger failed: ' + pushErr.message);
            }
        } catch(logErr) {
            logMsg = 'Warning: Logging failed (' + logErr.message + '), but Payment Successful.';
        }
     }
     
  } finally {
     lock.releaseLock();
  }

  // --- Redirect Logic ---
  // Pass details to the Store Page so it can render the receipt
  var backToStore = BLOGGER_FORM_URL + '?txnid=' + encodeURIComponent(txnid) +
                    '&status=' + status + 
                    '&amount=' + encodeURIComponent(amount) + 
                    '&time=' + encodeURIComponent(ts);

  // WhatsApp Message
  var waMsg = "✅ Payment Receipt\n" +
              "Txn ID: " + txnid + "\n" +
              "Amount: Rs. " + amount + "\n" +
              "Time: " + ts + "\n" +
              "Status: " + status.toUpperCase();
  var waUrl = "https://wa.me/?text=" + encodeURIComponent(waMsg);

  var html = '<!DOCTYPE html><html><head><base target="_top"><meta name="viewport" content="width=device-width, initial-scale=1">' +
             '<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600&display=swap" rel="stylesheet">' +
             '<style>' +
             'body { font-family: "Inter", sans-serif; text-align: center; padding: 40px; background: #f8fafc; color: #334155; }' +
             '.card { background: white; padding: 40px; border-radius: 16px; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1); max-width: 400px; margin: 0 auto; }' +
             'h1 { color: #10b981; margin-bottom: 20px; font-size: 24px; }' +
             'p { margin: 10px 0; font-size: 14px; }' +
             '.detail { font-weight: 600; color: #0f172a; }' +
             '.btn { display: inline-block; padding: 12px 24px; background: #0f172a; color: white; text-decoration: none; border-radius: 8px; font-weight: 600; margin-top: 30px; transition: background 0.2s; }' +
             '.btn:hover { background: #334155; }' +
             '.err { color: #ef4444; background: #fee2e2; padding: 10px; border-radius: 8px; font-size: 12px; margin-top: 20px; }' +
             '</style>' +
             '</head>' +
             '<body>' +
             '<div class="card">' +
             (status === 'success' ? 
               '<h1><div style="font-size:48px;margin-bottom:10px">✅</div>Payment Successful</h1>' : 
               '<h1 style="color:#ef4444"><div style="font-size:48px;margin-bottom:10px">❌</div>Payment Failed</h1>') +
               
             '<p>Transaction ID<br><span class="detail">' + txnid + '</span></p>' +
             '<p>Amount<br><span class="detail">Rs. ' + amount + '</span></p>' +
             '<p>Time<br><span class="detail">' + ts + '</span></p>' +
             '<p>Status<br><span class="detail">' + status.toUpperCase() + '</span></p>' +
             
             ((typeof logMsg !== 'undefined' && logMsg) ? '<div class="err">'+logMsg+'</div>' : '') +

             '<p style="margin-top:20px;color:#64748b;font-size:12px">Share receipt or return to app</p>' +
             '<a href="'+waUrl+'" target="_top" class="btn" style="background:#25D366">Share Receipt via WhatsApp</a>' +
             '<div style="margin-top:15px"><a href="'+backToStore+'" target="_top" style="color:#64748b;text-decoration:none;font-size:13px">Return to App</a></div>' +
             '</div>' +
             '</body></html>';
  return HtmlService.createHtmlOutput(html).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 2) Lookup tracking link */
function lookupLink(e) {
  var txnid = (e.parameter.txnid||'').trim();
  if (!txnid) return _serve({ error: 'Missing txnid' }, e.parameter.callback);
  var rows = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME).getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if ((rows[i][14]||'').toString().trim() === txnid) return _serve({ url: rows[i][15] }, e.parameter.callback);
  }
  return _serve({ error: 'Invalid txnid' }, e.parameter.callback);
}

/** Tracking endpoints */
function handleTracking(e) {
  var s    = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(TRACKING_SHEET);
  var last = s.getLastRow();
  // Return objects: { name, url, icon }
  if (last < 2) return _serve([], e.parameter.callback);
  
  // Fetch A to F (6 columns) to be safe
  var params = s.getRange(2, 1, last - 1, 6).getValues(); 
  var list = params.map(function(row) {
    if (!row[0]) return null;
    
    var icon = '';
    // Check Cols D, E, F, C for a URL that looks like an image
    // row indices: A=0, B=1, C=2, D=3, E=4, F=5
    var candidates = [row[3], row[4], row[5], row[2]]; 
    for (var i = 0; i < candidates.length; i++) {
       var val = String(candidates[i] || '').trim();
       if (val.match(/^https?:\/\/.+/i) && (val.indexOf('.png') > -1 || val.indexOf('.jpg') > -1 || val.indexOf('.jpeg') > -1 || val.indexOf('.svg') > -1 || val.indexOf('.webp') > -1 || val.indexOf('googleusercontent') > -1 || val.indexOf('drive.google.com') > -1)) {
          icon = val;
          break;
       }
    }

    return { 
      name: String(row[0]), 
      url:  String(row[1]||''), 
      icon: icon
    };
  }).filter(function(x) { return x; });
  
  return _serve(list, e.parameter.callback);
}
function handleTrackingMap(e) {
  var s    = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(TRACKING_SHEET);
  var last = s.getLastRow();
  if (last<2) return _serve({}, e.parameter.callback);
  var map = {};
  var vals = s.getRange(2,1,last-1,2).getValues();
  for (var i=0;i<vals.length;i++){ var n=vals[i][0], u=vals[i][1]; if(n) map[n]=u; }
  return _serve(map, e.parameter.callback);
}

function handleUPIMap(e) {
  var s = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('UPI Mapping');
  if(!s) return _serve([], e.parameter.callback);
  var data = s.getDataRange().getValues(); // A:C
  // Return array of { handle, name, logo }
  // Skip header
  var out = [];
  for(var i=1; i<data.length; i++) {
      out.push({
          name: String(data[i][1] || ''),
          logo: String(data[i][2] || '')
      });
  }
  return _serve(out, e.parameter.callback);
}

/** Search */
function handleSearch(e) {
  var q       = (e.parameter.q||'').toLowerCase().trim();
  var payment = (e.parameter.payment||'All');
  var start   = (e.parameter.startDate||'').trim();
  var end     = (e.parameter.endDate||'').trim();
  var offset  = parseInt(e.parameter.offset,10)||0;
  var limit   = parseInt(e.parameter.limit,10)||40;

  var sortBy  = (e.parameter.sortBy||'timestamp');    
  var order   = (e.parameter.order||'desc');          

  var sd=null, ed=null;
  if (start && end) { sd = new Date(start+'T00:00:00'); ed = new Date(end+'T23:59:59.999'); }

  var sheet  = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  var values = sheet.getDataRange().getValues(); 
  if (values.length <= 1) return _serve({ rows: [], total: 0 }, e.parameter.callback);

  var body = [];
  for (var i=1;i<values.length;i++){ body.push({ sheetRow: i+2, row: values[i] }); }

  // 1. Filter First
  var filtered = body.filter(function(item){
    var r = item.row;
    
    // Date & Payment filter
    var p = String(r[13] || '').trim();
    if (payment !== 'All' && p !== payment) return false;
    if (sd && ed) {
      // Robust Date Check
      var ts = _parseSheetTimestampToDate(r[0]);
      // If timestamp is invalid or null, skip? Or treat as match? 
      // Safest is to skip if we have a date filter active.
      if (!ts) return false;
      
      // Compare time-stripped for inclusive matching
      var tTime = ts.getTime();
      var sTime = sd.getTime();
      var eTime = ed.getTime();
      
      if (tTime < sTime || tTime > eTime) return false;
    }
    
    // Query filter (rough pass)
    if (q) {
       var rowStr = r.join(' ').toLowerCase();
       if (rowStr.indexOf(q) === -1) return false;
    }
    return true;
  });

  // 2. Score & Sort
  // Priority: 
  //  1. Customer Name STARTS WITH q (Score 100)
  //  2. Customer Name CONTAINS q (Score 50)
  //  3. Address/Other fields score lower
  if (q) {
    filtered.forEach(function(item) {
       var name = String(item.row[1] || '').toLowerCase(); // Recipient Name is index 1
       var addr = String(item.row[2] || '').toLowerCase(); // Address is index 2
       var rest = item.row.join(' ').toLowerCase();
       
       item.score = 0;
       if (name.startsWith(q)) item.score += 100;
       else if (name.indexOf(q) > -1) item.score += 50;
       
       if (addr.indexOf(q) > -1) item.score += 20;
       
       // Tie-breaker: recent dates first if scores equal
    });

    filtered.sort(function(a, b) {
       if (b.score !== a.score) return b.score - a.score; // Descending score
       // Secondary sort by date desc
       var da = _parseSheetTimestampToDate(a.row[0]) || new Date(0);
       var db = _parseSheetTimestampToDate(b.row[0]) || new Date(0);
       return db.getTime() - da.getTime(); 
    });
  } else {
    // Normal Sort (No Query)
    filtered.sort(function(a,b){
      function key(o){
        var r = o.row;
        if (sortBy === 'dispatchDate') return _parseDispatchCell(r[9]) || new Date(0);
        return _parseSheetTimestampToDate(r[0]) || new Date(0); 
      }
      var ka = key(a).getTime(), kb = key(b).getTime();
      return (order === 'asc') ? (ka - kb) : (kb - ka);
    });
  }

  var total = filtered.length;
  var page  = filtered.slice(offset, offset + limit);
  var tz = Session.getScriptTimeZone();
  var rows = page.map(function(item){
    var out  = item.row.slice();
    var disp = _parseDispatchCell(out[9]);
    out[9]   = disp ? Utilities.formatDate(disp, tz, 'yyyy-MM-dd') : ''; 
    return [item.sheetRow].concat(out);
  });

  return _serve({ rows: rows, total: total }, e.parameter.callback);
}

/** Insert */
function handleInsert(params) {
  if (!params.recipientName || !params.orderValue) return _serve({ error:'Missing recipientName/orderValue' });
  var tz    = Session.getScriptTimeZone();
  var tsStr = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm:ss");
  var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);

  var dispDate = null;
  if (params.dispatchDate) {
    var dt = _parseDispatchCell(params.dispatchDate);
    if (dt) dispDate = dt;
  }

  var txnid='', longUrl='', status='';
  if ((params.payment||'') === 'Unpaid') {
    txnid = 'TXN' + Date.now();
    var udf     = [ '', '', '', '', '', '', '', '', '', '' ];
    var hashArr = [ MERCHANT_KEY, txnid, String(params.orderValue), 'Order Payment', params.recipientName, 'test@example.com' ]
                  .concat(udf).concat([ SALT ]);
    var hash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_512, hashArr.join('|'))
               .map(function(b){ return ('0'+(b&0xFF).toString(16)).slice(-2); }).join('');
    
    var currentScriptUrl = ScriptApp.getService().getUrl();
    var surl = currentScriptUrl + '?txnid=' + txnid + '&status=success&amount=' + encodeURIComponent(params.orderValue);
    var furl = currentScriptUrl + '?txnid=' + txnid + '&status=failure&amount=' + encodeURIComponent(params.orderValue);
    longUrl = BLOGGER_FORM_URL +
      '?txnid=' + encodeURIComponent(txnid) +
      '&amount=' + encodeURIComponent(params.orderValue) +
      '&name=' + encodeURIComponent(params.recipientName) +
      '&hash=' + encodeURIComponent(hash) +
      '&surl=' + encodeURIComponent(surl) +
      '&furl=' + encodeURIComponent(furl) +
      '&service_provider=payu_paisa';
    status = 'Pending';
  } else {
    status = 'Paid';
  }

  sheet.insertRowBefore(2);
  var rowValues = [
    tsStr, params.recipientName, params.address||'', params.primaryPhone||'',
    params.secondaryPhone||'', params.preferredCourier||'', params.courieredVia||'',
    params.trackingNumber||'', params.trackingURL||'', '',
    params.orderValue, params.courierCharge||'', params.accountPhone||'',
    params.payment||'', txnid, longUrl, status, '' // Empty Col 18
  ];
  sheet.getRange(2,1,1,rowValues.length).setValues([ rowValues ]);

  if (dispDate) sheet.getRange(2,10).setValue(dispDate).setNumberFormat("dd/MM/yyyy");
  sheet.getRange("A2:A").setNumberFormat("@");
  sheet.getRange("K2:K").setNumberFormat("0.00");
  ensureBlankRows(500);
  return _serve({ success:true, longUrl: longUrl });
}

/** Edit */
function handleEdit(params) {
  try {
    if (!params.rowIndex) throw new Error('Missing rowIndex');
    var row   = parseInt(params.rowIndex,10);
    var tz    = Session.getScriptTimeZone();
    var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName(SHEET_NAME);
    var st    = String(sheet.getRange(row,17).getValue()).toLowerCase();

    if (st === 'success') { sheet.getRange(row,14).setValue('Paid'); delete params.payment; }

    var map = {
      courieredVia:7, trackingNumber:8, trackingURL:9, dispatchDate:10,
      orderValue:11,  courierCharge:12, accountPhone:13, payment:14, status:17
    };
    for (var f in map) {
      if (params[f] !== undefined) {
        var v = params[f];
        if (f === 'dispatchDate') {
          var d = _parseDispatchCell(v);
          if (d) sheet.getRange(row, map[f]).setValue(d).setNumberFormat("dd/MM/yyyy");
          else   sheet.getRange(row, map[f]).setValue(v);
        } else {
          sheet.getRange(row, map[f]).setValue(v);
        }
      }
    }

    if (params.payment!==undefined || params.status!==undefined) {
      var rd       = sheet.getRange(row,1,1,17).getValues()[0];
      var logSheet = ss.getSheetByName(STATUS_LOG_SHEET);
      var ts2      = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm:ss");
      logSheet.insertRowBefore(2);
      logSheet.getRange(2,1,1,5).setValues([[ ts2, rd[14], rd[16], rd[1], rd[10] ]]);
      logSheet.getRange("A2:A").setNumberFormat("@");
      logSheet.getRange("E2:E").setNumberFormat("0.00");
      ensureBlankRows(500);
    }

    // sheet.getRange("A2:A").setNumberFormat("@"); // Removed redundant format
    // ensureBlankRows(500); // Removed for performance
    return _serve({ success:true }, params.callback);
  } catch(e) {
    return _serve({ error:e.message }, params.callback);
  }
}

/** Delete */
function handleDelete(params) {
  try {
    if (!params.rowIndex) throw new Error('Missing rowIndex');
    var row = parseInt(params.rowIndex,10);
    var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    sheet.deleteRow(row);
    // ensureBlankRows(500); // Removed for performance
    return _serve({ success:true }, params.callback);
  } catch(e) {
    return _serve({ error:e.message }, params.callback);
  }
}

/** METRICS */
function handleMetrics(e) {
  var start = (e.parameter.startDate || '').trim();
  var end   = (e.parameter.endDate   || '').trim();
  if (!start || !end) return _serve({ error: 'Missing startDate or endDate' }, e.parameter.callback);

  var sd = new Date(start + 'T00:00:00');
  var ed = new Date(end   + 'T23:59:59.999');

  var rows = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME).getDataRange().getValues();
  if (rows.length <= 1) {
    return _serve({ totalOrders:0, paymentsReceived:0, totalOrderValue:0, totalCourierCharges:0, totalOutstanding:0 }, e.parameter.callback);
  }

  var totalOrders = 0, paymentsReceived = 0, totalOrderValue = 0, totalCourierCharges = 0;

  for (var i=1;i<rows.length;i++) {
    var r  = rows[i];
    var ts = _parseSheetTimestampToDate(r[0]);
    if (!(ts && ts >= sd && ts <= ed)) continue;

    totalOrders++;
    var ov  = parseFloat(String(r[10] || '0').replace(/[^0-9.]/g, '')) || 0; 
    var cc  = parseFloat(String(r[11] || '0').replace(/[^0-9.]/g, '')) || 0; 
    var pay = String(r[13] || '').trim().toLowerCase() === 'paid';

    totalOrderValue     += ov;
    totalCourierCharges += cc;
    if (pay) paymentsReceived += ov;
  }

  return _serve({
    totalOrders: totalOrders,
    paymentsReceived: paymentsReceived,
    totalOrderValue: totalOrderValue,
    totalCourierCharges: totalCourierCharges,
    totalOutstanding: totalOrderValue - paymentsReceived
  }, e.parameter.callback);
}

/** Get Latest Success Payments (for Voice Notifications) */
function handleLatestPayments(e) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName(STATUS_LOG_SHEET);
    if (!sheet) return _serve([], e.parameter.callback);
    
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return _serve([], e.parameter.callback);
    
    // Get latest 5 entries from Status Log
    var numRows = Math.min(5, lastRow - 1);
    var data = sheet.getRange(2, 1, numRows, 5).getValues(); // Time, TxnID, Status, Name, Amount
    
    var out = data.map(function(row) {
      return {
        txnid: String(row[1] || '').trim(),
        name: String(row[3] || '').trim(),
        amount: String(row[4] || '').trim()
      };
    }).filter(function(r) {
      // Only return strictly successful ones
      return r.txnid && r.txnid.startsWith('TXN');
    });
    
    return _serve(out, e.parameter.callback);
  } catch(err) {
    return _serve({ error: err.message }, e.parameter.callback);
  }
}

/** Ensure plenty of blank rows */
function ensureBlankRows(count) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheets = ss.getSheets();
  for (var i=0;i<sheets.length;i++){
    var sheet = sheets[i];
    if (sheet.getName() !== SHEET_NAME && sheet.getName() !== STATUS_LOG_SHEET) continue; // Only check main sheets
    var last = sheet.getLastRow();
    var max  = sheet.getMaxRows();
    var needed = (last + count) - max;
    if (needed>0) sheet.insertRowsAfter(max, needed);
  }
}

/** 
 * =========================================================
 * PAYU VERIFICATION API (Server-to-Server)
 * =========================================================
 */

function checkPayUStatus(txnid) {
  var command = 'verify_payment';
  var hashStr = MERCHANT_KEY + '|' + command + '|' + txnid + '|' + SALT;
  var hash    = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_512, hashStr)
                .map(function(b){ return ('0'+(b&0xFF).toString(16)).slice(-2); }).join('');

  var payload = {
    key: MERCHANT_KEY,
    command: command,
    var1: txnid,
    hash: hash
  };
  var options = { method: 'post', payload: payload };

  try {
    var response = UrlFetchApp.fetch('https://info.payu.in/merchant/postservice.php?form=2', options);
    var json     = JSON.parse(response.getContentText());
    
    if (json.status === 1 && json.transaction_details && json.transaction_details[txnid]) {
      var det = json.transaction_details[txnid];
      return { 
        status: det.status, // 'success', 'failure'
        addedon: det.addedon, // '2023-10-27 10:00:00'
        amt: det.amt,
        mode: det.mode, // 'UPI', 'CC', etc
        field3: det.field3, // UPI ID often here or UDF3
        bank_ref_num: det.bank_ref_num,
        error_Message: det.error_Message
      };
    }
  } catch (e) {
    Logger.log('PayU Check Failed: ' + e.message);
  }
  return null;
}

/**
 * TRIGGER FUNCTION: Run this every 10-15 minutes
 */
function processPendingPayments() {
  var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);
  var data  = sheet.getDataRange().getValues();
  var logSheet = ss.getSheetByName(STATUS_LOG_SHEET);
  var tz    = Session.getScriptTimeZone();
  var updates = 0;

  for (var i = 1; i < data.length; i++) {
    var status = (data[i][16] || '').toString().trim();
    var txnid  = (data[i][14] || '').toString().trim();

    if (status.toLowerCase() === 'pending' && txnid.startsWith('TXN')) {
      var result = checkPayUStatus(txnid); 
      
      if (result && result.status === 'success') {
        var niceTime = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm:ss");
        if (result.addedon) {
           var m = result.addedon.toString().match(/^(\d{4})-(\d{2})-(\d{2})\s+(\d{2}:\d{2}:\d{2})$/);
           if (m) niceTime = m[3] + '/' + m[2] + '/' + m[1] + ' ' + m[4];
           else niceTime = result.addedon;
        }

        var payAppRaw = (result.mode || '').toUpperCase();
        var vpa       = result.field3 || '';
        // Pre-fetch mapping if not already check?
        // Actually typically processPendingPayments is a batch job.
        // We should load mapping once at top of function.
        // But for now, let's just leave it or lazy load.
        // To fix correctly:
        var mappingSheet = ss.getSheetByName('UPI Mapping');
        var mappingData = mappingSheet ? mappingSheet.getDataRange().getValues() : [];
        var appName   = _getAppName(payAppRaw, vpa, mappingData);

        sheet.getRange(i + 1, 14).setValue('Paid'); 
        sheet.getRange(i + 1, 17).setValue('success');
        sheet.getRange(i + 1, 18).setValue(appName); // Update App Name
        
        // Use the new helper if deduplication is needed or use simple logic here
        // The dedup helper is _logTransaction but it needs all params.
        // For processing pending, simple dedup we can do here.
        var existingTxns = logSheet.getRange("B2:B" + (logSheet.getLastRow()||2)).getValues().flat();
        if (!existingTxns.includes(txnid)) {
             logSheet.insertRowBefore(2);
             // Col A: Time, B: TxnID, C: Status, D: Name, E: Amount, F: Mode/App, G: UPI ID, H: Bank Ref, I: App Name
             logSheet.getRange(2,1,1,9).setValues([[ niceTime, txnid, 'success (verified)', data[i][1], data[i][10], payAppRaw, vpa, result.bank_ref_num, appName ]]);
             updates++;
        }
      } else if (result && result.status === 'failure') {
        sheet.getRange(i + 1, 17).setValue('failed');
      }
    }
  }
  return _serve({ verified: updates });
}

function handleSaveSubscription(e) {
  try {
    var payload = {};
    if (e.postData) {
      payload = JSON.parse(e.postData.contents);
    } else if (e.parameter) {
      payload = e.parameter;
    }
    
    if (payload.token) {
      var props = PropertiesService.getScriptProperties();
      var tokens = JSON.parse(props.getProperty('fcm_tokens') || '[]');
      
      // Deduplicate
      if (tokens.indexOf(payload.token) === -1) {
        tokens.push(payload.token);
        // Keep last 50
        if (tokens.length > 50) tokens.shift();
        props.setProperty('fcm_tokens', JSON.stringify(tokens));
      }
      return _serve({ success: true, message: 'Token registered' });
    }
    return _serve({ error: "Missing token" });
  } catch (err) {
    return _serve({ error: err.message });
  }
}

function handleSaveNtfyTopic(e) {
  try {
    var payload = {};
    if (e.postData) {
      payload = JSON.parse(e.postData.contents);
    } else if (e.parameter) {
      payload = e.parameter;
    }
    var props = PropertiesService.getScriptProperties();
    if (payload.topic) {
      props.setProperty('ntfy_topic', payload.topic);
    } else {
      props.deleteProperty('ntfy_topic');
    }
    return _serve({ success: true });
  } catch(err) {
    return _serve({ error: err.message });
  }
}

function handleTestPushNotification(e) {
  try {
    var props = PropertiesService.getScriptProperties();
    var topic = props.getProperty('ntfy_topic');
    if (!topic) return _serve({ error: 'No ntfy topic found in ScriptProperties' });
    
    triggerPushNotifications('TEST_TXN', '1.00', 'Test Recipient');
    return _serve({ success: true, topic: topic });
  } catch(err) {
    return _serve({ error: err.message });
  }
}

function triggerPushNotifications(txnid, amount, name) {
  try {
    var props = PropertiesService.getScriptProperties();
    var tokens = JSON.parse(props.getProperty('fcm_tokens') || '[]');
    
    if (tokens.length === 0) {
      Logger.log('No FCM tokens found.');
      return;
    }

    var accessToken = getAccessToken();
    if (!accessToken) {
      Logger.log('Failed to generate Access Token for FCM.');
      return;
    }

    // Get Project ID from Service Account
    var sa = JSON.parse(props.getProperty('FIREBASE_SERVICE_ACCOUNT') || '{}');
    var projectId = sa.project_id;
    if (!projectId) { 
        Logger.log('Project ID not found in Service Account.'); 
        return; 
    }

    var messageBody = {
      message: {
        notification: {
          title: '💰 Payment Received!',
          body: 'Rupees ' + amount + ' from ' + name
        },
        data: {
          txnid: String(txnid),
          amount: String(amount),
          name: String(name),
          body: 'Rupees ' + amount + ' from ' + name // Redundant for data-only handling
        },
        webpush: {
          fcm_options: {
            link: SCRIPT_WEBAPP_URL
          },
            notification: {
                icon: 'https://cdn-icons-png.flaticon.com/512/2489/2489190.png'
            }
        }
      }
    };

    // Send to all tokens (Sequential for simplicity in GAS)
    tokens.forEach(function(token) {
        messageBody.message.token = token;
        try {
            UrlFetchApp.fetch('https://fcm.googleapis.com/v1/projects/' + projectId + '/messages:send', {
                method: 'post',
                contentType: 'application/json',
                headers: {
                    Authorization: 'Bearer ' + accessToken
                },
                payload: JSON.stringify(messageBody),
                muteHttpExceptions: true
            });
        } catch(e) {
            Logger.log('FCM Send Error for token ' + token.substring(0,5) + '... ' + e.message);
        }
    });
    
  } catch(e) {
    Logger.log('triggerPushNotifications global error: ' + e.message);
  }
}

/** 
 * JWT & Access Token Generation for Firebase (Google Service Account)
 * REQUIRES: Script Property 'FIREBASE_SERVICE_ACCOUNT' containing the JSON content.
 */
function getAccessToken() {
  try {
    var props = PropertiesService.getScriptProperties();
    var jsonStr = props.getProperty('FIREBASE_SERVICE_ACCOUNT');
    if (!jsonStr) {
        Logger.log('FIREBASE_SERVICE_ACCOUNT Script Property is missing.');
        return null;
    }
    
    var serviceAccount = JSON.parse(jsonStr);
    var privateKey = serviceAccount.private_key;
    var clientEmail = serviceAccount.client_email;
    
    var header = { alg: 'RS256', typ: 'JWT' };
    var now = Math.floor(Date.now() / 1000);
    var claim = {
      iss: clientEmail,
      scope: 'https://www.googleapis.com/auth/firebase.messaging',
      aud: 'https://oauth2.googleapis.com/token',
      exp: now + 3600,
      iat: now
    };

    var toSign = Utilities.base64EncodeWebSafe(JSON.stringify(header)) + '.' + Utilities.base64EncodeWebSafe(JSON.stringify(claim));
    var signature = Utilities.computeRsaSha256Signature(toSign, privateKey);
    var signedJwt = toSign + '.' + Utilities.base64EncodeWebSafe(signature);

    var options = {
      method: 'post',
      payload: {
        grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
        assertion: signedJwt
      }
    };
    
    var response = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', options);
    var json = JSON.parse(response.getContentText());
    return json.access_token;
  } catch(e) {
      Logger.log('getAccessToken Error: ' + e.message);
      return null;
  }
}

/* === AUTH HANDLERS === */

function handleSendOtp(e) {
  try {
    var payload = {};
    if (e.postData) {
        try { payload = JSON.parse(e.postData.contents); } catch(ex){}
    }
    if (!payload.email && e.parameter) payload = e.parameter;
    
    var email = payload.email;
    if (!email) return _serve({ error: 'Missing email' });

    var props = PropertiesService.getScriptProperties();
    var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var quotaKey = 'otp_quota_' + today;
    var count = Number(props.getProperty(quotaKey) || 0);

    if (count >= 10) {
      return _serve({ error: 'LIMIT_REACHED', message: 'Daily limit reached. Use Google Sign-In.' });
    }
    
    // Generate 6-digit OTP
    var otp = Math.floor(100000 + Math.random() * 900000);
    
    // Save to Cache (5 mins)
    var cache = CacheService.getScriptCache();
    cache.put('otp_' + email, String(otp), 300);
    
    // Send Email
    MailApp.sendEmail({
      to: email,
      subject: 'Antigravity Login OTP',
      htmlBody: 'Your verification code is <b>' + otp + '</b>. Valid for 5 minutes.'
    });
    
    // Update Quota
    props.setProperty(quotaKey, String(count + 1));
    
    return _serve({ success: true, count: count + 1 });
  } catch(err) {
    return _serve({ error: err.message });
  }
}

function handleVerifyOtp(e) {
  try {
    var payload = {};
    if (e.postData) {
        try { payload = JSON.parse(e.postData.contents); } catch(ex){}
    }
    if (!payload.code && e.parameter) payload = e.parameter;
    
    var email = payload.email;
    var code = payload.code;

    var cache = CacheService.getScriptCache();
    var stored = cache.get('otp_' + email);
    
    if (stored && String(stored) === String(code)) {
      cache.remove('otp_' + email);
      return _serve({ success: true });
    }
    return _serve({ error: 'Invalid or expired OTP' });
  } catch(err) {
    return _serve({ error: err.message });
  }
}

/**
 * ONE-TIME SETUP FUNCTION
 * Run this function once to save your Firebase Credentials to Script Properties.
 * After running, you can delete this function.
 */
function SETUP_FIREBASE_KEY() {
  var json = {
  "type": "service_account",
  "project_id": "makkaldms",
  "private_key_id": "c245734b941dbbf93f71d9101319ba1ceaeb5507",
  "private_key": "-----BEGIN PRIVATE KEY-----\nMIIEvAIBADANBgkqhkiG9w0BAQEFAASCBKYwggSiAgEAAoIBAQDh+Tw5F7NVMRm6\nr6oi+0DPM916QefO3v1lEXv69xMryIqncVVNMkntEUc8Wt0qVq3S/tpfbp/6vetp\nYo17iymoMH2Bv3uyFRUIGF3Rlmr6f9sORWSHceA/nOap3Y8TSq2pqaLmRC5DTRGu\nml4DZ3ZzfvxjYjYy4C49Kg5NsE3xO++3AzwdTcb/uFrsdjxmRzjFR9SW4DRHB6Sf\nxcJYsfScIRquD5jTApmWxqX8yY7JJgEOCHOQlUEGcqrkhYPcr9QGkCom66FTbutB\nni4JIn7E4D5P2j7gQ4h9u1dOHXbRHsC1NSYgcEHlMaI2uu868f/cgJUwbKiOc8DL\nU3JwtlcXAgMBAAECggEABBodIMAwY4cs+2Q9nL2eMzoIIYmuu+T1CUT5pi2erc3J\nzo5Sc8CfnOu9Ck3FSVkiIKa7BL53raU4RRp34lqSsAM+qVX2Ld5kxQKEOXjB37g7\nHBWLD0u0PBNiEIqoEpE+znSjiLXgzRyfXzcIJocAnHTH/28vTVnKcmvKr1hYTIe2\n77MZ1jJeaNrIgbssmKdBLhPjwoKL5K9mDqA7Hc6rM7eg2vuH6raoYpAwDvPJthQG\nKUjQ4F7f5IKlprYpqcZroY4reWrKyp/OVOuGABTHIUFMYuGio8G9sppiMc9UPwIZ\npjXZJQ5CTlI9XAIjEPvZR/BncW3FuX15CePkMQ8RwQKBgQDzGjhH7z3mq0qRf5Q0\nwlqbaDMCwrAcb7VKFJJp8F/BOYUQisYrhjCjcxRt9zp5GNR8RMQntQX/p1lVacuf\ns5Qe8twzFqCPcVihUgr7Vt2nOaMOaivknb8+JPdU7V/4iS06Qnfszor0k++bPh9H\nM9As9HL+lHUM0MRvegbsbfEB9wKBgQDt9l+/UtCNgbhOljIUlq/AueIkcjZRiG3P\nPb5Eh8jWjotGeUc5mk6a2lZ8x4vt6HegepXRO6hyfp1+yiuALx2Offnk7vQpUhIQ\n+G3F00/XwINX4hcJQ/Du9kO65PeU3+8WoMDy+YK9l29I+t5GvNbhzMrMXrx4iZE4\novD63iIL4QKBgFMyrQJJaXjxNHL5I6KuxU2caqDOOnFw9a1lvvoMrui1I8oWhF3O\n7gRyVRKRYuygx8/DxRIFzQjCoDswGuUME2xIF35QhyCwXPHQ3ztHblJV0m0TfvQd\n3J6LDi59krO/VsAykVJ1GW881ereZtv6aouIGXbxHeIF7MRuEcKGmc3fAoGANJ3E\ngA50tMVZFm9ZdXn4NJolab+jSRXsieVyG78WZnKwUw3f9Nmsxcq/Uungg+NiCCby\n14fkcCSU+IMFaVuBoo8yYS+A514RRpVX2GUoA2G66QTB6TePn5buVPXp1I5LVGqJ\nH3CSOw+v+KgX2/ZHYTgiI1xTOifY53gH5sCVMKECgYBbBy1UFAeT4ZbDwG7/XJsI\nPXrITOHqmj0eZ+tTiZFp2VhRumdZ4xRTyzalluVNhfGEJ3edze1WhBCxOTMuv+zi\n9y47X5fC+BWJrURsszgMz4LKBuRynDrTRy43NHwKRYyEFgGRwCyMkKySJ+GZvsGN\nZoGtCYj/C4KkbwtmLvIwWA==\n-----END PRIVATE KEY-----\n",
  "client_email": "firebase-adminsdk-fbsvc@makkaldms.iam.gserviceaccount.com",
  "client_id": "101539660028491381412",
  "auth_uri": "https://accounts.google.com/o/oauth2/auth",
  "token_uri": "https://oauth2.googleapis.com/token",
  "auth_provider_x509_cert_url": "https://www.googleapis.com/oauth2/v1/certs",
  "client_x509_cert_url": "https://www.googleapis.com/robot/v1/metadata/x509/firebase-adminsdk-fbsvc%40makkaldms.iam.gserviceaccount.com",
  "universe_domain": "googleapis.com"
};
  
  PropertiesService.getScriptProperties().setProperty('FIREBASE_SERVICE_ACCOUNT', JSON.stringify(json));
  Logger.log('SUCCESS: FIREBASE_SERVICE_ACCOUNT has been set!');
}
