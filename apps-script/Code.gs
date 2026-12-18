function getOperatorContactColumns(sheet, addMissing) {
  var headers = sheet.getLastColumn() > 0
    ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    : [];
  var mobileIndex = -1;
  var gmailIndex = -1;

  for (var i = 0; i < headers.length; i++) {
    var header = String(headers[i] || "").trim().toLowerCase();
    if (header === "mobile number") mobileIndex = i;
    if (header === "gmail id") gmailIndex = i;
  }

  if (addMissing && mobileIndex === -1) {
    mobileIndex = headers.length;
    headers.push("Mobile Number");
    sheet.getRange(1, mobileIndex + 1).setValue("Mobile Number");
  }
  if (addMissing && gmailIndex === -1) {
    gmailIndex = headers.length;
    headers.push("Gmail ID");
    sheet.getRange(1, gmailIndex + 1).setValue("Gmail ID");
  }

  return { mobileIndex: mobileIndex, gmailIndex: gmailIndex };
}

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var meterSheet = ss.getSheetByName("Meter");
  var opSheet = ss.getSheetByName("Operators");
  var clientSheet = ss.getSheetByName("Clients");
  var stockSheet = ss.getSheetByName("Stock");
  var attSheet = ss.getSheetByName("Attendance");
  var itemSheet = ss.getSheetByName("Items");

  // 1. Latest Closing Stock per Client + Item
  var clientStock = {};
  if (stockSheet && stockSheet.getLastRow() > 1) {
    var sData = stockSheet.getDataRange().getValues();
    for (var i = 1; i < sData.length; i++) {
      var cl = String(sData[i][3]).trim();
      var it = String(sData[i][4]).trim();
      var status = String(sData[i][8] || "").trim().toUpperCase();
      if (cl && it) {
        if (status === "DELETED") {
          delete clientStock[cl + "|" + it];
        } else {
          var closeVal = parseFloat(sData[i][7]);
          if (!isNaN(closeVal)) clientStock[cl + "|" + it] = closeVal;
        }
      }
    }
  }

  // 2. Latest 60 Stock & Consumption Logs (For Admin Delete/Audit)
  var stockLogs = [];
  if (stockSheet && stockSheet.getLastRow() > 1) {
    var sRows = stockSheet.getDataRange().getValues();
    for (var s = sRows.length - 1; s >= 1; s--) {
      var stStatus = String(sRows[s][8] || "ACTIVE").trim().toUpperCase();
      if (stStatus === "DELETED") continue;
      stockLogs.push({
        rowIndex: s + 1,
        date: sRows[s][1] ? Utilities.formatDate(new Date(sRows[s][1]), Session.getScriptTimeZone(), "yyyy-MM-dd") : "",
        operator: String(sRows[s][2]).trim(),
        client: String(sRows[s][3]).trim(),
        item: String(sRows[s][4]).trim(),
        received: parseFloat(sRows[s][5]) || 0,
        consumed: parseFloat(sRows[s][6]) || 0,
        closing: parseFloat(sRows[s][7]) || 0
      });
      if (stockLogs.length >= 60) break;
    }
  }

  // 3. ONLY Admin-Added Active Consumables (No default hardcoded items)
  var itemStatusMap = {};
  if (itemSheet && itemSheet.getLastRow() > 1) {
    var iData = itemSheet.getDataRange().getValues();
    for (var m = 1; m < iData.length; m++) {
      var iName = String(iData[m][0]).trim();
      var iStatus = String(iData[m][1] || "ACTIVE").trim().toUpperCase();
      if (!iName) continue;
      itemStatusMap[iName.toLowerCase()] = { name: iName, status: iStatus };
    }
  }
  var allItems = [];
  for (var key in itemStatusMap) {
    if (itemStatusMap[key].status === "ACTIVE") allItems.push(itemStatusMap[key].name);
  }

  // 4. Latest 8-Channel Meter Closing per Client + Machine
  var lastMeter = {};
  if (meterSheet && meterSheet.getLastRow() > 1) {
    var mData = meterSheet.getDataRange().getValues();
    for (var j = 1; j < mData.length; j++) {
      var mClient = String(mData[j][3]).trim();
      var mId = String(mData[j][4]).trim().toUpperCase();
      if (mClient && mId) {
        lastMeter[mClient + "|" + mId] = [
          mData[j][5] || 0, mData[j][6] || 0, mData[j][7] || 0, mData[j][8] || 0,
          mData[j][9] || 0, mData[j][10] || 0, mData[j][11] || 0, mData[j][12] || 0
        ];
      }
    }
  }

  // 5. Operators List
  var operators = [];
  if (opSheet && opSheet.getLastRow() > 1) {
    var contactColumns = getOperatorContactColumns(opSheet, false);
    var oData = opSheet.getDataRange().getValues();
    for (var k = 1; k < oData.length; k++) {
      if (String(oData[k][0]).trim() !== "" && String(oData[k][4]).trim() !== "Inactive") {
        operators.push({
          userId: String(oData[k][0]).trim(),
          password: String(oData[k][1]).trim(),
          name: String(oData[k][2]).trim(),
          site: String(oData[k][3]).trim(),
          faceData: oData[k][5] ? String(oData[k][5]) : "",
          mobileNumber: contactColumns.mobileIndex >= 0 ? String(oData[k][contactColumns.mobileIndex] || "").trim() : "",
          gmailId: contactColumns.gmailIndex >= 0 ? String(oData[k][contactColumns.gmailIndex] || "").trim() : ""
        });
      }
    }
  }

  // 6. Client & Machine List
  var clientMachines = [];
  if (clientSheet && clientSheet.getLastRow() > 1) {
    var cData = clientSheet.getDataRange().getValues();
    for (var c = 1; c < cData.length; c++) {
      var cName = String(cData[c][0]).trim();
      var mCode = String(cData[c][1]).trim().toUpperCase();
      if (cName !== "") clientMachines.push({ client: cName, machine: mCode });
    }
  }

  // 7. Current Month Present Dates per Operator
  var now = new Date();
  var curMonth = now.getMonth();
  var curYear = now.getFullYear();
  var attendanceDates = {};

  if (attSheet && attSheet.getLastRow() > 1) {
    var aRows = attSheet.getDataRange().getValues();
    for (var r = 1; r < aRows.length; r++) {
      var dVal = new Date(aRows[r][1]);
      var opName = String(aRows[r][2]).trim().toUpperCase();
      var st = String(aRows[r][4]).trim();
      if (!isNaN(dVal.getTime()) && dVal.getMonth() === curMonth && dVal.getFullYear() === curYear && opName && st === "Present") {
        if (!attendanceDates[opName]) attendanceDates[opName] = [];
        var iso = Utilities.formatDate(dVal, Session.getScriptTimeZone(), "yyyy-MM-dd");
        if (attendanceDates[opName].indexOf(iso) === -1) attendanceDates[opName].push(iso);
      }
    }
  }

  return ContentService.createTextOutput(JSON.stringify({
    clientStock: clientStock,
    stockLogs: stockLogs,
    items: allItems,
    meter: lastMeter,
    operators: operators,
    clientMachines: clientMachines,
    attendanceDates: attendanceDates
  })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = JSON.parse(e.postData.contents);
  var timestamp = new Date();

  if (data.type === "AddOperator") {
    var opSheet = ss.getSheetByName("Operators");
    if (!opSheet) {
      opSheet = ss.insertSheet("Operators");
      opSheet.appendRow(["User ID", "Password", "Operator Name", "Client Site", "Status", "Face Photo"]);
    }
    var contactColumns = getOperatorContactColumns(opSheet, true);
    var newOperator = Array(opSheet.getLastColumn()).fill("");
    newOperator[0] = data.userId;
    newOperator[1] = data.password;
    newOperator[2] = data.name;
    newOperator[3] = data.site;
    newOperator[4] = "Active";
    newOperator[5] = data.faceData || "";
    newOperator[contactColumns.mobileIndex] = data.mobileNumber || "";
    newOperator[contactColumns.gmailIndex] = data.gmailId || "";
    opSheet.appendRow(newOperator);
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "UpdateOperatorDetails") {
    var opSheet = ss.getSheetByName("Operators");
    if (opSheet && opSheet.getLastRow() > 1) {
      var contactColumns = getOperatorContactColumns(opSheet, true);
      var rows = opSheet.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim().toLowerCase() === String(data.userId).trim().toLowerCase()) {
          opSheet.getRange(i + 1, contactColumns.mobileIndex + 1).setValue(data.mobileNumber || "");
          opSheet.getRange(i + 1, contactColumns.gmailIndex + 1).setValue(data.gmailId || "");
        }
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "DeleteOperator") {
    var opSheet = ss.getSheetByName("Operators");
    if (opSheet && opSheet.getLastRow() > 1) {
      var rows = opSheet.getDataRange().getValues();
      for (var i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]).trim().toLowerCase() === String(data.userId).trim().toLowerCase()) opSheet.deleteRow(i + 1);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "AddClientMachine") {
    var cSheet = ss.getSheetByName("Clients");
    if (!cSheet) {
      cSheet = ss.insertSheet("Clients");
      cSheet.appendRow(["Client Name", "Machine ID"]);
    }
    cSheet.appendRow([data.client, data.machine]);
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "DeleteClientMachine") {
    var cSheet = ss.getSheetByName("Clients");
    if (cSheet && cSheet.getLastRow() > 1) {
      var cRows = cSheet.getDataRange().getValues();
      for (var j = cRows.length - 1; j >= 1; j--) {
        if (String(cRows[j][0]).trim().toLowerCase() === String(data.client).trim().toLowerCase() &&
            String(cRows[j][1]).trim().toUpperCase() === String(data.machine).trim().toUpperCase()) cSheet.deleteRow(j + 1);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "DeleteClientAll") {
    var cSheet = ss.getSheetByName("Clients");
    if (cSheet && cSheet.getLastRow() > 1) {
      var cRows = cSheet.getDataRange().getValues();
      for (var j = cRows.length - 1; j >= 1; j--) {
        if (String(cRows[j][0]).trim().toLowerCase() === String(data.client).trim().toLowerCase()) cSheet.deleteRow(j + 1);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "AddConsumable") {
    var iSheet = ss.getSheetByName("Items");
    if (!iSheet) {
      iSheet = ss.insertSheet("Items");
      iSheet.appendRow(["Item Name", "Status"]);
    }
    iSheet.appendRow([data.itemName, "ACTIVE"]);
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "DeleteConsumable") {
    var iSheet = ss.getSheetByName("Items");
    if (!iSheet) {
      iSheet = ss.insertSheet("Items");
      iSheet.appendRow(["Item Name", "Status"]);
    }
    iSheet.appendRow([data.itemName, "DELETED"]);
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "StockBulk") {
    var sSheet = ss.getSheetByName("Stock");
    if (!sSheet) {
      sSheet = ss.insertSheet("Stock");
      sSheet.appendRow(["Timestamp", "Date", "Operator", "Client", "Item", "Received", "Consumed", "Closing", "Status"]);
    }
    var items = data.items || [];
    for (var i = 0; i < items.length; i++) {
      sSheet.appendRow([
        timestamp, data.date, data.operator, data.client,
        items[i].name, items[i].received || 0, items[i].consumed || 0, items[i].closing, items[i].status || "ACTIVE"
      ]);
    }
    recalculateStockSheet(sSheet);
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "DeleteStockRow") {
    var sSheet = ss.getSheetByName("Stock");
    if (sSheet && data.rowIndex && data.rowIndex >= 2 && data.rowIndex <= sSheet.getLastRow()) {
      sSheet.deleteRow(data.rowIndex);
      recalculateStockSheet(sSheet);
    }
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "DeleteStockRecord") {
    var sSheet = ss.getSheetByName("Stock");
    if (!sSheet) {
      sSheet = ss.insertSheet("Stock");
      sSheet.appendRow(["Timestamp", "Date", "Operator", "Client", "Item", "Received", "Consumed", "Closing", "Status"]);
    }
    sSheet.appendRow([timestamp, data.date, "ADMIN", data.client, data.item, 0, 0, 0, "DELETED"]);
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "Meter8") {
    var mSheet = ss.getSheetByName("Meter");
    if (!mSheet) {
      mSheet = ss.insertSheet("Meter");
      mSheet.appendRow(["Timestamp", "Date", "Operator", "Client", "Machine ID", "Light Coffee", "Strong Coffee", "Black Coffee", "Light Tea", "Strong Tea", "Black Tea", "Milk", "Hot Water"]);
    }
    var r = data.closings || [0, 0, 0, 0, 0, 0, 0, 0];
    mSheet.appendRow([
      timestamp, data.date, data.operator, data.client, data.machineId,
      r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7]
    ]);
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  if (data.type === "Attendance") {
    var aSheet = ss.getSheetByName("Attendance");
    if (!aSheet) {
      aSheet = ss.insertSheet("Attendance");
      aSheet.appendRow(["Timestamp", "Date", "Operator", "Client", "Status", "Face Verification"]);
    }
    aSheet.appendRow([timestamp, data.date, data.operator, data.site, data.status, data.faceVerified || "AI Face Verified"]);
    return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput(JSON.stringify({ status: "error" })).setMimeType(ContentService.MimeType.JSON);
}

// Auto-Recalculate Closing Stock Column (Column H) across entire Stock sheet
function recalculateStockSheet(sSheet) {
  if (!sSheet || sSheet.getLastRow() <= 1) return;
  var data = sSheet.getDataRange().getValues();
  var running = {};

  for (var i = 1; i < data.length; i++) {
    var status = String(data[i][8] || "ACTIVE").trim().toUpperCase();
    if (status === "DELETED") continue;
    var cl = String(data[i][3]).trim().toLowerCase();
    var it = String(data[i][4]).trim().toLowerCase();
    var key = cl + "|" + it;
    var rec = parseFloat(data[i][5]) || 0;
    var cons = parseFloat(data[i][6]) || 0;
    if (running[key] === undefined) running[key] = 0;
    var newClose = +(running[key] + rec - cons).toFixed(2);
    running[key] = newClose;
    data[i][7] = newClose;
  }

  var closingCol = [];
  for (var j = 1; j < data.length; j++) closingCol.push([data[j][7]]);
  sSheet.getRange(2, 8, closingCol.length, 1).setValues(closingCol);
}
