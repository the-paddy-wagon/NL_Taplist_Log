/**
 * 1. WEB APP ENTRY POINT
 */
function doGet(e) {
  // CHANGED: Must use createTemplateFromFile to allow includes
  return HtmlService.createTemplateFromFile('Sidebar')
      .evaluate()
      .setTitle('Technician Tap Log')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * 2. SPREADSHEET MENU
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Tap Log System')
    .addItem('Open Entry Form', 'showSidebar')
    .addToUi();
}

/**
 * 3. SIDEBAR FUNCTION
 */
function showSidebar() {
  // CHANGED: Must use createTemplateFromFile to allow includes
  var html = HtmlService.createTemplateFromFile('Sidebar')
      .evaluate()
      .setTitle('Technician Tap Log')
      .setWidth(450);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * NEW: INCLUDE FUNCTION
 * This allows Sidebar.html to pull in the content of other files.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename)
      .getContent();
}

/**
 * 4. GET CONFIGURATION (From Multiple External Spreadsheets)
 */
function getFormConfig() {
  var customers = [];
  var breweries = [];

  // IDs - Trimmed to remove accidental whitespace
  var custSpreadsheetId = "1FlJ7Ep3ntxyt2-yPuMlWqfEBNM7jFMUato9NmU2Z4lE".trim();
  var brewSpreadsheetId = "1bCjoP3Syr4c28XEh7QjViaBAbq246fsDcXliXUqxAAU".trim();

  // --- A. FETCH CUSTOMER DATA ---
  try {
    var custSS = SpreadsheetApp.openById(custSpreadsheetId);
    var custSheet = custSS.getSheetByName("sourceCustomerAddressReport");
    
    if (custSheet) {
      var custMap = getHeaderMap(custSheet, 3);
      var nameIdx = custMap['Address Name'];
      var addrIdx = custMap['AddressLine1'];
      
      if (nameIdx !== undefined && addrIdx !== undefined) {
        var custData = custSheet.getDataRange().getValues();
        for (var i = 3; i < custData.length; i++) {
          var row = custData[i];
          if (row.length > Math.max(nameIdx, addrIdx) && row[nameIdx] && row[nameIdx] !== "") {
            customers.push({ name: row[nameIdx], address: row[addrIdx] });
          }
        }
      } else {
        throw new Error("Headers 'Address Name' or 'AddressLine1' not found in Customer Sheet (checked Row 3).");
      }
    } else {
      throw new Error("Sheet 'sourceCustomerAddressReport' not found.");
    }
  } catch (e) {
    throw new Error("Customer DB Error: " + e.message + " (Check Script Permissions)");
  }

  // --- B. FETCH BREWERY DATA ---
  try {
    var brewSS = SpreadsheetApp.openById(brewSpreadsheetId);
    var brewSheet = brewSS.getSheetByName("Breweries");
    
    if (brewSheet) {
      var brewMap = getHeaderMap(brewSheet); 
      var brewIdx = brewMap['Brewery'];
      if (brewIdx !== undefined) {
        var brewData = brewSheet.getDataRange().getValues();
        for (var j = 1; j < brewData.length; j++) {
          var row = brewData[j];
          if (row.length > brewIdx && row[brewIdx] && row[brewIdx] !== "") {
            breweries.push(row[brewIdx]);
          }
        }
      } else {
        throw new Error("Header 'Brewery' not found in Brewery Sheet.");
      }
    } else {
      throw new Error("Sheet 'Breweries' not found.");
    }
  } catch (e) {
    throw new Error("Brewery DB Error: " + e.message);
  }

  return {
    userEmail: getUserEmail(),
    customers: customers,
    breweries: breweries
  };
}

/**
 * 5. HELPER: GET HEADER MAP
 */
function getHeaderMap(sheet, rowNum) {
  var r = rowNum || 1;
  if (sheet.getLastColumn() < 1 || sheet.getLastRow() < r) return {};
  var headers = sheet.getRange(r, 1, 1, sheet.getLastColumn()).getValues()[0];
  var map = {};
  for (var i = 0; i < headers.length; i++) {
    var header = headers[i].toString().trim();
    if (header) {
      map[header] = i;
    }
  }
  return map;
}

/**
 * 6. GET CUSTOMER HISTORY (Hybrid)
 */
function getCustomerHistory(customerName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // --- PART A: Get System Info from 'SystemDetails' ---
  var sysSheet = ss.getSheetByName("SystemDetails");
  var systemInfo = { systemType: "", totalTaps: "" };
  
  if (sysSheet && sysSheet.getLastRow() > 1) {
    var sysData = sysSheet.getDataRange().getValues();
    var sysMap = getHeaderMap(sysSheet);
    
    if (sysMap['Customer Name'] !== undefined) {
      for (var i = 1; i < sysData.length; i++) {
        if (String(sysData[i][sysMap['Customer Name']]) === String(customerName)) {
          systemInfo.systemType = sysData[i][sysMap['System Type']];
          systemInfo.totalTaps = sysData[i][sysMap['Total Number of Taps']];
          break; 
        }
      }
    }
  }

  // --- PART B: Get Last Batch Lines from 'Form Responses' ---
  var respSheet = ss.getSheetByName("Form Responses");
  if (!respSheet || respSheet.getLastRow() <= 1) return null;

  var data = respSheet.getDataRange().getValues();
  var map = getHeaderMap(respSheet);
  
  var customerRows = [];
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][map['Customer Name']]) === String(customerName)) {
      customerRows.push(data[i]);
    }
  }
  
  if (customerRows.length === 0) {
    if (systemInfo.systemType !== "") {
       return {
         timestamp: "No logs yet",
         systemType: systemInfo.systemType,
         totalTaps: systemInfo.totalTaps,
         lines: []
       };
    }
    return null;
  }

  customerRows.sort(function(a, b) {
    var dateA = new Date(a[map['Timestamp']]).getTime();
    var dateB = new Date(b[map['Timestamp']]).getTime();
    return dateB - dateA; 
  });
  var latestRow = customerRows[0];
  var latestTime = new Date(latestRow[map['Timestamp']]).getTime();
  
  var batchLines = [];
  for (var k = 0; k < customerRows.length; k++) {
    var row = customerRows[k];
    var rowTime = new Date(row[map['Timestamp']]).getTime();
    
    if (Math.abs(rowTime - latestTime) < 60000) { 
       batchLines.push(parseLineFromRow(row, map));
    } else {
       break; 
    }
  }

  batchLines.reverse();
  return {
    timestamp: latestRow[map['Timestamp']].toLocaleString(), 
    systemType: systemInfo.systemType || latestRow[map['System Type']], // Prefer SystemDetails
    totalTaps: systemInfo.totalTaps || latestRow[map['Total Number of Taps']],
    lines: batchLines
  };
}

function parseLineFromRow(row, map) {
  return {
    lineId: row[map['Line ID']],
    brewery: row[map['Brewery']],
    brand: row[map['Brand']],
    splitLine: (String(row[map['Split Line']]).toUpperCase() === "TRUE") ? 'on' : 'off',
    pointsDispense: row[map['Points of Dispense']],
    cleaned: row[map['Cleaned']],
    rotatorLine: (String(row[map['Rotator Line']]).toUpperCase() === "TRUE") ? 'on' : 'off'
  };
}

function getUserEmail() {
  try {
    return Session.getActiveUser().getEmail();
  } catch (e) {
    return "";
  }
}

/**
 * 7. UPDATE SYSTEM DETAILS
 */
function updateSystemDetails(common, timestamp) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("SystemDetails");
  
  if (!sheet) return; 
  
  var map = getHeaderMap(sheet);
  var data = sheet.getDataRange().getValues();
  var rowIndex = -1;
  if (map['Customer Name'] !== undefined) {
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][map['Customer Name']]) === String(common.customerName)) {
        rowIndex = i + 1;
        break;
      }
    }
  }
  
  var colSys = map['System Type'] !== undefined ? map['System Type'] + 1 : 2;
  var colTaps = map['Total Number of Taps'] !== undefined ? map['Total Number of Taps'] + 1 : 3;
  var colTime = map['Timestamp'] !== undefined ? map['Timestamp'] + 1 : 4;
  if (rowIndex > 0) {
    sheet.getRange(rowIndex, colSys).setValue(common.systemType);
    sheet.getRange(rowIndex, colTaps).setValue(common.totalTaps);
    sheet.getRange(rowIndex, colTime).setValue(timestamp);
  } else {
    var lastCol = sheet.getLastColumn();
    var newRowArr = new Array(lastCol).fill("");
    if (map['Customer Name'] !== undefined) newRowArr[map['Customer Name']] = common.customerName;
    if (map['System Type'] !== undefined) newRowArr[map['System Type']] = common.systemType;
    if (map['Total Number of Taps'] !== undefined) newRowArr[map['Total Number of Taps']] = common.totalTaps;
    if (map['Timestamp'] !== undefined) newRowArr[map['Timestamp']] = timestamp;
    sheet.appendRow(newRowArr);
  }
}

/**
 * 8. PROCESS BATCH SUBMISSION
 */
function processBatch(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Form Responses");
  if (!sheet) sheet = ss.getActiveSheet();

  var map = getHeaderMap(sheet);
  var lastColIndex = sheet.getLastColumn();
  
  var common = data.common;
  var lines = data.lines;   
  var timestamp = new Date();
  
  // Update the separate SystemDetails sheet
  updateSystemDetails(common, timestamp);
  var rowsToWrite = [];
  
  for (var i = 0; i < lines.length; i++) {
    var line = lines[i];
    var newRow = new Array(lastColIndex).fill("");
    
    var isSplit = line.splitLine === 'on' ? "TRUE" : "FALSE";
    var isRotator = line.rotatorLine === 'on' ? "TRUE" : "FALSE";
    var pointsOfDispense = (isSplit === "TRUE") ? line.pointsDispense : 1;
    // --- MAPPING DATA TO COLUMNS ---
    if (map['Timestamp'] !== undefined) newRow[map['Timestamp']] = timestamp;
    if (map['Technician Name'] !== undefined) newRow[map['Technician Name']] = common.techName;
    if (map['Customer Name'] !== undefined) newRow[map['Customer Name']] = common.customerName;
    // REMOVED: Address, System Type, and Total Taps are no longer written to the Log
    // if (map['Address'] !== undefined) newRow[map['Address']] = common.customerAddress;
    // if (map['System Type'] !== undefined) newRow[map['System Type']] = common.systemType;
    // if (map['Total Number of Taps'] !== undefined) newRow[map['Total Number of Taps']] = common.totalTaps;
    if (map['Line ID'] !== undefined) newRow[map['Line ID']] = line.lineId;
    if (map['Brewery'] !== undefined) newRow[map['Brewery']] = line.brewery;
    if (map['Brand'] !== undefined) newRow[map['Brand']] = line.brand;
    if (map['Split Line'] !== undefined) newRow[map['Split Line']] = isSplit;
    if (map['Points of Dispense'] !== undefined) newRow[map['Points of Dispense']] = pointsOfDispense;
    if (map['Cleaned'] !== undefined) newRow[map['Cleaned']] = line.cleaned;
    if (map['Rotator Line'] !== undefined) newRow[map['Rotator Line']] = isRotator;

    rowsToWrite.push(newRow);
  }
  
  if (rowsToWrite.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rowsToWrite.length, lastColIndex).setValues(rowsToWrite);
  }
  return true;
}

/**
 * --- MANUAL AUTHORIZATION HELPER ---
 */
function forceAuthorization() {
  var custId = "1FlJ7Ep3ntxyt2-yPuMlWqfEBNM7jFMUato9NmU2Z4lE".trim();
  var brewId = "1bCjoP3Syr4c28XEh7QjViaBAbq246fsDcXliXUqxAAU".trim();
  
  console.log("Attempting to open Customer Sheet...");
  SpreadsheetApp.openById(custId);
  
  console.log("Attempting to open Brewery Sheet...");
  SpreadsheetApp.openById(brewId);
  
  console.log("Success! Permissions are active.");
}
