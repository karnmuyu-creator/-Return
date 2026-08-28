var SPREADSHEET_ID = "1sK0xC9tfoM6MZ2u8T1lebc6quFlTjtORS7sq6jJ_p0Q";

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('ระบบบริหารจัดการซากเคลมและซาก Return')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// Automatically ensure the custom columns exist in the DATA sheet
function initializeHeaders(sheet) {
  // Row 2 contains the headers of the DATA sheet
  var lastCol = sheet.getLastColumn();
  var headerRange = sheet.getRange(2, 1, 1, Math.max(lastCol, 22));
  var headers = headerRange.getValues()[0];
  
  // Custom columns to append if they don't exist
  var customCols = [
    "สถานะซากเคลม", 
    "วันที่รับกลับ", 
    "เลขที่บิลรับกลับ", 
    "กำหนดวันที่ส่งคืนซาก", 
    "การจัดการซาก", 
    "เลขที่บิลส่งคืนพนักงาน"
  ];
  
  var needsUpdate = false;
  if (headers.length < 28) {
    needsUpdate = true;
  } else {
    for (var i = 0; i < customCols.length; i++) {
      if (headers[22 + i] !== customCols[i]) {
        needsUpdate = true;
        break;
      }
    }
  }
  
  if (needsUpdate) {
    // Write starting from Column 23 (W)
    sheet.getRange(2, 23, 1, customCols.length).setValues([customCols]);
    SpreadsheetApp.flush();
  }
}

// Convert date cell value to YYYY-MM-DD
function parseDateValue(value) {
  if (value === null || value === undefined || value === "") return "";
  
  var date;
  if (value instanceof Date) {
    date = value;
  } else if (typeof value === "number") {
    // Excel/Google Sheets date serial number (e.g. 46059 or 244533)
    // Excel epoch is Dec 30, 1899
    date = new Date(Math.round((value - 25569) * 86400 * 1000));
  } else if (typeof value === "string") {
    var cleanVal = value.trim();
    if (!cleanVal) return "";
    
    // Check if it's a serial number string
    if (/^\d+(\.\d+)?$/.test(cleanVal)) {
      date = new Date(Math.round((parseFloat(cleanVal) - 25569) * 86400 * 1000));
    } else {
      // Try to parse format DD/MM/YYYY or DD/MM/YY or DD-MM-YYYY
      var parts = cleanVal.split(/[\/\-]/);
      if (parts.length === 3) {
        var day = parseInt(parts[0], 10);
        var month = parseInt(parts[1], 10) - 1; // 0-based month in JS
        var year = parseInt(parts[2], 10);
        // Correct 2-digit years if present
        if (year < 100) year += (year < 50 ? 2000 : 1900);
        date = new Date(year, month, day);
      } else {
        date = new Date(cleanVal);
      }
    }
  }
  
  if (date && !isNaN(date.getTime())) {
    var year = date.getFullYear();
    // B.E. to A.D. conversion (e.g. 2569 to 2026)
    if (year > 2400) {
      year -= 543;
    }
    var mm = ("0" + (date.getMonth() + 1)).slice(-2);
    var dd = ("0" + date.getDate()).slice(-2);
    return year + "-" + mm + "-" + dd;
  }
  
  return "";
}

// Fetch all claims (DATA) and return salvage data
function getWorkspaceData() {
  try {
    var ss = getSpreadsheet();
    
    // 1. Fetch DATA Sheet (Claim Salvage)
    var claimSheet = ss.getSheetByName("DATA");
    if (!claimSheet) throw new Error("ไม่พบชีท 'DATA' ในไฟล์ Google Sheets");
    
    // Ensure tracking columns exist
    initializeHeaders(claimSheet);
    
    var claimLastRow = claimSheet.getLastRow();
    var claimData = [];
    if (claimLastRow >= 3) {
      // Retrieve values from Row 3 to last row, columns 1 to 28
      var values = claimSheet.getRange(3, 1, claimLastRow - 2, 28).getValues();
      for (var i = 0; i < values.length; i++) {
        var row = values[i];
        var billNo = String(row[3] || "").trim();
        var billType = String(row[7] || "").trim();
        
        // Skip empty rows and filter for 'Normal' bill types
        if (!billNo) continue;
        
        var claimDate = parseDateValue(row[2]);
        var billDate = parseDateValue(row[4]);
        var claimApproveDate = parseDateValue(row[18]);
        
        // Custom columns (23 to 28)
        var salvageStatus = String(row[22] || "").trim();
        var dateReceived = parseDateValue(row[23]);
        var billReceived = String(row[24] || "").trim();
        var scheduledReturnDate = parseDateValue(row[25]);
        var salvageAction = String(row[26] || "").trim();
        var empBillNo = String(row[27] || "").trim();
        
        // Claim confirmed value
        var claimValue = 0;
        if (row[20] !== undefined && row[20] !== null && row[20] !== "") {
          claimValue = parseFloat(String(row[20]).replace(/,/g, "")) || 0;
        }
        
        claimData.push({
          rowNumber: i + 3, // Row index in spreadsheet
          seq: row[0],
          claimNo: String(row[1] || "").trim(),
          claimDate: claimDate,
          billNo: billNo,
          billDate: billDate,
          damageType: String(row[5] || "").trim(),
          customerType: String(row[6] || "").trim(),
          billType: billType,
          sender: String(row[8] || "").trim(),
          inspector: String(row[9] || "").trim(),
          stdSummary: String(row[10] || "").trim(),
          dc1: String(row[11] || "").trim(),
          dc2: String(row[12] || "").trim(),
          dc3: String(row[13] || "").trim(),
          responsible: String(row[14] || "").trim(),
          evaluator: String(row[15] || "").trim(),
          deductDoc: String(row[16] || "").trim(), // e.g. ส่งพระราม 9
          approver: String(row[17] || "").trim(),
          claimApproveDate: claimApproveDate,
          claimApproveStatus: String(row[19] || "").trim(),
          claimValue: claimValue,
          pendingReason: String(row[21] || "").trim(),
          // Custom columns
          salvageStatus: salvageStatus,
          dateReceived: dateReceived,
          billReceived: billReceived,
          scheduledReturnDate: scheduledReturnDate,
          salvageAction: salvageAction,
          empBillNo: empBillNo
        });
      }
    }
    
    // 2. Fetch ซาก Return Sheet
    var returnSheet = ss.getSheetByName("ซาก Return");
    if (!returnSheet) throw new Error("ไม่พบชีท 'ซาก Return' ในไฟล์ Google Sheets");
    
    var returnLastRow = returnSheet.getLastRow();
    var returnData = [];
    if (returnLastRow >= 2) {
      // Row 1 contains headers, Row 2 to last row contains data
      var values = returnSheet.getRange(2, 1, returnLastRow - 1, returnSheet.getLastColumn()).getValues();
      for (var i = 0; i < values.length; i++) {
        var row = values[i];
        var billNo = String(row[2] || "").trim();
        if (!billNo) continue; // Skip empty rows
        
        var billDate = parseDateValue(row[3]);
        var docDate = parseDateValue(row[6]);
        var compensationDate = parseDateValue(row[7]);
        var claimOutDate = parseDateValue(row[12]);
        
        var billValue = parseFloat(String(row[20] || "").replace(/,/g, "")) || 0;
        var damageValue = parseFloat(String(row[21] || "").replace(/,/g, "")) || 0;
        var actualCompensation = parseFloat(String(row[22] || "").replace(/,/g, "")) || 0;
        var productQty = parseFloat(row[31]) || 0;
        
        returnData.push({
          rowNumber: i + 2,
          seq: row[0],
          retNo: String(row[1] || "").trim(),
          billNo: billNo,
          billDate: billDate,
          paymentType: String(row[4] || "").trim(),
          clearStatus: String(row[5] || "").trim(), // e.g. 01 รับเรื่อง
          docDate: docDate, // Date documents received / Start of 30 days
          compensationDate: compensationDate,
          compensationType: String(row[8] || "").trim(),
          depositNo: String(row[9] || "").trim(),
          bankCode: String(row[10] || "").trim(),
          claimOutDate: claimOutDate,
          claimDuration: row[13],
          pendingDuration: row[14],
          mainProblem: String(row[15] || "").trim(),
          subProblem: String(row[16] || "").trim(),
          carCode: String(row[17] || "").trim(),
          insuranceClaimNo: String(row[18] || "").trim(),
          accidentPoint: String(row[19] || "").trim(),
          billValue: billValue,
          damageValue: damageValue,
          actualCompensation: actualCompensation,
          salvageStatus: String(row[23] || "").trim(),
          responsibility: String(row[24] || "").trim(),
          hrDeductNo: String(row[25] || "").trim(),
          productType: String(row[26] || "").trim(),
          senderCompany: String(row[27] || "").trim(),
          receiverCompany: String(row[28] || "").trim(),
          claimant: String(row[29] || "").trim(),
          productDetails: String(row[30] || "").trim(),
          productQty: productQty,
          unit: String(row[32] || "").trim(),
          sourceDc: String(row[33] || "").trim(),
          destDc: String(row[34] || "").trim(),
          incidentDc: String(row[35] || "").trim(),
          region: String(row[36] || "").trim(),
          customerNotifiedUnit: String(row[37] || "").trim(),
          billStatus: String(row[38] || "").trim(),
          causeDetails: String(row[39] || "").trim(),
          billStatusCur: String(row[40] || "").trim(),
          notes: String(row[41] || "").trim()
        });
      }
    }
    
    // 3. Extract unique DC names for slicer/filters from both sheets and the master 'index' sheet
    var dcSet = {};
    
    // First, load from the master index sheet if it exists
    var indexSheet = ss.getSheetByName("index");
    if (indexSheet) {
      var indexLastRow = indexSheet.getLastRow();
      if (indexLastRow >= 2) {
        var indexVals = indexSheet.getRange(2, 1, indexLastRow - 1, 1).getValues();
        for (var i = 0; i < indexVals.length; i++) {
          var dcVal = String(indexVals[i][0]).trim();
          if (dcVal) dcSet[dcVal] = true;
        }
      }
    }
    
    // Fallback: Scan claims and returns sheets for any other DCs
    claimData.forEach(function(item) {
      if (item.dc1) dcSet[item.dc1] = true;
      if (item.dc2) dcSet[item.dc2] = true;
      if (item.dc3) dcSet[item.dc3] = true;
    });
    
    returnData.forEach(function(item) {
      if (item.incidentDc) dcSet[item.incidentDc] = true;
      if (item.sourceDc) dcSet[item.sourceDc] = true;
      if (item.destDc) dcSet[item.destDc] = true;
    });
    
    var dcs = Object.keys(dcSet).sort();
    
    return {
      success: true,
      claims: claimData,
      returns: returnData,
      dcs: dcs
    };
    
  } catch (error) {
    return {
      success: false,
      error: error.message || error.toString()
    };
  }
}

// Update a row in the DATA sheet
function updateClaimRow(rowNumber, data) {
  try {
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName("DATA");
    if (!sheet) throw new Error("ไม่พบชีท 'DATA'");
    
    // Check ranges
    if (rowNumber < 3) throw new Error("แถวที่แก้ไขไม่ถูกต้อง");
    
    // Format dates to standard format or leave blank
    var formattedDateReceived = data.dateReceived ? parseDateValue(data.dateReceived) : "";
    var formattedScheduledReturnDate = data.scheduledReturnDate ? parseDateValue(data.scheduledReturnDate) : "";
    
    // Convert text to uppercase/trim
    var cleanBillReceived = String(data.billReceived || "").trim();
    var cleanEmpBillNo = String(data.empBillNo || "").trim();
    
    // Validate bill numbers if they are set (must be 13 digits)
    if (cleanBillReceived && !/^\d{13}$/.test(cleanBillReceived)) {
      throw new Error("เลขที่บิลรับกลับต้องเป็นตัวเลข 13 หลักเท่านั้น");
    }
    if (cleanEmpBillNo && !/^\d{13}$/.test(cleanEmpBillNo)) {
      throw new Error("เลขที่บิลส่งคืนพนักงานต้องเป็นตัวเลข 13 หลักเท่านั้น");
    }
    
    // Convert dates back to local formatting for spreadsheet (DD/MM/YYYY or Date object)
    // To ensure Google Sheets saves as correct date, we can write a JS Date object
    var dateReceivedObj = formattedDateReceived ? new Date(formattedDateReceived) : "";
    var scheduledReturnDateObj = formattedScheduledReturnDate ? new Date(formattedScheduledReturnDate) : "";
    
    // Write values to cells starting from column 23 (W) to 28 (AB)
    // 23: สถานะซากเคลม
    // 24: วันที่รับกลับ
    // 25: เลขที่บิลรับกลับ
    // 26: กำหนดวันที่ส่งคืนซาก
    // 27: การจัดการซาก
    // 28: เลขที่บิลส่งคืนพนักงาน
    
    var updates = [
      [
        data.salvageStatus || "",
        dateReceivedObj,
        cleanBillReceived,
        scheduledReturnDateObj,
        data.salvageAction || "",
        cleanEmpBillNo
      ]
    ];
    
    sheet.getRange(rowNumber, 23, 1, 6).setValues(updates);
    SpreadsheetApp.flush();
    
    return {
      success: true
    };
  } catch (error) {
    return {
      success: false,
      error: error.message || error.toString()
    };
  }
}
