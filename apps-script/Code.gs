function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Shopee PayLater Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function checkAndInitSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = ss.getSheetByName('ตั้งค่าระบบ');
  var logsSheet = ss.getSheetByName('ประวัติการโอน');

  if (!settingsSheet || settingsSheet.getLastColumn() < 11 || settingsSheet.getLastRow() < 8) {
    if (!settingsSheet) settingsSheet = ss.insertSheet('ตั้งค่าระบบ');

    var setup = [
      ['หัวข้อตั้งค่า', 'ค่าที่กำหนด', 'คำอธิบาย', '', '', '', '', '', '', '', ''],
      ['Folder ID', '', 'ID โฟลเดอร์เก็บสลิป/รูป', '', '', '', '', '', '', '', ''],
      ['App Color', '#10b981', 'รหัสสีแอป (Hex)', '', '', '', '', '', '', '', ''],
      ['Global Due Date', '5', 'วันที่ครบกำหนด (ใส่เลข)', '', '', '', '', '', '', '', ''],
      ['Admin Username', 'admin', 'ชื่อผู้ใช้สำหรับแอดมิน', '', '', '', '', '', '', '', ''],
      ['Admin Password', '1234', 'รหัสผ่านแอดมิน (ยกเลิกการใช้แล้ว)', '', '', '', '', '', '', '', ''],
      ['PromptPay Number', '0825424340', 'เบอร์พร้อมเพย์รับเงิน', '', '', '', '', '', '', '', ''],
      ['ชื่อ-สกุล', 'Username', 'Password', 'วันชำระ', 'ยอดทั้งหมด', 'ยอดงวดละ', 'งวดทั้งหมด', 'จ่ายแล้ว', 'ค่าอื่นๆ', 'ชื่อสินค้า', 'รูปลิงก์สินค้า']
    ];
    settingsSheet.getRange(1, 1, setup.length, 11).setValues(setup);
    settingsSheet.getRange('A1:C1').setBackground('#1e293b').setFontColor('white').setFontWeight('bold');
    settingsSheet.getRange('A8:K8').setBackground('#334155').setFontColor('white').setFontWeight('bold');
    settingsSheet.setColumnWidths(1, 11, 120);
  }

  if (!logsSheet || logsSheet.getLastColumn() < 7) {
    if (!logsSheet) logsSheet = ss.insertSheet('ประวัติการโอน');
    if(logsSheet.getLastRow() === 0) {
        logsSheet.getRange(1, 1, 1, 7).setValues([['วันที่-เวลา', 'ชื่อผู้โอน', 'ชื่อสินค้า', 'จำนวนเงิน', 'ลิงก์สลิป', 'สถานะ', 'RowId']]);
        logsSheet.getRange('A1:G1').setBackground('#1e293b').setFontColor('white').setFontWeight('bold');
        logsSheet.setColumnWidths(1, 7, 150);
    }
  }
}

function getAppData() {
  checkAndInitSheets();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = {
    folderId: ss.getSheetByName('ตั้งค่าระบบ').getRange('B2').getValue().toString(),
    appColor: ss.getSheetByName('ตั้งค่าระบบ').getRange('B3').getValue().toString() || '#10b981',
    globalDate: ss.getSheetByName('ตั้งค่าระบบ').getRange('B4').getValue().toString(),
    adminUser: ss.getSheetByName('ตั้งค่าระบบ').getRange('B5').getValue().toString().trim() || 'admin',
    adminPass: ss.getSheetByName('ตั้งค่าระบบ').getRange('B6').getValue().toString().trim() || '1234',
    promptpay: ss.getSheetByName('ตั้งค่าระบบ').getRange('B7').getValue().toString().trim() || '0825424340',
    users: {},
    logs: []
  };

  var data = ss.getSheetByName('ตั้งค่าระบบ').getDataRange().getValues();
  for (var i = 8; i < data.length; i++) {
    var username = data[i][1] ? data[i][1].toString().trim() : "";
    if (username && data[i][2]) {
      if(!config.users[username]) {
        config.users[username] = {
          name: data[i][0] ? data[i][0].toString().trim() : "",
          username: username,
          password: data[i][2].toString().trim(),
          products: []
        };
      }

      config.users[username].products.push({
        rowId: i + 1,
        dueDate: data[i][3] ? data[i][3].toString().trim() : "",
        totalAmount: data[i][4] ? data[i][4].toString().trim() : "0",
        installment: data[i][5] ? data[i][5].toString().trim() : "0",
        totalPeriods: data[i][6] ? data[i][6].toString().trim() : "0",
        paidPeriods: data[i][7] ? data[i][7].toString().trim() : "0",
        otherExp: data[i][8] ? data[i][8].toString().trim() : "0",
        productName: data[i][9] ? data[i][9].toString().trim() : "สินค้าทั่วไป",
        productImage: (data[i].length >= 11 && data[i][10]) ? data[i][10].toString().trim() : ""
      });
    }
  }

  var logsData = ss.getSheetByName('ประวัติการโอน').getDataRange().getValues();
  for (var j = 1; j < logsData.length; j++) {
    if (logsData[j][1]) {
      var pName = logsData[j].length >= 7 ? logsData[j][2].toString() : "สินค้าทั่วไป";
      var amt = logsData[j].length >= 7 ? logsData[j][3].toString() : logsData[j][2].toString();
      var slip = logsData[j].length >= 7 ? logsData[j][4].toString() : logsData[j][3].toString();
      var stat = logsData[j].length >= 7 ? logsData[j][5].toString() : (logsData[j][4] ? logsData[j][4].toString() : 'รอตรวจสอบ');
      var rId = logsData[j].length >= 7 ? logsData[j][6].toString() : "";

      config.logs.push({
        logRowId: j + 1,
        date: logsData[j][0].toString(),
        name: logsData[j][1].toString(),
        productName: pName,
        amount: amt,
        slip: slip,
        status: stat || 'รอตรวจสอบ',
        productRowId: rId
      });
    }
  }
  // จัดเรียง log ล่าสุดอยู่บน
  config.logs.reverse();

  return config;
}

function uploadPayment(formObject) {
  try {
    var config = getAppData();
    if (!config.folderId) return "Error: ยังไม่ได้ตั้งค่า Folder ID";

    var folder = DriveApp.getFolderById(config.folderId);
    var uName = formObject.userName;
    var targetProductRow = parseInt(formObject.productId);
    var pName = formObject.productName || "สินค้าทั่วไป";

    var d = new Date();
    var dateStr = Utilities.formatDate(d, Session.getScriptTimeZone(), "ddMMyy_HHmm");
    var newFileName = uName + "_" + pName + "_" + dateStr;

    var blob = formObject.slipFile;
    blob.setName(newFileName);
    var file = folder.createFile(blob);

    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var directUrl = "https://lh3.googleusercontent.com/d/" + file.getId();

    var dateFormatted = Utilities.formatDate(d, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss");
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ประวัติการโอน');

    sheet.appendRow(["'" + dateFormatted, "'" + uName, "'" + pName, "'" + formObject.amount, "'" + directUrl, "'รอตรวจสอบ", targetProductRow]);
    return "Success";
  } catch (e) { return "Error: " + e.toString(); }
}

function confirmPaymentLog(logRowId, productRowId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var logsSheet = ss.getSheetByName('ประวัติการโอน');

    logsSheet.getRange(logRowId, 6).setValue("'ยืนยันแล้ว");

    if (productRowId && productRowId !== "undefined" && productRowId !== "null" && productRowId !== "") {
        var settingsSheet = ss.getSheetByName('ตั้งค่าระบบ');
        var currentPaid = parseInt(settingsSheet.getRange(productRowId, 8).getValue()) || 0;
        settingsSheet.getRange(productRowId, 8).setValue("'" + (currentPaid + 1));
    }

    return "Success";
  } catch(e) { return "Error: " + e.toString(); }
}

function saveGlobalSettings(settings) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ตั้งค่าระบบ');
    sheet.getRange('B2').setValue("'" + settings.folderId);
    sheet.getRange('B3').setValue("'" + settings.appColor);
    sheet.getRange('B4').setValue("'" + settings.globalDate);
    sheet.getRange('B5').setValue("'" + settings.adminUser);
    sheet.getRange('B6').setValue("'" + settings.adminPass);
    sheet.getRange('B7').setValue("'" + settings.promptpay);
    return "Success";
  } catch(e) { return e.toString(); }
}

function saveAdminUserForm(formObject) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('ตั้งค่าระบบ');
    var targetRow = parseInt(formObject.rowId) || -1;

    var imageUrl = formObject.oldProductImage || "";

    // Check if a new file was uploaded
    var blob = formObject.productImageFile;
    if (blob && blob.getName && blob.getName() !== "") {
        var folderId = sheet.getRange('B2').getValue().toString();
        if (!folderId) return "Error: ต้องตั้งค่า Folder ID ก่อนจึงจะอัปโหลดรูปได้";
        var folder = DriveApp.getFolderById(folderId);
        var dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "ddMMyy_HHmmss");
        var newFileName = "Product_" + formObject.username + "_" + dateStr;
        blob.setName(newFileName);
        var file = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        imageUrl = "https://lh3.googleusercontent.com/d/" + file.getId();
    }

    var rowData = [
      "'" + formObject.name,
      "'" + formObject.username,
      "'" + formObject.password,
      "'" + formObject.dueDate,
      "'" + (formObject.totalAmount || "0"),
      "'" + (formObject.installment || "0"),
      "'" + (formObject.totalPeriods || "0"),
      "'" + (formObject.paidPeriods || "0"),
      "'" + (formObject.otherExp || "0"),
      "'" + (formObject.productName || "สินค้าทั่วไป"),
      "'" + imageUrl
    ];

    if (targetRow !== -1) {
      sheet.getRange(targetRow, 1, 1, 11).setValues([rowData]);
      var allData = sheet.getDataRange().getValues();
      for(var i=8; i<allData.length; i++) {
        if(allData[i][1] === formObject.username) {
            sheet.getRange(i+1, 1).setValue("'" + formObject.name);
            sheet.getRange(i+1, 3).setValue("'" + formObject.password);
        }
      }
    } else {
      sheet.appendRow(rowData);
    }
    return "Success";
  } catch(e) {
    return "Error: " + e.toString();
  }
}

function saveUserPersonal(user) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ตั้งค่าระบบ');
    var data = sheet.getDataRange().getValues();
    for (var i = 8; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString().trim() === user.username) {
        sheet.getRange(i + 1, 1).setValue("'" + user.name);
        sheet.getRange(i + 1, 3).setValue("'" + user.password);
      }
    }
    return "Success";
  } catch(e) { return e.toString(); }
}

function deleteUser(username) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ตั้งค่าระบบ');
    var data = sheet.getDataRange().getValues();
    for (var i = data.length - 1; i >= 8; i--) {
      if (data[i][1] && data[i][1].toString().trim() === username) {
        sheet.deleteRow(i + 1);
      }
    }
    return "Success";
  } catch(e) { return e.toString(); }
}

function deleteProduct(rowId) {
    try {
        var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ตั้งค่าระบบ');
        sheet.deleteRow(rowId);
        return "Success";
    } catch(e) { return e.toString(); }
}
