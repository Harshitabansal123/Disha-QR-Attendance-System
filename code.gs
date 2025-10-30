function onFormSubmit(e) {
  if (!e) return;

  var sheet = e.source.getActiveSheet(); // ✅ safer for triggers
  var row = e.range.getRow();

  var name = sheet.getRange(row, 2).getValue();     // Column B - Name
  var email = sheet.getRange(row, 3).getValue();    // Column C - Email
  var timestamp = sheet.getRange(row, 1).getValue();// Column A - Timestamp

  // Create unique ID
  var uniqueId = Utilities.base64Encode(name + "_" + email + "_" + timestamp).replace(/=/g, "");

  // ✅ Replace this with your actual web app link after deployment
  var webAppUrl = "https://script.google.com/macros/s/AKfycbz4eVgedKXej99Q-X76qqJPxJWmx7XYQM_-PE7Lw8NjwyoeuMdNjzF62IqsUmIpYFr1/exec"; 

  // Generate QR link that opens attendance marking page
  var qrData = webAppUrl + "?id=" + encodeURIComponent(uniqueId);
  var qrUrl = "https://api.qrserver.com/v1/create-qr-code/?size=200x200&data=" + encodeURIComponent(qrData);

  // Save QR link in the sheet (for reference)
  sheet.getRange(row, 6).setValue(qrUrl); // Column F

  // Generate QR image
  var imageBlob = UrlFetchApp.fetch(qrUrl).getBlob().setName("qrcode.png");

  // Email content
  var subject = "🎟️ Disha 4.0 Registration QR Code";
  var message = `
Hello ${name},

Thank you for registering for Disha 4.0!
Please find your QR code below — show this at the venue for check-in.

Best regards,  
Team Disha 4.0
`;

  var htmlBody = `
  <p>Hello ${name},</p>
  <p>Thank you for registering for <b>Disha 4.0</b>!</p>
  <p>Show this QR code at the event for check-in:</p>
  <img src="cid:qrcode" width="200" height="200"/>
  <p>See you soon! 🎉</p>
  `;

  // Send QR email
  MailApp.sendEmail({
    to: email,
    subject: subject,
    body: message,
    htmlBody: htmlBody,
    inlineImages: { qrcode: imageBlob }
  });
}

// ✅ When someone scans the QR code, this runs
function doGet(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Form Responses 1");
  var id = e.parameter.id;
  
  if (!id) {
    return ContentService.createTextOutput("⚠️ Invalid QR code.").setMimeType(ContentService.MimeType.TEXT);
  }

  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var name = data[i][1];
    var email = data[i][2];
    var timestamp = data[i][0];
    var uniqueId = Utilities.base64Encode(name + "_" + email + "_" + timestamp).replace(/=/g, "");

    if (uniqueId === id) {
      sheet.getRange(i + 1, 7).setValue("Present"); // Column G for attendance
      return ContentService.createTextOutput("✅ Attendance marked for " + name + "!").setMimeType(ContentService.MimeType.TEXT);
    }
  }

  return ContentService.createTextOutput("❌ QR not recognized. Please contact event help desk.").setMimeType(ContentService.MimeType.TEXT);
}
