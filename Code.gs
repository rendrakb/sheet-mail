function sendPersonalizedEmails() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var dataRange = sheet.getDataRange();
  var data = dataRange.getValues();

  var headerRow = data[0];
  var emailIndex = headerRow.indexOf("email address");
  var nameIndex = headerRow.indexOf("name");
  var phoneNumberIndex = headerRow.indexOf("phone number");

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var recipientEmail = row[emailIndex];
    var recipientName = row[nameIndex];
    var recipientPhoneNumber = row[phoneNumberIndex];

    var subject = "Hello " + recipientName + ", this is an email from XXXX-XXXX";
    var body = "Hello " + recipientName + ", with phone number " + recipientPhoneNumber + ", you are confirmed for invitation to the XXXX-XXXX. Please confirm to phone number xxxx-xxxx or please confirm directly to XXXX-XXXX before the xx-xx-xxxx. Thanks";

    GmailApp.sendEmail(recipientEmail, subject, body);
  }
}