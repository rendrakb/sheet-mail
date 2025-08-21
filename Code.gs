function sendPersonalizedEmails() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var data = sheet.getDataRange().getValues();

  if (data.length < 2) {
    Logger.log("No data rows found.");
    return;
  }

  var headerRow = data[0].map(String).map((h) => h.trim().toLowerCase());
  var emailIndex = headerRow.indexOf("email address");
  var nameIndex = headerRow.indexOf("name");
  var phoneIndex = headerRow.indexOf("phone number");

  if (emailIndex === -1 || nameIndex === -1 || phoneIndex === -1) {
    throw new Error(
      "One or more required columns (email address, name, phone number) not found."
    );
  }

  for (var i = 1; i < data.length; i++) {
    try {
      var row = data[i];
      var recipientEmail = String(row[emailIndex]).trim();
      var recipientName = String(row[nameIndex]).trim();
      var recipientPhone = String(row[phoneIndex]).trim();

      if (!recipientEmail || !recipientName) {
        Logger.log("Skipping row " + (i + 1) + ": Missing required data.");
        continue;
      }

      if (!recipientEmail.match(/^[^\s@]+@[^\s@]+\.[^\s@]+$/)) {
        Logger.log("Invalid email at row " + (i + 1) + ": " + recipientEmail);
        continue;
      }

      var subject =
        "Hello " + recipientName + ", this is an email from XXXX-XXXX";
      var body =
        "Hello " +
        recipientName +
        ", with phone number " +
        recipientPhone +
        ", you are confirmed for invitation to the XXXX-XXXX.\n\n" +
        "Please confirm to phone number xxxx-xxxx or directly to XXXX-XXXX before the xx-xx-xxxx.\n\nThanks.";

      GmailApp.sendEmail(recipientEmail, subject, body);
      Logger.log("Email sent to " + recipientEmail);
    } catch (err) {
      Logger.log("Error at row " + (i + 1) + ": " + err.message);
    }
  }
}
