function sendEmailOnNewResponse(e) {
  // responses sheet
  const sheet = e.source.getActiveSheet();
  // just-submitted row
  const row = e.range.getRow();
  const lastCol = sheet.getLastColumn();

  // gets questions and answers
  // getRange(row, col, num rows, num cols)
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const values = sheet.getRange(row, 1, 1, lastCol).getValues()[0];

  // Build a simple message
  var subject = "";
  var lines = ["", ""];


  // Add all fields if you want
  for (let i = 0; i < headers.length; i++) {
    const question = headers[i];
    const answer = values[i];

    if (question && answer !== "" && answer != null) {
      lines.push("[" + question + "]: ");
      lines.push(answer);
      lines.push("");
    }
  }
  const body = lines.join("\n");


  // Create email list of emails you want to notify
  const emails = [""];

  // Send emails
  for(const email of emails) {
    MailApp.sendEmail(email, subject, body);
  }
}
