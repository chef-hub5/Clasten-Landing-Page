const ADMIN_EMAIL = "dclasten@gmail.com";
const SPREADSHEET_PROPERTY = "CONTACT_SPREADSHEET_ID";
const CONTACT_TOPICS = [
  "Request a product demo",
  "Hotel Management product question",
  "Suggest a Clasten system",
  "General question",
  "Privacy or security question"
];

function doGet() {
  return ContentService.createTextOutput("Clasten contact endpoint is active.");
}

function setupContactSheet() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getOrCreateContactSheet_();
    MailApp.getRemainingDailyQuota();
    const url = sheet.getParent().getUrl();
    Logger.log("Clasten contact spreadsheet: " + url);
    return url;
  } finally {
    lock.releaseLock();
  }
}

function doPost(event) {
  const parameters = event && event.parameter ? event.parameter : {};
  const requestId = String(parameters.callbackId || "");

  if (!/^[a-zA-Z0-9_-]{1,80}$/.test(requestId)) {
    return createResponse_(requestId, false, "The request could not be verified. Please try again.");
  }

  if (String(parameters.website || "").trim()) {
    return createResponse_(requestId, true, "Thank you. Your request was received.");
  }

  const name = cleanText_(parameters.name, 120, false);
  const email = cleanText_(parameters.email, 254, false);
  const topic = cleanText_(parameters.topic, 100, false);
  const message = cleanText_(parameters.message, 2000, true);

  if (
    !email ||
    !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) ||
    !CONTACT_TOPICS.includes(topic) ||
    name === null ||
    message === null
  ) {
    return createResponse_(requestId, false, "Please check your details and try again.");
  }

  let sheet;
  let row;
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);
    sheet = getOrCreateContactSheet_();
    sheet.appendRow([
      new Date(),
      safeSheetValue_(name),
      safeSheetValue_(email),
      safeSheetValue_(topic),
      safeSheetValue_(message),
      "Sending"
    ]);
    row = sheet.getLastRow();
  } catch (error) {
    console.error("Could not save contact request: " + error);
    return createResponse_(requestId, false, "We could not save your request. Please email " + ADMIN_EMAIL + ".");
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }

  let adminSent = false;
  let userSent = false;
  const requestBody = [
    "A new Clasten contact request was received.",
    "",
    "Name: " + (name || "Not provided"),
    "Reply email: " + email,
    "Request: " + topic,
    "",
    "Message:",
    message || "Not provided"
  ].join("\n");

  try {
    MailApp.sendEmail({
      to: ADMIN_EMAIL,
      subject: "Clasten contact request: " + topic,
      body: requestBody,
      replyTo: email
    });
    adminSent = true;
  } catch (error) {
    console.error("Could not send admin contact notification: " + error);
  }
  try {
    MailApp.sendEmail({
      to: email,
      subject: "We received your message - Clasten",
      body: [
        "Hello" + (name ? " " + name : "") + ",",
        "",
        "Thank you for contacting Clasten. We received your request and will get back to you.",
        "",
        "Request: " + topic,
        "",
        "Your message:",
        message || "Not provided",
        "",
        "Clasten",
        ADMIN_EMAIL
      ].join("\n")
    });
    userSent = true;
  } catch (error) {
    console.error("Could not send user contact confirmation: " + error);
  }

  const emailStatus = adminSent && userSent ? "Sent" : adminSent || userSent ? "Partial" : "Failed";
  try {
    sheet.getRange(row, 6).setValue(emailStatus);
  } catch (error) {
    console.error("Could not update contact email status: " + error);
  }

  if (adminSent && userSent) {
    return createResponse_(requestId, true, "Thanks! Your request was sent, and a confirmation email is on its way.");
  }
  return createResponse_(
    requestId,
    true,
    "Your request was saved, but we could not send all notification emails. You can also contact " + ADMIN_EMAIL + "."
  );
}

function getOrCreateSpreadsheet_() {
  const properties = PropertiesService.getScriptProperties();
  let spreadsheetId = properties.getProperty(SPREADSHEET_PROPERTY);
  if (!spreadsheetId) {
    const spreadsheet = SpreadsheetApp.create("Clasten Contact Requests");
    spreadsheetId = spreadsheet.getId();
    properties.setProperty(SPREADSHEET_PROPERTY, spreadsheetId);
  }
  return SpreadsheetApp.openById(spreadsheetId);
}

function getOrCreateContactSheet_() {
  const spreadsheet = getOrCreateSpreadsheet_();
  let sheet = spreadsheet.getSheetByName("Contacts");
  if (!sheet) {
    const defaultSheet = spreadsheet.getSheets()[0];
    if (spreadsheet.getSheets().length === 1 && defaultSheet.getLastRow() === 0) {
      defaultSheet.setName("Contacts");
      sheet = defaultSheet;
    } else {
      sheet = spreadsheet.insertSheet("Contacts");
    }
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Submitted", "Name", "Email", "Topic", "Message", "Email status"]);
  }
  return sheet;
}

function cleanText_(value, maxLength, preserveNewlines) {
  let text = String(value || "").replace(/\u0000/g, "").trim();
  if (text.length > maxLength) return null;
  if (preserveNewlines) {
    text = text.replace(/\r\n?/g, "\n").replace(/[ \t]+\n/g, "\n");
  } else {
    text = text.replace(/[\r\n\t]+/g, " ").replace(/\s+/g, " ");
  }
  return text;
}

function safeSheetValue_(value) {
  return /^[\s]*[=+\-@]/.test(value) ? "'" + value : value;
}

function createResponse_(requestId, success, message) {
  const payload = JSON.stringify({
    type: "clasten-contact-result",
    requestId: requestId,
    success: success,
    message: message
  });
  const html = "<!doctype html><html><body><script>window.top.postMessage(" +
    payload +
    ", '*');</script></body></html>";
  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
