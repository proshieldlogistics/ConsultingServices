// Paste this into Extensions > Apps Script in your Google Sheet.
// Creates one tab per form type (order, quote, signup, status_check) automatically
// and emails you when a new order, quote request, or sign-up arrives.

var NOTIFY_EMAIL = "proshieldlogistics@gmail.com";          // <-- your email address(es), comma-separated
var NOTIFY_TYPES = ["order", "quote", "signup"]; // which form types trigger an email
var SEND_CUSTOMER_CONFIRMATION = true;          // email the customer a receipt for orders

function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var type = data.type || "other";
  var sheet = ss.getSheetByName(type) || ss.insertSheet(type);
  var keys = Object.keys(data).filter(function (k) { return k !== "type"; });

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["timestamp"].concat(keys));
  }
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  keys.forEach(function (k) {
    if (headers.indexOf(k) === -1) {
      sheet.getRange(1, headers.length + 1).setValue(k);
      headers.push(k);
    }
  });
  var row = headers.map(function (h) {
    return h === "timestamp" ? new Date() : (data[h] !== undefined ? data[h] : "");
  });
  sheet.appendRow(row);

  // Email notifications must never block saving the row
  try { notify(type, data, ss.getUrl()); } catch (err) { console.error(err); }

  return ContentService.createTextOutput("ok");
}

function notify(type, data, sheetUrl) {
  if (NOTIFY_TYPES.indexOf(type) === -1) return;

  var labels = { order: "New order", quote: "New quote request", signup: "New business account sign-up" };
  var subject = "[ProShield Logistics] " + labels[type] +
    (data.orderId ? " " + data.orderId : "") +
    (data.total ? " - $" + data.total : "");

  var lines = Object.keys(data)
    .filter(function (k) { return k !== "type"; })
    .map(function (k) { return k + ": " + data[k]; });
  lines.push("", "Open the sheet: " + sheetUrl);

  MailApp.sendEmail({
    to: NOTIFY_EMAIL,
    subject: subject,
    body: lines.join("\n"),
    replyTo: data.email || NOTIFY_EMAIL,
    name: "ProShield Logistics Website"
  });

  if (type === "order" && SEND_CUSTOMER_CONFIRMATION && data.email) {
    MailApp.sendEmail({
      to: data.email,
      subject: "We received your order " + (data.orderId || ""),
      body: "Thank you for your order with ProShield Logistics.\n\n" +
            "Order number: " + data.orderId + "\n" +
            "Items: " + data.items + "\n" +
            "Subtotal: $" + data.subtotal + "\n" +
            (Number(data.discount) ? "Discount (" + data.discountCode + "): -$" + data.discount + "\n" : "") +
            "Shipping: $" + data.shipping + "\n" +
            "Tax: $" + data.tax + "\n" +
            "Total: $" + data.total + "\n\n" +
            "We will contact you to confirm shipping and payment.",
      replyTo: NOTIFY_EMAIL,
      name: "ProShield Logistics"
    });
  }
}
