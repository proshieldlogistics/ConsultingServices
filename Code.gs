// ProShield Logistics - Google Apps Script backend
// Paste into Extensions > Apps Script in your Google Sheet, then Deploy > New deployment > Web app
// (Execute as: Me, Who has access: Anyone). See README.md for full steps.
//
// Tabs used:
//   products      - sku | name | category | subcategory | price ($) | lot number | Quantity   (optional: image, active)
//   order         - created automatically; has a "status" column you edit (Received, Processing, Shipped, ...)
//   quote, signup, status_check - created automatically

var NOTIFY_EMAIL = "proshieldlogistics@gmail.com"; // comma-separated for several addresses
var NOTIFY_TYPES = ["order", "quote", "signup"];
var SEND_CUSTOMER_CONFIRMATION = true;   // email the customer a receipt for orders
var LOW_STOCK_AT = 3;                    // flag items in the owner email when stock falls to this or below

// The website reads these from the sheet, so this is the ONE place to change pricing.
var PRICING = {
  taxRate: 0.09125,
  taxShipping: false,
  shippingFee: 15,
  freeShippingOver: 250,
  codes: {
    WELCOME10: { type: "percent", value: 10 },
    SAVE20: { type: "fixed", value: 20 }
  }
};

// Which fields each form may store (anything else is ignored).
var FIELDS = {
  quote:  ["name", "email", "company", "details"],
  signup: ["name", "email", "company"],
  order:  ["name", "email", "phone", "address", "notes"]
};
var REQUIRED = {
  quote:  ["name", "email", "details"],
  signup: ["name", "email", "company"],
  order:  ["name", "email", "address"]
};

/* ------------------------------ web endpoints ------------------------------ */

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.action === "products") {
      return json_({ ok: true, products: readProducts_().list, pricing: PRICING });
    }
    if (p.action === "status") {
      return json_(lookupOrder_(String(p.order || ""), String(p.email || "")));
    }
    return json_({ ok: true, service: "ProShield Logistics" });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: "Server error" });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var data = JSON.parse(e.postData.contents);
    var type = String(data.type || "");
    if (!FIELDS[type]) return json_({ ok: false, error: "Unknown form type" });

    var clean = {};
    FIELDS[type].forEach(function (k) { clean[k] = String(data[k] == null ? "" : data[k]).trim().slice(0, 2000); });
    for (var i = 0; i < REQUIRED[type].length; i++) {
      if (!clean[REQUIRED[type][i]]) return json_({ ok: false, error: "Please fill in all required fields." });
    }
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(clean.email)) return json_({ ok: false, error: "Please enter a valid email address." });

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var record = clean, result = { ok: true };

    if (type === "order") {
      var built = buildOrder_(ss, data, clean);
      if (!built.ok) return json_(built);
      if (built.duplicate) return json_({ ok: true, orderId: built.orderId, duplicate: true });
      record = built.record;
      result = { ok: true, orderId: record.orderId, total: record.total };
      var low = built.low;
    }

    appendObject_(getSheet_(ss, type), record);

    try { notify_(type, record, ss.getUrl(), low || []); } catch (err) { console.error(err); }
    return json_(result);
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: "Server error. Please try again." });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ------------------------------ orders ------------------------------ */

// Re-prices the cart from the products tab, checks stock, and decrements it.
// The browser's totals are never trusted.
function buildOrder_(ss, data, clean) {
  var orderId = String(data.orderId || "");
  if (!/^ORD-[A-Z0-9]{4,20}$/.test(orderId)) return { ok: false, error: "Invalid order number." };

  // Same order submitted twice (e.g. a retry) -> acknowledge, don't duplicate
  var osheet = getSheet_(ss, "order");
  if (osheet.getLastRow() > 1) {
    var oh = osheet.getRange(1, 1, 1, osheet.getLastColumn()).getValues()[0];
    var idCol = oh.indexOf("orderId");
    if (idCol > -1) {
      var ids = osheet.getRange(2, idCol + 1, osheet.getLastRow() - 1, 1).getValues();
      for (var r = 0; r < ids.length; r++) if (ids[r][0] === orderId) return { ok: true, duplicate: true, orderId: orderId };
    }
  }

  var lines = [];
  try { lines = JSON.parse(data.lines || "[]"); } catch (e) {}
  if (!lines.length || lines.length > 100) return { ok: false, error: "Your cart is empty." };

  var cat = readProducts_();
  var bySku = {};
  cat.list.forEach(function (p) { bySku[p.sku] = p; });

  var merged = {};
  lines.forEach(function (l) {
    var q = Math.floor(Number(l.qty));
    if (l && l.sku && q > 0) merged[l.sku] = (merged[l.sku] || 0) + q;
  });

  var items = [], subtotal = 0, problems = [];
  Object.keys(merged).forEach(function (sku) {
    var p = bySku[sku], q = merged[sku];
    if (!p) { problems.push(sku + " is no longer available"); return; }
    if (q > p.qty) { problems.push(p.name + ": only " + p.qty + " in stock"); return; }
    subtotal += p.price * q;
    items.push({ p: p, q: q });
  });
  if (problems.length) return { ok: false, error: "Stock changed: " + problems.join("; "), stock: true };
  if (!items.length) return { ok: false, error: "Your cart is empty." };

  var code = String(data.discountCode || "").toUpperCase().trim();
  var promo = PRICING.codes[code];
  var discount = 0;
  if (promo) {
    discount = promo.type === "percent" ? subtotal * promo.value / 100 : promo.value;
    discount = Math.min(discount, subtotal);
  } else { code = ""; }
  var net = subtotal - discount;
  var shipping = net < PRICING.freeShippingOver ? PRICING.shippingFee : 0;
  var tax = (net + (PRICING.taxShipping ? shipping : 0)) * PRICING.taxRate;
  var r2 = function (n) { return (Math.round(n * 100) / 100).toFixed(2); };

  // Decrement stock
  var low = [];
  items.forEach(function (it) {
    var left = it.p.qty - it.q;
    cat.sheet.getRange(it.p.row, cat.qtyCol + 1).setValue(left);
    if (left <= LOW_STOCK_AT) low.push(it.p.name + " (" + it.p.sku + "): " + left + " left");
  });

  var record = {
    name: clean.name, email: clean.email, phone: clean.phone, address: clean.address, notes: clean.notes,
    orderId: orderId,
    items: items.map(function (it) { return it.q + " x " + it.p.name + " (" + it.p.sku + ", Lot " + (it.p.lot || "-") + ")"; }).join("; "),
    subtotal: r2(subtotal), discountCode: code, discount: r2(discount),
    tax: r2(tax), shipping: r2(shipping), total: r2(net + shipping + tax),
    status: "Received"
  };
  return { ok: true, record: record, low: low };
}

function lookupOrder_(orderId, email) {
  orderId = orderId.trim().toUpperCase();
  email = email.trim().toLowerCase();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var found = null;
  var sheet = ss.getSheetByName("order");
  if (sheet && sheet.getLastRow() > 1) {
    var vals = sheet.getDataRange().getValues();
    var h = vals[0];
    var iId = h.indexOf("orderId"), iEm = h.indexOf("email"), iSt = h.indexOf("status"),
        iTot = h.indexOf("total"), iTs = h.indexOf("timestamp");
    for (var r = 1; r < vals.length; r++) {
      if (String(vals[r][iId]).toUpperCase() === orderId && String(vals[r][iEm]).toLowerCase() === email) {
        found = {
          ok: true, orderId: orderId,
          status: (iSt > -1 && vals[r][iSt]) ? String(vals[r][iSt]) : "Received",
          total: iTot > -1 ? String(vals[r][iTot]) : "",
          date: iTs > -1 && vals[r][iTs] instanceof Date ? vals[r][iTs].toISOString() : ""
        };
        break;
      }
    }
  }
  try { appendObject_(getSheet_(ss, "status_check"), { order: orderId, email: email, found: found ? "yes" : "no" }); } catch (e) {}
  return found || { ok: false, error: "We couldn't find that order. Check the order number and the email used." };
}

/* ------------------------------ products ------------------------------ */

function readProducts_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("products");
  if (!sheet || sheet.getLastRow() < 2) return { list: [], sheet: sheet, qtyCol: -1 };
  var vals = sheet.getDataRange().getValues();
  var h = vals[0].map(function (x) { return String(x).toLowerCase().trim(); });
  var find = function (re) { for (var i = 0; i < h.length; i++) if (re.test(h[i])) return i; return -1; };
  var c = {
    sku: find(/^sku$/), name: find(/^name$/), cat: find(/^category$/), sub: find(/^sub/),
    price: find(/price/), lot: find(/lot/), qty: find(/^(quantity|qty|stock)$/),
    image: find(/^image/), active: find(/^active$/)
  };
  var list = [];
  for (var r = 1; r < vals.length; r++) {
    var v = vals[r], sku = String(v[c.sku] || "").trim();
    if (!sku) continue;
    if (c.active > -1 && /^(no|false|0|n)$/i.test(String(v[c.active]).trim())) continue;
    list.push({
      sku: sku,
      name: String(v[c.name] || ""),
      cat: String(v[c.cat] || "Other"),
      sub: String(v[c.sub] || ""),
      price: Number(v[c.price]) || 0,
      lot: v[c.lot] === "" || v[c.lot] == null ? "" : String(v[c.lot]),
      qty: c.qty > -1 ? Math.max(0, Math.floor(Number(v[c.qty]) || 0)) : 0,
      image: c.image > -1 ? String(v[c.image] || "") : "",
      row: r + 1
    });
  }
  return { list: list, sheet: sheet, qtyCol: c.qty };
}

/* ------------------------------ email ------------------------------ */

function notify_(type, data, sheetUrl, low) {
  if (NOTIFY_TYPES.indexOf(type) === -1) return;
  var labels = { order: "New order", quote: "New quote request", signup: "New business account sign-up" };
  var subject = "[ProShield Logistics] " + labels[type] +
    (data.orderId ? " " + data.orderId : "") + (data.total ? " - $" + data.total : "");

  var lines = Object.keys(data).map(function (k) { return k + ": " + data[k]; });
  if (low && low.length) lines.push("", "LOW STOCK:", low.join("\n"));
  lines.push("", "Open the sheet: " + sheetUrl);

  MailApp.sendEmail({ to: NOTIFY_EMAIL, subject: subject, body: lines.join("\n"),
    replyTo: data.email || NOTIFY_EMAIL, name: "ProShield Logistics Website" });

  if (type === "order" && SEND_CUSTOMER_CONFIRMATION && data.email) {
    MailApp.sendEmail({
      to: data.email,
      subject: "We received your order " + data.orderId,
      body: "Thank you for your order with ProShield Logistics.\n\n" +
            "Order number: " + data.orderId + "\n" +
            "Items: " + data.items + "\n" +
            "Subtotal: $" + data.subtotal + "\n" +
            (Number(data.discount) ? "Discount (" + data.discountCode + "): -$" + data.discount + "\n" : "") +
            "Shipping: $" + data.shipping + "\n" +
            "Tax: $" + data.tax + "\n" +
            "Total: $" + data.total + "\n\n" +
            "We will contact you to confirm shipping and payment.\n" +
            "You can check your order status any time on our website with your order number and this email address.",
      replyTo: NOTIFY_EMAIL, name: "ProShield Logistics"
    });
  }
}

// OPTIONAL: emails the customer when you change the "status" cell of an order.
// Setup: Apps Script > Triggers > Add trigger > onStatusEdit > From spreadsheet > On edit.
function onStatusEdit(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  if (sh.getName() !== "order" || e.range.getRow() < 2) return;
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  if (h[e.range.getColumn() - 1] !== "status") return;
  var row = sh.getRange(e.range.getRow(), 1, 1, h.length).getValues()[0];
  var email = row[h.indexOf("email")], id = row[h.indexOf("orderId")], status = e.range.getValue();
  if (!email || !status) return;
  MailApp.sendEmail({ to: email, subject: "Order " + id + ": " + status,
    body: "Your ProShield Logistics order " + id + " is now: " + status + ".\n\nQuestions? Just reply to this email.",
    replyTo: NOTIFY_EMAIL, name: "ProShield Logistics" });
}

/* ------------------------------ helpers ------------------------------ */

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getSheet_(ss, name) { return ss.getSheetByName(name) || ss.insertSheet(name); }

// Stops "=HYPERLINK(...)"-style text typed into a form from becoming a live formula in your sheet.
function safeCell_(v) {
  var s = String(v);
  return /^[=+\-@]/.test(s) && !/^[+\-]?[\d\s().\-]+$/.test(s) ? "'" + s : s;
}

function appendObject_(sheet, obj) {
  var headers = sheet.getLastRow() === 0 ? ["timestamp"] : sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  Object.keys(obj).forEach(function (k) { if (headers.indexOf(k) === -1) headers.push(k); });
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  var row = headers.map(function (h) {
    return h === "timestamp" ? new Date() : (obj[h] !== undefined ? safeCell_(obj[h]) : "");
  });
  sheet.appendRow(row);
}
