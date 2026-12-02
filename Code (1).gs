/**
 * NURSERY BOARD — Google Sheets backend (version 5)
 * ------------------------------------------------------------
 * Paste this into Extensions → Apps Script of a Google Sheet.
 * Sheet tabs are created / upgraded automatically when the app opens.
 * Admin PIN (default 1234) can be changed from the app (⚙ Settings).
 */

var SHEETS = {
  Nurseries: ['ID', 'Name'],
  Seeds:     ['ID', 'English', 'Kannada', 'Grow Days', 'Rate'],
  Vendors:   ['ID', 'Name', 'Phone', 'Place'],
  Purchases: ['ID', 'Date', 'Nursery ID', 'Seed ID', 'Vendor ID', 'Quantity', 'Unit', 'Amount', 'Payment', 'Paid', 'Notes'],
  Orders:    ['ID', 'No', 'Created', 'Nursery ID', 'Name', 'Phone', 'Location', 'Seeds', 'Items JSON', 'Need By',
              'Status', 'Notes', 'Sown On', 'Amount', 'Payment Terms', 'Vehicle', 'Driver Name', 'Driver Phone',
              'Dispatched On', 'Delivered On', 'Parent ID', 'Trays JSON', 'Bill Key', 'Bill Link',
              'Vehicle ID', 'Reminded On', 'Delivered At'],
  Payments:  ['ID', 'Date', 'Order ID', 'Amount', 'Kind', 'Method', 'Notes'],
  Settings:  ['Key', 'Value'],
  Workers:   ['ID', 'Name', 'Phone', 'Nursery ID', 'Role', 'Pay Type', 'Rate', 'Biometric ID', 'Joined', 'Active'],
  Attendance: ['ID', 'Date', 'Worker ID', 'In', 'Out', 'Status', 'Source'],
  'Salary Payments': ['ID', 'Month', 'Worker ID', 'Amount', 'Date', 'Method', 'Notes'],
  Vehicles:  ['ID', 'Number', 'Type', 'Driver Name', 'Driver Phone', 'Nursery ID', 'Active', 'Driver Key', 'Driver Link'],
  Expenses:  ['ID', 'Date', 'Nursery ID', 'Category', 'Amount', 'Notes']
};

// Columns kept as plain text so phone numbers, vehicle numbers and dates are not changed by Sheets
var TEXT_COLS = {
  Vendors: ['Phone'],
  Purchases: ['Date'],
  Orders: ['Created', 'Phone', 'Need By', 'Sown On', 'Vehicle', 'Driver Phone', 'Dispatched On', 'Delivered On', 'Reminded On', 'Delivered At'],
  Payments: ['Date'],
  Settings: ['Value'],
  Workers: ['Phone', 'Biometric ID', 'Joined'],
  Attendance: ['Date', 'In', 'Out'],
  'Salary Payments': ['Month', 'Date'],
  Vehicles: ['Number', 'Driver Phone'],
  Expenses: ['Date']
};

var STATUSES = ['new', 'confirmed', 'growing', 'ready', 'dispatched', 'delivered', 'cancelled'];
var TERMS = ['advance', 'before_dispatch', 'credit'];
var UNITS = ['packets', 'grams', 'kg'];
var METHODS = ['cash', 'upi', 'bank'];
var EXPORT_FOLDER = 'Nursery Board Exports';
var ATT_STATUS = ['present', 'half', 'absent', 'leave'];
var PAY_TYPES = ['monthly', 'daily'];
var EXPENSE_CATS = ['fuel', 'fertilizer', 'trays', 'labour', 'electricity', 'rent', 'repair', 'other'];
var WA_KEYS = { token: 'WhatsApp token', phoneId: 'WhatsApp phone ID', template: 'WhatsApp template', language: 'WhatsApp language',
  auto: 'Auto reminders', hour: 'Reminder hour' };
// Business details printed on bills (edit in the app: ⚙ Settings)
var BUSINESS_KEYS = { name: 'Business name', address: 'Business address', phone: 'Business phone',
  upi: 'UPI ID', upiName: 'UPI name', gstin: 'GSTIN', note: 'Bill note' };

// ID, English, Kannada, days to grow, rate (₹ per plant) — blank = not set yet
var DEFAULT_SEEDS = [
  ['S01', 'Tomato', 'ಟೊಮೆಟೊ', 25, ''],
  ['S02', 'Chilli', 'ಮೆಣಸಿನಕಾಯಿ', 30, ''],
  ['S03', 'Brinjal', 'ಬದನೆಕಾಯಿ', 25, ''],
  ['S04', 'Capsicum', 'ದೊಣ್ಣೆ ಮೆಣಸಿನಕಾಯಿ', 30, ''],
  ['S05', 'Cabbage', 'ಎಲೆಕೋಸು', 25, ''],
  ['S06', 'Cauliflower', 'ಹೂಕೋಸು', 25, ''],
  ['S07', 'Knol-khol', 'ನವಿಲುಕೋಸು', '', ''],
  ['S08', 'Onion', 'ಈರುಳ್ಳಿ', '', ''],
  ['S09', 'Okra (Bhindi)', 'ಬೆಂಡೆಕಾಯಿ', '', ''],
  ['S10', 'Beans', 'ಹುರುಳಿಕಾಯಿ', '', ''],
  ['S11', 'Cucumber', 'ಸೌತೆಕಾಯಿ', 18, ''],
  ['S12', 'Bitter gourd', 'ಹಾಗಲಕಾಯಿ', '', ''],
  ['S13', 'Bottle gourd', 'ಸೋರೆಕಾಯಿ', '', ''],
  ['S14', 'Ridge gourd', 'ಹೀರೆಕಾಯಿ', '', ''],
  ['S15', 'Pumpkin', 'ಕುಂಬಳಕಾಯಿ', 18, ''],
  ['S16', 'Watermelon', 'ಕಲ್ಲಂಗಡಿ', 18, ''],
  ['S17', 'Muskmelon', 'ಕರಬೂಜ', '', ''],
  ['S18', 'Papaya', 'ಪಪ್ಪಾಯಿ', '', ''],
  ['S19', 'Drumstick', 'ನುಗ್ಗೆಕಾಯಿ', '', ''],
  ['S20', 'Marigold', 'ಚೆಂಡು ಹೂವು', '', ''],
  ['S21', 'Mangalore cucumber', 'ಮಂಗಳೂರು ಸೌತೆಕಾಯಿ', 18, ''],
  ['S22', 'Bajji chilli', 'ಬಜ್ಜಿ ಮೆಣಸಿನಕಾಯಿ', 30, '']
];

/* ======================= Web app entry ======================= */

function doGet() {
  ensureSetup_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Nursery Board · ನರ್ಸರಿ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Run once from the editor after pasting the code: creates the tabs and asks Google for permission. */
function setup() {
  ensureSetup_();
  return 'OK';
}

/* ======================= Public (farmer order form) ======================= */

function getFormData() {
  ensureSetup_();
  return publicData_();
}

function submitOrder(o) {
  o = o || {};
  if (o.website) return { ok: true, no: 0 }; // spam-trap field: real people never fill it
  var c = cleanOrder_(o, false);
  return withLock_(function () {
    var order = insertOrder_(c);
    return { ok: true, no: order.no };
  });
}

/** Public bill page data. Needs the secret key that is part of the bill link. */
function getBill(id, key) {
  var row = readAll_('Orders').filter(function (r) { return str_(r['ID']) === String(id); })[0];
  if (!row || !key || str_(row['Bill Key']).length < 10 || str_(row['Bill Key']) !== String(key)) throw new Error('NOT_FOUND');
  var payments = readAll_('Payments').map(paymentFromRow_).filter(function (p) { return p.orderId === String(id); });
  var o = orderFromRow_(row, paidMap_(payments));
  if (o.status === 'cancelled') throw new Error('NOT_FOUND');
  var seeds = seedMap_();
  var nursery = readAll_('Nurseries').filter(function (r) { return str_(r['ID']) === o.nurseryId; })[0];
  return {
    business: business_(), nursery: nursery ? str_(nursery['Name']) : '',
    order: {
      no: o.no, created: o.created, name: o.name, phone: o.phone, location: o.location, needBy: o.needBy,
      status: o.status, terms: o.terms, amount: o.amount, paid: o.paid, balance: o.balance, deliveredOn: o.deliveredOn,
      items: o.items.map(function (i) {
        var s = seeds[i.seedId] || { en: i.seedId, kn: i.seedId, rate: 0 };
        return { en: s.en, kn: s.kn, qty: i.qty, rate: s.rate };
      }),
      payments: payments.map(function (p) { return { date: p.date, amount: p.amount, method: p.method, kind: p.kind }; })
    }
  };
}

/**
 * Attendance from a biometric machine / its software / a small bridge program.
 * POST to the web app URL with JSON: { "key": "<Attendance key from Settings>",
 *   "logs": [ { "id": "101", "time": "2026-11-17 08:58:00" }, ... ] }
 * or with ?key=... and a plain-text body in ZKTeco ATTLOG style: "101<TAB>2026-11-17 08:58:00<TAB>..." per line.
 */
function doPost(e) {
  var out = function (o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); };
  try {
    ensureSetup_();
    var body = (e && e.postData && e.postData.contents) || '', data = null;
    try { data = JSON.parse(body); } catch (x) { data = null; }
    var key = (data && data.key) || (e && e.parameter && e.parameter.key) || '';
    var stored = str_(settings_()['attendance key']);
    if (!stored || String(key) !== stored) return out({ ok: false, error: 'KEY' });
    var logs = data && Array.isArray(data.logs) ? data.logs : body.split(/\r?\n/).map(function (line) {
      var p = line.split('\t'); return p.length >= 2 ? { id: p[0], time: p[1] } : null;
    }).filter(Boolean);
    var r = withLock_(function () { return applyPunches_(logs, 'biometric'); });
    r.ok = true;
    return out(r);
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

/** Driver page: deliveries for one vehicle (needs the vehicle's secret key from its driver link). */
function getDriverData(vehicleId, key) {
  var v = vehicleRow_(vehicleId, key);
  var seeds = seedMap_(), nName = {};
  readAll_('Nurseries').forEach(function (r) { nName[str_(r['ID'])] = str_(r['Name']); });
  var paid = paidMap_(readAll_('Payments').map(paymentFromRow_)), today = today_();
  var orders = readAll_('Orders').map(function (r) { return orderFromRow_(r, paid); }).filter(function (o) {
    return o.vehicleId === v.id && (o.status === 'dispatched' || (o.status === 'delivered' && o.deliveredOn.slice(0, 10) === today));
  }).sort(function (a, b) { return a.status === b.status ? a.no - b.no : (a.status === 'dispatched' ? -1 : 1); });
  return {
    business: business_().name, vehicle: { id: v.id, number: v.number, driverName: v.driverName, driverPhone: v.driverPhone },
    orders: orders.map(function (o) {
      return { id: o.id, no: o.no, name: o.name, phone: o.phone, location: o.location, status: o.status, nursery: nName[o.nurseryId] || '',
        balance: Math.max(0, o.balance), terms: o.terms, deliveredOn: o.deliveredOn, dispatchedOn: o.dispatchedOn,
        items: o.items.map(function (i) { var s = seeds[i.seedId] || { en: i.seedId, kn: i.seedId }; return { en: s.en, kn: s.kn, qty: i.qty }; }) };
    })
  };
}

/** Driver marks an order delivered (optionally with cash collected and the phone's location). */
function driverDeliver(vehicleId, key, orderId, d) {
  d = d || {};
  var v = vehicleRow_(vehicleId, key);
  withLock_(function () {
    var o = orderById_(orderId);
    if (o.vehicleId !== v.id || o.status !== 'dispatched') throw new Error('NOT_FOUND');
    var collect = money_(d.collect);
    if (collect < 0 || collect > 1e8) throw new Error('INVALID');
    if (collect > 0) insertPayment_(o.id, collect, 'payment', d.method === 'upi' ? 'upi' : 'cash', 'Collected by driver ' + v.number);
    var at = '';
    var lat = Number(d.lat), lng = Number(d.lng);
    if (isFinite(lat) && isFinite(lng) && Math.abs(lat) <= 90 && Math.abs(lng) <= 180 && (lat || lng)) at = lat.toFixed(5) + ',' + lng.toFixed(5);
    updateRow_('Orders', o.id, { 'Status': 'delivered', 'Delivered On': now_(), 'Delivered At': at });
  });
  return getDriverData(vehicleId, key);
}

/** Daily time-trigger entry point: WhatsApp reminders to farmers whose delivery date is today. */
function dailyReminders() {
  return withLock_(function () { return sendReminders_(); });
}

/* ======================= Admin: read ======================= */

function getData(pin) {
  checkPin_(pin);
  return buildAll_();
}

/** Short link for the farmer order form of one nursery (made once, then remembered in Settings). */
function getShortLink(pin, nurseryId) {
  checkPin_(pin);
  var base = ScriptApp.getService().getUrl();
  if (!base) throw new Error('NOT_DEPLOYED');
  var long = base + '?page=form&n=' + encodeURIComponent(nurseryId);
  var key = 'Short link ' + nurseryId;
  var saved = settings_()[key.toLowerCase()];
  if (saved) {
    var parts = String(saved).split(' | ');
    if (parts[0] === long && parts[1]) return { short: parts[1], long: long };
  }
  var short = shorten_(long);
  if (short) withLock_(function () { setSetting_(key, long + ' | ' + short); });
  return { short: short || long, long: long };
}

/** Bill link for one order (short link, remembered in the order row). */
function getBillLink(pin, id) {
  checkPin_(pin);
  var base = ScriptApp.getService().getUrl();
  if (!base) throw new Error('NOT_DEPLOYED');
  return withLock_(function () {
    var row = readAll_('Orders').filter(function (r) { return str_(r['ID']) === String(id); })[0];
    if (!row) throw new Error('NOT_FOUND');
    var key = str_(row['Bill Key']);
    if (key.length < 10) { key = randomKey_(); updateRow_('Orders', id, { 'Bill Key': key }); }
    var long = base + '?page=bill&id=' + encodeURIComponent(id) + '&k=' + key;
    var saved = str_(row['Bill Link']).split(' | ');
    if (saved[0] === long && saved[1]) return { short: saved[1], long: long };
    var short = shorten_(long);
    if (short) updateRow_('Orders', id, { 'Bill Link': long + ' | ' + short });
    return { short: short || long, long: long };
  });
}

/* ======================= Admin: orders ======================= */

function addOrder(pin, o) {
  return admin_(pin, function () {
    o = o || {};
    var c = cleanOrder_(o, true);
    var adv = money_(o.advance);
    var order = insertOrder_(c);
    if (adv > 0) insertPayment_(order.id, adv, 'advance', o.advanceMethod, '');
  });
}

/** Edit an order: seeds, quantities, date, farmer details, amount, payment terms. */
function updateOrder(pin, id, o) {
  return admin_(pin, function () {
    var cur = orderById_(id);
    var c = cleanOrder_(o || {}, true);
    updateRow_('Orders', cur.id, {
      'Name': c.name, 'Phone': c.phone, 'Location': c.location, 'Need By': c.needBy,
      'Items JSON': JSON.stringify(c.items), 'Seeds': c.seedsText, 'Amount': c.amount, 'Payment Terms': c.terms
    });
  });
}

function updateOrderNotes(pin, id, notes, sownOn) {
  return admin_(pin, function () {
    var patch = { 'Notes': clip_(notes, 1000) };
    if (sownOn !== undefined && sownOn !== null && (sownOn === '' || isDate_(sownOn))) patch['Sown On'] = sownOn;
    updateRow_('Orders', orderById_(id).id, patch);
  });
}

/**
 * Start growing (or correct the trays): t = { sownOn, trays: { N1: 10, N2: 4 } }.
 * Trays can be all in one nursery or split between nurseries.
 */
function setTrays(pin, id, t) {
  return admin_(pin, function () {
    t = t || {};
    var o = orderById_(id);
    if (o.status === 'cancelled') throw new Error('INVALID');
    var nIds = readAll_('Nurseries').map(function (r) { return str_(r['ID']); });
    var trays = {}, total = 0;
    Object.keys(t.trays || {}).forEach(function (k) {
      var n = Math.round(Number(t.trays[k]) || 0);
      if (nIds.indexOf(k) < 0 || n < 0 || n > 100000) throw new Error('INVALID');
      if (n > 0) { trays[k] = n; total += n; }
    });
    if (!total) throw new Error('TRAYS');
    var patch = { 'Trays JSON': JSON.stringify(trays), 'Sown On': isDate_(t.sownOn) ? t.sownOn : (o.sownOn || today_()) };
    if (o.status === 'new' || o.status === 'confirmed') patch['Status'] = 'growing';
    updateRow_('Orders', o.id, patch);
  });
}

/** Move an order to another stage. "Out for delivery" must go through dispatchOrder (needs vehicle + driver). */
function setOrderStatus(pin, id, status) {
  return admin_(pin, function () {
    var o = orderById_(id);
    if (STATUSES.indexOf(status) < 0) throw new Error('INVALID');
    if (status === o.status) return;
    if (status === 'dispatched') throw new Error('USE_DISPATCH');
    if (status === 'growing' && !Object.keys(o.trays).length) throw new Error('USE_GROWING');
    if (status === 'delivered' && !payOk_(o)) throw new Error('BALANCE');
    var patch = { 'Status': status };
    if (status === 'new' || status === 'confirmed') patch['Sown On'] = '';
    else if (status !== 'cancelled' && !o.sownOn) patch['Sown On'] = today_();
    patch['Delivered On'] = status === 'delivered' ? now_() : '';
    updateRow_('Orders', o.id, patch);
  });
}

/**
 * Send out for delivery. d = { vehicle, driverName, driverPhone, amount, collect:{amount, method},
 *                              allowCredit, overLimitOk }
 */
function dispatchOrder(pin, id, d) {
  return admin_(pin, function () {
    d = d || {};
    var o = orderById_(id);
    if (o.status === 'cancelled' || o.status === 'delivered') throw new Error('INVALID');
    var veh = d.vehicleId ? readAll_('Vehicles').filter(function (r) { return str_(r['ID']) === String(d.vehicleId); })[0] : null;
    if (d.vehicleId && !veh) throw new Error('NOT_FOUND');
    if (veh) {
      if (!d.vehicle) d.vehicle = str_(veh['Number']);
      if (!d.driverPhone) d.driverPhone = str_(veh['Driver Phone']);
      if (!d.driverName) d.driverName = str_(veh['Driver Name']);
    }
    var vehicle = clip_(d.vehicle, 20).toUpperCase();
    var driverPhone = phone10_(d.driverPhone);
    if (!vehicle || driverPhone.length !== 10) throw new Error('DISPATCH');
    settle_(o, d);
    updateRow_('Orders', o.id, {
      'Status': 'dispatched', 'Vehicle': vehicle, 'Driver Name': clip_(d.driverName, 60),
      'Driver Phone': driverPhone, 'Dispatched On': now_(), 'Delivered On': '', 'Sown On': o.sownOn || today_(),
      'Vehicle ID': veh ? str_(veh['ID']) : ''
    });
  });
}

/** Mark delivered (for example when the farmer picks up), with the same payment check. */
function deliverOrder(pin, id, d) {
  return admin_(pin, function () {
    var o = orderById_(id);
    if (o.status === 'cancelled') throw new Error('INVALID');
    settle_(o, d || {});
    updateRow_('Orders', o.id, { 'Status': 'delivered', 'Delivered On': now_(), 'Sown On': o.sownOn || today_() });
  });
}

/** Split an order: s = { items:[{seedId, qty}], needBy } — those quantities move to a new order. */
function splitOrder(pin, id, s) {
  return admin_(pin, function () {
    s = s || {};
    var o = orderById_(id);
    if (['dispatched', 'delivered', 'cancelled'].indexOf(o.status) >= 0) throw new Error('SPLIT');
    if (!isDate_(s.needBy)) throw new Error('INVALID');
    var move = {};
    (s.items || []).forEach(function (i) {
      var q = Math.round(Number(i && i.qty) || 0);
      if (q > 0) move[String(i.seedId)] = (move[String(i.seedId)] || 0) + q;
    });
    var keep = [], moved = [];
    o.items.forEach(function (i) {
      var m = Math.min(move[i.seedId] || 0, i.qty);
      if (move[i.seedId] > i.qty) throw new Error('SPLIT');
      if (m > 0) moved.push({ seedId: i.seedId, qty: m });
      if (i.qty - m > 0) keep.push({ seedId: i.seedId, qty: i.qty - m });
    });
    if (!moved.length || !keep.length) throw new Error('SPLIT');

    // share the order amount by value (seed rate) or, if no rates, by number of plants
    var seeds = seedMap_();
    var val = function (items) {
      return items.reduce(function (a, i) { return a + i.qty * ((seeds[i.seedId] && seeds[i.seedId].rate) || 0); }, 0);
    };
    var qty = function (items) { return items.reduce(function (a, i) { return a + i.qty; }, 0); };
    var share = val(o.items) > 0 ? val(moved) / val(o.items) : qty(moved) / qty(o.items);
    var newAmount = Math.round(o.amount * share);

    updateRow_('Orders', o.id, {
      'Items JSON': JSON.stringify(keep), 'Seeds': seedsText_(keep, seeds), 'Amount': o.amount - newAmount
    });
    insertOrder_({
      nurseryId: o.nurseryId, name: o.name, phone: o.phone, location: o.location, needBy: s.needBy,
      items: moved, seedsText: seedsText_(moved, seeds), notes: 'Split from #' + (o.no || o.id),
      amount: newAmount, terms: o.terms, status: o.status, sownOn: o.sownOn, parentId: o.id
    });
  });
}

function deleteOrder(pin, id) {
  return admin_(pin, function () {
    deleteWhere_('Payments', function (r) { return str_(r['Order ID']) === String(id); });
    deleteWhere_('Orders', function (r) { return str_(r['ID']) === String(id); });
  });
}

/* ======================= Admin: farmer payments ======================= */

function addPayment(pin, orderId, p) {
  return admin_(pin, function () {
    p = p || {};
    var o = orderById_(orderId);
    var amt = money_(p.amount);
    if (!(amt > 0)) throw new Error('INVALID');
    insertPayment_(o.id, amt, p.kind === 'advance' ? 'advance' : 'payment', p.method, p.notes, p.date);
  });
}

function deletePayment(pin, id) {
  return admin_(pin, function () {
    deleteWhere_('Payments', function (r) { return str_(r['ID']) === String(id); });
  });
}

/* ======================= Admin: nurseries, vendors, purchases ======================= */

function renameNursery(pin, id, name) {
  return admin_(pin, function () {
    name = clip_(name, 60);
    if (!name) throw new Error('INVALID');
    updateRow_('Nurseries', id, { 'Name': name });
  });
}

function addVendor(pin, v) {
  var newId = newId_('V');
  var d = admin_(pin, function () {
    v = v || {};
    var name = clip_(v.name, 80);
    if (!name) throw new Error('INVALID');
    append_('Vendors', { 'ID': newId, 'Name': name, 'Phone': phone10_(v.phone), 'Place': clip_(v.place, 80) });
  });
  d.newId = newId;
  return d;
}

function updateVendor(pin, v) {
  return admin_(pin, function () {
    v = v || {};
    var name = clip_(v.name, 80);
    if (!name) throw new Error('INVALID');
    updateRow_('Vendors', v.id, { 'Name': name, 'Phone': phone10_(v.phone), 'Place': clip_(v.place, 80) });
  });
}

function deleteVendor(pin, id) {
  return admin_(pin, function () {
    var used = readAll_('Purchases').some(function (r) { return str_(r['Vendor ID']) === String(id); });
    if (used) throw new Error('IN_USE');
    deleteWhere_('Vendors', function (r) { return str_(r['ID']) === String(id); });
  });
}

/**
 * p = { nurseryId, seedId, vendorId, qty, unit, amount, payment:'cash'|'credit', paid, date, notes }
 * cash   → paid in full now
 * credit → pay later (paid = amount paid now, can be 0)
 */
function addPurchase(pin, p) {
  return admin_(pin, function () {
    p = p || {};
    var qty = Number(p.qty);
    var seeds = seedMap_();
    var nIds = readAll_('Nurseries').map(function (r) { return str_(r['ID']); });
    var vIds = readAll_('Vendors').map(function (r) { return str_(r['ID']); });
    if (!seeds[p.seedId] || vIds.indexOf(String(p.vendorId)) < 0 || nIds.indexOf(String(p.nurseryId)) < 0 ||
        !(qty > 0) || qty > 1e7) throw new Error('INVALID');
    var amount = money_(p.amount);
    if (amount < 0) throw new Error('INVALID');
    var payment = p.payment === 'credit' ? 'credit' : 'cash';
    var paid = payment === 'cash' ? amount : Math.min(money_(p.paid), amount);
    if (payment === 'credit' && !(amount > 0)) throw new Error('AMOUNT');
    append_('Purchases', {
      'ID': newId_('P'), 'Date': isDate_(p.date) ? p.date : today_(), 'Nursery ID': String(p.nurseryId),
      'Seed ID': String(p.seedId), 'Vendor ID': String(p.vendorId), 'Quantity': qty,
      'Unit': UNITS.indexOf(p.unit) >= 0 ? p.unit : 'packets', 'Amount': amount || '',
      'Payment': payment, 'Paid': paid, 'Notes': clip_(p.notes, 300)
    });
  });
}

function deletePurchase(pin, id) {
  return admin_(pin, function () {
    deleteWhere_('Purchases', function (r) { return str_(r['ID']) === String(id); });
  });
}

/** Pay off part or all of the credit for ONE purchase. */
function payPurchase(pin, id, amount) {
  return admin_(pin, function () {
    var amt = money_(amount);
    if (!(amt > 0)) throw new Error('INVALID');
    var p = readAll_('Purchases').map(purchaseFromRow_).filter(function (x) { return x.id === String(id); })[0];
    if (!p) throw new Error('NOT_FOUND');
    updateRow_('Purchases', p.id, { 'Paid': Math.min(p.amount, p.paid + amt) });
  });
}

/** Pay a vendor: the money clears their oldest unpaid purchases first. */
function payVendor(pin, vendorId, amount) {
  return admin_(pin, function () {
    var left = money_(amount);
    if (!(left > 0)) throw new Error('INVALID');
    var list = readAll_('Purchases').map(purchaseFromRow_).filter(function (p) {
      return p.vendorId === String(vendorId) && p.amount - p.paid > 0;
    }).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    if (!list.length) throw new Error('NO_DUE');
    list.forEach(function (p) {
      if (left <= 0) return;
      var pay = Math.min(left, p.amount - p.paid);
      updateRow_('Purchases', p.id, { 'Paid': round2_(p.paid + pay) });
      left = round2_(left - pay);
    });
  });
}

/* ======================= Admin: seeds + settings ======================= */

function addSeed(pin, s) {
  return admin_(pin, function () {
    s = s || {};
    var en = clip_(s.en, 60), kn = clip_(s.kn, 60) || en;
    if (!en) throw new Error('INVALID');
    var max = 0;
    readAll_('Seeds').forEach(function (r) {
      var n = parseInt(String(r['ID']).replace(/\D/g, ''), 10);
      if (n > max) max = n;
    });
    append_('Seeds', {
      'ID': 'S' + (max + 1 < 10 ? '0' : '') + (max + 1), 'English': en, 'Kannada': kn,
      'Grow Days': days_(s.days) || '', 'Rate': money_(s.rate) || ''
    });
  });
}

function updateSeed(pin, s) {
  return admin_(pin, function () {
    s = s || {};
    var en = clip_(s.en, 60), kn = clip_(s.kn, 60) || en;
    if (!en) throw new Error('INVALID');
    updateRow_('Seeds', s.id, { 'English': en, 'Kannada': kn, 'Grow Days': days_(s.days) || '', 'Rate': money_(s.rate) || '' });
  });
}

function saveSettings(pin, s) {
  return admin_(pin, function () {
    s = s || {};
    if (s.newPin !== undefined && s.newPin !== '') {
      if (!/^\d{4,8}$/.test(String(s.newPin))) throw new Error('PIN_FORMAT');
      setSetting_('Admin PIN', String(s.newPin));
    }
    if (s.creditLimit !== undefined) setSetting_('Credit limit', String(money_(s.creditLimit) || ''));
    if (s.whatsapp) {
      var w = s.whatsapp;
      if (w.token) setSetting_(WA_KEYS.token, String(w.token).trim());
      if (w.phoneId !== undefined) setSetting_(WA_KEYS.phoneId, digits_(w.phoneId));
      if (w.template !== undefined) setSetting_(WA_KEYS.template, String(w.template).trim().replace(/[^\w]/g, '').slice(0, 100));
      if (w.language !== undefined) setSetting_(WA_KEYS.language, /^[a-z]{2}(_[A-Z]{2})?$/.test(w.language) ? w.language : 'en');
      if (w.hour !== undefined) setSetting_(WA_KEYS.hour, String(Math.min(22, Math.max(5, Math.round(Number(w.hour) || 7)))));
      if (w.auto !== undefined) {
        setSetting_(WA_KEYS.auto, w.auto ? 'on' : 'off');
        setReminderTrigger_(!!w.auto, Number(settings_()['reminder hour']) || 7);
      }
    }
    if (s.business) {
      var b = s.business;
      if (b.upi && !/^[\w.\-]{2,256}@[a-zA-Z][\w.\-]{1,63}$/.test(String(b.upi).trim())) throw new Error('UPI');
      Object.keys(BUSINESS_KEYS).forEach(function (k) {
        if (b[k] !== undefined) setSetting_(BUSINESS_KEYS[k], k === 'upi' ? String(b[k]).trim() : clip_(b[k], k === 'address' || k === 'note' ? 300 : 100));
      });
    }
  });
}

/* ======================= Admin: workers, attendance, salary ======================= */

function saveWorker(pin, w) {
  return admin_(pin, function () {
    w = w || {};
    var name = clip_(w.name, 80);
    var nIds = readAll_('Nurseries').map(function (r) { return str_(r['ID']); });
    if (!name || nIds.indexOf(String(w.nurseryId)) < 0 || PAY_TYPES.indexOf(w.payType) < 0) throw new Error('INVALID');
    var rate = money_(w.rate);
    if (rate < 0) throw new Error('INVALID');
    var bio = String(w.biometricId == null ? '' : w.biometricId).trim().slice(0, 30);
    if (bio && readAll_('Workers').some(function (r) { return str_(r['Biometric ID']).trim() === bio && str_(r['ID']) !== String(w.id || ''); })) throw new Error('BIO_TAKEN');
    var row = { 'Name': name, 'Phone': phone10_(w.phone), 'Nursery ID': String(w.nurseryId), 'Role': clip_(w.role, 40),
      'Pay Type': w.payType, 'Rate': rate, 'Biometric ID': bio, 'Joined': isDate_(w.joined) ? w.joined : '', 'Active': w.active === false ? 'no' : 'yes' };
    if (w.id) updateRow_('Workers', w.id, row);
    else { row['ID'] = newId_('W'); append_('Workers', row); }
  });
}

/** Removes a worker; one with attendance or salary history is only marked "left" so old records stay correct. */
function deleteWorker(pin, id) {
  return admin_(pin, function () {
    var used = readAll_('Attendance').some(function (r) { return str_(r['Worker ID']) === String(id); }) ||
               readAll_('Salary Payments').some(function (r) { return str_(r['Worker ID']) === String(id); });
    if (used) updateRow_('Workers', id, { 'Active': 'no' });
    else deleteWhere_('Workers', function (r) { return str_(r['ID']) === String(id); });
  });
}

/** Attendance + salary payments for one month ("yyyy-MM"). */
function getAttendance(pin, month) {
  checkPin_(pin);
  if (!/^\d{4}-\d{2}$/.test(String(month || ''))) throw new Error('INVALID');
  return {
    month: month,
    records: readAll_('Attendance').map(attFromRow_).filter(function (a) { return a.date.slice(0, 7) === month; })
  };
}

/** Save the attendance of several workers for one day. entries = [{ workerId, status, in, out }] */
function markAttendance(pin, date, entries) {
  checkPin_(pin);
  if (!isDate_(date)) throw new Error('INVALID');
  var wIds = readAll_('Workers').map(function (r) { return str_(r['ID']); });
  withLock_(function () {
    (entries || []).forEach(function (e) {
      if (!e || wIds.indexOf(String(e.workerId)) < 0) throw new Error('INVALID');
      if (e.status === '' || e.status == null) { deleteWhere_('Attendance', function (r) { return str_(r['Worker ID']) === String(e.workerId) && cellDate_(r['Date']) === date; }); return; }
      if (ATT_STATUS.indexOf(e.status) < 0) throw new Error('INVALID');
      upsertAttendance_(String(e.workerId), date, { status: e.status, in: time_(e.in), out: time_(e.out), source: 'manual' });
    });
  });
  return getAttendance(pin, date.slice(0, 7));
}

/** Punches from an exported file of the biometric software: logs = [{ id, time }] */
function importPunches(pin, logs) {
  checkPin_(pin);
  if (!Array.isArray(logs) || logs.length > 20000) throw new Error('INVALID');
  return withLock_(function () { return applyPunches_(logs, 'import'); });
}

function paySalary(pin, p) {
  return admin_(pin, function () {
    p = p || {};
    var amt = money_(p.amount);
    if (!(amt > 0) || !/^\d{4}-\d{2}$/.test(String(p.month || ''))) throw new Error('INVALID');
    if (!readAll_('Workers').some(function (r) { return str_(r['ID']) === String(p.workerId); })) throw new Error('NOT_FOUND');
    append_('Salary Payments', { 'ID': newId_('Z'), 'Month': p.month, 'Worker ID': String(p.workerId), 'Amount': amt,
      'Date': isDate_(p.date) ? p.date : today_(), 'Method': METHODS.indexOf(p.method) >= 0 ? p.method : 'cash', 'Notes': clip_(p.notes, 200) });
  });
}

function deleteSalaryPayment(pin, id) {
  return admin_(pin, function () { deleteWhere_('Salary Payments', function (r) { return str_(r['ID']) === String(id); }); });
}

function newAttendanceKey(pin) {
  return admin_(pin, function () { setSetting_('Attendance key', randomKey_() + randomKey_()); });
}

/* ======================= Admin: vehicles, deliveries, reminders, expenses ======================= */

function saveVehicle(pin, v) {
  return admin_(pin, function () {
    v = v || {};
    var number = clip_(v.number, 20).toUpperCase();
    var phone = phone10_(v.driverPhone);
    var nIds = readAll_('Nurseries').map(function (r) { return str_(r['ID']); });
    if (!number || phone.length !== 10 || nIds.indexOf(String(v.nurseryId)) < 0) throw new Error('INVALID');
    var row = { 'Number': number, 'Type': clip_(v.type, 40), 'Driver Name': clip_(v.driverName, 60), 'Driver Phone': phone,
      'Nursery ID': String(v.nurseryId), 'Active': v.active === false ? 'no' : 'yes' };
    if (v.id) updateRow_('Vehicles', v.id, row);
    else { row['ID'] = newId_('T'); row['Driver Key'] = randomKey_(); append_('Vehicles', row); }
  });
}

function deleteVehicle(pin, id) {
  return admin_(pin, function () {
    var used = readAll_('Orders').some(function (r) { return str_(r['Vehicle ID']) === String(id); });
    if (used) updateRow_('Vehicles', id, { 'Active': 'no' });
    else deleteWhere_('Vehicles', function (r) { return str_(r['ID']) === String(id); });
  });
}

/** Link for the driver's phone: shows the vehicle's deliveries with a "Delivered" button. */
function getDriverLink(pin, vehicleId) {
  checkPin_(pin);
  var base = ScriptApp.getService().getUrl();
  if (!base) throw new Error('NOT_DEPLOYED');
  return withLock_(function () {
    var r = readAll_('Vehicles').filter(function (x) { return str_(x['ID']) === String(vehicleId); })[0];
    if (!r) throw new Error('NOT_FOUND');
    var key = str_(r['Driver Key']);
    if (key.length < 10) { key = randomKey_(); updateRow_('Vehicles', vehicleId, { 'Driver Key': key }); }
    var long = base + '?page=driver&v=' + encodeURIComponent(vehicleId) + '&k=' + key;
    var saved = str_(r['Driver Link']).split(' | ');
    if (saved[0] === long && saved[1]) return { short: saved[1], long: long };
    var short = shorten_(long);
    if (short) updateRow_('Vehicles', vehicleId, { 'Driver Link': long + ' | ' + short });
    return { short: short || long, long: long };
  });
}

/** Remember that today's delivery message was sent to this farmer (by tapping WhatsApp). */
function markReminded(pin, orderId) {
  return admin_(pin, function () { updateRow_('Orders', orderById_(orderId).id, { 'Reminded On': today_() }); });
}

/** Send today's WhatsApp reminders now through the WhatsApp Cloud API (needs the WhatsApp settings). */
function sendRemindersNow(pin) {
  checkPin_(pin);
  var r = withLock_(function () { return sendReminders_(); });
  var d = buildAll_();
  d.reminders = r;
  return d;
}

function addExpense(pin, x) {
  return admin_(pin, function () {
    x = x || {};
    var amt = money_(x.amount);
    var nIds = readAll_('Nurseries').map(function (r) { return str_(r['ID']); });
    if (!(amt > 0) || nIds.indexOf(String(x.nurseryId)) < 0) throw new Error('INVALID');
    append_('Expenses', { 'ID': newId_('E'), 'Date': isDate_(x.date) ? x.date : today_(), 'Nursery ID': String(x.nurseryId),
      'Category': EXPENSE_CATS.indexOf(x.category) >= 0 ? x.category : 'other', 'Amount': amt, 'Notes': clip_(x.notes, 200) });
  });
}

function deleteExpense(pin, id) {
  return admin_(pin, function () { deleteWhere_('Expenses', function (r) { return str_(r['ID']) === String(id); }); });
}

/* ======================= Export bills (PDF / Excel) ======================= */

/**
 * opt = { scope: 'all' | 'pending', format: 'pdf' | 'xlsx', nurseryId: 'all' | 'N1' ... }
 * Saves the file in the Google Drive folder "Nursery Board Exports" and returns its links.
 */
function exportBills(pin, opt) {
  checkPin_(pin);
  opt = opt || {};
  var pending = opt.scope === 'pending', pdf = opt.format === 'pdf';
  var tables = exportTables_(buildAll_(), pending, opt.nurseryId || 'all');
  var stamp = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH-mm');
  var title = (business_().name || 'Nursery Board') + ' - ' + (pending ? 'Pending bills' : 'All bills') + ' - ' + stamp;
  var tmp = SpreadsheetApp.create(title);
  try {
    tables.forEach(function (tb, i) {
      var sh = i === 0 ? tmp.getSheets()[0] : tmp.insertSheet(tb.name);
      if (i === 0) sh.setName(tb.name);
      var rows = tb.rows, w = rows[0].length;
      (tb.text || []).forEach(function (c) { sh.getRange(1, c + 1, rows.length, 1).setNumberFormat('@'); });
      sh.getRange(1, 1, rows.length, w).setValues(rows);
      sh.getRange(1, 1, 1, w).setFontWeight('bold').setBackground('#e8f5e9');
      if (tb.total) sh.getRange(rows.length, 1, 1, w).setFontWeight('bold');
      (tb.money || []).forEach(function (c) { if (rows.length > 1) sh.getRange(2, c + 1, rows.length - 1, 1).setNumberFormat('#,##0.00'); });
      sh.setFrozenRows(1);
      sh.autoResizeColumns(1, w);
    });
    SpreadsheetApp.flush();
    var url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=' +
      (pdf ? 'pdf&size=A4&portrait=false&fitw=true&gridlines=true&printtitle=false&sheetnames=true&pagenum=CENTER' +
             '&top_margin=0.4&bottom_margin=0.4&left_margin=0.3&right_margin=0.3' : 'xlsx');
    var res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('EXPORT');
    var file = exportFolder_().createFile(res.getBlob().setName(title + (pdf ? '.pdf' : '.xlsx')));
    return { name: file.getName(), url: file.getUrl(), download: 'https://drive.google.com/uc?export=download&id=' + file.getId() };
  } finally {
    try { DriveApp.getFileById(tmp.getId()).setTrashed(true); } catch (e) { /* ignore */ }
  }
}

function exportTables_(d, pending, nid) {
  var nName = {}; d.nurseries.forEach(function (n) { nName[n.id] = n.name; });
  var seeds = {}; d.seeds.forEach(function (s) { seeds[s.id] = s; });
  var vName = {}; d.vendors.forEach(function (v) { vName[v.id] = v; });
  var inN = function (id) { return nid === 'all' || id === nid; };
  var stageName = { 'new': 'New', confirmed: 'Confirmed', growing: 'Growing', ready: 'Ready', dispatched: 'Out for delivery', delivered: 'Delivered' };
  var termName = { advance: 'Advance, rest before dispatch', before_dispatch: 'Full payment before dispatch', credit: 'Credit' };
  var orders = d.orders.filter(function (o) {
    return o.status !== 'cancelled' && inN(o.nurseryId) && (!pending || o.balance > 0);
  }).sort(function (a, b) { return a.no - b.no; });
  var tot = [0, 0, 0];
  var bills = [['Bill No', 'Date', 'Nursery', 'Farmer', 'Phone', 'Location', 'Seeds', 'Need By', 'Stage', 'Payment terms',
                'Amount', 'Paid', 'Balance', 'Trays', 'Vehicle', 'Driver', 'Delivered On']];
  orders.forEach(function (o) {
    tot[0] += o.amount; tot[1] += o.paid; tot[2] += Math.max(0, o.balance);
    bills.push(['#' + o.no, o.created.slice(0, 10), nName[o.nurseryId] || '', o.name, o.phone, o.location,
      seedsText_(o.items, seeds), o.needBy, stageName[o.status] || o.status, termName[o.terms] || o.terms,
      o.amount, o.paid, Math.max(0, o.balance),
      Object.keys(o.trays).map(function (k) { return (nName[k] || k) + ': ' + o.trays[k]; }).join(', '),
      o.vehicle, (o.driverName ? o.driverName + ' ' : '') + o.driverPhone, o.deliveredOn]);
  });
  bills.push(['TOTAL (' + orders.length + ')', '', '', '', '', '', '', '', '', '', round2_(tot[0]), round2_(tot[1]), round2_(tot[2]), '', '', '', '']);
  var tables = [{ name: pending ? 'Pending bills' : 'Bills', rows: bills, text: [0, 1, 4, 7, 16], money: [10, 11, 12], total: true }];

  // money owed by each farmer
  var farmers = {}, fOrder = [];
  orders.forEach(function (o) {
    if (!farmers[o.phone]) { farmers[o.phone] = { name: o.name, phone: o.phone, bills: 0, amount: 0, paid: 0, balance: 0, credit: 0 }; fOrder.push(o.phone); }
    var f = farmers[o.phone]; f.bills++; f.amount += o.amount; f.paid += o.paid; f.balance += Math.max(0, o.balance);
    if (o.balance > 0 && (o.status === 'dispatched' || o.status === 'delivered')) f.credit += o.balance;
  });
  var fr = [['Farmer', 'Phone', 'Bills', 'Amount', 'Paid', 'Balance', 'Of which on credit (delivered)']];
  fOrder.forEach(function (p) { var f = farmers[p]; fr.push([f.name, f.phone, f.bills, round2_(f.amount), round2_(f.paid), round2_(f.balance), round2_(f.credit)]); });
  tables.push({ name: 'Farmers', rows: fr, text: [1], money: [3, 4, 5, 6] });

  if (!pending) {
    var pr = [['Date', 'Bill No', 'Farmer', 'Type', 'Paid by', 'Amount']];
    var oById = {}; d.orders.forEach(function (o) { oById[o.id] = o; });
    d.payments.filter(function (p) { var o = oById[p.orderId]; return o && inN(o.nurseryId); })
      .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; })
      .forEach(function (p) { var o = oById[p.orderId]; pr.push([p.date, '#' + o.no, o.name, p.kind, p.method.toUpperCase(), p.amount]); });
    tables.push({ name: 'Payments received', rows: pr, text: [0, 1], money: [5] });
  }

  var purchases = d.purchases.filter(function (p) { return inN(p.nurseryId); });
  var vd = {}, vOrder = [];
  purchases.forEach(function (p) {
    if (!vd[p.vendorId]) { vd[p.vendorId] = { amount: 0, paid: 0 }; vOrder.push(p.vendorId); }
    vd[p.vendorId].amount += p.amount; vd[p.vendorId].paid += p.paid;
  });
  var vr = [['Vendor', 'Phone', 'Place', 'Bought (₹)', 'Paid (₹)', 'To pay (₹)']];
  vOrder.forEach(function (id) {
    var v = vName[id] || { name: '(removed vendor)', phone: '', place: '' }, x = vd[id];
    if (pending && x.amount - x.paid <= 0) return;
    vr.push([v.name, v.phone, v.place, round2_(x.amount), round2_(x.paid), round2_(x.amount - x.paid)]);
  });
  tables.push({ name: 'Vendor dues', rows: vr, text: [1], money: [3, 4, 5] });

  if (!pending) {
    var pu = [['Date', 'Nursery', 'Seed', 'Vendor', 'Quantity', 'Unit', 'Amount', 'Payment', 'Paid', 'Due']];
    purchases.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; }).forEach(function (p) {
      pu.push([p.date, nName[p.nurseryId] || '', seeds[p.seedId] ? seeds[p.seedId].en : p.seedId, (vName[p.vendorId] || {}).name || '',
        p.qty, p.unit, p.amount, p.payment, p.paid, round2_(p.amount - p.paid)]);
    });
    tables.push({ name: 'Seed purchases', rows: pu, text: [0], money: [6, 8, 9] });
  }
  return tables;
}

function exportFolder_() {
  var it = DriveApp.getFoldersByName(EXPORT_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(EXPORT_FOLDER);
}

/* ======================= Internals: building data ======================= */

function admin_(pin, fn) {
  checkPin_(pin);
  return withLock_(function () {
    fn();
    return buildAll_();
  });
}

function publicData_() {
  return {
    nurseries: readAll_('Nurseries').map(function (r) { return { id: str_(r['ID']), name: str_(r['Name']) }; }),
    seeds: readAll_('Seeds').map(function (r) {
      return {
        id: str_(r['ID']), en: str_(r['English']), kn: str_(r['Kannada']) || str_(r['English']),
        days: days_(r['Grow Days']), rate: money_(r['Rate'])
      };
    })
  };
}

function buildAll_() {
  var d = publicData_();
  var set = settings_();
  d.creditLimit = money_(set['credit limit']);
  d.business = business_();
  d.attendanceKey = str_(set['attendance key']);
  d.whatsapp = { configured: !!(set['whatsapp token'] && set['whatsapp phone id'] && set['whatsapp template']),
    phoneId: str_(set['whatsapp phone id']), template: str_(set['whatsapp template']), language: str_(set['whatsapp language']) || 'en',
    auto: str_(set['auto reminders']) === 'on', hour: Number(set['reminder hour']) || 7 };
  d.today = today_();
  try { d.appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) { d.appUrl = ''; }
  d.workers = readAll_('Workers').map(workerFromRow_);
  d.vehicles = readAll_('Vehicles').map(function (r) { var v = vehicleFromRow_(r); delete v.key; delete v.link; return v; });
  d.salaryPayments = readAll_('Salary Payments').map(salaryFromRow_);
  d.expenses = readAll_('Expenses').map(function (r) {
    return { id: str_(r['ID']), date: str_(r['Date']), nurseryId: str_(r['Nursery ID']), category: EXPENSE_CATS.indexOf(str_(r['Category'])) >= 0 ? str_(r['Category']) : 'other',
      amount: money_(r['Amount']), notes: str_(r['Notes']) };
  });
  d.vendors = readAll_('Vendors').map(function (r) {
    return { id: str_(r['ID']), name: str_(r['Name']), phone: str_(r['Phone']), place: str_(r['Place']) };
  });
  d.purchases = readAll_('Purchases').map(purchaseFromRow_);
  d.payments = readAll_('Payments').map(paymentFromRow_);
  var paid = paidMap_(d.payments);
  d.orders = readAll_('Orders').map(function (r) { return orderFromRow_(r, paid); });
  return d;
}

function orderFromRow_(r, paid) {
  var items = [];
  try { items = JSON.parse(r['Items JSON'] || '[]'); } catch (e) { items = []; }
  if (!Array.isArray(items)) items = [];
  items = items.filter(function (i) { return i && i.seedId; }).map(function (i) {
    return { seedId: String(i.seedId), qty: Math.round(Number(i.qty) || 0) };
  });
  var id = str_(r['ID']);
  var st = str_(r['Status']).toLowerCase();
  var terms = str_(r['Payment Terms']);
  var amount = money_(r['Amount']);
  var p = round2_(paid[id] || 0);
  return {
    id: id, no: Number(r['No']) || 0, created: str_(r['Created']), nurseryId: str_(r['Nursery ID']),
    name: str_(r['Name']), phone: str_(r['Phone']), location: str_(r['Location']), items: items,
    needBy: str_(r['Need By']), status: STATUSES.indexOf(st) >= 0 ? st : 'new', notes: str_(r['Notes']),
    sownOn: str_(r['Sown On']), amount: amount, paid: p, balance: round2_(amount - p),
    terms: TERMS.indexOf(terms) >= 0 ? terms : 'advance', vehicle: str_(r['Vehicle']),
    driverName: str_(r['Driver Name']), driverPhone: str_(r['Driver Phone']),
    dispatchedOn: str_(r['Dispatched On']), deliveredOn: str_(r['Delivered On']), parentId: str_(r['Parent ID']),
    trays: parseTrays_(r['Trays JSON']), hasBill: str_(r['Bill Key']).length >= 10,
    vehicleId: str_(r['Vehicle ID']), remindedOn: str_(r['Reminded On']), deliveredAt: str_(r['Delivered At'])
  };
}

function purchaseFromRow_(r) {
  var payment = str_(r['Payment']) === 'credit' ? 'credit' : 'cash';
  var amount = money_(r['Amount']);
  var paid = r['Paid'] === '' || r['Paid'] == null ? (payment === 'cash' ? amount : 0) : money_(r['Paid']);
  return {
    id: str_(r['ID']), date: str_(r['Date']), nurseryId: str_(r['Nursery ID']), seedId: str_(r['Seed ID']),
    vendorId: str_(r['Vendor ID']), qty: Number(r['Quantity']) || 0, unit: UNITS.indexOf(str_(r['Unit'])) >= 0 ? str_(r['Unit']) : 'packets',
    amount: amount, payment: payment, paid: Math.min(paid, amount), notes: str_(r['Notes'])
  };
}

function paymentFromRow_(r) {
  return {
    id: str_(r['ID']), date: str_(r['Date']), orderId: str_(r['Order ID']), amount: money_(r['Amount']),
    kind: str_(r['Kind']) === 'advance' ? 'advance' : 'payment',
    method: METHODS.indexOf(str_(r['Method'])) >= 0 ? str_(r['Method']) : 'cash', notes: str_(r['Notes'])
  };
}

function paidMap_(payments) {
  var m = {};
  payments.forEach(function (p) { m[p.orderId] = (m[p.orderId] || 0) + p.amount; });
  return m;
}

function orderById_(id) {
  var row = readAll_('Orders').filter(function (r) { return str_(r['ID']) === String(id); })[0];
  if (!row) throw new Error('NOT_FOUND');
  return orderFromRow_(row, paidMap_(readAll_('Payments').map(paymentFromRow_)));
}

function workerFromRow_(r) {
  return { id: str_(r['ID']), name: str_(r['Name']), phone: str_(r['Phone']), nurseryId: str_(r['Nursery ID']), role: str_(r['Role']),
    payType: str_(r['Pay Type']) === 'daily' ? 'daily' : 'monthly', rate: money_(r['Rate']), biometricId: str_(r['Biometric ID']).trim(),
    joined: str_(r['Joined']), active: str_(r['Active']) !== 'no' };
}

function vehicleFromRow_(r) {
  return { id: str_(r['ID']), number: str_(r['Number']), type: str_(r['Type']), driverName: str_(r['Driver Name']),
    driverPhone: str_(r['Driver Phone']), nurseryId: str_(r['Nursery ID']), active: str_(r['Active']) !== 'no',
    key: str_(r['Driver Key']), link: str_(r['Driver Link']) };
}

function vehicleRow_(id, key) {
  var r = readAll_('Vehicles').filter(function (x) { return str_(x['ID']) === String(id); })[0];
  if (!r) throw new Error('NOT_FOUND');
  var v = vehicleFromRow_(r);
  if (!key || v.key.length < 10 || v.key !== String(key)) throw new Error('NOT_FOUND');
  return v;
}

function salaryFromRow_(r) {
  return { id: str_(r['ID']), month: str_(r['Month']).slice(0, 7), workerId: str_(r['Worker ID']), amount: money_(r['Amount']),
    date: str_(r['Date']), method: METHODS.indexOf(str_(r['Method'])) >= 0 ? str_(r['Method']) : 'cash', notes: str_(r['Notes']) };
}

function attFromRow_(r) {
  return { id: str_(r['ID']), date: str_(r['Date']), workerId: str_(r['Worker ID']), in: str_(r['In']), out: str_(r['Out']),
    status: ATT_STATUS.indexOf(str_(r['Status'])) >= 0 ? str_(r['Status']) : 'present', source: str_(r['Source']) || 'manual' };
}

function cellDate_(v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), 'yyyy-MM-dd') : str_(v); }

/** "8:5", "08:05", "08:05:33" → "08:05"; anything else → "" */
function time_(v) {
  var m = String(v == null ? '' : v).trim().match(/^(\d{1,2}):(\d{1,2})(?::\d{1,2})?$/);
  if (!m || +m[1] > 23 || +m[2] > 59) return '';
  return ('0' + m[1]).slice(-2) + ':' + ('0' + m[2]).slice(-2);
}

function upsertAttendance_(workerId, date, a) {
  var rows = readAll_('Attendance');
  var ex = rows.filter(function (r) { return str_(r['Worker ID']) === workerId && cellDate_(r['Date']) === date; })[0];
  var row = { 'Date': date, 'Worker ID': workerId, 'In': a.in || '', 'Out': a.out || '', 'Status': a.status, 'Source': a.source };
  if (ex) updateRow_('Attendance', str_(ex['ID']), row);
  else { row['ID'] = newId_('A'); append_('Attendance', row); }
}

/**
 * Turn raw punches into attendance: first punch of the day = in, last = out.
 * Under 4 hours between in and out = half day. Unknown machine IDs are reported back.
 */
function applyPunches_(logs, source) {
  var byBio = {};
  readAll_('Workers').map(workerFromRow_).forEach(function (w) { if (w.biometricId) byBio[w.biometricId] = w; });
  var groups = {}, unknown = {}, bad = 0;
  (logs || []).forEach(function (l) {
    var id = String(l && l.id != null ? l.id : '').trim();
    var t = parsePunch_(l && l.time);
    if (!id || !t) { bad++; return; }
    var w = byBio[id] || byBio[String(Number(id))];
    if (!w) { unknown[id] = true; return; }
    var k = w.id + '|' + t.date;
    var g = groups[k] = groups[k] || { workerId: w.id, date: t.date, times: [] };
    g.times.push(t.time);
  });
  var existing = readAll_('Attendance').map(attFromRow_);
  var saved = 0;
  Object.keys(groups).forEach(function (k) {
    var g = groups[k];
    var ex = existing.filter(function (a) { return a.workerId === g.workerId && a.date === g.date; })[0];
    var times = g.times.concat(ex ? [ex.in, ex.out] : []).filter(Boolean).sort();
    var tin = times[0], tout = times.length > 1 ? times[times.length - 1] : '';
    if (tout === tin) tout = '';
    var hours = tout ? (mins_(tout) - mins_(tin)) / 60 : null;
    var status = hours !== null && hours < 4 ? 'half' : 'present';
    upsertAttendance_(g.workerId, g.date, { status: status, in: tin, out: tout, source: source });
    saved++;
  });
  return { saved: saved, punches: (logs || []).length, unknown: Object.keys(unknown), bad: bad };
}

function mins_(hhmm) { var p = hhmm.split(':'); return +p[0] * 60 + +p[1]; }

/** Accepts "2026-11-17 08:58:00", "2026-11-17T08:58", "17/11/2026 08:58", "17-11-2026 8:58 AM". */
function parsePunch_(v) {
  var s = String(v == null ? '' : v).trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})(?::\d{2})?(?:\s*([AaPp][Mm]))?/) ||
          s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})[ T,]+(\d{1,2}):(\d{2})(?::\d{2})?(?:\s*([AaPp][Mm]))?/);
  if (!m) return null;
  var y, mo, d;
  if (m[1].length === 4) { y = +m[1]; mo = +m[2]; d = +m[3]; } else { d = +m[1]; mo = +m[2]; y = +m[3]; }
  var h = +m[4], mi = +m[5], ap = (m[6] || '').toLowerCase();
  if (ap === 'pm' && h < 12) h += 12;
  if (ap === 'am' && h === 12) h = 0;
  var date = y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
  if (!isDate_(date) || h > 23 || mi > 59) return null;
  return { date: date, time: ('0' + h).slice(-2) + ':' + ('0' + mi).slice(-2) };
}

function setReminderTrigger_(on, hour) {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyReminders') ScriptApp.deleteTrigger(t); });
  if (on) ScriptApp.newTrigger('dailyReminders').timeBased().everyDays(1).atHour(hour).create();
}

/** Sends a WhatsApp template message to every farmer whose delivery date (Need By) is today. */
function sendReminders_() {
  var set = settings_();
  var token = str_(set['whatsapp token']), phoneId = str_(set['whatsapp phone id']), tpl = str_(set['whatsapp template']);
  var lang = str_(set['whatsapp language']) || 'en';
  if (!token || !phoneId || !tpl) throw new Error('WA_SETUP');
  var today = today_(), nName = {};
  readAll_('Nurseries').forEach(function (r) { nName[str_(r['ID'])] = str_(r['Name']); });
  var paid = paidMap_(readAll_('Payments').map(paymentFromRow_));
  var due = readAll_('Orders').map(function (r) { return orderFromRow_(r, paid); }).filter(function (o) {
    return o.needBy === today && o.status !== 'delivered' && o.status !== 'cancelled' && o.remindedOn !== today && o.phone.length === 10;
  });
  var sent = 0, failed = [];
  due.forEach(function (o) {
    var payload = { messaging_product: 'whatsapp', to: '91' + o.phone, type: 'template',
      template: { name: tpl, language: { code: lang }, components: [{ type: 'body', parameters: [
        { type: 'text', text: o.name }, { type: 'text', text: '#' + o.no },
        { type: 'text', text: nName[o.nurseryId] || business_().name || 'Nursery' },
        { type: 'text', text: today.split('-').reverse().join('/') } ] }] } };
    try {
      var res = UrlFetchApp.fetch('https://graph.facebook.com/v20.0/' + phoneId + '/messages', {
        method: 'post', contentType: 'application/json', payload: JSON.stringify(payload),
        headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
      if (res.getResponseCode() >= 200 && res.getResponseCode() < 300) {
        updateRow_('Orders', o.id, { 'Reminded On': today }); sent++;
      } else {
        var msg = ''; try { msg = JSON.parse(res.getContentText()).error.message; } catch (e) { msg = 'HTTP ' + res.getResponseCode(); }
        failed.push({ no: o.no, name: o.name, error: String(msg).slice(0, 120) });
      }
    } catch (e) { failed.push({ no: o.no, name: o.name, error: String(e && e.message || e).slice(0, 120) }); }
  });
  return { sent: sent, failed: failed, total: due.length };
}

function business_() {
  var set = settings_(), b = {};
  Object.keys(BUSINESS_KEYS).forEach(function (k) { b[k] = str_(set[BUSINESS_KEYS[k].toLowerCase()]); });
  return b;
}

function parseTrays_(v) {
  var t = {};
  try { t = JSON.parse(v || '{}') || {}; } catch (e) { t = {}; }
  var out = {};
  Object.keys(t).forEach(function (k) { var n = Math.round(Number(t[k]) || 0); if (n > 0) out[k] = n; });
  return out;
}

function randomKey_() {
  var c = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789', s = '';
  for (var i = 0; i < 16; i++) s += c.charAt(Math.floor(Math.random() * c.length));
  return s;
}

function payOk_(o) { return o.balance <= 0 || o.terms === 'credit'; }

/** Payment + credit check before dispatch / delivery. Checks everything first, then writes. */
function settle_(o, d) {
  var amount = o.amount;
  if (d.amount !== undefined && d.amount !== null && d.amount !== '') {
    amount = money_(d.amount);
    if (amount < 0) throw new Error('INVALID');
  }
  var collect = d.collect ? money_(d.collect.amount) : 0;
  if (collect < 0) throw new Error('INVALID');
  var balance = round2_(amount - o.paid - collect);
  var terms = o.terms;
  if (balance > 0 && terms !== 'credit') {
    if (!d.allowCredit) throw new Error('BALANCE');
    terms = 'credit';
  }
  if (balance > 0) {
    var limit = money_(settings_()['credit limit']);
    if (limit > 0 && !d.overLimitOk) {
      var owed = balance;
      buildAll_().orders.forEach(function (x) {
        // money already owed: other orders of this farmer that went out without full payment
        if (x.id !== o.id && x.phone === o.phone && (x.status === 'dispatched' || x.status === 'delivered') && x.balance > 0) owed += x.balance;
      });
      if (owed > limit) throw new Error('CREDIT_LIMIT');
    }
  }
  // all checks passed — now write
  var patch = {};
  if (amount !== o.amount) patch['Amount'] = amount;
  if (terms !== o.terms) patch['Payment Terms'] = terms;
  if (Object.keys(patch).length) updateRow_('Orders', o.id, patch);
  if (collect > 0) insertPayment_(o.id, collect, 'payment', d.collect.method, '');
}

/* ======================= Internals: cleaning input ======================= */

function cleanOrder_(o, admin) {
  var base = publicData_();
  var nIds = base.nurseries.map(function (n) { return n.id; });
  var seeds = {};
  base.seeds.forEach(function (s) { seeds[s.id] = s; });
  var merged = {};
  (Array.isArray(o.items) ? o.items : []).forEach(function (i) {
    var q = Math.round(Number(i && i.qty) || 0);
    if (i && seeds[i.seedId] && q > 0 && q <= 10000000) merged[i.seedId] = (merged[i.seedId] || 0) + q;
  });
  var items = Object.keys(merged).slice(0, 60).map(function (k) { return { seedId: k, qty: merged[k] }; });
  var c = {
    nurseryId: nIds.indexOf(String(o.nurseryId)) >= 0 ? String(o.nurseryId) : nIds[0],
    name: clip_(o.name, 100), phone: phone10_(o.phone), location: clip_(o.location, 300),
    needBy: String(o.needBy || ''), items: items, seedsText: seedsText_(items, seeds),
    notes: admin ? clip_(o.notes, 1000) : '',
    amount: admin ? Math.max(0, money_(o.amount)) : 0,
    terms: admin && TERMS.indexOf(o.terms) >= 0 ? o.terms : 'advance'
  };
  if (!c.name || !c.location || c.phone.length !== 10 || !items.length || !isDate_(c.needBy)) {
    throw new Error('INVALID');
  }
  return c;
}

function insertOrder_(c) {
  var no = 0;
  readAll_('Orders').forEach(function (r) { var n = Number(r['No']) || 0; if (n > no) no = n; });
  var order = { id: newId_('O'), no: no + 1 };
  append_('Orders', {
    'ID': order.id, 'No': order.no, 'Created': now_(), 'Nursery ID': c.nurseryId, 'Name': c.name,
    'Phone': c.phone, 'Location': c.location, 'Seeds': c.seedsText, 'Items JSON': JSON.stringify(c.items),
    'Need By': c.needBy, 'Status': c.status || 'new', 'Notes': c.notes || '', 'Sown On': c.sownOn || '',
    'Amount': c.amount || 0, 'Payment Terms': c.terms || 'advance', 'Parent ID': c.parentId || '',
    'Trays JSON': c.trays ? JSON.stringify(c.trays) : '', 'Bill Key': randomKey_()
  });
  return order;
}

function insertPayment_(orderId, amount, kind, method, notes, date) {
  append_('Payments', {
    'ID': newId_('Y'), 'Date': isDate_(date) ? date : today_(), 'Order ID': orderId, 'Amount': round2_(amount),
    'Kind': kind === 'advance' ? 'advance' : 'payment', 'Method': METHODS.indexOf(method) >= 0 ? method : 'cash',
    'Notes': clip_(notes, 200)
  });
}

function seedMap_() {
  var m = {};
  publicData_().seeds.forEach(function (s) { m[s.id] = s; });
  return m;
}

function seedsText_(items, seeds) {
  return items.map(function (i) { return (seeds[i.seedId] ? seeds[i.seedId].en : i.seedId) + ' × ' + i.qty; }).join(', ');
}

/* ======================= Internals: sheet access ======================= */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function ensureSetup_() {
  var ss = ss_();
  var created = false;
  Object.keys(SHEETS).forEach(function (name) {
    if (ss.getSheetByName(name)) return;
    created = true;
    var sh = ss.insertSheet(name);
    var head = SHEETS[name];
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#e8f5e9');
    sh.setFrozenRows(1);
    (TEXT_COLS[name] || []).forEach(function (col) {
      sh.getRange(2, head.indexOf(col) + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@');
    });
    if (name === 'Nurseries') sh.getRange(2, 1, 2, 2).setValues([['N1', 'Nursery 1'], ['N2', 'Nursery 2']]);
    if (name === 'Seeds') sh.getRange(2, 1, DEFAULT_SEEDS.length, 5).setValues(DEFAULT_SEEDS);
    if (name === 'Settings') {
      sh.getRange(2, 1, 2, 2).setNumberFormat('@').setValues([['Admin PIN', '1234'], ['Credit limit', '']]);
    }
  });
  upgradeSheets_(ss);
  if (!str_(settings_()['attendance key'])) setSetting_('Attendance key', randomKey_() + randomKey_());
  if (created) {
    var first = ss.getSheetByName('Sheet1');
    if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  }
}

/** Adds new columns / seeds to a sheet made by an older version of this app. Old data is kept. */
function upgradeSheets_(ss) {
  Object.keys(SHEETS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    var head = headers_(sh);
    var missing = SHEETS[name].filter(function (h) { return head.indexOf(h) < 0; });
    if (!missing.length) return;
    var start = head.length + 1;
    sh.getRange(1, start, 1, missing.length).setValues([missing]).setFontWeight('bold').setBackground('#e8f5e9');
    var n = sh.getLastRow() - 1;
    var ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues() : [];
    missing.forEach(function (col, k) {
      if ((TEXT_COLS[name] || []).indexOf(col) >= 0) {
        sh.getRange(2, start + k, sh.getMaxRows() - 1, 1).setNumberFormat('@');
      }
    });
    if (name === 'Seeds' && missing.indexOf('Grow Days') >= 0) {
      var col = start + missing.indexOf('Grow Days'), def = {};
      DEFAULT_SEEDS.forEach(function (d) { def[d[0]] = d; });
      ids.forEach(function (r, i) { if (def[r[0]] && def[r[0]][3] !== '') sh.getRange(i + 2, col).setValue(def[r[0]][3]); });
      var have = ids.map(function (r) { return String(r[0]); });
      DEFAULT_SEEDS.forEach(function (d) {
        if (have.indexOf(d[0]) >= 0) return;
        append_('Seeds', { 'ID': d[0], 'English': d[1], 'Kannada': d[2], 'Grow Days': d[3], 'Rate': d[4] });
      });
    }
    if (name === 'Orders' && missing.indexOf('No') >= 0 && ids.length) {
      var noCol = start + missing.indexOf('No');
      sh.getRange(2, noCol, ids.length, 1).setValues(ids.map(function (r, i) { return [r[0] === '' ? '' : i + 1]; }));
    }
  });
}

function checkPin_(pin) {
  var stored = str_(settings_()['admin pin']).trim() || '1234';
  if (String(pin == null ? '' : pin).trim() !== stored) throw new Error('PIN');
}

function settings_() {
  var m = {};
  readAll_('Settings').forEach(function (r) { m[str_(r['Key']).trim().toLowerCase()] = str_(r['Value']); });
  return m;
}

function setSetting_(key, value) {
  var sh = ss_().getSheetByName('Settings');
  var n = sh.getLastRow() - 1;
  var keys = n > 0 ? sh.getRange(2, 1, n, 1).getValues() : [];
  for (var i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim().toLowerCase() === key.toLowerCase()) {
      sh.getRange(i + 2, 2).setNumberFormat('@').setValue(value);
      return;
    }
  }
  append_('Settings', { 'Key': key, 'Value': value });
}

function readAll_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  var vals = sh.getDataRange().getValues();
  var head = vals.shift().map(function (h) { return String(h).trim(); });
  var tz = tz_();
  return vals.filter(function (r) { return r[0] !== '' && r[0] != null; }).map(function (r) {
    var o = {};
    head.forEach(function (h, i) {
      var v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      o[h] = v === undefined ? '' : v;
    });
    return o;
  });
}

function headers_(sh) {
  var c = sh.getLastColumn();
  if (c < 1) return [];
  return sh.getRange(1, 1, 1, c).getValues()[0].map(function (h) { return String(h).trim(); });
}

function append_(name, obj) {
  var sh = ss_().getSheetByName(name);
  var head = headers_(sh);
  var row = sh.getLastRow() + 1;
  textFormat_(sh, name, head, row, Object.keys(obj));
  sh.getRange(row, 1, 1, head.length).setValues([head.map(function (h) { return obj[h] == null ? '' : obj[h]; })]);
}

/** Update several cells of one row (found by ID). Only the given columns are touched. */
function updateRow_(name, id, patch) {
  var sh = ss_().getSheetByName(name);
  var head = headers_(sh);
  var r = findRow_(sh, id);
  if (r < 0) throw new Error('NOT_FOUND');
  var keys = Object.keys(patch).filter(function (k) { return head.indexOf(k) >= 0; });
  if (!keys.length) return;
  textFormat_(sh, name, head, r, keys);
  keys.forEach(function (k) { sh.getRange(r, head.indexOf(k) + 1).setValue(patch[k] == null ? '' : patch[k]); });
}

function textFormat_(sh, name, head, row, keys) {
  (TEXT_COLS[name] || []).forEach(function (col) {
    var c = head.indexOf(col);
    if (c >= 0 && keys.indexOf(col) >= 0) sh.getRange(row, c + 1).setNumberFormat('@');
  });
}

function findRow_(sh, id) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  var ids = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function deleteWhere_(name, test) {
  var sh = ss_().getSheetByName(name);
  if (sh.getLastRow() < 2) return;
  var vals = sh.getDataRange().getValues();
  var head = vals[0].map(function (h) { return String(h).trim(); });
  for (var i = vals.length - 1; i >= 1; i--) {
    var o = {};
    head.forEach(function (h, k) { o[h] = vals[i][k]; });
    if (test(o)) sh.deleteRow(i + 1);
  }
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw new Error('BUSY');
  try { return fn(); } finally { lock.releaseLock(); }
}

function shorten_(url) {
  var apis = ['https://tinyurl.com/api-create.php?url=', 'https://is.gd/create.php?format=simple&url='];
  for (var i = 0; i < apis.length; i++) {
    try {
      var res = UrlFetchApp.fetch(apis[i] + encodeURIComponent(url), { muteHttpExceptions: true });
      var t = String(res.getContentText() || '').trim();
      if (res.getResponseCode() === 200 && /^https:\/\/\S+$/.test(t) && t.length < 60) return t;
    } catch (e) { /* try the next one */ }
  }
  return '';
}

/* ======================= Internals: small helpers ======================= */

function newId_(prefix) {
  return prefix + Date.now().toString(36).toUpperCase() + Math.floor(Math.random() * 46656).toString(36).toUpperCase();
}

function clip_(v, n) {
  var s = String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // stop text being treated as a formula
  return s;
}

function phone10_(v) {
  var p = digits_(v);
  if (p.length === 12 && p.indexOf('91') === 0) p = p.slice(2);
  if (p.length === 11 && p.charAt(0) === '0') p = p.slice(1);
  return p;
}

function isDate_(v) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(v || ''))) return false;
  var p = String(v).split('-').map(Number);
  var d = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  return d.getUTCFullYear() === p[0] && d.getUTCMonth() === p[1] - 1 && d.getUTCDate() === p[2];
}

function money_(v) { var n = Number(String(v == null ? '' : v).replace(/[,₹\s]/g, '')); return isFinite(n) ? round2_(n) : 0; }
function round2_(n) { return Math.round(n * 100) / 100; }
function days_(v) { var n = Math.round(Number(v) || 0); return n > 0 && n < 400 ? n : 0; }
function digits_(v) { return String(v == null ? '' : v).replace(/\D/g, '').slice(0, 15); }
function str_(v) { return v == null ? '' : String(v); }
function tz_() { return Session.getScriptTimeZone() || 'Asia/Kolkata'; }
function today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm'); }
