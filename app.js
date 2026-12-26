"use strict";
{
const STORAGE_KEY = "hugger-tailoring-inventory-v1";
// Excel report layout and business details (letterhead) live in excel-report.js.
const { BUSINESS, XL, addReportSheet, addInvoiceSheet, addNameListSheet, describeWorkbook, brandImages } = window.HuggerExcel;
const LOCALE = "en-PH"; // Philippine formatting: ₱, dates, times
const currency = new Intl.NumberFormat(LOCALE, { style: "currency", currency: "PHP", maximumFractionDigits: 2 });
const numberFormat = new Intl.NumberFormat(LOCALE, { maximumFractionDigits: 2 });
const swatches = ["#f1f0ec"]; // monochrome, matching the logo
const CLIENT_TYPES = ["Hospital", "School", "University", "Clinic", "Hotel", "Restaurant", "Corporate", "Government", "Other"];
const TYPE_PLURALS = { Hospital: "Hospitals", School: "Schools", University: "Universities & colleges", Clinic: "Clinics", Hotel: "Hotels", Restaurant: "Restaurants", Corporate: "Corporate", Government: "Government", Other: "Other" };
const TYPE_COLORS = { Hospital: "#f1f0ec", School: "#f1f0ec", University: "#f1f0ec", Clinic: "#f1f0ec", Hotel: "#f1f0ec", Restaurant: "#f1f0ec", Corporate: "#f1f0ec", Government: "#f1f0ec", Other: "#f1f0ec" };
const CLIENT_STATUSES = ["Active", "Prospect", "Inactive"];
const ACTIVITY_LIMIT = 200; // enough history for the 14-day movement chart

const starterItems = [
  { id: "seed-linen", name: "European linen", variant: "Natural · 180 gsm", category: "Fabric", location: "Fabric rack · A1", quantity: 42, unit: "m", minimum: 12, cost: 450 },
  { id: "seed-cotton", name: "Cotton poplin", variant: "Soft white · 120 gsm", category: "Fabric", location: "Fabric rack · A2", quantity: 28, unit: "m", minimum: 10, cost: 180 },
  { id: "seed-thread", name: "All-purpose thread", variant: "Ivory · No. 120", category: "Thread", location: "Thread drawer · B1", quantity: 8, unit: "spools", minimum: 10, cost: 65 },
  { id: "seed-buttons", name: "Horn buttons", variant: "Warm tortoise · 18 mm", category: "Notions", location: "Notions cabinet · C3", quantity: 64, unit: "pcs", minimum: 24, cost: 12 },
  { id: "seed-interfacing", name: "Lightweight interfacing", variant: "Fusible · White", category: "Interfacing", location: "Fabric rack · A4", quantity: 6, unit: "m", minimum: 8, cost: 120 },
  { id: "seed-zippers", name: "Invisible zipper", variant: "Sand · 22 cm", category: "Notions", location: "Notions cabinet · C2", quantity: 31, unit: "pcs", minimum: 12, cost: 25 },
  { id: "seed-linen-blue", name: "Washed linen", variant: "Dusty blue · 160 gsm", category: "Fabric", location: "Fabric rack · A3", quantity: 19, unit: "m", minimum: 8, cost: 520 },
  { id: "seed-labels", name: "Woven care labels", variant: "Hugger · Natural", category: "Packaging", location: "Packing shelf · D1", quantity: 115, unit: "pcs", minimum: 30, cost: 4 }
];
const starterClients = [
  { id: "client-riverside", name: "Riverside General Hospital", type: "Hospital", status: "Active", contact: "Ana Cruz, nursing supervisor", phone: "555 0142", email: "purchasing@riverside.example", address: "12 River Rd", notes: "Scrubs and lab coats, about 120 sets a year", quantity: 120 },
  { id: "client-maple", name: "Maple Grove Elementary", type: "School", status: "Active", contact: "Mr. Dela Rosa, admin office", phone: "555 0178", email: "office@maplegrove.example", address: "48 Maple Ave", notes: "Pupil uniforms before each school year", quantity: 450 },
  { id: "client-sunrise", name: "Sunrise National High School", type: "School", status: "Prospect", contact: "Ms. Reyes, PTA treasurer", phone: "555 0115", email: "pta@sunrisehs.example", address: "3 Sunrise Blvd", notes: "Quote sent for PE shirts and blouses", quantity: 0 },
  { id: "client-northpoint", name: "Northpoint Dental Clinic", type: "Clinic", status: "Active", contact: "Dr. Santos", phone: "555 0190", email: "hello@northpoint.example", address: "77 North St", notes: "Clinic tunics, embroidered logo", quantity: 24 },
  { id: "client-harbor", name: "Harbor View Hotel", type: "Hotel", status: "Inactive", contact: "Front office manager", phone: "555 0163", email: "hr@harborview.example", address: "1 Pier Rd", notes: "Housekeeping uniforms, last order 2025", quantity: 0 },
  { id: "client-cityhealth", name: "City Health Office", type: "Government", status: "Active", contact: "Procurement desk", phone: "555 0101", email: "procurement@cityhealth.example", address: "City Hall, 2nd floor", notes: "Barangay health worker vests", quantity: 200 }
];

const $ = (selector) => document.querySelector(selector);
const elements = {
  clientDialog: $("#client-dialog"), clientForm: $("#client-form"),
  clientsBody: $("#clients-body"), clientsEmpty: $("#clients-empty"),
  clientSearch: $("#client-search"), clientStatusFilter: $("#client-status-filter"), clientTabs: $("#client-tabs"),
  activityList: $("#activity-list"), toastRegion: $("#toast-region"), syncNote: $("#sync-note"),
  personDialog: $("#person-dialog"), personForm: $("#person-form"),
  loginDialog: $("#login-dialog")
};

const isText = (value) => typeof value === "string";
function isValidItem(item) {
  return item && isText(item.id) && isText(item.name) && isText(item.category) && isText(item.location) &&
    isText(item.variant) && isText(item.unit) &&
    Number.isFinite(item.quantity) && item.quantity >= 0 &&
    Number.isFinite(item.minimum) && item.minimum >= 0 &&
    Number.isFinite(item.cost) && item.cost >= 0;
}
function isValidClient(client) {
  return client && ["id", "name", "type", "status", "contact", "phone", "email", "address", "notes"].every((key) => isText(client[key]));
}
// Total pieces to be made for the client; older records without it count as 0.
function withQuantity(client) {
  const quantity = Number(client.quantity);
  const money = (value) => { const n = Number(value); return Number.isFinite(n) && n >= 0 ? Math.round(n * 100) / 100 : 0; };
  return { ...client, quantity: Number.isFinite(quantity) && quantity >= 0 ? quantity : 0,
    projectAmount: money(client.projectAmount), amountCollected: money(client.amountCollected) };
}
const projectRemaining = (client) => Math.max(0, Math.round(((client.projectAmount || 0) - (client.amountCollected || 0)) * 100) / 100);
const totalToMake = (clients) => clients.reduce((sum, client) => sum + (client.quantity || 0), 0);

// ---- People under a client: measurements, field/course and payment ----
const MEASUREMENTS = [
  { key: "chest", label: "Chest / bust", short: "Ch" },
  { key: "waist", label: "Waist", short: "W" },
  { key: "hip", label: "Hip", short: "H" },
  { key: "shoulder", label: "Shoulder", short: "Sh" },
  { key: "sleeve", label: "Sleeve length", short: "Sl" },
  { key: "neck", label: "Neck", short: "N" },
  { key: "topLength", label: "Top length", short: "TL" },
  { key: "pantsLength", label: "Pants / skirt length", short: "PL" }
];
const PAYMENT_METHODS = ["Cash", "GCash"];
const peso = currency;
const money2 = (value) => Math.round(value * 100) / 100;

function isValidPerson(person) {
  return person && isText(person.id) && isText(person.clientId) && isText(person.name) && person.name.trim() !== "";
}
function normalizePerson(person) {
  const number = (value, fallback = 0) => { const n = Number(value); return Number.isFinite(n) && n >= 0 ? n : fallback; };
  const source = person.measurements && typeof person.measurements === "object" ? person.measurements : {};
  const measurements = {};
  for (const { key } of MEASUREMENTS) {
    const value = Number(source[key]);
    if (source[key] !== null && source[key] !== "" && Number.isFinite(value) && value > 0) measurements[key] = value;
  }
  return {
    id: String(person.id), clientId: person.clientId ? String(person.clientId) : "", name: String(person.name),
    course: String(person.course ?? ""), size: String(person.size ?? ""),
    quantity: Math.round(number(person.quantity, 1)),
    unit: person.unit === "cm" ? "cm" : "in",
    measurements,
    payment: PAYMENT_METHODS.includes(person.payment) ? person.payment : "Cash",
    status: GARMENT_STATUSES.includes(person.status) ? person.status : "Pending",
    amountDue: money2(number(person.amountDue)), amountPaid: money2(number(person.amountPaid)),
    gcashRef: String(person.gcashRef ?? ""), receiptNo: String(person.receiptNo ?? ""), phone: String(person.phone ?? ""), email: String(person.email ?? ""), notifiedAt: Math.round(number(person.notifiedAt)), notifiedVia: String(person.notifiedVia ?? ""), notes: String(person.notes ?? ""),
    createdAt: number(person.createdAt, Date.now())
  };
}
const GARMENT_STATUSES = ["Received", "Pending", "Ready", "Not received"];
const STATUS_LABELS = { Ready: "Ready for pick-up" };
const statusLabel = (status) => STATUS_LABELS[status] || status;
const statusKey = (status) => status === "Received" ? "received" : status === "Not received" ? "not-received" : status === "Ready" ? "ready" : "pending";
const statusPill = (person) => `<span class="garment-pill garment-${statusKey(person.status)}">${escapeHtml(statusLabel(person.status))}</span>`;
const isWalkIn = (person) => !person.clientId;
const walkIns = () => state.people.filter(isWalkIn);
const balanceOf = (person) => money2(Math.max(0, person.amountDue - person.amountPaid));
function isValidEntry(entry) {
  return entry && isText(entry.text) && isText(entry.type) && Number.isFinite(entry.at);
}
const cloneSeeds = () => ({
  items: starterItems.map((item) => ({ ...item })),
  clients: starterClients.map((client) => ({ ...client })),
  people: [],
  activity: [],
  bookings: []
});

// ---- Bookings (overview calendar): fittings, measurements, pick-ups, payment dates ----
const BOOKING_TYPES = ["Fitting", "Measurement", "Pick-up", "Payment due", "Other"];
function normalizeBooking(booking) {
  const at = Number(booking.at);
  return {
    id: String(booking.id), at: Number.isFinite(at) ? at : 0,
    type: BOOKING_TYPES.includes(booking.type) ? booking.type : "Other",
    personId: booking.personId ? String(booking.personId) : "",
    title: String(booking.title ?? "").slice(0, 120), notes: String(booking.notes ?? "").slice(0, 140),
    createdAt: Number(booking.createdAt) || 0
  };
}
const isValidBooking = (booking) => booking && isText(booking.id) && Number.isFinite(Number(booking.at)) && Number(booking.at) > 0;

// Storage modes:
//   "cloud"    – opened as the published Claude web app (its shared database)
//   "supabase" – supabase-config.js is filled in (no sign-in, data lives in Supabase)
//   "local"    – neither: saved in this browser only
const inWebApp = typeof window.claude?.use === "function";
const useSupabase = !inWebApp && Boolean(window.SUPABASE_URL && window.SUPABASE_PUBLISHABLE_KEY && window.supabase?.createClient);
let mode = inWebApp || useSupabase ? "connecting" : "local";
let db = null;
let sb = null;

function loadLocalState() {
  try {
    const stored = localStorage.getItem(STORAGE_KEY);
    if (stored === null) return cloneSeeds();
    const parsed = JSON.parse(stored);
    if (!parsed || !Array.isArray(parsed.items) || !parsed.items.every(isValidItem) ||
      !Array.isArray(parsed.activity) || !parsed.activity.every(isValidEntry) ||
      (parsed.clients !== undefined && (!Array.isArray(parsed.clients) || !parsed.clients.every(isValidClient)))) {
      throw new Error("Saved inventory has an unexpected format.");
    }
    return {
      items: parsed.items,
      clients: (parsed.clients ?? starterClients).map(withQuantity),
      people: Array.isArray(parsed.people) ? parsed.people.filter(isValidPerson).map(normalizePerson) : [],
      activity: parsed.activity.slice(0, ACTIVITY_LIMIT),
      bookings: Array.isArray(parsed.bookings) ? parsed.bookings.filter(isValidBooking).map(normalizeBooking) : []
    };
  } catch (error) {
    console.error("Could not load saved inventory.", error);
    window.setTimeout(() => showToast("Couldn't read saved inventory; showing starter data. Check browser storage and reload to try again."));
    return cloneSeeds();
  }
}

let state = mode === "local" ? loadLocalState() : { items: [], clients: [], people: [], activity: [], bookings: [] };
const lastShown = { inventory: [], clients: [], people: [], client: [], activity: [], sales: [], analysis: [] };
let activeClientType = "all";

function saveLocalState() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    return true;
  } catch (error) {
    console.error("Could not save inventory.", error);
    showToast("Your browser couldn't save this change. Check available storage and try again.");
    return false;
  }
}

let writeChain = Promise.resolve();
function queueWrite(operation) {
  const result = writeChain.then(operation);
  writeChain = result.catch(() => {});
  return result;
}

async function supabaseCall(query) {
  const { error } = await query;
  if (error) throw { code: "supabase", status: error.code, message: error.message };
}

const missingColumns = new Set();
async function upsertWithStatusFallback(table, record) {
  const row = toRows[table] ? toRows[table](record) : { ...record };
  for (let attempt = 0; ; attempt++) {
    for (const column of missingColumns) delete row[column];
    try {
      return await supabaseCall(sb.from(table).upsert(row));
    } catch (error) {
      const column = /'([a-z_]+)' column/i.exec(error?.message || "")?.[1];
      if (attempt > 4 || !column || !(column in row)) throw error;
      missingColumns.add(column);
      showToast("Saved, but some new fields need a database update: run npm run db:setup once.");
    }
  }
}

// One writer per backend. Each change is a list of ops:
//   { op: "upsert", table, record } | { op: "update", table, id, patch } | { op: "remove", table, id }
const writers = {
  cloud: {
    upsert: (table, record) => db.collection(table).doc(record.id).set(withoutId(record)),
    update: (table, id, patch) => db.collection(table).doc(id).update(patch),
    remove: (table, id) => db.collection(table).doc(id).delete(),
    activity: () => db.doc("meta/activity").set({ entries: state.activity })
  },
  supabase: {
    upsert: upsertWithStatusFallback,
    update: (table, id, patch) => supabaseCall(sb.from(table).update(patch).eq("id", id)),
    remove: (table, id) => supabaseCall(sb.from(table).delete().eq("id", id)),
    activity: (entry = state.activity[0]) => {
      const { text, type, at } = entry;
      return supabaseCall(sb.from("activity").insert({ text, type, at }));
    }
  }
};

// ---- Offline: a copy of the data on this device, plus an outbox of changes still to send ----
const OFFLINE_DATA_KEY = "hugger-offline-data-v1";
const OUTBOX_KEY = "hugger-outbox-v1";
const REFUSED_KEY = "hugger-outbox-refused-v1";
let hasSession = false;   // signed in to Supabase (needed to send changes)
let appStarted = false;   // data is showing (online or from the offline copy)
let outbox = readJson(OUTBOX_KEY, []);
if (!Array.isArray(outbox)) outbox = [];

function readJson(key, fallback) {
  try { return JSON.parse(localStorage.getItem(key) ?? "null") ?? fallback; } catch { return fallback; }
}
const isOnline = () => navigator.onLine !== false;
const isNetworkError = (error) => !isOnline() ||
  /failed to fetch|networkerror|load failed|network request failed|fetch failed|err_internet|aborted/i.test(String(error?.message ?? error ?? ""));
const isAuthError = (error) => /jwt|token|PGRST30|401/i.test(`${error?.status ?? ""} ${error?.message ?? ""}`);

function saveOfflineCopy() {
  if (mode !== "supabase") return;
  try {
    localStorage.setItem(OFFLINE_DATA_KEY, JSON.stringify({ savedAt: Date.now(), clients: state.clients, people: state.people, activity: state.activity, bookings: state.bookings }));
  } catch (error) {
    console.warn("Couldn't keep an offline copy.", error);
  }
}
function loadOfflineCopy() {
  const saved = readJson(OFFLINE_DATA_KEY, null);
  if (!saved || !Array.isArray(saved.clients)) return false;
  state.clients = saved.clients.filter(isValidClient).map(withQuantity);
  state.people = Array.isArray(saved.people) ? saved.people.filter(isValidPerson).map(normalizePerson) : [];
  state.activity = Array.isArray(saved.activity) ? saved.activity.filter(isValidEntry).slice(0, ACTIVITY_LIMIT) : [];
  state.bookings = Array.isArray(saved.bookings) ? saved.bookings.filter(isValidBooking).map(normalizeBooking) : [];
  offlineCopyTime = Number(saved.savedAt) || 0;
  return true;
}
let offlineCopyTime = 0;

function writeOutbox() {
  try {
    localStorage.setItem(OUTBOX_KEY, JSON.stringify(outbox));
  } catch (error) {
    console.error("Couldn't save the offline outbox.", error);
    showToast("This device is out of storage, so offline changes may be lost. Reconnect to the internet soon.");
  }
}
let offlineToastShown = false;
function addToOutbox(ops) {
  outbox.push(...ops.map((op) => ({ ...op, queuedAt: Date.now() })));
  writeOutbox();
  if (!offlineToastShown) {
    offlineToastShown = true;
    showToast("Saved on this device. It will sync automatically when the internet is back.");
  }
  updateConnectionUi();
}

function sendOp(op) {
  const writer = writers.supabase;
  if (op.op === "upsert") return writer.upsert(op.table, op.record);
  if (op.op === "update") return writer.update(op.table, op.id, op.patch);
  if (op.op === "remove") return writer.remove(op.table, op.id);
  if (op.op === "activity") return op.entry ? writer.activity(op.entry) : Promise.resolve();
  if (op.op === "notify") return sendReadyMessage(op);
  return Promise.resolve();
}

// Sends the outbox in order. Stops (and keeps the rest) if the internet drops or the sign-in expired.
let syncing = false;
async function syncOutbox() {
  if (syncing || !outbox.length || !hasSession || !isOnline()) return outbox.length === 0;
  syncing = true;
  const total = outbox.length;
  let refused = 0;
  updateConnectionUi();
  try {
    while (outbox.length) {
      try {
        await queueWrite(() => sendOp(outbox[0]));
      } catch (error) {
        if (isNetworkError(error)) break;
        if (isAuthError(error)) { hasSession = false; break; }
        // The server refused this change for good (e.g. bad data): set it aside, don't block the rest.
        console.error("A saved offline change was refused.", outbox[0], error);
        const kept = readJson(REFUSED_KEY, []);
        try { localStorage.setItem(REFUSED_KEY, JSON.stringify([...kept, { ...outbox[0], error: error?.message || String(error) }].slice(-200))); } catch {}
        refused++;
      }
      outbox.shift();
      writeOutbox();
    }
  } finally {
    syncing = false;
  }
  const sent = total - outbox.length - refused;
  if (!outbox.length) {
    offlineToastShown = false;
    if (sent) showToast(`Back online · ${sent} offline change${sent === 1 ? "" : "s"} synced.`);
  }
  if (refused) showToast(`${refused} offline change${refused === 1 ? " was" : "s were"} refused by the server and not saved online.`);
  updateConnectionUi();
  return outbox.length === 0;
}

// Saves the current change plus its newest activity entry.
// Supabase: sent right away when online; otherwise kept in the outbox and sent later (auto-save offline).
async function persist(ops) {
  if (mode === "local") return saveLocalState();
  const writer = writers[mode];
  if (!writer) {
    showToast("Still connecting to your saved data. Try again in a moment.");
    return false;
  }
  if (mode === "supabase") {
    const pending = [...ops, { op: "activity", entry: state.activity[0] }];
    saveOfflineCopy();
    if (outbox.length || !hasSession || !isOnline()) {
      addToOutbox(pending);
      if (hasSession && isOnline()) syncOutbox();
      return true;
    }
    for (let index = 0; index < pending.length; index++) {
      try {
        await queueWrite(() => sendOp(pending[index]));
      } catch (error) {
        if (isNetworkError(error)) {
          addToOutbox(pending.slice(index));
          return true;
        }
        return saveFailed(error);
      }
    }
    return true;
  }
  try {
    for (const op of ops) {
      if (op.op === "upsert") await queueWrite(() => writer.upsert(op.table, op.record));
      if (op.op === "update") await queueWrite(() => writer.update(op.table, op.id, op.patch));
      if (op.op === "remove") await queueWrite(() => writer.remove(op.table, op.id));
    }
    await queueWrite(writer.activity);
    return true;
  } catch (error) {
    return saveFailed(error);
  }
}

function saveFailed(error) {
  console.error("Could not save change.", error);
  const code = error?.code;
  showToast(code === "invalid_argument" ? "You have view-only access, so this change wasn't saved."
    : code === "quota_exceeded" ? "Storage is full. Remove some old records and try again."
    : error?.status === "42501" ? "Your account isn't allowed to change this data."
    : code === "supabase" && /client_id/.test(error.message || "") ? "Walk-in customers need a one-time database update: run npm run db:setup, then try again."
    : code === "supabase" ? `Supabase couldn't save this change: ${error.message}`
    : "Couldn't save this change. Check your connection and try again.");
  if (mode === "supabase") refreshAll();
  return false;
}

// ---- Supabase ----
const toText = (value) => value == null ? "" : String(value);
const fromRows = {
  items: (rows) => rows.map((row) => ({
    id: toText(row.id), name: toText(row.name), variant: toText(row.variant), category: toText(row.category),
    location: toText(row.location), unit: toText(row.unit),
    quantity: Number(row.quantity), minimum: Number(row.minimum), cost: Number(row.cost)
  })).filter(isValidItem),
  clients: (rows) => rows.map((row) => Object.fromEntries(
    ["id", "name", "type", "status", "contact", "phone", "email", "address", "notes"].map((key) => [key, toText(row[key])])
      .concat([["quantity", row.quantity], ["projectAmount", row.project_amount], ["amountCollected", row.amount_collected]])
  )).filter(isValidClient).map(withQuantity),
  activity: (rows) => rows.map((row) => ({ text: toText(row.text), type: toText(row.type), at: Number(row.at) })).filter(isValidEntry),
  bookings: (rows) => rows.map((row) => ({ id: toText(row.id), at: Number(row.at), type: toText(row.type), personId: toText(row.person_id), title: row.title, notes: row.notes, createdAt: row.created_at }))
    .filter(isValidBooking).map(normalizeBooking),
  people: (rows) => rows.map((row) => normalizePerson({
    id: toText(row.id), clientId: toText(row.client_id), name: toText(row.name), course: row.course, size: row.size,
    quantity: row.quantity, unit: row.unit, measurements: row.measurements, payment: row.payment_method,
    amountDue: row.amount_due, amountPaid: row.amount_paid, gcashRef: row.gcash_ref, receiptNo: row.receipt_no, phone: row.phone, email: row.email, notifiedAt: row.notified_at, notifiedVia: row.notified_via, notes: row.notes, createdAt: row.created_at,
    status: row.status
  })).filter(isValidPerson)
};
// JS record → Supabase columns, for tables whose names differ.
const toRows = {
  bookings: (b) => ({ id: b.id, at: b.at, type: b.type, person_id: b.personId || null, title: b.title, notes: b.notes, created_at: b.createdAt }),
  clients: ({ projectAmount, amountCollected, ...rest }) => ({ ...rest, project_amount: projectAmount || 0, amount_collected: amountCollected || 0 }),
  people: (person) => ({
    id: person.id, client_id: person.clientId || null, name: person.name, course: person.course, size: person.size,
    quantity: person.quantity, unit: person.unit, measurements: person.measurements, payment_method: person.payment,
    amount_due: person.amountDue, amount_paid: person.amountPaid, gcash_ref: person.gcashRef, receipt_no: person.receiptNo, phone: person.phone, email: person.email, notes: person.notes, created_at: person.createdAt, status: person.status
  })
};

async function refreshTable(table) {
  let query = sb.from(table).select("*");
  if (table === "activity") query = query.order("at", { ascending: false }).limit(ACTIVITY_LIMIT);
  const { data, error } = await query;
  if (error) throw error;
  state[table] = fromRows[table](data ?? []);
}

async function refreshAll() {
  // Offline changes go first, so the server copy doesn't hide them.
  if (outbox.length && !(await syncOutbox())) {
    updateConnectionUi();
    render();
    return;
  }
  if (!hasSession || !isOnline()) {
    updateConnectionUi();
    render();
    return;
  }
  try {
    await Promise.all(["clients", "activity"].map(refreshTable));
    // People is newer: if its table isn't set up yet, keep the rest of the app working.
    await refreshTable("people").catch((error) => {
      console.warn("People table not available yet.", error);
      state.people = [];
      if (!refreshAll.warned) showToast("To save people, run npm run db:setup once (adds the People table).");
      refreshAll.warned = true;
    });
    await refreshTable("bookings").catch((error) => {
      console.warn("Bookings table not available yet.", error);
      if (!refreshAll.bookingsWarned) showToast("To save bookings online, run npm run db:setup once (adds the Bookings table).");
      refreshAll.bookingsWarned = true;
    });
    if (mode === "connecting") mode = "supabase";
    saveOfflineCopy();
    updateConnectionUi();
  } catch (error) {
    console.error("Could not load data from Supabase.", error);
    if (mode === "connecting") mode = "supabase";
    if (isNetworkError(error)) updateConnectionUi();
    else {
      setSyncNote("slow");
      showToast(`Couldn't load data from Supabase: ${error.message || "check your connection"}`);
    }
  }
  render();
}

const refreshTimers = {};
function scheduleRefresh(table) {
  window.clearTimeout(refreshTimers[table]);
  refreshTimers[table] = window.setTimeout(async () => {
    if (outbox.length) return; // keep offline changes on screen until they're sent
    try {
      await refreshTable(table);
      saveOfflineCopy();
      render();
    } catch (error) {
      console.error(`Could not refresh ${table}.`, error);
    }
  }, 250);
}

// ---- Loading screen and welcome message ----
let splashHidden = false;
function hideSplash() {
  if (splashHidden) return;
  splashHidden = true;
  $("#splash")?.classList.add("done");
  let justUnlocked = false;
  try { justUnlocked = sessionStorage.getItem("hugger-just-unlocked") === "1"; sessionStorage.removeItem("hugger-just-unlocked"); } catch {}
  if (!justUnlocked) return;
  const owed = state.people.reduce((sum, person) => sum + balanceOf(person), 0);
  const notes = [owed ? `${peso.format(owed)} still to collect` : ""].filter(Boolean);
  window.setTimeout(() => showToast(`Welcome back to Hugger Tailoring ’76.${notes.length ? ` ${notes.join(" · ")}.` : ""}`), 500);
}
window.setTimeout(hideSplash, 9000); // never leave the loading screen up if the network is slow

// ---- 6-digit PIN lock ----
// The PIN is the password of one shared staff account in Supabase (HUGGER_STAFF_EMAIL in supabase-config.js),
// so the data itself is locked: without the PIN, Supabase returns nothing.
let supabaseStarted = false;
async function onSignedIn() {
  hasSession = true;
  if (supabaseStarted) return;
  supabaseStarted = true;
  if (elements.loginDialog?.open) elements.loginDialog.close();
  if ($("#reauth-dialog")?.open) $("#reauth-dialog").close();
  if (!appStarted) showOfflineCopy();
  await refreshAll();
  hideSplash();
  const channel = sb.channel("hugger-changes");
  for (const table of ["clients", "activity", "people", "bookings"]) {
    channel.on("postgres_changes", { event: "*", schema: "public", table }, () => scheduleRefresh(table));
  }
  channel.subscribe();
  // Website orders & products (website.js) start once staff are signed in.
  window.HuggerApp.signedIn = true;
  window.dispatchEvent(new CustomEvent("hugger:signedin"));
}

// Not unlocked yet: go to the PIN page (index.html).
function showLogin() {
  document.body.classList.add("locked");
  window.location.replace("index.html");
  return;
  setSyncNote("locked");
  $("#login-error").hidden = true;
  $("#login-pin").value = "";
  if (!elements.loginDialog.open) elements.loginDialog.showModal();
  $("#login-pin").focus();
}

// Shows the data saved on this device right away (also the only data while offline).
function showOfflineCopy() {
  appStarted = true;
  mode = "supabase";
  document.body.classList.remove("locked");
  $("#lock-button").hidden = false;
  loadOfflineCopy();
  render();
  updateConnectionUi();
}

const unlockedThisTab = () => { try { return sessionStorage.getItem("hugger-unlocked") === "1"; } catch { return false; } };

async function connectSupabase() {
  setSyncNote("connecting");
  if (!window.supabase?.createClient) {
    // Library not saved on this device yet (first visit was never online).
    if (unlockedThisTab()) { showOfflineCopy(); hideSplash(); } else showLogin();
    return;
  }
  sb = window.supabase.createClient(window.SUPABASE_URL, window.SUPABASE_PUBLISHABLE_KEY, window.HUGGER_AUTH);
  sb.auth.onAuthStateChange((event, session) => {
    if (event === "SIGNED_OUT") { if (isOnline() && !appStarted) window.location.replace("index.html"); else { hasSession = false; updateConnectionUi(); } }
    else if (session) window.setTimeout(onSignedIn);
  });
  let session = null;
  try { ({ data: { session } } = await sb.auth.getSession()); } catch {}
  if (session) onSignedIn();
  else if (unlockedThisTab()) {
    // PIN was accepted offline (or the sign-in expired while offline): work from this device's copy.
    showOfflineCopy();
    hideSplash();
    if (isOnline()) askPinToSync();
  } else showLogin();
}

// ---- Online / offline indicator and re-sync ----
function updateConnectionUi() {
  const banner = $("#offline-banner");
  const count = outbox.length;
  const waiting = count ? ` · ${count} change${count === 1 ? "" : "s"} waiting to sync` : "";
  let text = "";
  let showButton = false;
  if (mode !== "supabase") return;
  if (!isOnline()) {
    text = `Offline · changes are saved on this device${waiting}`;
    setSyncNote("offline");
  } else if (!hasSession) {
    text = `Back online · enter the PIN to sync${waiting || " the latest data"}`;
    showButton = true;
    setSyncNote("offline");
  } else if (syncing) {
    text = `Syncing ${count} offline change${count === 1 ? "" : "s"}…`;
    setSyncNote("connecting");
  } else if (count) {
    text = `${count} change${count === 1 ? "" : "s"} waiting to sync`;
    setSyncNote("offline");
  } else {
    setSyncNote("supabase");
  }
  if (!banner) return;
  banner.hidden = !text;
  $("#offline-banner-text").textContent = text;
  $("#offline-banner-button").hidden = !showButton;
  document.body.classList.toggle("is-offline", !isOnline());
}

function askPinToSync() {
  const dialog = $("#reauth-dialog");
  if (!dialog || dialog.open || !sb) return;
  $("#reauth-error").hidden = true;
  $("#reauth-pin").value = "";
  dialog.showModal();
  $("#reauth-pin").focus();
}

async function handleReauth(event) {
  event.preventDefault();
  const input = $("#reauth-pin");
  const error = $("#reauth-error");
  const button = $("#reauth-submit");
  const fail = (message) => { error.textContent = message; error.hidden = false; input.value = ""; input.focus(); };
  if (!/^\d{6}$/.test(input.value)) return fail("Enter all 6 digits of the PIN.");
  if (!isOnline()) return fail("Still offline. Your changes stay saved on this device.");
  button.disabled = true;
  button.textContent = "Syncing…";
  try {
    const { error: authError } = await sb.auth.signInWithPassword({ email: window.HUGGER_STAFF_EMAIL, password: input.value });
    if (authError) {
      return fail(authError.message === "Invalid login credentials" ? "Wrong PIN. Try again."
        : /rate|too many/i.test(authError.message) ? "Too many tries. Wait a few minutes, then try again."
        : isNetworkError(authError) ? "Can't reach the server yet. Your changes stay saved on this device." : authError.message);
    }
    $("#reauth-dialog").close();
    hasSession = true;
    if (supabaseStarted) await refreshAll(); else await onSignedIn();
  } catch (problem) {
    fail(isNetworkError(problem) ? "Can't reach the server yet. Your changes stay saved on this device." : String(problem?.message || problem));
  } finally {
    button.disabled = false;
    button.textContent = "Sync now";
  }
}

window.addEventListener("online", () => {
  if (mode !== "supabase") return;
  updateConnectionUi();
  if (hasSession) refreshAll();
  else if (appStarted) askPinToSync();
});
window.addEventListener("offline", () => {
  if (mode !== "supabase") return;
  updateConnectionUi();
  showToast("You're offline. Keep working: changes save on this device and sync when the internet is back.");
});
// Retry now and then, in case the "online" event was missed.
window.setInterval(() => { if (outbox.length && hasSession && isOnline()) refreshAll(); }, 60 * 1000);

async function handleLogin(event) {
  event.preventDefault();
  const input = $("#login-pin");
  const error = $("#login-error");
  const button = $("#login-submit");
  const pin = input.value.trim();
  const fail = (message) => {
    error.textContent = message;
    error.hidden = false;
    input.value = "";
    input.focus();
  };
  if (!/^\d{6}$/.test(pin)) return fail("Enter all 6 digits of the PIN.");
  if (!window.HUGGER_STAFF_EMAIL) return fail("The staff account isn't set up. Add HUGGER_STAFF_EMAIL to supabase-config.js.");
  button.disabled = true;
  button.textContent = "Unlocking…";
  error.hidden = true;
  const { error: authError } = await sb.auth.signInWithPassword({ email: window.HUGGER_STAFF_EMAIL, password: pin });
  button.disabled = false;
  button.textContent = "Unlock";
  if (authError) {
    return fail(authError.message === "Invalid login credentials" ? "Wrong PIN. Try again."
      : /rate|too many/i.test(authError.message) ? "Too many tries. Wait a few minutes, then try again."
      : authError.message);
  }
  onSignedIn();
}

function setSyncNote(kind) {
  const labels = {
    local: "Saved on this device",
    connecting: "Connecting to saved data…",
    cloud: "Saved online · shared with your team",
    supabase: "Saved in Supabase · shared with your team",
    locked: "Locked · enter the PIN to see your data",    slow: "Can't reach saved data yet; showing what's loaded",
    offline: "Offline · saved on this device, syncs when back online"
  };
  elements.syncNote.lastChild.textContent = ` ${labels[kind]}`;
  elements.syncNote.classList.toggle("sync-warn", kind === "connecting" || kind === "slow" || kind === "offline");
}

async function connectCloud() {
  setSyncNote("connecting");
  try { db = await window.claude.use("db"); } catch (error) { db = null; }
  if (!db) {
    mode = "local";
    state = loadLocalState();
    setSyncNote("offline");
    render();
    return;
  }
  mode = "cloud";
  const confirmed = { items: false, clients: false, people: false, activity: false };
  const slowTimer = window.setTimeout(() => setSyncNote("slow"), 10000);
  const markLoaded = (key, snapshot) => {
    if (!snapshot.metadata.fromCache) confirmed[key] = true;
    if (Object.values(confirmed).every(Boolean)) {
      window.clearTimeout(slowTimer);
      setSyncNote("cloud");
      hideSplash();
    }
  };
  const onError = (error) => {
    console.error("Saved data stopped updating.", error);
    window.clearTimeout(slowTimer);
    setSyncNote("slow");
  };
  db.collection("items").onSnapshot((snapshot) => {
    state.items = snapshot.docs.map((doc) => ({ ...doc.data(), id: doc.id })).filter(isValidItem);
    markLoaded("items", snapshot);
    render();
  }, onError);
  db.collection("clients").onSnapshot((snapshot) => {
    state.clients = snapshot.docs.map((doc) => ({ ...doc.data(), id: doc.id })).filter(isValidClient).map(withQuantity);
    markLoaded("clients", snapshot);
    render();
  }, onError);
  db.collection("people").onSnapshot((snapshot) => {
    state.people = snapshot.docs.map((doc) => ({ ...doc.data(), id: doc.id })).filter(isValidPerson).map(normalizePerson);
    markLoaded("people", snapshot);
    render();
  }, onError);
  db.doc("meta/activity").onSnapshot((snapshot) => {
    const entries = snapshot.exists ? snapshot.data().entries : [];
    state.activity = Array.isArray(entries) ? entries.filter(isValidEntry).slice(0, ACTIVITY_LIMIT) : [];
    markLoaded("activity", snapshot);
    renderActivity();
  }, onError);
}

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (character) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;"
  })[character]);
}

const safeType = (type) => CLIENT_TYPES.includes(type) ? type : "Other";

function updateStats() {
  $("#nav-client-count").textContent = numberFormat.format(state.clients.length);
  $("#nav-people-count").textContent = numberFormat.format(walkIns().length);
  $("#nav-sales-count").textContent = numberFormat.format(salesEntries().length);
}

function renderClientTabs() {
  const types = CLIENT_TYPES.filter((type) => state.clients.some((client) => safeType(client.type) === type));
  if (activeClientType !== "all" && !types.includes(activeClientType)) activeClientType = "all";
  const tab = (value, label, count) => `<button class="filter-tab${activeClientType === value ? " active" : ""}" aria-pressed="${activeClientType === value}" type="button" data-client-type="${value}">${label} <span>${numberFormat.format(count)}</span></button>`;
  elements.clientTabs.innerHTML = tab("all", "All clients", state.clients.length) +
    types.map((type) => tab(type, TYPE_PLURALS[type], state.clients.filter((client) => safeType(client.type) === type).length)).join("");
}

function projectCell(client) {
  if (!client.projectAmount && !client.amountCollected) return '<span class="muted-dash">—</span>';
  const share = client.projectAmount ? Math.min(100, client.amountCollected / client.projectAmount * 100) : 100;
  const left = projectRemaining(client);
  return `<div class="project-cell"><strong>${peso.format(client.projectAmount)}</strong>
    <span class="project-bar${left === 0 ? " done" : ""}"><i style="width:${share.toFixed(0)}%"></i></span>
    <small>${left === 0 ? `Fully collected` : `${peso.format(client.amountCollected)} collected · <b>${peso.format(left)} left</b>`}</small></div>`;
}

// ---- Client details window: everything about one client ----
let clientDetailsId = "";
function openClientDetails(client) {
  clientDetailsId = client.id;
  const type = safeType(client.type);
  const people = peopleOf(client.id);
  const assigned = people.reduce((sum, p) => sum + p.quantity, 0);
  const peoplePaid = money2(people.reduce((sum, p) => sum + p.amountPaid, 0));
  const total = client.projectAmount || 0;
  const collected = money2((client.amountCollected || 0) + peoplePaid);
  const left = Math.max(0, money2(total - collected));
  const share = total ? Math.min(100, Math.round(collected / total * 100)) : 0;
  $("#client-details-title").textContent = client.name;
  $("#client-details-subtitle").textContent = `${type} · ${client.status}`;
  const row = (label, value) => value ? `<div class="pay-detail-row"><span>${escapeHtml(label)}</span><strong>${value}</strong></div>` : "";
  $("#client-details-body").innerHTML = `
    <div class="pay-figures">
      <div><span>Project</span><strong>${peso.format(total)}</strong></div>
      <div><span>Collected</span><strong class="good">${peso.format(collected)}</strong></div>
      <div><span>Remaining</span><strong class="${left > 0 ? "owe" : "good"}">${peso.format(left)}</strong></div>
    </div>
    ${total ? `<div class="pay-progress" role="img" aria-label="${share}% collected"><i style="width:${share}%"></i></div>
    <p class="pay-progress-note">${share}% collected (client payments + people payments)</p>` : `<p class="pay-progress-note">No project amount set yet. Add one with Edit client.</p>`}
    <div class="pay-detail-list">
      ${row("To make", client.quantity ? `${numberFormat.format(client.quantity)} pcs` : "Not set")}
      ${row("People", `${numberFormat.format(people.length)} · ${numberFormat.format(assigned)} pcs assigned`)}
      ${row("Contact person", escapeHtml(client.contact))}
      ${row("Phone", client.phone ? `<a href="tel:${escapeHtml(client.phone.replace(/\s/g, ""))}">${escapeHtml(client.phone)}</a>` : "")}
      ${row("Email", client.email ? `<a href="mailto:${escapeHtml(client.email)}">${escapeHtml(client.email)}</a>` : "")}
      ${row("Address", escapeHtml(client.address))}
      ${row("What we make", escapeHtml(client.notes))}
    </div>`;
  $("#client-details-open").setAttribute("href", clientHref(client.id));
  $("#client-details-dialog").showModal();
}

function renderClients() {
  renderClientTabs();
  const query = elements.clientSearch.value.trim().toLocaleLowerCase();
  const status = elements.clientStatusFilter.value;
  const clients = state.clients.filter((client) => {
    const searchable = [client.name, client.type, client.contact, client.phone, client.email, client.address, client.notes].join(" ").toLocaleLowerCase();
    return (activeClientType === "all" || safeType(client.type) === activeClientType) &&
      (status === "all" || client.status === status) && (!query || searchable.includes(query));
  }).sort((a, b) => a.name.localeCompare(b.name));
  lastShown.clients = clients;
  elements.clientsBody.innerHTML = clients.map((client) => {
    const type = safeType(client.type);
    const statusClass = client.status === "Prospect" ? "status-prospect" : client.status === "Inactive" ? "status-inactive" : "status-in-stock";
    return `<tr>
      <td><div class="material-cell"><span class="material-swatch client-swatch" style="background:${TYPE_COLORS[type]}">${escapeHtml(client.name.slice(0, 1).toUpperCase())}</span><span class="material-copy"><a class="client-link" href="${clientHref(client.id)}">${escapeHtml(client.name)}</a><span>${escapeHtml(client.notes || client.address || type)}</span></span></div></td>
      <td><span class="type-pill type-${type}">${escapeHtml(type)}</span></td>
      <td>${projectCell(client)}</td>
      <td><span class="status-pill ${statusClass}">${escapeHtml(client.status)}</span></td>
      <td><div class="row-actions"><button class="pay-details-button" type="button" data-client-details="${escapeHtml(client.id)}" aria-label="Details of ${escapeHtml(client.name)}">Details</button><a class="row-action" href="${clientHref(client.id)}" title="People, orders and payments">People <b>${numberFormat.format(peopleOf(client.id).length)}</b></a><button class="row-action edit-action" type="button" data-edit-client="${escapeHtml(client.id)}" aria-label="Edit ${escapeHtml(client.name)}" title="Edit client"><svg class="btn-icon" viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg></button></div></td>
    </tr>`;
  }).join("");
  elements.clientsEmpty.hidden = clients.length > 0 || mode === "connecting";
  $("#clients-add-row").hidden = state.clients.length === 0;   // the empty state has its own Add button
  $("#clients-count").textContent = mode === "connecting" ? "Loading clients…" : clients.length === state.clients.length
    ? `Showing ${numberFormat.format(clients.length)} ${clients.length === 1 ? "client" : "clients"}`
    : `Showing ${numberFormat.format(clients.length)} of ${numberFormat.format(state.clients.length)} clients`;
  const shownTotal = totalToMake(clients);
  const shownProject = clients.reduce((sum, client) => sum + (client.projectAmount || 0), 0);
  const shownCollected = clients.reduce((sum, client) => sum + (client.amountCollected || 0), 0);
  $("#clients-to-make").textContent = mode === "connecting" ? "" : `Total to make: ${numberFormat.format(shownTotal)} pcs` +
    (shownProject || shownCollected ? ` · Projects ${peso.format(shownProject)} · Collected ${peso.format(shownCollected)}` : "");
}

function formatTime(timestamp) {
  const date = new Date(timestamp);
  if (date.toDateString() === new Date().toDateString()) {
    return date.toLocaleTimeString(LOCALE, { hour: "numeric", minute: "2-digit" });
  }
  return date.toLocaleDateString(LOCALE, { month: "short", day: "numeric" });
}

function renderActivity() {
  if (!elements.activityList) return;
  const entries = state.activity.slice(0, 5);
  const icons = { out: "↓", add: "+", client: "◉" };
  elements.activityList.innerHTML = entries.length ? entries.map((entry) => {
    const klass = entry.type === "out" ? "out" : entry.type === "add" || entry.type === "client" ? "add" : "";
    const action = /^(Removed|Deleted)/.test(entry.text) ? "act-remove" : /^(Updated|Website)/.test(entry.text) ? "act-update" : "act-add";
    return `<div class="activity-entry"><span class="activity-icon ${klass} ${action}" aria-hidden="true">${icons[entry.type] || "↑"}</span><div class="activity-copy">${escapeHtml(entry.text)}</div><time class="activity-time" datetime="${new Date(entry.at).toISOString()}">${formatTime(entry.at)}</time></div>`;
  }).join("") : '<div class="activity-empty">Your client and walk-in updates will show up here.</div>';
}

// ---- Pages: each sidebar tab is its own page at #overview, #clients, #people, #sales, #website ----
const PAGES = {
  overview: { title: "Overview", heading: "Hugger Tailoring ’76", eyebrow: "Welcome back", subtitle: "Orders, payments, pick-ups and bookings, day by day.", search: "Search people..." },
  clients: { title: "Clients", eyebrow: "Who we sew for", subtitle: "Hospitals, schools and the other teams we dress.", search: "Search clients..." },
  people: { title: "Walk-in", eyebrow: "Walk-in customers", subtitle: "Walk-in orders and payments, kept separate from client projects.", search: "Search walk-ins..." },
  sales: { title: "Sales", eyebrow: "Walk-ins & clients", subtitle: "Every sale in one place, kept in separate sections for walk-in customers and client projects.", search: "Search sales..." },
  website: { title: "Website", eyebrow: "Online shop", subtitle: "Orders and quote requests from the website, and the products it shows.", search: "Search orders..." }
};
let currentPage = "overview";

function showPage() {
  const requested = decodeURIComponent(window.location.hash.slice(1));
  if (requested.startsWith("client/")) {
    if (currentClientId !== requested.slice(7)) activeCourse = "all";
    currentClientId = requested.slice(7);
    currentPage = "client";
  } else {
    currentPage = PAGES[requested] ? requested : "overview";
  }
  const page = PAGES[currentPage] || PAGES.clients;
  document.querySelectorAll("[data-view]").forEach((view) => { view.hidden = view.dataset.view !== currentPage; });
  document.querySelectorAll("[data-views]").forEach((element) => { element.hidden = !element.dataset.views.split(" ").includes(currentPage); });
  document.querySelectorAll(".nav-link").forEach((link) => {
    const active = link.getAttribute("href") === `#${currentPage === "client" ? "clients" : currentPage}`;
    link.classList.toggle("active", active);
    if (active) link.setAttribute("aria-current", "page");
    else link.removeAttribute("aria-current");
  });
  $("#page-title").textContent = page.heading || page.title;
  $("#page-eyebrow").textContent = page.eyebrow;
  $("#page-subtitle").textContent = page.subtitle;
  syncGlobalSearch(page);
  document.title = `${page.title} · Hugger Tailoring '76`;
  $("#chart-tip").hidden = true;
  window.scrollTo(0, 0);
  if (currentPage === "client") renderClientPage();
  if (currentPage === "people") renderPeoplePage();
  if (currentPage === "sales") { renderSalesPage(); renderSalesAnalysis(); }
  updatePersonButtons();
  const exportLabel = { overview: "Export all (Excel)", clients: "Export clients", people: "Export walk-ins", sales: "Export sales", client: "Export all" }[currentPage] || "Export Excel";
  document.querySelectorAll("[data-export-excel]").forEach((button) => { button.lastChild.textContent = ` ${exportLabel}`; });
  if (currentPage === "sales") setSalesView(activeSalesView);
}

// ---- Overview dashboard ----
const percent = (part, whole) => whole ? `${Math.round(part / whole * 100)}%` : "0%";
const plural = (count, one, many = `${one}s`) => `${numberFormat.format(count)} ${count === 1 ? one : many}`;
const tableHtml = (header, rows, numeric = []) => `<table><thead><tr>${header.map((title, i) =>
  `<th scope="col"${numeric.includes(i) ? ' class="num"' : ""}>${escapeHtml(title)}</th>`).join("")}</tr></thead><tbody>${rows.map((row) =>
  `<tr>${row.map((cell, i) => `<td${numeric.includes(i) ? ' class="num"' : ""}>${escapeHtml(cell)}</td>`).join("")}</tr>`).join("")}</tbody></table>`;
const tip = (title, ...lines) => escapeHtml(JSON.stringify([title, ...lines]));

function renderClientsChart() {
  const statuses = ["Active", "Prospect", "Inactive"];
  const rows = CLIENT_TYPES.map((type) => {
    const ofType = state.clients.filter((client) => safeType(client.type) === type);
    const counts = Object.fromEntries(statuses.map((status) => [status, ofType.filter((client) => client.status === status).length]));
    return { type, total: ofType.length, counts };
  }).filter((row) => row.total).sort((a, b) => b.total - a.total);
  const max = rows[0]?.total || 1;
  const top = rows[0];
  const tie = rows[1] && rows[1].total === top.total;
  $("#clients-chart-title").textContent = !rows.length ? "No clients yet"
    : tie ? `${plural(state.clients.length, "client")} across ${plural(rows.length, "type")}`
    : `${TYPE_PLURALS[top.type]} are your largest group: ${top.total} of ${state.clients.length} clients`;
  $("#clients-chart").innerHTML = rows.length ? rows.map((row) => `
    <div class="hbar-row">
      <span class="hbar-label">${escapeHtml(TYPE_PLURALS[row.type])}</span>
      <span class="hbar-track" style="background:transparent">${statuses.filter((status) => row.counts[status]).map((status) =>
        `<span class="hbar-seg" data-tip="${tip(TYPE_PLURALS[row.type], `${status}: ${row.counts[status]}`, `${row.total} in total`)}" style="width:${row.counts[status] / max * 100}%;background:var(--c-${status.toLowerCase()})"></span>`).join("")}</span>
      <span class="hbar-value">${row.total}<small> · ${row.counts.Active} active</small></span>
    </div>`).join("") : '<div class="chart-empty">Add hospitals, schools and other clients to see the mix.</div>';
  $("#clients-chart-table").innerHTML = tableHtml(["Type", "Active", "Prospect", "Inactive", "Total"],
    rows.map((row) => [TYPE_PLURALS[row.type], row.counts.Active, row.counts.Prospect, row.counts.Inactive, row.total]), [1, 2, 3, 4]);
}

function niceMax(value) {
  if (value <= 4) return 4;
  const step = 10 ** Math.floor(Math.log10(value));
  return [1, 2, 2.5, 5, 10].map((m) => m * step).find((candidate) => candidate >= value);
}

function columnPath(x, base, width, height) {
  if (height <= 0) return "";
  const r = Math.min(3, width / 2, height);
  const top = base - height;
  return `M${x},${base}V${top + r}Q${x},${top} ${x + r},${top}H${x + width - r}Q${x + width},${top} ${x + width},${top + r}V${base}Z`;
}

// ---- Overview widgets (hero, mini bars, latest people, calendar, clients) ----

const manilaToday = () => {
  const parts = Object.fromEntries(new Intl.DateTimeFormat("en-US", { timeZone: "Asia/Manila", year: "numeric", month: "numeric", day: "numeric" })
    .formatToParts(new Date()).map((part) => [part.type, Number(part.value)]));
  return { year: parts.year, month: parts.month - 1, day: parts.day };
};

// ---- Overview calendar: orders, payments, pick-ups and bookings by day ----
const EVENT_TYPES = [
  { id: "walkin", label: "Walk-in orders" },
  { id: "client", label: "Client orders" },
  { id: "payment", label: "Payments" },
  { id: "ready", label: "Ready for pick-up" },
  { id: "booking", label: "Bookings" }
];
const calendarFilters = new Set(EVENT_TYPES.map((type) => type.id));
let calendarOffset = 0;
let calendarDay = "";   // "YYYY-MM-DD" of the selected day
const dayKey = (date) => `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
const todayKey = () => { const t = manilaToday(); return dayKey(new Date(t.year, t.month, t.day)); };
const clockTime = (at) => new Date(at).toLocaleTimeString(LOCALE, { hour: "numeric", minute: "2-digit" });

const firstName = (name) => String(name || "").trim().split(/\s+/)[0] || "";
function bookingName(booking) {
  const person = booking.personId && state.people.find((entry) => entry.id === booking.personId);
  return person ? person.name : booking.title || "No customer";
}

// Every dated thing in the workroom, as one list of calendar events.
function calendarEvents() {
  const events = [];
  const clientName = (id) => state.clients.find((client) => client.id === id)?.name || "Client";
  for (const person of state.people) {
    if (!person.createdAt) continue;
    events.push({
      type: isWalkIn(person) ? "walkin" : "client", at: person.createdAt, personId: person.id,
      title: person.name, short: `${firstName(person.name)} · ${plural(person.quantity, "pc", "pcs")}`,
      detail: [isWalkIn(person) ? "Walk-in order" : clientName(person.clientId), `${numberFormat.format(person.quantity)} pcs`,
        person.amountDue ? `${peso.format(person.amountDue)} due` : ""].filter(Boolean).join(" · ")
    });
  }
  for (const entry of state.activity) {
    if (entry.type === "payment") {
      const paid = entry.text.match(/^Payment (.+?) from (.+?)(?: \(|$)/);
      events.push({ type: "payment", at: entry.at, title: entry.text, detail: "", short: paid ? `${paid[1].replace(/\.00$/, "")} ${firstName(paid[2])}` : "Payment" });
    }
    else if (/^Told .+ ready for pick-up/.test(entry.text)) events.push({ type: "ready", at: entry.at, title: entry.text.replace(/^Told /, "").replace(/ their order is ready for pick-up/, ""), short: `Ready · ${firstName(entry.text.replace(/^Told /, ""))}`, detail: entry.text.match(/\(([^)]+)\)$/)?.[1] ? `Told by ${entry.text.match(/\(([^)]+)\)$/)[1]}` : "Told it's ready" });
  }
  for (const booking of state.bookings) {
    events.push({ type: "booking", at: booking.at, bookingId: booking.id, personId: booking.personId, title: `${booking.type}: ${bookingName(booking)}`, detail: booking.notes,
      short: `${clockTime(booking.at).replace(/:00(?= )/, "").replace(" ", "").toLowerCase()} ${firstName(bookingName(booking))} · ${booking.type}` });
  }
  return events.sort((a, b) => a.at - b.at);
}

function eventItem(event, withDate = false) {
  const label = EVENT_TYPES.find((type) => type.id === event.type)?.label || "";
  const when = withDate
    ? new Date(event.at).toLocaleString(LOCALE, { weekday: "short", month: "short", day: "numeric", hour: "numeric", minute: "2-digit" })
    : clockTime(event.at);
  const action = event.bookingId
    ? `<button class="row-action" type="button" data-edit-booking="${escapeHtml(event.bookingId)}">Edit</button>`
    : event.personId ? `<button class="row-action" type="button" data-pay-details="${escapeHtml(event.personId)}">Details</button>` : "";
  return `<li class="booking-item ev-${event.type}">
      <span class="ev-mark" aria-hidden="true"></span>
      <div class="booking-copy"><span class="booking-meta"><time datetime="${new Date(event.at).toISOString()}">${escapeHtml(when)}</time> · ${escapeHtml(label)}</span>
        <strong>${escapeHtml(event.title)}</strong>${event.detail ? `<small>${escapeHtml(event.detail)}</small>` : ""}</div>
      ${action}
    </li>`;
}

function renderBookingCalendar() {
  const box = $("#booking-calendar");
  if (!box) return;
  if (!calendarDay) calendarDay = todayKey();
  const today = manilaToday();
  const view = new Date(today.year, today.month + calendarOffset, 1);
  const year = view.getFullYear(), month = view.getMonth();
  const events = calendarEvents().filter((event) => calendarFilters.has(event.type));
  const byDay = new Map();
  for (const event of events) {
    const key = dayKey(new Date(event.at));
    if (!byDay.has(key)) byDay.set(key, []);
    byDay.get(key).push(event);
  }
  const first = new Date(year, month, 1 - view.getDay());
  const cells = [];
  for (let i = 0; i < 42; i++) {
    const date = new Date(first.getFullYear(), first.getMonth(), first.getDate() + i);
    const key = dayKey(date);
    const list = byDay.get(key) || [];
    const kinds = EVENT_TYPES.filter((type) => list.some((event) => event.type === type.id));
    const outside = date.getMonth() !== month;
    const label = `${date.toLocaleDateString(LOCALE, { weekday: "long", month: "long", day: "numeric" })}${list.length ? `, ${plural(list.length, "entry", "entries")}` : ""}. Opens in a new tab`;
    cells.push(`<button type="button" class="bc-day${outside ? " outside" : ""}${key === todayKey() ? " today" : ""}${key === calendarDay ? " selected" : ""}" data-day="${key}" aria-label="${escapeHtml(label)}"${key === calendarDay ? ' aria-pressed="true"' : ' aria-pressed="false"'}>
        <span class="bc-num">${date.getDate()}</span>
        ${list.length ? `<span class="bc-entries">${list.slice(0, 3).map((event) => `<span class="bc-entry ev-${event.type}" title="${escapeHtml(event.title)}"><i class="ev-dot"></i><span>${escapeHtml(event.short || event.title)}</span></span>`).join("")}${list.length > 3 ? `<span class="bc-more">+${list.length - 3} more</span>` : ""}</span>
        <span class="bc-marks">${kinds.map((type) => `<i class="ev-dot ev-${type.id}"></i>`).join("")}</span>` : ""}
      </button>`);
  }
  const chips = EVENT_TYPES.map((type) => {
    const on = calendarFilters.has(type.id);
    return `<button type="button" class="bc-filter ev-${type.id}${on ? " on" : ""}" data-filter="${type.id}" aria-pressed="${on}"><i class="ev-dot ev-${type.id}"></i>${type.label}</button>`;
  }).join("");
  box.innerHTML = `<header class="bc-head">
      <h2>${escapeHtml(view.toLocaleDateString(LOCALE, { month: "long", year: "numeric" }))}</h2>
      <div class="bc-nav">
        <button class="cal-nav" type="button" data-cal="-1" aria-label="Previous month">‹</button>
        <button class="cal-today" type="button" data-cal="0">Today</button>
        <button class="cal-nav" type="button" data-cal="1" aria-label="Next month">›</button>
      </div>
    </header>
    <div class="bc-filters" role="group" aria-label="Show on the calendar">${chips}</div>
    <div class="bc-grid">${["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"].map((d) => `<span class="bc-dow">${d}</span>`).join("")}${cells.join("")}</div>`;

  // Selected day
  const [y, m, d] = calendarDay.split("-").map(Number);
  const selected = new Date(y, m - 1, d);
  const dayEvents = byDay.get(calendarDay) || [];
  $("#booking-day-title").textContent = calendarDay === todayKey() ? "Today" : selected.toLocaleDateString(LOCALE, { weekday: "long" });
  $("#booking-day-sub").textContent = `${selected.toLocaleDateString(LOCALE, { month: "long", day: "numeric", year: "numeric" })} · ${dayEvents.length ? plural(dayEvents.length, "entry", "entries") : "Nothing yet"}`;
  $("#booking-day-list").innerHTML = dayEvents.length
    ? `<ul>${dayEvents.map((event) => eventItem(event)).join("")}</ul>`
    : `<p class="booking-empty">No orders, payments or bookings on this day.</p>`;
  const upcoming = state.bookings.filter((booking) => booking.at >= Date.now() - 60 * 60 * 1000).sort((a, b) => a.at - b.at).slice(0, 6)
    .map((booking) => ({ type: "booking", at: booking.at, bookingId: booking.id, personId: booking.personId, title: `${booking.type}: ${bookingName(booking)}`, detail: booking.notes }));
  $("#booking-upcoming").innerHTML = upcoming.length
    ? `<ul>${upcoming.map((event) => eventItem(event, true)).join("")}</ul>`
    : `<p class="booking-empty">No upcoming bookings. Use <b>Add booking</b> for fittings, measurements and pick-ups.</p>`;
}

// ---- Add / edit a booking ----
const personOptionLabel = (person) => `${person.name} — ${person.clientId ? state.clients.find((client) => client.id === person.clientId)?.name || "Client" : "Walk-in"}`;
function openBookingDialog(booking) {
  const form = $("#booking-form");
  form.reset();
  $("#booking-error").hidden = true;
  $("#booking-id").value = booking?.id || "";
  $("#booking-dialog-title").textContent = booking ? "Edit booking" : "Add booking";
  $("#booking-delete").hidden = !booking;
  $("#booking-delete").textContent = "Delete";
  $("#booking-people").innerHTML = [...state.people].sort((a, b) => a.name.localeCompare(b.name))
    .map((person) => `<option value="${escapeHtml(personOptionLabel(person))}"></option>`).join("");
  const at = booking ? new Date(booking.at) : null;
  const [y, m, d] = (calendarDay || todayKey()).split("-");
  $("#booking-type").value = booking?.type || "Fitting";
  $("#booking-date").value = at ? dayKey(at) : `${y}-${m}-${d}`;
  $("#booking-time").value = at ? `${String(at.getHours()).padStart(2, "0")}:${String(at.getMinutes()).padStart(2, "0")}` : "09:00";
  const person = booking?.personId && state.people.find((entry) => entry.id === booking.personId);
  $("#booking-person").value = person ? personOptionLabel(person) : booking?.title || "";
  $("#booking-notes").value = booking?.notes || "";
  $("#booking-dialog").showModal();
  $("#booking-type").focus();
}

async function handleBookingSubmit(event) {
  event.preventDefault();
  const error = $("#booking-error");
  const fail = (message) => { error.textContent = message; error.hidden = false; };
  const date = $("#booking-date").value;
  if (!date) return fail("Choose the booking date.");
  const [hours, minutes] = ($("#booking-time").value || "09:00").split(":").map(Number);
  const [y, m, d] = date.split("-").map(Number);
  const at = new Date(y, m - 1, d, hours || 0, minutes || 0).getTime();
  if (!Number.isFinite(at)) return fail("Enter a valid date and time.");
  const who = $("#booking-person").value.trim();
  const person = state.people.find((entry) => personOptionLabel(entry) === who);
  const existing = state.bookings.find((entry) => entry.id === $("#booking-id").value);
  const booking = normalizeBooking({
    id: existing?.id || newId("booking"), at, type: $("#booking-type").value,
    personId: person?.id || "", title: person ? person.name : who, notes: $("#booking-notes").value.trim(),
    createdAt: existing?.createdAt || Date.now()
  });
  state.bookings = replaceById(state.bookings, booking);
  const when = new Date(at).toLocaleString(LOCALE, { month: "short", day: "numeric", hour: "numeric", minute: "2-digit" });
  addActivity(`${existing ? "Updated booking" : "Booked"} ${booking.type.toLowerCase()} for ${bookingName(booking)} on ${when}`, "booking");
  calendarDay = dayKey(new Date(at));
  calendarOffset = (() => { const t = manilaToday(); return (y - t.year) * 12 + (m - 1 - t.month); })();
  $("#booking-dialog").close();
  render();
  const saved = await persist([{ op: "upsert", table: "bookings", record: booking }]);
  if (saved) showToast(existing ? "Booking updated." : `Booking added for ${when}.`);
}

async function handleBookingDelete() {
  const button = $("#booking-delete");
  if (button.textContent !== "Click again to delete") {
    button.textContent = "Click again to delete";
    return;
  }
  const booking = state.bookings.find((entry) => entry.id === $("#booking-id").value);
  if (!booking) return;
  state.bookings = state.bookings.filter((entry) => entry.id !== booking.id);
  addActivity(`Removed booking: ${booking.type.toLowerCase()} for ${bookingName(booking)}`, "remove");
  $("#booking-dialog").close();
  render();
  const saved = await persist([{ op: "remove", table: "bookings", id: booking.id }]);
  if (saved) showToast("Booking deleted.");
}

function renderDashboard() {
  renderBookingCalendar();
  renderClientsChart();
}

// One tooltip for every chart mark that carries data-tip.
function setupChartTooltips() {
  const tipBox = $("#chart-tip");
  const dashboard = $(".dashboard");
  if (!tipBox || !dashboard) return;
  const show = (target, x, y) => {
    let lines;
    try { lines = JSON.parse(target.dataset.tip); } catch { return; }
    tipBox.innerHTML = `<strong>${escapeHtml(lines[0])}</strong>${lines.slice(1).map((line) => `<div>${escapeHtml(line)}</div>`).join("")}`;
    tipBox.hidden = false;
    const width = tipBox.offsetWidth;
    const height = tipBox.offsetHeight;
    tipBox.style.left = `${Math.min(window.innerWidth - width - 8, Math.max(8, x + 14))}px`;
    tipBox.style.top = `${y - height - 12 < 8 ? y + 16 : y - height - 12}px`;
  };
  dashboard.addEventListener("pointermove", (event) => {
    const target = event.target.closest("[data-tip]");
    if (target) show(target, event.clientX, event.clientY);
    else tipBox.hidden = true;
  });
  dashboard.addEventListener("pointerleave", () => { tipBox.hidden = true; });
  window.addEventListener("scroll", () => { tipBox.hidden = true; }, { passive: true });
}

// ---- Client page: #client/<id> lists the people for one client ----
let currentClientId = "";
let activeCourse = "all";
const currentClient = () => state.clients.find((client) => client.id === currentClientId);
const peopleOf = (clientId) => state.people.filter((person) => person.clientId === clientId);
const clientHref = (id) => `#client/${encodeURIComponent(id)}`;

function measurementSummary(person) {
  const parts = MEASUREMENTS.filter(({ key }) => person.measurements[key]).map(({ key, short }) => `${short} ${numberFormat.format(person.measurements[key])}`);
  return parts.length ? `${parts.join(" · ")} ${person.unit}` : "";
}

function updateClientHeading() {
  if (currentPage !== "client") return;
  const client = currentClient();
  const title = client ? client.name : mode === "connecting" ? "Loading client…" : "Client not found";
  $("#page-title").textContent = title;
  $("#page-eyebrow").textContent = client ? `${safeType(client.type)} · ${client.status}` : "Client";
  $("#page-subtitle").textContent = client
    ? [client.notes, client.contact, client.phone].filter(Boolean).join(" · ") || "People, orders and payments for this client."
    : mode === "connecting" ? "" : "It may have been deleted. Go back to all clients.";
  document.title = `${title} · Hugger Tailoring '76`;
  $("#edit-current-client").hidden = !client;
  $("#invoice-current-client").hidden = !client;
  $("#namelist-current-client").hidden = !client;
  updatePersonButtons();
}
function updatePersonButtons() {
  const canAdd = currentPage === "client" ? Boolean(currentClient()) : true;
  document.querySelectorAll("[data-open-person]").forEach((button) => {
    button.disabled = !canAdd;
    button.title = canAdd ? "" : "Add a client first";
  });
}

// Summary cards shared by a client's page and the People tab.
function projectCardHtml(client) {
  const total = client.projectAmount || 0, collected = client.amountCollected || 0, left = projectRemaining(client);
  if (!total && !collected) {
    return `<article class="stat-card project-card project-empty"><div><span class="stat-label">Project amount</span>
      <p>Add the total worth of this project and how much you've collected with <b>Edit client</b>.</p></div></article>`;
  }
  const share = total ? Math.min(100, collected / total * 100) : 100;
  return `<article class="stat-card project-card">
      <div class="project-figure"><span class="stat-label">Project amount</span><strong>${peso.format(total)}</strong></div>
      <div class="project-figure"><span class="stat-label">Collected</span><strong class="good">${peso.format(collected)}</strong></div>
      <div class="project-figure"><span class="stat-label">Remaining</span><strong class="${left ? "owe" : "good"}">${peso.format(left)}</strong></div>
      <div class="project-progress"><span class="project-bar${left === 0 ? " done" : ""}"><i style="width:${share.toFixed(0)}%"></i></span><small>${Math.round(share)}% collected</small></div>
    </article>`;
}

function peopleStatsHtml(people, target, noTargetHint) {
  const noTarget = target === null;
  const pieces = people.reduce((sum, person) => sum + person.quantity, 0);
  const due = people.reduce((sum, person) => sum + person.amountDue, 0);
  const paid = people.reduce((sum, person) => sum + person.amountPaid, 0);
  const balance = people.reduce((sum, person) => sum + balanceOf(person), 0);
  const gcash = people.filter((person) => person.payment === "GCash").length;
  const owing = people.filter((person) => balanceOf(person) > 0).length;
  const progress = target ? Math.min(100, pieces / target * 100) : 0;
  const over = target && pieces > target;
  return `
    ${noTarget ? `<article class="stat-card">
      <div class="stat-top"><span class="stat-label">Pieces ordered</span></div>
      <div class="stat-value">${numberFormat.format(pieces)}</div>
      <div class="stat-foot">${escapeHtml(noTargetHint)}</div>
    </article>` : `<article class="stat-card">
      <div class="stat-top"><span class="stat-label">Pieces assigned</span></div>
      <div class="stat-value">${numberFormat.format(pieces)}<small class="stat-of"> / ${target ? numberFormat.format(target) : "—"}</small></div>
      <div class="progress${over ? " over" : ""}"><span style="width:${over ? 100 : progress}%"></span></div>
      <div class="stat-foot">${!target ? escapeHtml(noTargetHint) : over ? `${numberFormat.format(pieces - target)} pcs more than the total to make` : `${numberFormat.format(target - pieces)} pcs still to assign`}</div>
    </article>`}
    <article class="stat-card">
      <div class="stat-top"><span class="stat-label">People</span></div>
      <div class="stat-value">${numberFormat.format(people.length)}</div>
      <div class="stat-foot">${numberFormat.format(people.filter((person) => person.status === "Received").length)} received · ${numberFormat.format(people.filter((person) => person.status === "Ready").length)} ready · ${plural(new Set(people.map((person) => person.course).filter(Boolean)).size, "field / course", "fields / courses")}</div>
    </article>
    <article class="stat-card">
      <div class="stat-top"><span class="stat-label">People payments</span></div>
      <div class="stat-value">${peso.format(paid)}</div>
      <div class="stat-foot">of ${peso.format(due)} due · ${numberFormat.format(gcash)} GCash · ${numberFormat.format(people.length - gcash)} Cash</div>
    </article>
    <article class="stat-card${balance > 0 ? " stat-card-alert" : ""}">
      <div class="stat-top"><span class="stat-label">People balance</span></div>
      <div class="stat-value">${peso.format(balance)}</div>
      <div class="stat-foot">${owing ? `${plural(owing, "person", "people")} still owe` : "Nobody owes anything"}</div>
    </article>`;
}

// One table row for a person; the People tab adds a Client column.
function personRow(person, withClient, withDetails = true) {
  const owed = balanceOf(person);
  const payState = person.amountDue === 0 ? (person.amountPaid ? `Paid ${peso.format(person.amountPaid)}` : "No amount set")
    : owed === 0 ? `Paid ${peso.format(person.amountPaid)}` : `Balance ${peso.format(owed)}`;
  const client = withClient ? state.clients.find((entry) => entry.id === person.clientId) : null;
  const course = `<td>${person.course ? `<span class="category-pill">${escapeHtml(person.course)}</span>` : '<span class="muted-dash">—</span>'}</td>`;
  const qty = `<td class="to-make-cell"><strong>${numberFormat.format(person.quantity)}</strong> <small>pcs</small></td>`;
  const clientCell = `<td>${client ? `<a class="client-link client-link-small" href="${clientHref(client.id)}">${escapeHtml(client.name)}</a>` : '<span class="muted-dash">Unknown client</span>'}</td>`;
  return `<tr>
    <td><div class="material-cell"><span class="material-swatch client-swatch">${escapeHtml(person.name.slice(0, 1).toUpperCase())}</span><span class="material-copy"><strong>${escapeHtml(person.name)}</strong><span>${escapeHtml([isWalkIn(person) && person.phone ? `☎ ${person.phone}` : "", person.notes].filter(Boolean).join(" · ") || "—")}</span></span></div></td>
    ${withClient ? clientCell + qty + course : course + qty}
    <td>${withDetails
      // Walk-in: just Cash / GCash and a Details button (amounts are in the Details window)
      ? `<div class="pay-cell pay-cell-compact"><span class="pay-pill pay-${person.payment.toLowerCase()}">${escapeHtml(person.payment)}</span><button class="pay-details-button" type="button" data-pay-details="${escapeHtml(person.id)}" aria-label="Payment details for ${escapeHtml(person.name)}">Details</button></div>`
      : `<div class="pay-cell"><span class="pay-pill pay-${person.payment.toLowerCase()}">${escapeHtml(person.payment)}</span><span class="${owed > 0 ? "owed" : "settled"}">${escapeHtml(payState)}</span>${person.receiptNo ? `<span class="receipt-no">Receipt #${escapeHtml(person.receiptNo)}</span>` : ""}</div>`}</td>
    <td>${statusPill(person)}</td>
    <td><div class="row-actions"><button class="row-action edit-action" type="button" data-edit-person="${escapeHtml(person.id)}" aria-label="Edit ${escapeHtml(person.name)}" title="Edit person"><svg class="btn-icon" viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg></button></div></td>
  </tr>`;
}

// ---- Payment details (Walk-in): what's due, paid and left, with the payment record ----
let payDetailsPersonId = "";
function openPaymentDetails(person) {
  payDetailsPersonId = person.id;
  const due = person.amountDue, paid = person.amountPaid, left = balanceOf(person);
  const state_ = due === 0 && paid === 0 ? ["none", "No amount set"]
    : left === 0 ? ["paid", "Fully paid"]
    : paid > 0 ? ["partial", "Partly paid"] : ["unpaid", "Not paid yet"];
  const share = due > 0 ? Math.min(100, Math.round(paid / due * 100)) : paid > 0 ? 100 : 0;
  const client = person.clientId ? state.clients.find((c) => c.id === person.clientId) : null;
  $("#pay-details-title").textContent = person.name;
  $("#pay-details-subtitle").textContent = [client ? client.name : "Walk-in customer", person.course, `${numberFormat.format(person.quantity)} pcs`].filter(Boolean).join(" · ");
  const row = (label, value) => value ? `<div class="pay-detail-row"><span>${escapeHtml(label)}</span><strong>${value}</strong></div>` : "";
  $("#pay-details-body").innerHTML = `
    <div class="pay-status pay-status-${state_[0]}">${escapeHtml(state_[1])}</div>
    <div class="pay-figures">
      <div><span>Amount due</span><strong>${peso.format(due)}</strong></div>
      <div><span>Paid</span><strong class="good">${peso.format(paid)}</strong></div>
      <div><span>Balance</span><strong class="${left > 0 ? "owe" : "good"}">${peso.format(left)}</strong></div>
    </div>
    <div class="pay-progress" role="img" aria-label="${share}% paid"><i style="width:${share}%"></i></div>
    <p class="pay-progress-note">${due > 0 ? `${share}% paid${left > 0 ? ` · ${peso.format(left)} still to collect` : ""}` : "No amount due has been set for this order."}</p>
    <div class="pay-detail-list">
      ${row("Phone", escapeHtml(person.phone))}
      ${row("Email", escapeHtml(person.email))}
      ${person.notifiedAt ? row("Told it's ready", escapeHtml(`${person.notifiedVia || "Sent"} · ${new Date(person.notifiedAt).toLocaleString(LOCALE, { month: "short", day: "numeric", hour: "numeric", minute: "2-digit" })}`)) : ""}
      ${row("Payment method", escapeHtml(person.payment))}
      ${person.payment === "GCash" ? row("GCash reference", escapeHtml(person.gcashRef || "Not recorded")) : ""}
      ${row("Receipt no.", escapeHtml(person.receiptNo || "Not recorded"))}
      ${row("Garment status", statusPill(person))}
      ${row("Order date", escapeHtml(new Date(person.createdAt).toLocaleDateString(LOCALE, { month: "long", day: "numeric", year: "numeric" })))}
      ${row("Notes", escapeHtml(person.notes))}
    </div>`;
  $("#pay-details-notify").hidden = person.status !== "Ready";
  $("#pay-details-dialog").showModal();
}
$("#pay-details-notify").addEventListener("click", () => {
  const person = state.people.find((entry) => entry.id === payDetailsPersonId);
  $("#pay-details-dialog").close();
  if (person) openNotifyDialog(person);
});

// ---- "Ready for pick-up" message: opens the device's SMS or email app with the message filled in ----
let notifyPersonId = null;
const smsNumber = (phone) => String(phone || "").replace(/[^\d+]/g, "");
const isEmail = (value) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(value || "").trim());
// Kept short and plain (no ₱ sign or curly quotes) so it fits one SMS.
function readyMessage(person) {
  const first = person.name.split(/\s+/)[0] || person.name;
  const left = balanceOf(person);
  const pcs = `${numberFormat.format(person.quantity)} pc${person.quantity === 1 ? "" : "s"}`;
  return `Hi ${first}! Your Hugger Tailoring '76 order (${pcs}) is ready for pick-up at Roxas Ave, Kalibo.`
    + (left > 0 ? ` Balance: PHP ${left.toFixed(2)}.` : "")
    + ` Thank you! 0966 077 0732`;
}

// ---- Automatic sending (Supabase function "notify-ready": SMS by Semaphore, email by Brevo) ----
// Throws only for network problems (so the outbox keeps it for later); other results come back as a toast.
async function sendReadyMessage(op, { fallbackWindow = false } = {}) {
  const person = state.people.find((entry) => entry.id === op.personId);
  const name = person?.name || "the customer";
  if (!sb) throw new TypeError("Failed to fetch");
  const { data, error } = await sb.functions.invoke("notify-ready", { body: { personId: op.personId, message: op.message } });
  if (!error) {
    const sent = data?.sent?.length ? data.sent.join(" + ") : "message";
    showToast(`Sent to ${name} by ${sent}: ready for pick-up.`);
    if (data?.problems?.length) console.warn("Some ready-for-pick-up messages failed:", data.problems);
    return true;
  }
  if (error.name === "FunctionsFetchError") throw new TypeError("Failed to fetch");
  const status = error.context?.status;
  if (status === 401) throw { status: "401", message: "JWT expired" };
  let detail = null;
  try { detail = await error.context.json(); } catch {}
  const notSetUp = status === 404 || detail?.error === "not_configured";
  const why = detail?.error === "no_contact" ? "no mobile number or email saved"
    : notSetUp ? "automatic sending isn't set up yet"
    : detail?.problems?.join("; ") || detail?.error || error.message;
  console.warn("Ready-for-pick-up message not sent.", status, detail);
  if (fallbackWindow && person) {
    showToast(`Couldn't send automatically (${why}). Send it from your phone instead.`);
    openNotifyDialog(person);
  } else {
    showToast(`Couldn't send to ${name} automatically: ${why}. Use Details → Notify customer.`);
  }
  return false;
}

// Right after a person is marked ready: send now, or keep it in the outbox until online.
async function autoNotifyReady(person) {
  if (mode !== "supabase") return openNotifyDialog(person);
  const op = { op: "notify", personId: person.id, message: readyMessage(person) };
  if (outbox.length || !hasSession || !isOnline()) {
    addToOutbox([op]);
    showToast(`${person.name}'s ready-for-pick-up message will send when the internet is back.`);
    if (hasSession && isOnline()) syncOutbox();
    return;
  }
  try {
    await sendReadyMessage(op, { fallbackWindow: true });
  } catch (error) {
    if (isNetworkError(error)) addToOutbox([op]);
    else if (isAuthError(error)) { hasSession = false; addToOutbox([op]); updateConnectionUi(); }
    else showToast(`Couldn't send the message: ${error?.message || error}`);
  }
}
function openNotifyDialog(person) {
  notifyPersonId = person.id;
  const phone = smsNumber(person.phone);
  const email = isEmail(person.email) ? person.email.trim() : "";
  $("#notify-title").textContent = `Tell ${person.name} it's ready`;
  $("#notify-subtitle").textContent = [phone && `SMS: ${person.phone}`, email && `Email: ${email}`].filter(Boolean).join(" · ") || "No phone number or email saved yet.";
  $("#notify-message").value = readyMessage(person);
  $("#notify-sms").hidden = !phone;
  $("#notify-email").hidden = !email;
  $("#notify-send").hidden = !(phone || email);
  $("#notify-edit").hidden = Boolean(phone || email);
  $("#notify-missing").hidden = Boolean(phone || email);
  $("#notify-dialog").showModal();
}
function notifyLinks() {
  const person = state.people.find((entry) => entry.id === notifyPersonId);
  const body = $("#notify-message").value.trim();
  return {
    person,
    sms: person ? `sms:${smsNumber(person.phone)}?body=${encodeURIComponent(body)}` : "",
    email: person ? `mailto:${encodeURIComponent(person.email.trim())}?subject=${encodeURIComponent("Your order is ready for pick-up · Hugger Tailoring '76")}&body=${encodeURIComponent(body)}` : ""
  };
}
async function logNotified(person, channel) {
  addActivity(`Told ${person.name} their order is ready for pick-up (${channel})`, "client");
  render();
  await persist([]);
}
$("#notify-sms").addEventListener("click", () => {
  const { person, sms } = notifyLinks();
  if (!person) return;
  window.location.href = sms;
  logNotified(person, "SMS");
});
$("#notify-email").addEventListener("click", () => {
  const { person, email } = notifyLinks();
  if (!person) return;
  window.location.href = email;
  logNotified(person, "email");
});
$("#notify-send").addEventListener("click", async () => {
  const person = state.people.find((entry) => entry.id === notifyPersonId);
  const message = $("#notify-message").value.trim();
  if (!person || !message) return;
  const op = { op: "notify", personId: person.id, message };
  if (mode !== "supabase") return showToast("Automatic sending needs the online database.");
  const button = $("#notify-send");
  button.disabled = true;
  button.textContent = "Sending…";
  try {
    if (outbox.length || !hasSession || !isOnline()) {
      addToOutbox([op]);
      showToast("Offline: the message will send when the internet is back.");
      $("#notify-dialog").close();
    } else if (await sendReadyMessage(op)) {
      $("#notify-dialog").close();
    }
  } catch (error) {
    if (isNetworkError(error)) { addToOutbox([op]); $("#notify-dialog").close(); }
    else showToast(`Couldn't send the message: ${error?.message || error}`);
  } finally {
    button.disabled = false;
    button.textContent = "Send now";
  }
});
$("#notify-copy").addEventListener("click", async () => {
  try {
    await navigator.clipboard.writeText($("#notify-message").value.trim());
    showToast("Message copied. Paste it in SMS, Messenger or email.");
  } catch {
    $("#notify-message").select();
    showToast("Select the message and copy it.");
  }
});
$("#notify-edit").addEventListener("click", () => {
  const person = state.people.find((entry) => entry.id === notifyPersonId);
  $("#notify-dialog").close();
  if (person) openPersonDialog(person);
});
$("#pay-details-edit").addEventListener("click", () => {
  const person = state.people.find((entry) => entry.id === payDetailsPersonId);
  $("#pay-details-dialog").close();
  if (person) openPersonDialog(person);
});

// ---- People tab (#people): everyone across all clients ----
let activePeopleTab = "all";
const PEOPLE_TABS = [
  { id: "all", label: "Everyone", test: () => true },
  { id: "balance", label: "With balance", test: (person) => balanceOf(person) > 0 },
  { id: "paid", label: "Fully paid", test: (person) => person.amountDue > 0 && balanceOf(person) === 0 }
];

function fillSelect(select, firstLabel, options) {
  const previous = select.value;
  select.innerHTML = `<option value="all">${escapeHtml(firstLabel)}</option>` +
    options.map(([value, label]) => `<option value="${escapeHtml(value)}">${escapeHtml(label)}</option>`).join("");
  select.value = options.some(([value]) => value === previous) ? previous : "all";
}

function renderPeoplePage() {
  if (currentPage !== "people") return;
  const all = walkIns();
  $("#all-people-stats").innerHTML = peopleStatsHtml(all, null, "Walk-in orders");
  fillSelect($("#all-people-course"), "All courses", [...new Set(all.map((person) => person.course).filter(Boolean))].sort((x, y) => x.localeCompare(y)).map((course) => [course, course]));
  const courseFilter = $("#all-people-course").value;
  const paymentFilter = $("#all-people-payment").value;
  const statusFilter = $("#all-people-status").value;
  const query = $("#all-people-search").value.trim().toLocaleLowerCase();
  const base = all.filter((person) => (courseFilter === "all" || person.course === courseFilter) &&
    (paymentFilter === "all" || person.payment === paymentFilter) &&
    (statusFilter === "all" || person.status === statusFilter) &&
    (!query || [person.name, person.phone, person.course, person.notes, person.gcashRef, person.receiptNo].join(" ").toLocaleLowerCase().includes(query)));
  const tab = PEOPLE_TABS.find((item) => item.id === activePeopleTab) || PEOPLE_TABS[0];
  $("#all-people-tabs").innerHTML = PEOPLE_TABS.map((item) =>
    `<button class="filter-tab${item === tab ? " active" : ""}" aria-pressed="${item === tab}" type="button" data-people-tab="${item.id}">${item.label} <span>${numberFormat.format(base.filter(item.test).length)}</span></button>`).join("");
  const shown = base.filter(tab.test).sort((x, y) => y.createdAt - x.createdAt);
  lastShown.people = shown;
  $("#all-people-body").innerHTML = shown.map((person) => personRow(person, false, true)).join("");
  $("#all-people-empty").hidden = shown.length > 0 || mode === "connecting";
  $("#walkins-add-row").hidden = all.length === 0;
  $("#all-people-empty-title").textContent = all.length ? "Nobody matches these filters" : "No walk-in customers yet";
  $("#all-people-empty-text").textContent = all.length ? "Try another tab, course or status."
    : "Add customers who walk in on their own. Orders for schools, hospitals and other clients go on each client's page.";
  $("#all-people-count").textContent = shown.length === all.length ? plural(all.length, "walk-in customer") : `${plural(shown.length, "walk-in customer")} of ${numberFormat.format(all.length)}`;
  const pieces = shown.reduce((sum, person) => sum + person.quantity, 0);
  const balance = shown.reduce((sum, person) => sum + balanceOf(person), 0);
  $("#all-people-totals").innerHTML = shown.length ? `<strong>${numberFormat.format(pieces)} pcs</strong> · balance <strong>${escapeHtml(peso.format(balance))}</strong>` : "";
}

// ---- Sales tab (#sales): walk-in customers and client projects together, in separate sections ----
// Walk-in sale = one walk-in order (amount due / paid).
// Client sale = the client's project amount / amount collected; if none is set yet,
// the totals of that client's people payments are used instead.
const SALE_KINDS = [
  { id: "walkin", label: "Walk-in customers", short: "Walk-in" },
  { id: "client", label: "Client projects", short: "Client" }
];
let activeSalesTab = "all";

function salesEntries() {
  const walkInSales = walkIns().map((person) => ({
    kind: "walkin", id: person.id, name: person.name,
    category: "Walk-in",
    description: [person.course, `${numberFormat.format(person.quantity)} pcs`, person.notes].filter(Boolean).join(" · "),
    receiptNo: person.receiptNo, payment: person.payment, status: person.status,
    amount: person.amountDue, collected: person.amountPaid, balance: balanceOf(person), at: person.createdAt
  }));
  const clientSales = state.clients.map((client) => {
    const people = peopleOf(client.id);
    const fromProject = Boolean(client.projectAmount || client.amountCollected);
    const amount = fromProject ? client.projectAmount : money2(people.reduce((sum, p) => sum + p.amountDue, 0));
    // Project: client's "Amount collected" + its people's payments (same as on the invoice).
    const peoplePaid = money2(people.reduce((sum, p) => sum + p.amountPaid, 0));
    const collected = fromProject ? money2((client.amountCollected || 0) + peoplePaid) : peoplePaid;
    const balance = fromProject ? Math.max(0, money2(client.projectAmount - collected)) : money2(people.reduce((sum, p) => sum + balanceOf(p), 0));
    const type = safeType(client.type);
    return {
      kind: "client", id: client.id, name: client.name, category: type,
      description: [client.notes, client.quantity ? `${numberFormat.format(client.quantity)} pcs` : "",
        fromProject ? (peoplePaid ? "Project amount · incl. people payments" : "Project amount") : `From ${plural(people.length, "person's", "people's")} payments`].filter(Boolean).join(" · "),
      receiptNo: "", payment: "", status: client.status,
      amount, collected, balance, at: 0
    };
  }).filter((sale) => sale.amount > 0 || sale.collected > 0);
  return [...walkInSales, ...clientSales];
}

function salesSum(list) {
  return {
    amount: money2(list.reduce((sum, s) => sum + s.amount, 0)),
    collected: money2(list.reduce((sum, s) => sum + s.collected, 0)),
    balance: money2(list.reduce((sum, s) => sum + s.balance, 0))
  };
}

function salesStatsHtml(all) {
  const total = salesSum(all);
  const part = (kind) => salesSum(all.filter((s) => s.kind === kind));
  const w = part("walkin"), c = part("client");
  const share = total.amount ? Math.round(w.amount / total.amount * 100) : 0;
  const owing = all.filter((s) => s.balance > 0).length;
  return `
    <article class="stat-card">
      <div class="stat-top"><span class="stat-label">Total sales</span></div>
      <div class="stat-value">${peso.format(total.amount)}</div>
      <div class="stat-foot">${plural(all.length, "sale")}</div>
    </article>
    <article class="stat-card">
      <div class="stat-top"><span class="stat-label">Collected</span></div>
      <div class="stat-value">${peso.format(total.collected)}</div>
      <div class="stat-foot">${percent(total.collected, total.amount)} of total sales</div>
    </article>
    <article class="stat-card${total.balance > 0 ? " stat-card-alert" : ""}">
      <div class="stat-top"><span class="stat-label">Balance to collect</span></div>
      <div class="stat-value">${peso.format(total.balance)}</div>
      <div class="stat-foot">${owing ? `${plural(owing, "sale")} not fully paid` : "Everything is paid"}</div>
    </article>
    <article class="stat-card sales-split">
      <div class="stat-top"><span class="stat-label">Walk-in vs clients</span></div>
      <div class="split-rows">
        <div><span><i class="kind-dot kind-walkin"></i>Walk-in</span><strong>${peso.format(w.amount)}</strong></div>
        <div><span><i class="kind-dot kind-client"></i>Clients</span><strong>${peso.format(c.amount)}</strong></div>
      </div>
      <div class="split-bar" role="img" aria-label="Walk-in ${share}% of sales, clients ${100 - share}%"><i style="width:${share}%"></i></div>
    </article>`;
}

function saleRow(sale) {
  const paidState = sale.amount === 0 ? "No amount set" : sale.balance === 0 ? "Fully paid" : "";
  const isClient = sale.kind === "client";
  const nameHtml = isClient ? `<a class="client-link" href="${clientHref(sale.id)}">${escapeHtml(sale.name)}</a>` : `<strong>${escapeHtml(sale.name)}</strong>`;
  const kindPill = isClient ? `<span class="type-pill type-${escapeHtml(sale.category)}">${escapeHtml(sale.category)}</span>`
    : '<span class="kind-pill kind-walkin">Walk-in</span>';
  const statusCell = isClient
    ? `<span class="status-pill ${sale.status === "Prospect" ? "status-prospect" : sale.status === "Inactive" ? "status-inactive" : "status-in-stock"}">${escapeHtml(sale.status)}</span>`
    : statusPill(sale);
  const action = isClient
    ? `<button class="row-action" type="button" data-invoice-client="${escapeHtml(sale.id)}" title="Create a billing statement for ${escapeHtml(sale.name)}">Billing</button><a class="row-action" href="${clientHref(sale.id)}" title="Open client">Open</a>`
    : `<button class="row-action edit-action" type="button" data-edit-person="${escapeHtml(sale.id)}" aria-label="Edit ${escapeHtml(sale.name)}" title="Edit walk-in"><svg class="btn-icon" viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg></button>`;
  return `<tr>
    <td><div class="material-cell"><span class="material-swatch client-swatch">${escapeHtml(sale.name.slice(0, 1).toUpperCase())}</span><span class="material-copy">${nameHtml}<span>${kindPill}${sale.receiptNo ? ` <span class="receipt-no">Receipt #${escapeHtml(sale.receiptNo)}</span>` : ""}</span></span></div></td>
    <td class="sale-desc">${escapeHtml(sale.description || "—")}${sale.payment ? ` <span class="pay-pill pay-${sale.payment.toLowerCase()}">${escapeHtml(sale.payment)}</span>` : ""}</td>
    <td class="num" data-label="Amount">${peso.format(sale.amount)}</td>
    <td class="num" data-label="Collected">${peso.format(sale.collected)}</td>
    <td class="num" data-label="Balance">${sale.balance > 0 ? `<b class="owed">${peso.format(sale.balance)}</b>` : `<span class="settled">${paidState}</span>`}</td>
    <td>${statusCell}</td>
    <td><div class="row-actions">${action}</div></td>
  </tr>`;
}

function renderSalesPage() {
  if (currentPage !== "sales") return;
  const all = salesEntries();
  $("#sales-stats").innerHTML = salesStatsHtml(all);
  const query = $("#sales-search").value.trim().toLocaleLowerCase();
  const payment = $("#sales-payment").value;
  const base = all.filter((sale) => (payment === "all" || (payment === "balance" ? sale.balance > 0 : sale.amount > 0 && sale.balance === 0)) &&
    (!query || [sale.name, sale.category, sale.description, sale.receiptNo, sale.status].join(" ").toLocaleLowerCase().includes(query)));
  const tabs = [{ id: "all", label: "All sales" }, ...SALE_KINDS.map((kind) => ({ id: kind.id, label: kind.short === "Client" ? "Clients" : kind.short }))];
  if (!tabs.some((tab) => tab.id === activeSalesTab)) activeSalesTab = "all";
  $("#sales-tabs").innerHTML = tabs.map((tab) => {
    const count = tab.id === "all" ? base.length : base.filter((sale) => sale.kind === tab.id).length;
    return `<button class="filter-tab${tab.id === activeSalesTab ? " active" : ""}" aria-pressed="${tab.id === activeSalesTab}" type="button" data-sales-tab="${tab.id}">${tab.label} <span>${numberFormat.format(count)}</span></button>`;
  }).join("");
  const shown = base.filter((sale) => activeSalesTab === "all" || sale.kind === activeSalesTab);
  // Separate sections: walk-ins (newest first), then clients (A–Z), each with its own subtotal.
  const groups = SALE_KINDS.map((kind) => ({ kind, rows: shown.filter((sale) => sale.kind === kind.id)
    .sort((x, y) => kind.id === "walkin" ? y.at - x.at : x.name.localeCompare(y.name)) })).filter((group) => group.rows.length);
  lastShown.sales = groups.flatMap((group) => group.rows);
  $("#sales-body").innerHTML = groups.map(({ kind, rows }) => {
    const sum = salesSum(rows);
    return `<tr class="sales-group-row kind-row-${kind.id}"><th scope="rowgroup" colspan="2"><i class="kind-dot kind-${kind.id}"></i>${escapeHtml(kind.label)} <small>${plural(rows.length, "sale")}</small></th>
      <td class="num">${peso.format(sum.amount)}</td><td class="num">${peso.format(sum.collected)}</td>
      <td class="num">${sum.balance > 0 ? `<b class="owed">${peso.format(sum.balance)}</b>` : '<span class="settled">Fully paid</span>'}</td><td colspan="2"></td></tr>` +
      rows.map(saleRow).join("");
  }).join("");
  $("#sales-empty").hidden = shown.length > 0 || mode === "connecting";
  $("#sales-empty-title").textContent = all.length ? "No sales match these filters" : "No sales yet";
  $("#sales-empty-text").textContent = all.length ? "Try another tab, payment filter or search."
    : "Sales show up here once a walk-in customer has an amount, or a client has a project amount.";
  $("#sales-count").textContent = shown.length === all.length ? plural(all.length, "sale") : `${plural(shown.length, "sale")} of ${numberFormat.format(all.length)}`;
  const sum = salesSum(shown);
  $("#sales-totals").innerHTML = shown.length ? `sales <strong>${escapeHtml(peso.format(sum.amount))}</strong> · collected <strong>${escapeHtml(peso.format(sum.collected))}</strong> · balance <strong>${escapeHtml(peso.format(sum.balance))}</strong>` : "";
}

// ---- Sales analysis: daily / weekly / monthly / yearly, by order date ----
// Every walk-in and every person under a client is an order with a date (createdAt).
// Sales = amount due; collected = amount paid (counted on the order's date).
// Client project amounts have no date, so they're shown in a note instead.
let activeSalesView = "list";
let analysisPeriod = "week";
const PERIODS = {
  day: { count: 14, noun: "day", plural: "days", current: "Today", previous: "yesterday", best: "Best days" },
  week: { count: 12, noun: "week", plural: "weeks", current: "This week", previous: "last week", best: "Best weeks" },
  month: { count: 12, noun: "month", plural: "months", current: "This month", previous: "last month", best: "Best months" },
  year: { count: 5, noun: "year", plural: "years", current: "This year", previous: "last year", best: "Best years" }
};
function periodStart(date, period) {
  const d = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  if (period === "week") d.setDate(d.getDate() - ((d.getDay() + 6) % 7));       // weeks start on Monday
  if (period === "month") d.setDate(1);
  if (period === "year") { d.setMonth(0); d.setDate(1); }
  return d;
}
function shiftPeriod(date, period, steps) {
  const d = new Date(date);
  if (period === "day") d.setDate(d.getDate() + steps);
  if (period === "week") d.setDate(d.getDate() + steps * 7);
  if (period === "month") d.setMonth(d.getMonth() + steps);
  if (period === "year") d.setFullYear(d.getFullYear() + steps);
  return d;
}
function periodLabel(start, period, long = false) {
  if (period === "day") return start.toLocaleDateString(LOCALE, long ? { weekday: "short", month: "short", day: "numeric", year: "numeric" } : { month: "short", day: "numeric" });
  if (period === "week") {
    const end = shiftPeriod(start, "day", 6);
    return long ? `${start.toLocaleDateString(LOCALE, { month: "short", day: "numeric" })} – ${end.toLocaleDateString(LOCALE, { month: "short", day: "numeric", year: "numeric" })}`
      : start.toLocaleDateString(LOCALE, { month: "short", day: "numeric" });
  }
  if (period === "month") return start.toLocaleDateString(LOCALE, long ? { month: "long", year: "numeric" } : { month: "short" });
  return String(start.getFullYear());
}
function analysisBuckets(period) {
  const { count } = PERIODS[period];
  const current = periodStart(new Date(), period);
  const buckets = [];
  for (let i = count - 1; i >= 0; i -= 1) {
    const start = shiftPeriod(current, period, -i);
    buckets.push({ start, end: shiftPeriod(start, period, 1), orders: 0, pieces: 0, sales: 0, collected: 0, walkin: 0, client: 0 });
  }
  const first = buckets[0].start.getTime();
  for (const person of state.people) {
    if (person.createdAt < first) continue;
    const bucket = buckets.find((b) => person.createdAt >= b.start.getTime() && person.createdAt < b.end.getTime());
    if (!bucket) continue;
    bucket.orders += 1;
    bucket.pieces += person.quantity;
    bucket.sales += person.amountDue;
    bucket.collected += person.amountPaid;
    bucket[isWalkIn(person) ? "walkin" : "client"] += person.amountDue;
  }
  for (const b of buckets) for (const key of ["sales", "collected", "walkin", "client"]) b[key] = money2(b[key]);
  return buckets;
}
const shortPeso = (value) => value >= 1e6 ? `₱${numberFormat.format(Math.round(value / 1e5) / 10)}M` : value >= 1e3 ? `₱${numberFormat.format(Math.round(value / 100) / 10)}k` : `₱${numberFormat.format(value)}`;
function changeText(now, before, previousName) {
  if (!before && !now) return `No change from ${previousName}`;
  if (!before) return `New this period · none ${previousName}`;
  const change = Math.round((now - before) / before * 100);
  return `<span class="${change > 0 ? "trend-up" : change < 0 ? "trend-down" : ""}">${change > 0 ? "▲" : change < 0 ? "▼" : "■"} ${Math.abs(change)}%</span> vs ${previousName}`;
}

function renderSalesAnalysis() {
  if (currentPage !== "sales" || activeSalesView !== "analysis") return;
  const period = analysisPeriod;
  const meta = PERIODS[period];
  const buckets = analysisBuckets(period);
  lastShown.analysis = buckets;
  const now = buckets[buckets.length - 1];
  const before = buckets[buckets.length - 2];
  document.querySelectorAll("#analysis-periods [data-period]").forEach((button) => {
    const on = button.dataset.period === period;
    button.classList.toggle("active", on);
    button.setAttribute("aria-pressed", String(on));
  });

  // KPI cards: this period vs the one before
  const rate = now.sales ? Math.round(now.collected / now.sales * 100) : 0;
  $("#analysis-stats").innerHTML = `
    <article class="stat-card"><div class="stat-top"><span class="stat-label">${meta.current} · sales</span></div>
      <div class="stat-value">${peso.format(now.sales)}</div><div class="stat-foot"><span>${changeText(now.sales, before.sales, meta.previous)}</span></div></article>
    <article class="stat-card"><div class="stat-top"><span class="stat-label">${meta.current} · collected</span></div>
      <div class="stat-value">${peso.format(now.collected)}</div><div class="stat-foot"><span>${now.sales ? `${rate}% of this ${meta.noun}'s sales` : changeText(now.collected, before.collected, meta.previous)}</span></div></article>
    <article class="stat-card"><div class="stat-top"><span class="stat-label">${meta.current} · orders</span></div>
      <div class="stat-value">${numberFormat.format(now.orders)}</div><div class="stat-foot"><span>${numberFormat.format(now.pieces)} pcs · ${changeText(now.orders, before.orders, meta.previous)}</span></div></article>
    <article class="stat-card"><div class="stat-top"><span class="stat-label">Average per ${meta.noun}</span></div>
      <div class="stat-value">${peso.format(money2(buckets.reduce((s, b) => s + b.sales, 0) / buckets.length))}</div><div class="stat-foot">over the last ${buckets.length} ${meta.plural}</div></article>`;

  // Column chart: sales and collected per period
  const totalSales = money2(buckets.reduce((s, b) => s + b.sales, 0));
  const totalCollected = money2(buckets.reduce((s, b) => s + b.collected, 0));
  $("#analysis-kicker").textContent = `Sales · last ${buckets.length} ${meta.plural}`;
  $("#analysis-title").textContent = totalSales ? `${peso.format(totalSales)} in sales, ${peso.format(totalCollected)} collected` : `No sales in the last ${buckets.length} ${meta.plural}`;
  const box = $("#analysis-chart");
  const W = box.clientWidth || 700;
  const H = box.clientHeight || 230;
  const m = { top: 10, right: 4, bottom: 24, left: 48 };
  const plotW = W - m.left - m.right;
  const plotH = H - m.top - m.bottom;
  const yMax = niceMax(Math.max(1, ...buckets.map((b) => Math.max(b.sales, b.collected))));
  const y = (v) => m.top + plotH - v / yMax * plotH;
  const band = plotW / buckets.length;
  const barW = Math.max(4, Math.min(22, (band - 10) / 2));
  const narrow = W < 520;
  let svg = [0, yMax / 2, yMax].map((t) => `<line x1="${m.left}" x2="${W - m.right}" y1="${y(t)}" y2="${y(t)}" stroke="var(--c-grid)" stroke-width="1"/>
    <text x="${m.left - 8}" y="${y(t) + 3}" text-anchor="end">${escapeHtml(shortPeso(t))}</text>`).join("");
  buckets.forEach((b, i) => {
    const cx = m.left + band * i + band / 2, base = y(0);
    svg += `<path d="${columnPath(cx - barW - 1, base, barW, base - y(b.sales))}" fill="var(--c-sales)"/>`;
    svg += `<path d="${columnPath(cx + 1, base, barW, base - y(b.collected))}" fill="var(--c-collected)"/>`;
    if (!narrow || (buckets.length - 1 - i) % 2 === 0) {   // phones: every other label, always the latest
      const label = i === buckets.length - 1 ? meta.current : periodLabel(b.start, period);
      svg += `<text x="${cx}" y="${H - 6}" text-anchor="middle">${escapeHtml(label)}</text>`;
    }
    svg += `<rect class="hit" x="${m.left + band * i}" y="${m.top}" width="${band}" height="${plotH}" rx="4" data-tip="${tip(periodLabel(b.start, period, true),
      `Sales: ${peso.format(b.sales)}`, `Collected: ${peso.format(b.collected)}`, `${plural(b.orders, "order")} · ${numberFormat.format(b.pieces)} pcs`)}"/>`;
  });
  box.innerHTML = `<svg viewBox="0 0 ${W} ${H}" preserveAspectRatio="none">${svg}</svg>` +
    (totalSales ? "" : `<p class="chart-overlay">Add walk-ins or people under clients. Their orders show up here by the date they were added.</p>`);
  $("#analysis-table").innerHTML = tableHtml(["Period", "Orders", "Pieces", "Walk-in", "Clients", "Sales", "Collected", "Balance"],
    [...buckets].reverse().map((b) => [periodLabel(b.start, period, true), numberFormat.format(b.orders), numberFormat.format(b.pieces),
      peso.format(b.walkin), peso.format(b.client), peso.format(b.sales), peso.format(b.collected), peso.format(Math.max(0, money2(b.sales - b.collected)))]),
    [1, 2, 3, 4, 5, 6, 7]);

  // Walk-in vs clients this period
  $("#split-kicker").textContent = meta.current;
  const share = now.sales ? Math.round(now.walkin / now.sales * 100) : 0;
  $("#analysis-split").innerHTML = now.sales ? `
    <div class="split-rows analysis-split-rows">
      <div><span><i class="kind-dot kind-walkin"></i>Walk-in</span><strong>${peso.format(now.walkin)}</strong><small>${share}%</small></div>
      <div><span><i class="kind-dot kind-client"></i>Clients</span><strong>${peso.format(now.client)}</strong><small>${100 - share}%</small></div>
    </div>
    <div class="split-bar" role="img" aria-label="Walk-in ${share}% of sales, clients ${100 - share}%"><i style="width:${share}%"></i></div>`
    : `<p class="analysis-empty">No orders ${meta.current.toLowerCase()} yet.</p>`;

  // Best periods
  $("#best-kicker").textContent = meta.best;
  const best = [...buckets].filter((b) => b.sales > 0).sort((a, b) => b.sales - a.sales).slice(0, 5);
  const top = best[0]?.sales || 1;
  $("#analysis-best").innerHTML = best.length ? best.map((b) => `
    <div class="best-row"><span>${escapeHtml(periodLabel(b.start, period, true))}</span>
      <span class="best-bar"><i style="width:${(b.sales / top * 100).toFixed(1)}%"></i></span><strong>${peso.format(b.sales)}</strong></div>`).join("")
    : `<p class="analysis-empty">No sales in the last ${buckets.length} ${meta.plural}.</p>`;

  // Project amounts that have no date
  const projects = state.clients.filter((client) => client.projectAmount > 0);
  const projectTotal = money2(projects.reduce((s, c) => s + c.projectAmount, 0));
  $("#analysis-footnote").textContent = projects.length
    ? `Not in this analysis: ${plural(projects.length, "client project")} worth ${peso.format(projectTotal)}, because project amounts have no date. They're counted on the Sales list.`
    : "";
}

function setSalesView(view) {
  activeSalesView = view;
  document.querySelectorAll("[data-sales-view]").forEach((tab) => {
    const on = tab.dataset.salesView === view;
    tab.classList.toggle("active", on);
    tab.setAttribute("aria-selected", String(on));
  });
  $("#sales-list-view").hidden = view !== "list";
  $("#sales-analysis-view").hidden = view !== "analysis";
  document.querySelectorAll("[data-export-excel]").forEach((button) => {
    if (currentPage === "sales") button.lastChild.textContent = view === "analysis" ? " Export analysis" : " Export sales";
  });
  if (view === "analysis") renderSalesAnalysis(); else renderSalesPage();
}

function renderClientPage() {
  if (currentPage !== "client") return;
  updateClientHeading();
  const client = currentClient();
  const people = client ? peopleOf(client.id) : [];
  const pieces = people.reduce((sum, person) => sum + person.quantity, 0);
  const due = people.reduce((sum, person) => sum + person.amountDue, 0);
  const paid = people.reduce((sum, person) => sum + person.amountPaid, 0);
  const balance = people.reduce((sum, person) => sum + balanceOf(person), 0);
  const gcash = people.filter((person) => person.payment === "GCash").length;
  const target = client?.quantity || 0;
  const progress = target ? Math.min(100, pieces / target * 100) : 0;
  const over = target && pieces > target;
  $("#client-stats").innerHTML = client ? projectCardHtml(client) + peopleStatsHtml(people, client.quantity || 0, "Set the total to make with Edit client") : "";

  const courses = [...new Set(people.map((person) => person.course || "No course"))].sort((x, y) => x.localeCompare(y));
  if (activeCourse !== "all" && !courses.includes(activeCourse)) activeCourse = "all";
  const tab = (value, label, count) => `<button class="filter-tab${activeCourse === value ? " active" : ""}" aria-pressed="${activeCourse === value}" type="button" data-course="${escapeHtml(value)}">${escapeHtml(label)} <span>${numberFormat.format(count)}</span></button>`;
  $("#course-tabs").innerHTML = tab("all", "Everyone", people.length) +
    courses.map((course) => tab(course, course, people.filter((person) => (person.course || "No course") === course).length)).join("");
  $("#course-options").innerHTML = [...new Set(state.people.map((person) => person.course).filter(Boolean))]
    .sort((x, y) => x.localeCompare(y)).map((course) => `<option value="${escapeHtml(course)}"></option>`).join("");

  const query = $("#people-search").value.trim().toLocaleLowerCase();
  const paymentFilter = $("#people-payment-filter").value;
  const statusFilter = $("#people-status-filter").value;
  const shown = people.filter((person) => {
    const searchable = [person.name, person.course, person.notes, person.gcashRef, person.receiptNo].join(" ").toLocaleLowerCase();
    return (activeCourse === "all" || (person.course || "No course") === activeCourse) &&
      (paymentFilter === "all" || person.payment === paymentFilter ||
        (paymentFilter === "balance" && balanceOf(person) > 0) || (paymentFilter === "paid" && person.amountDue > 0 && balanceOf(person) === 0)) &&
      (statusFilter === "all" || person.status === statusFilter) &&
      (!query || searchable.includes(query));
  }).sort((x, y) => x.name.localeCompare(y.name));

  lastShown.client = shown;
  $("#people-body").innerHTML = shown.map((person) => personRow(person, false, true)).join("");
  $("#people-empty").hidden = !client || shown.length > 0 || mode === "connecting";
  $("#people-add-row").hidden = !client || people.length === 0;
  $("#people-empty strong").textContent = people.length ? "Nobody matches these filters" : "No people yet";
  $("#people-count").textContent = shown.length === people.length ? plural(people.length, "person", "people")
    : `${plural(shown.length, "person", "people")} of ${numberFormat.format(people.length)}`;
  const shownPieces = shown.reduce((sum, person) => sum + person.quantity, 0);
  const shownBalance = shown.reduce((sum, person) => sum + balanceOf(person), 0);
  $("#people-totals").innerHTML = shown.length ? `<strong>${numberFormat.format(shownPieces)} pcs</strong> · balance <strong>${escapeHtml(peso.format(shownBalance))}</strong>` : "";
}

function buildMeasureInputs() {
  $("#measure-grid").innerHTML = MEASUREMENTS.map(({ key, label }) =>
    `<label class="field">${label}<input id="measure-${key}" name="m-${key}" type="number" min="0" step="0.1" inputmode="decimal" placeholder="—"></label>`).join("");
}

function updatePaymentFields() {
  const method = elements.personForm.querySelector('input[name="payment"]:checked')?.value || "Cash";
  $("#gcash-ref-field").hidden = method !== "GCash";
  const due = Number($("#person-amount-due").value || 0);
  const paid = Number($("#person-amount-paid").value || 0);
  const balance = money2(Math.max(0, due - paid));
  $("#person-balance").textContent = due || paid
    ? balance > 0 ? `Balance: ${peso.format(balance)}` : paid > due ? `Paid in full · ${peso.format(paid - due)} over` : "Paid in full"
    : "";
  $("#person-balance").classList.toggle("owed", balance > 0);
}

let personWalkIn = false;
function openPersonDialog(person) {
  personWalkIn = person ? isWalkIn(person) : currentPage !== "client";
  if (!personWalkIn && !state.clients.length) {
    showToast("Add a client first.");
    return;
  }
  const sortedClients = [...state.clients].sort((x, y) => x.name.localeCompare(y.name));
  const clientId = person?.clientId || (currentPage === "client" && currentClient() ? currentClientId : "") || sortedClients[0]?.id || "";
  elements.personForm.reset();
  $("#person-client").innerHTML = sortedClients.map((client) => `<option value="${escapeHtml(client.id)}">${escapeHtml(client.name)}</option>`).join("");
  $("#person-client").value = clientId;
  $("#person-client").closest("label").hidden = personWalkIn;
  $("#person-client").required = !personWalkIn;
  updatePersonDialogClient();
  $("#person-id").value = person ? person.id : "";
  $("#person-dialog-title").textContent = personWalkIn ? (person ? "Edit walk-in customer" : "Add a walk-in customer") : person ? "Edit person" : "Add a person";
  $("#save-person-button").textContent = person ? "Save changes" : "Save person";
  $("#person-error").hidden = true;
  $("#person-delete").hidden = !person;
  $("#person-delete").textContent = "Remove";
  $("#person-delete-confirm").hidden = true;
  const p = person || { name: "", course: activeCourse !== "all" && activeCourse !== "No course" ? activeCourse : "", size: "", quantity: 1, unit: "in", measurements: {}, payment: "Cash", status: "Pending", amountDue: 0, amountPaid: 0, gcashRef: "", receiptNo: "", notes: "" };
  $("#person-name").value = p.name;
  $("#person-course").value = p.course;
  $("#person-quantity").value = p.quantity;
  elements.personForm.querySelector(`input[name="payment"][value="${p.payment}"]`).checked = true;
  elements.personForm.querySelector(`input[name="status"][value="${p.status}"]`).checked = true;
  $("#person-amount-due").value = p.amountDue || "";
  $("#person-amount-paid").value = p.amountPaid || "";
  $("#person-gcash-ref").value = p.gcashRef;
  $("#person-receipt").value = p.receiptNo || "";
  $("#person-phone").value = p.phone || "";
  $("#person-email").value = p.email || "";
  $("#person-notes").value = p.notes;
  updatePaymentFields();
  elements.personDialog.showModal();
  $("#person-name").focus();
}

function updatePersonDialogClient() {
  const client = state.clients.find((entry) => entry.id === $("#person-client").value);
  $("#person-dialog-client").textContent = personWalkIn ? "WALK-IN" : client ? client.name.toUpperCase() : "CLIENT";
}

async function handlePersonSubmit(event) {
  event.preventDefault();
  const client = personWalkIn ? null : state.clients.find((entry) => entry.id === $("#person-client").value);
  const error = $("#person-error");
  const fail = (message) => { error.textContent = message; error.hidden = false; };
  if (!personWalkIn && !client) return fail("Choose which client this person belongs to.");
  const form = new FormData(elements.personForm);
  const text = (key) => String(form.get(key) ?? "").trim();
  const name = text("name");
  if (!name) return fail("Enter the person's name.");
  const quantity = Number(text("quantity"));
  if (!Number.isInteger(quantity) || quantity < 0) return fail("Quantity must be a whole number of pieces, 0 or more.");
  const amountDue = Number(text("amountDue") || 0);
  const amountPaid = Number(text("amountPaid") || 0);
  if (!Number.isFinite(amountDue) || amountDue < 0 || !Number.isFinite(amountPaid) || amountPaid < 0) return fail("Amounts must be 0 or more.");
  const payment = text("payment") === "GCash" ? "GCash" : "Cash";
  const email = text("email");
  if (email && !isEmail(email)) return fail("Enter a valid email address, or leave it empty.");
  const status = GARMENT_STATUSES.includes(text("status")) ? text("status") : "Pending";
  const existing = state.people.find((entry) => entry.id === $("#person-id").value);
  const person = normalizePerson({
    id: existing?.id || newId("person"), clientId: client ? client.id : "", name, course: text("course"), size: existing?.size || "", quantity,
    unit: existing?.unit || "in", measurements: existing?.measurements || {}, payment, status, amountDue, amountPaid,
    gcashRef: payment === "GCash" ? text("gcashRef") : "", receiptNo: text("receiptNo"),
    phone: text("phone"), email, notes: text("notes"), createdAt: existing?.createdAt || Date.now()
  });
  state.people = replaceById(state.people, person);
  addActivity(!client ? (existing ? `Updated walk-in customer ${person.name}` : `Added walk-in customer ${person.name}`)
    : existing ? `Updated ${person.name} for ${client.name}` : `Added ${person.name} to ${client.name}${person.course ? ` (${person.course})` : ""}`, "client");
  // A new payment is also kept as its own dated entry, so it shows on the calendar.
  const paidNow = money2(person.amountPaid - (existing?.amountPaid || 0));
  const extra = [];
  if (paidNow > 0) {
    const payment = { text: `Payment ${peso.format(paidNow)} from ${person.name} (${person.payment})`, type: "payment", at: Date.now() };
    state.activity = [state.activity[0], payment, ...state.activity.slice(1)].slice(0, ACTIVITY_LIMIT);
    extra.push({ op: "activity", entry: payment });
  }
  elements.personDialog.close();
  render();
  const saved = await persist([{ op: "upsert", table: "people", record: person }, ...extra]);
  if (saved) showToast(existing ? "Person updated." : `${person.name} added.`);
  // Just marked ready: tell the customer automatically (SMS and/or email).
  if (saved && person.status === "Ready" && existing?.status !== "Ready") autoNotifyReady(person);
}

async function handlePersonDelete() {
  const confirmNote = $("#person-delete-confirm");
  if (confirmNote.hidden) {
    confirmNote.hidden = false;
    $("#person-delete").textContent = "Yes, remove";
    return;
  }
  const person = state.people.find((entry) => entry.id === $("#person-id").value);
  if (!person) return;
  state.people = state.people.filter((entry) => entry.id !== person.id);
  addActivity(`Removed ${person.name} from ${state.clients.find((entry) => entry.id === person.clientId)?.name || "a client"}`, "client");
  elements.personDialog.close();
  render();
  const saved = await persist([{ op: "remove", table: "people", id: person.id }]);
  if (saved) showToast("Person removed.");
}

function render() {
  updateStats();
  renderClients();
  renderActivity();
  renderDashboard();
  renderClientPage();
  renderPeoplePage();
  renderSalesPage();
  renderSalesAnalysis();
  updatePersonButtons();
}

function addActivity(text, type) {
  state.activity = [{ text, type, at: Date.now() }, ...state.activity].slice(0, ACTIVITY_LIMIT);
}

function showToast(message) {
  const toast = document.createElement("div");
  toast.className = "toast";
  toast.textContent = message;
  elements.toastRegion.append(toast);
  window.setTimeout(() => toast.remove(), 3400);
}

const newId = (prefix) => `${prefix}-${crypto.randomUUID()}`;
const withoutId = ({ id, ...body }) => body;

function updateProjectLine() {
  const total = Number($("#client-project").value || 0), collected = Number($("#client-collected").value || 0);
  const line = $("#client-project-line");
  if (!total && !collected) { line.textContent = ""; line.className = "balance-line"; return; }
  const left = Math.round((total - collected) * 100) / 100;
  line.textContent = left < 0 ? "Collected is more than the project amount." : left === 0 ? "Fully collected." : `Remaining to collect: ${peso.format(left)}`;
  line.className = `balance-line${left !== 0 ? " owed" : ""}`;
}

function openClientDialog(client) {
  elements.clientForm.reset();
  $("#client-id").value = client ? client.id : "";
  $("#client-dialog-title").textContent = client ? "Edit client" : "Add a client";
  $("#save-client-button").textContent = client ? "Save changes" : "Save client";
  $("#client-delete").hidden = !client;
  $("#client-delete").textContent = "Delete";
  $("#client-delete-confirm").hidden = true;
  if (client) {
    for (const key of ["name", "contact", "phone", "email", "address", "notes"]) $(`#client-${key}`).value = client[key];
    $("#client-quantity").value = client.quantity || "";
    $("#client-project").value = client.projectAmount || "";
    $("#client-collected").value = client.amountCollected || "";
    $("#client-type").value = safeType(client.type);
    $("#client-status").value = CLIENT_STATUSES.includes(client.status) ? client.status : "Active";
  } else if (activeClientType !== "all") {
    $("#client-type").value = activeClientType;
  }
  updateProjectLine();
  elements.clientDialog.showModal();
  $("#client-name").focus();
}

function replaceById(list, record) {
  const index = list.findIndex((entry) => entry.id === record.id);
  return index >= 0 ? list.map((entry, i) => i === index ? record : entry) : [...list, record];
}

async function handleClientSubmit(event) {
  event.preventDefault();
  const form = new FormData(elements.clientForm);
  const field = (key) => String(form.get(key) ?? "").trim();
  const client = {
    id: $("#client-id").value || newId("client"),
    name: field("name"), type: safeType(field("type")),
    status: CLIENT_STATUSES.includes(field("status")) ? field("status") : "Active",
    contact: field("contact"), phone: field("phone"), email: field("email"),
    address: field("address"), notes: field("notes"),
    quantity: Number(field("quantity") || 0),
    projectAmount: Number(field("projectAmount") || 0),
    amountCollected: Number(field("amountCollected") || 0)
  };
  if (!client.name) {
    showToast("Enter the client's name.");
    return;
  }
  if (!Number.isInteger(client.quantity) || client.quantity < 0) {
    showToast("Quantity to make must be a whole number of pieces, 0 or more.");
    return;
  }
  if (![client.projectAmount, client.amountCollected].every((n) => Number.isFinite(n) && n >= 0)) {
    showToast("Project amount and amount collected must be 0 or more.");
    return;
  }
  if (client.projectAmount > 0 && client.amountCollected > client.projectAmount) {
    showToast("Amount collected can't be more than the project amount.");
    return;
  }
  client.projectAmount = Math.round(client.projectAmount * 100) / 100;
  client.amountCollected = Math.round(client.amountCollected * 100) / 100;
  const existing = state.clients.some((entry) => entry.id === client.id);
  state.clients = replaceById(state.clients, client);
  addActivity(existing ? `Updated client ${client.name}` : `Added ${client.type.toLowerCase()} client ${client.name}`, "client");
  elements.clientDialog.close();
  render();
  const saved = await persist([{ op: "upsert", table: "clients", record: client }]);
  if (saved) showToast(existing ? "Client details saved." : "Client added.");
}

async function handleClientDelete() {
  const confirmNote = $("#client-delete-confirm");
  if (confirmNote.hidden) {
    confirmNote.hidden = false;
    $("#client-delete").textContent = "Yes, delete";
    return;
  }
  const id = $("#client-id").value;
  const client = state.clients.find((entry) => entry.id === id);
  if (!client) return;
  const people = peopleOf(id);
  state.clients = state.clients.filter((entry) => entry.id !== id);
  state.people = state.people.filter((person) => person.clientId !== id);
  addActivity(`Removed client ${client.name}${people.length ? ` and ${plural(people.length, "person", "people")}` : ""}`, "client");
  elements.clientDialog.close();
  if (currentPage === "client" && currentClientId === id) window.location.hash = "clients";
  render();
  const saved = await persist([...people.map((person) => ({ op: "remove", table: "people", id: person.id })), { op: "remove", table: "clients", id }]);
  if (saved) showToast("Client deleted.");
}

const todayStamp = () => new Date().toISOString().slice(0, 10);

// Hands a file to the viewer: the platform's save dialog in the web app, a normal download otherwise.
async function saveFile(filename, blob) {
  if (inWebApp) {
    try {
      const downloads = await window.claude.use("downloads");
      if (!downloads) throw new Error("Downloads unavailable");
      await downloads.save({ filename, data: blob });
      return true;
    } catch (error) {
      console.error("Export failed.", error);
      return false;
    }
  }
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.append(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  return true;
}

// ---- Excel export: branded reports (ExcelJS). Each page exports its own data, as filtered on screen ----
const byName = (a, b) => a.name.localeCompare(b.name);
const clientNameOf = (id) => state.clients.find((client) => client.id === id)?.name || "";
const fileSlug = (text) => text.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 40) || "client";
const sortPeople = (list) => [...list].sort((x, y) => clientNameOf(x.clientId).localeCompare(clientNameOf(y.clientId)) || x.course.localeCompare(y.course) || x.name.localeCompare(y.name));

let logoCache;
async function logoBase64() {
  if (logoCache !== undefined) return logoCache;
  const toDataUrl = (blob) => new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(blob);
  });
  try {
    const response = await fetch("logo.jpg");
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    logoCache = String(await toDataUrl(await response.blob())).split(",")[1];
  } catch {
    try { // opened as a file: copy the logo already shown in the sidebar
      const img = $(".brand-logo");
      const canvas = document.createElement("canvas");
      canvas.width = img.naturalWidth;
      canvas.height = img.naturalHeight;
      canvas.getContext("2d").drawImage(img, 0, 0);
      logoCache = canvas.toDataURL("image/jpeg", 0.92).split(",")[1];
    } catch (error) {
      console.warn("Logo not added to the Excel file.", error);
      logoCache = null;
    }
  }
  return logoCache;
}

// ---- What each kind of report contains ----
function clientsReport(clients, filterNote) {
  const assigned = (client) => peopleOf(client.id).reduce((sum, person) => sum + person.quantity, 0);
  return {
    name: "Clients", title: "Client list", filterNote,
    figures: [["Clients", clients.length, XL.int], ["Active", clients.filter((client) => client.status === "Active").length, XL.int],
      ["Pieces to make", totalToMake(clients), XL.int], ["Project value", money2(clients.reduce((sum, c) => sum + (c.projectAmount || 0), 0)), XL.peso],
      ["Collected", money2(clients.reduce((sum, c) => sum + (c.amountCollected || 0), 0)), XL.peso]],
    columns: [
      { header: "Client / business", width: 30, bold: true, wrap: true }, { header: "Type", width: 14 }, { header: "Status", width: 10 },
      { header: "Pieces to make", width: 12, format: XL.int }, { header: "People", width: 9, format: XL.int }, { header: "Pieces assigned", width: 12, format: XL.int },
      { header: "Project amount", width: 15, format: XL.peso }, { header: "Collected", width: 15, format: XL.peso },
      { header: "Remaining", width: 15, format: XL.peso, flag: (value) => value > 0 },
      { header: "Contact person", width: 24, wrap: true }, { header: "Phone", width: 15 }, { header: "Email", width: 28 },
      { header: "Address", width: 26, wrap: true }, { header: "What we make", width: 32, wrap: true }
    ],
    rows: clients.map((client) => [client.name, safeType(client.type), client.status, client.quantity || 0, peopleOf(client.id).length, assigned(client),
      client.projectAmount || 0, client.amountCollected || 0, projectRemaining(client),
      client.contact, client.phone, client.email, client.address, client.notes]),
    totals: ["Total", "", "", totalToMake(clients), clients.reduce((sum, client) => sum + peopleOf(client.id).length, 0),
      clients.reduce((sum, client) => sum + assigned(client), 0),
      money2(clients.reduce((sum, c) => sum + (c.projectAmount || 0), 0)), money2(clients.reduce((sum, c) => sum + (c.amountCollected || 0), 0)),
      money2(clients.reduce((sum, c) => sum + projectRemaining(c), 0)), "", "", "", "", ""]
  };
}

function salesReport(sales, filterNote = "") {
  const sum = salesSum(sales);
  const of = (kind) => salesSum(sales.filter((sale) => sale.kind === kind));
  return {
    name: "Sales", title: "Sales — walk-in customers & client projects", filterNote,
    figures: [["Total sales", sum.amount, XL.peso], ["Collected", sum.collected, XL.peso], ["Balance", sum.balance, XL.peso],
      ["Walk-in sales", of("walkin").amount, XL.peso], ["Client sales", of("client").amount, XL.peso]],
    columns: [
      { header: "Sale type", width: 12, align: "center" }, { header: "Customer / client", width: 28, bold: true, wrap: true },
      { header: "Category", width: 13 }, { header: "Description", width: 34, wrap: true },
      { header: "Amount", width: 14, format: XL.peso }, { header: "Collected", width: 14, format: XL.peso },
      { header: "Balance", width: 14, format: XL.peso, flag: (value) => value > 0 },
      { header: "Status", width: 13, align: "center" }, { header: "Payment", width: 10, align: "center" }, { header: "Receipt no.", width: 14 }
    ],
    rows: sales.map((sale) => [sale.kind === "client" ? "Client" : "Walk-in", sale.name, sale.category, sale.description,
      sale.amount, sale.collected, sale.balance, sale.status, sale.payment, sale.receiptNo]),
    totals: ["Total", "", "", "", sum.amount, sum.collected, sum.balance, "", "", ""]
  };
}

function analysisReport(buckets, period) {
  const meta = PERIODS[period];
  const sum = (key) => money2(buckets.reduce((s, b) => s + b[key], 0));
  const name = period === "day" ? "Daily" : `${period[0].toUpperCase()}${period.slice(1)}ly`;
  return {
    name: "Sales analysis", title: `Sales analysis — ${name.toLowerCase()} (last ${buckets.length} ${meta.plural})`,
    filterNote: "By order date · walk-ins and people under clients",
    figures: [["Sales", sum("sales"), XL.peso], ["Collected", sum("collected"), XL.peso], ["Balance", Math.max(0, money2(sum("sales") - sum("collected"))), XL.peso],
      ["Orders", buckets.reduce((s, b) => s + b.orders, 0), XL.int], [`Average per ${meta.noun}`, money2(sum("sales") / buckets.length), XL.peso]],
    columns: [
      { header: name.replace(/ly$/, "").replace("Dai", "Day"), width: 26, bold: true }, { header: "Orders", width: 9, format: XL.int }, { header: "Pieces", width: 9, format: XL.int },
      { header: "Walk-in sales", width: 15, format: XL.peso }, { header: "Client sales", width: 15, format: XL.peso },
      { header: "Total sales", width: 15, format: XL.peso }, { header: "Collected", width: 15, format: XL.peso },
      { header: "Balance", width: 15, format: XL.peso, flag: (value) => value > 0 }, { header: "Collected %", width: 12, format: "0%" }
    ],
    rows: buckets.map((b) => [periodLabel(b.start, period, true), b.orders, b.pieces, b.walkin, b.client, b.sales, b.collected,
      Math.max(0, money2(b.sales - b.collected)), b.sales ? b.collected / b.sales : 0]),
    totals: ["Total", buckets.reduce((s, b) => s + b.orders, 0), buckets.reduce((s, b) => s + b.pieces, 0), sum("walkin"), sum("client"),
      sum("sales"), sum("collected"), Math.max(0, money2(sum("sales") - sum("collected"))), sum("sales") ? sum("collected") / sum("sales") : 0],
    notes: ["Client project amounts have no date, so they are not included here; see the Sales list for them."]
  };
}

function peopleReport(people, { client = null, filterNote = "", walkIn = false } = {}) {
  const withClient = !client && !walkIn;
  const due = people.reduce((sum, person) => sum + person.amountDue, 0);
  const paid = people.reduce((sum, person) => sum + person.amountPaid, 0);
  const balance = people.reduce((sum, person) => sum + balanceOf(person), 0);
  const pieces = people.reduce((sum, person) => sum + person.quantity, 0);
  const columns = [
    ...(withClient ? [{ header: "Client / business", width: 26, wrap: true }] : []),
    { header: "Name", width: 24, bold: true }, ...(walkIn ? [{ header: "Phone", width: 15 }] : []), { header: "Field / course", width: 20, wrap: true },
    { header: "Qty (pcs)", width: 9, format: XL.int }, { header: "Status", width: 13, align: "center" },
    { header: "Payment", width: 10, align: "center" }, { header: "Amount due", width: 13, format: XL.peso },
    { header: "Amount paid", width: 13, format: XL.peso }, { header: "Balance", width: 13, format: XL.peso, flag: (value) => value > 0 },
    { header: "Receipt no.", width: 14 }, { header: "GCash ref", width: 17 }, { header: "Notes", width: 26, wrap: true }
  ];
  const rows = people.map((person) => [
    ...(withClient ? [clientNameOf(person.clientId) || "Walk-in"] : []),
    person.name, ...(walkIn ? [person.phone] : []), person.course, person.quantity, statusLabel(person.status),
    person.payment, person.amountDue, person.amountPaid, balanceOf(person), person.receiptNo, person.gcashRef, person.notes
  ]);
  const totals = columns.map(() => "");
  const at = (header) => columns.findIndex((column) => column.header === header);
  totals[0] = "Total";
  totals[at("Qty (pcs)")] = pieces;
  totals[at("Amount due")] = money2(due);
  totals[at("Amount paid")] = money2(paid);
  totals[at("Balance")] = money2(balance);
  const details = client ? [
    ["Client", client.name],
    ["Type · status", `${safeType(client.type)} · ${client.status}`],
    ["Contact person", client.contact],
    ["Phone", client.phone],
    ["Email", client.email],
    ["Address", client.address],
    ["Pieces to make", client.quantity ? `${numberFormat.format(client.quantity)} pcs` : ""],
    ["Project amount", client.projectAmount ? `${peso.format(client.projectAmount)}  (collected ${peso.format(client.amountCollected || 0)}, remaining ${peso.format(projectRemaining(client))})` : ""],
    ["What we make", client.notes]
  ].filter(([, value]) => value) : null;
  return {
    name: walkIn ? "Walk-ins" : "People", title: walkIn ? "Walk-in customers" : client ? `People & orders — ${client.name}` : "People & orders", details, filterNote,
    figures: [["People", people.length, XL.int], ["Pieces", pieces, XL.int], ["Collected", money2(paid), XL.peso], ["Balance", money2(balance), XL.peso],
      ["GCash / Cash", `${people.filter((p) => p.payment === "GCash").length} / ${people.filter((p) => p.payment === "Cash").length}`]],
    columns, rows, totals
  };
}

// Short description of the filters in use, printed under the title.
function filterNoteFor(page) {
  const parts = [];
  const pick = (selector, all = "all") => { const el = $(selector); return el && el.value !== all ? el.options?.[el.selectedIndex]?.text || el.value : ""; };
  const search = (selector) => { const value = $(selector)?.value.trim(); return value ? `search "${value}"` : ""; };
  if (page === "clients") parts.push(activeClientType !== "all" ? TYPE_PLURALS[activeClientType] : "", pick("#client-status-filter"), search("#client-search"));
  if (page === "people") parts.push(activePeopleTab !== "all" ? PEOPLE_TABS.find((tab) => tab.id === activePeopleTab)?.label : "",
    pick("#all-people-course"), pick("#all-people-payment"), pick("#all-people-status"), search("#all-people-search"));
  if (page === "client") parts.push(activeCourse !== "all" ? activeCourse : "", pick("#people-payment-filter"), pick("#people-status-filter"), search("#people-search"));
  if (page === "sales") parts.push(activeSalesTab !== "all" ? (SALE_KINDS.find((kind) => kind.id === activeSalesTab)?.label || "") : "",
    pick("#sales-payment"), search("#sales-search"));
  const used = parts.filter(Boolean);
  return used.length ? `Filtered: ${used.join(", ")}` : "";
}

async function exportExcel() {
  const ExcelJS = window.ExcelJS;
  if (!ExcelJS) {
    showToast("Excel export couldn't load. Check your internet connection and reload the page.");
    return;
  }
  const note = filterNoteFor(currentPage);
  let reports;
  let filename;
  let message;
  if (currentPage === "clients") {
    reports = [clientsReport([...lastShown.clients].sort(byName), note)];
    filename = "hugger-clients";
    message = `Exported ${plural(lastShown.clients.length, "client")}.`;
  } else if (currentPage === "people") {
    const people = [...lastShown.people].sort((x, y) => x.name.localeCompare(y.name));
    reports = [peopleReport(people, { walkIn: true, filterNote: note })];
    filename = "hugger-walk-ins";
    message = `Exported ${plural(people.length, "walk-in customer")}.`;
  } else if (currentPage === "sales" && activeSalesView === "analysis") {
    reports = [analysisReport(lastShown.analysis, analysisPeriod)];
    filename = `hugger-sales-analysis-${analysisPeriod === "day" ? "daily" : `${analysisPeriod}ly`}`;
    message = `Exported the ${analysisPeriod === "day" ? "daily" : `${analysisPeriod}ly`} sales analysis.`;
  } else if (currentPage === "sales") {
    reports = [salesReport(lastShown.sales, note)];
    filename = "hugger-sales";
    message = `Exported ${plural(lastShown.sales.length, "sale")}.`;
  } else if (currentPage === "client") {
    const client = currentClient();
    if (!client) return showToast("This client could not be found.");
    reports = [peopleReport(sortPeople(lastShown.client), { client, filterNote: note })];
    filename = `hugger-people-${fileSlug(client.name)}`;
    message = `Exported ${plural(lastShown.client.length, "person", "people")} for ${client.name}.`;
  } else {
    reports = [clientsReport([...state.clients].sort(byName)), peopleReport(sortPeople(state.people)), salesReport(salesEntries())];
    filename = "hugger-all";
    message = "Exported everything: Clients, People and Sales sheets.";
  }
  try {
    const workbook = new ExcelJS.Workbook();
    describeWorkbook(workbook, reports.map((report) => report.title).join(", "));
    const logo = await logoBase64();
    const images = await brandImages(workbook, logo);
    for (const report of reports) addReportSheet(workbook, images, report);
    const bytes = await workbook.xlsx.writeBuffer();
    const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const saved = await saveFile(`${filename}-${todayStamp()}.xlsx`, blob);
    showToast(saved ? message : "The Excel file wasn't saved.");
  } catch (error) {
    console.error("Excel export failed.", error);
    showToast("Couldn't create the Excel file. Please try again.");
  }
}

// ---- Invoices: one Excel invoice per client, for collecting what they still owe ----
// What gets billed: the client's project amount (less amount collected), or, when no project amount
// is set, each person's order under the client (less what they've paid).
// What an invoice bills:
//  - items: the client's project amount (when set), as one line;
//  - people: every person under the client with their order, amount due, paid and balance;
//  - clientPaid: the client's own "Amount collected" (added to the people's payments).
// With no project amount, the people's amounts due are what's billed.
function invoiceFor(client) {
  const exact = (total, qty) => qty > 0 && Math.round(total * 100) % qty === 0;
  // Every person under the client is listed, even before an amount is entered
  const people = [...peopleOf(client.id)]
    .sort((x, y) => x.course.localeCompare(y.course) || x.name.localeCompare(y.name))
    .map((person) => ({
      name: person.name,
      detail: [
        person.course,
        `${numberFormat.format(person.quantity)} pcs`,
        person.notes,
        person.amountPaid > 0 ? `Paid by ${person.payment}${person.receiptNo ? `, receipt #${person.receiptNo}` : ""}${person.payment === "GCash" && person.gcashRef ? `, ref. ${person.gcashRef}` : ""}` : "",
        statusLabel(person.status)
      ].filter(Boolean).join(" · "),
      due: person.amountDue, paid: person.amountPaid
    }));
  const items = [];
  if (client.projectAmount > 0) {
    const qty = client.quantity || 0;
    const perPiece = exact(client.projectAmount, qty);
    items.push({
      description: client.notes || "Tailoring project",
      detail: [`${safeType(client.type)} project`, qty && !perPiece ? `${numberFormat.format(qty)} pcs` : ""].filter(Boolean).join(" · "),
      qty: perPiece ? qty : 1, unit: perPiece ? "pcs" : "lot",
      price: perPiece ? money2(client.projectAmount / qty) : client.projectAmount
    });
  }
  const clientPaid = client.projectAmount > 0 ? client.amountCollected || 0 : 0;
  const peopleDue = money2(people.reduce((sum, p) => sum + p.due, 0));
  const peoplePaid = money2(people.reduce((sum, p) => sum + p.paid, 0));
  // With a project amount: the people's orders are part of the project, so they're taken off it,
  // then what the client paid. Without one: the people's orders minus what they paid.
  const total = items.length ? client.projectAmount : peopleDue;
  const due = Math.max(0, money2(items.length ? total - peopleDue - clientPaid : peopleDue - peoplePaid));
  return {
    source: items.length ? "Project amount" : plural(people.length, "person's order", "people's orders"),
    items, people, clientPaid, total, peopleDue, peoplePaid, due
  };
}

let invoiceClientId = "";
let invoiceNumber = "";   // made automatically: INV-<date>-<client initials>-<time>
const dateInput = (date) => `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
function openInvoiceDialog(client) {
  const invoice = invoiceFor(client);
  if (!invoice.items.length && !invoice.people.length) {
    showToast("Nothing to bill yet: add a project amount with Edit client, or amounts for this client's people.");
    return;
  }
  invoiceClientId = client.id;
  const { total, due } = invoice;
  const today = new Date();
  const initials = client.name.split(/\s+/).filter((w) => /^[A-Za-z0-9]/.test(w)).map((w) => w[0].toUpperCase()).join("").slice(0, 4) || "CL";
  const time = `${String(today.getHours()).padStart(2, "0")}${String(today.getMinutes()).padStart(2, "0")}`;
  invoiceNumber = `INV-${dateInput(today).replace(/-/g, "")}-${initials}-${time}`;
  $("#invoice-client-name").textContent = client.name;
  $("#invoice-date").value = dateInput(today);
  $("#invoice-notes").value = "";
  $("#invoice-error").hidden = true;
  $("#invoice-preview").innerHTML = `
    <div><span>Billed from</span><strong>${escapeHtml(invoice.source)}</strong></div>
    <div><span>${invoice.items.length ? "Project" : "Total"}</span><strong>${peso.format(total)}</strong></div>
    ${invoice.items.length
      ? `<div><span>Less people's orders</span><strong>${peso.format(invoice.peopleDue)}</strong></div>
         <div><span>Paid by client</span><strong>${peso.format(invoice.clientPaid)}</strong></div>`
      : `<div><span>Paid</span><strong>${peso.format(invoice.peoplePaid)}</strong></div>`}
    <div class="${due > 0 ? "owe" : "paid"}"><span>Balance due</span><strong>${peso.format(due)}</strong></div>`;
  $("#invoice-dialog").showModal();
  $("#invoice-date").focus();
}

async function handleInvoiceSubmit(event) {
  event.preventDefault();
  const client = state.clients.find((entry) => entry.id === invoiceClientId);
  const error = $("#invoice-error");
  const fail = (message) => { error.textContent = message; error.hidden = false; };
  if (!client) return fail("This client could not be found.");
  if (!window.ExcelJS) return fail("Excel export couldn't load. Check your internet connection and reload the page.");
  const number = invoiceNumber;
  const date = new Date(`${$("#invoice-date").value}T00:00:00`);
  if (Number.isNaN(date.getTime())) return fail("Enter the billing date.");
  const now = new Date();
  date.setHours(now.getHours(), now.getMinutes());   // printed as the invoice's date and time
  const { items, people, clientPaid } = invoiceFor(client);
  const button = $("#invoice-submit");
  button.disabled = true;
  try {
    const workbook = new ExcelJS.Workbook();
    describeWorkbook(workbook, `Billing statement — ${client.name}`);
    const images = await brandImages(workbook, await logoBase64());
    const { due } = addInvoiceSheet(workbook, images, {
      number, date,
      client: { name: client.name, contact: client.contact, address: client.address, phone: client.phone, email: client.email },
      items, people, clientPaid, notes: $("#invoice-notes").value.trim()
    });
    const blob = new Blob([await workbook.xlsx.writeBuffer()], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const stamp = `${dateInput(date).replace(/-/g, "")}-${String(date.getHours()).padStart(2, "0")}${String(date.getMinutes()).padStart(2, "0")}`;
    const saved = await saveFile(`billing-${fileSlug(client.name)}-${stamp}.xlsx`, blob);
    if (!saved) return fail("The billing file wasn't saved. Try again.");
    $("#invoice-dialog").close();
    showToast(`Billing for ${client.name} downloaded · balance due ${peso.format(due)}.`);
  } catch (err) {
    console.error("Billing export failed.", err);
    fail("Couldn't create the billing statement. Please try again.");
  } finally {
    button.disabled = false;
  }
}
// ---- Name list for a client (the list given to the client): one sheet per field / course ----
async function exportNameList(client) {
  if (!window.ExcelJS) return showToast("Excel export couldn't load. Check your internet connection and reload the page.");
  const people = [...peopleOf(client.id)].sort((a, b) => a.createdAt - b.createdAt);
  if (!people.length) return showToast("This client has no people yet. Add people first.");
  // Group by field / course (sheets in A–Z order, "Others" last)
  const groups = new Map();
  for (const person of people) {
    const key = person.course.trim() || "Others";
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(person.name);
  }
  const used = new Set();
  const sheetNameFor = (text) => {
    let base = text.replace(/[\[\]:*?\/\\]/g, "-").slice(0, 28) || "List";
    let name = base, n = 2;
    while (used.has(name.toLowerCase())) name = `${base.slice(0, 25)} (${n++})`;
    used.add(name.toLowerCase());
    return name;
  };
  try {
    const workbook = new ExcelJS.Workbook();
    describeWorkbook(workbook, `${client.name} — name list`);
    const images = await brandImages(workbook, await logoBase64());
    const ordered = [...groups].sort(([x], [y]) => (x === "Others") - (y === "Others") || x.localeCompare(y, undefined, { numeric: true }));
    for (const [group, names] of ordered) {
      addNameListSheet(workbook, images, { sheetName: sheetNameFor(group), title: client.name, group, names });
    }
    const blob = new Blob([await workbook.xlsx.writeBuffer()], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const saved = await saveFile(`${fileSlug(client.name)}-name-list-${todayStamp()}.xlsx`, blob);
    showToast(saved ? `Name list for ${client.name} downloaded: ${plural(people.length, "name")} in ${plural(groups.size, "group")}.` : "The Excel file wasn't saved.");
  } catch (error) {
    console.error("Name list export failed.", error);
    showToast("Couldn't create the name list. Please try again.");
  }
}
$("#namelist-current-client").addEventListener("click", () => { const client = currentClient(); if (client) exportNameList(client); });

$("#invoice-form").addEventListener("submit", handleInvoiceSubmit);
$("#invoice-current-client").addEventListener("click", () => { const client = currentClient(); if (client) openInvoiceDialog(client); });
$("#sales-body").addEventListener("click", (event) => {
  const id = event.target.closest("[data-invoice-client]")?.dataset.invoiceClient;
  const client = id && state.clients.find((entry) => entry.id === id);
  if (client) openInvoiceDialog(client);
});

document.querySelectorAll("[data-open-client]").forEach((button) => button.addEventListener("click", () => openClientDialog()));
document.querySelectorAll("[data-close-dialog]").forEach((button) => button.addEventListener("click", () => button.closest("dialog").close()));
elements.clientForm.addEventListener("submit", handleClientSubmit);
$("#client-delete").addEventListener("click", handleClientDelete);
elements.clientSearch.addEventListener("input", renderClients);
elements.clientStatusFilter.addEventListener("change", renderClients);
elements.clientTabs.addEventListener("click", (event) => {
  const button = event.target.closest("[data-client-type]");
  if (!button) return;
  activeClientType = button.dataset.clientType;
  renderClients();
});
document.querySelectorAll("[data-export-excel]").forEach((button) => button.addEventListener("click", exportExcel));
$("#client-details-edit").addEventListener("click", () => {
  const client = state.clients.find((entry) => entry.id === clientDetailsId);
  $("#client-details-dialog").close();
  if (client) openClientDialog(client);
});
$("#client-details-open").addEventListener("click", () => $("#client-details-dialog").close());
elements.clientsBody.addEventListener("click", (event) => {
  const details = event.target.closest("[data-client-details]");
  if (details) {
    const client = state.clients.find((entry) => entry.id === details.dataset.clientDetails);
    if (client) openClientDetails(client);
    return;
  }
  const button = event.target.closest("[data-edit-client]");
  const client = button && state.clients.find((entry) => entry.id === button.dataset.editClient);
  if (client) openClientDialog(client);
});
elements.personForm.addEventListener("submit", handlePersonSubmit);
for (const id of ["#client-project", "#client-collected"]) $(id).addEventListener("input", updateProjectLine);
elements.personForm.addEventListener("input", updatePaymentFields);
elements.personForm.addEventListener("change", updatePaymentFields);
$("#person-delete").addEventListener("click", handlePersonDelete);
document.querySelectorAll("[data-open-person]").forEach((button) => button.addEventListener("click", () => openPersonDialog()));
$("#edit-current-client").addEventListener("click", () => { const client = currentClient(); if (client) openClientDialog(client); });
for (const body of [$("#people-body"), $("#all-people-body"), $("#sales-body")]) {
  body.addEventListener("click", (event) => {
    const details = event.target.closest("[data-pay-details]");
    if (details) {
      const person = state.people.find((entry) => entry.id === details.dataset.payDetails);
      if (person) openPaymentDetails(person);
      return;
    }
    const button = event.target.closest("[data-edit-person]");
    const person = button && state.people.find((entry) => entry.id === button.dataset.editPerson);
    if (person) openPersonDialog(person);
  });
}
$("#person-client").addEventListener("change", updatePersonDialogClient);
$("#all-people-tabs").addEventListener("click", (event) => {
  const button = event.target.closest("[data-people-tab]");
  if (!button) return;
  activePeopleTab = button.dataset.peopleTab;
  renderPeoplePage();
});
$("#all-people-search").addEventListener("input", renderPeoplePage);
$("#sales-tabs").addEventListener("click", (event) => {
  const button = event.target.closest("[data-sales-tab]");
  if (!button) return;
  activeSalesTab = button.dataset.salesTab;
  renderSalesPage();
});
$("#sales-search").addEventListener("input", renderSalesPage);
document.querySelectorAll("[data-sales-view]").forEach((tab) => tab.addEventListener("click", () => setSalesView(tab.dataset.salesView)));
$("#analysis-periods").addEventListener("click", (event) => {
  const button = event.target.closest("[data-period]");
  if (!button) return;
  analysisPeriod = button.dataset.period;
  renderSalesAnalysis();
});
// Tooltips and resizing for the analysis chart
{
  const board = $(".analysis-board");
  const tipBox = $("#chart-tip");
  board.addEventListener("pointermove", (event) => {
    const target = event.target.closest("[data-tip]");
    if (!target) { tipBox.hidden = true; return; }
    let lines;
    try { lines = JSON.parse(target.dataset.tip); } catch { return; }
    tipBox.innerHTML = `<strong>${escapeHtml(lines[0])}</strong>${lines.slice(1).map((line) => `<div>${escapeHtml(line)}</div>`).join("")}`;
    tipBox.hidden = false;
    tipBox.style.left = `${Math.min(window.innerWidth - tipBox.offsetWidth - 8, Math.max(8, event.clientX + 14))}px`;
    tipBox.style.top = `${event.clientY - tipBox.offsetHeight - 12 < 8 ? event.clientY + 16 : event.clientY - tipBox.offsetHeight - 12}px`;
  });
  board.addEventListener("pointerleave", () => { tipBox.hidden = true; });
  new ResizeObserver(() => renderSalesAnalysis()).observe($("#analysis-chart"));
}
$("#sales-payment").addEventListener("change", renderSalesPage);
for (const id of ["#all-people-course", "#all-people-payment", "#all-people-status"]) $(id).addEventListener("change", renderPeoplePage);
$("#people-status-filter").addEventListener("change", renderClientPage);
$("#course-tabs").addEventListener("click", (event) => {
  const button = event.target.closest("[data-course]");
  if (!button) return;
  activeCourse = button.dataset.course;
  renderClientPage();
});
$("#people-search").addEventListener("input", renderClientPage);
$("#people-payment-filter").addEventListener("change", renderClientPage);
window.addEventListener("hashchange", showPage);
document.addEventListener("keydown", (event) => {
  if (event.key === "/" && !document.querySelector("dialog[open]") &&
    !["INPUT", "SELECT", "TEXTAREA"].includes(document.activeElement.tagName)) {
    event.preventDefault();
    $("#global-search").focus();
  }
});
$("#booking-calendar")?.addEventListener("click", (event) => {
  const step = event.target.closest("[data-cal]")?.dataset.cal;
  const day = event.target.closest("[data-day]")?.dataset.day;
  const filter = event.target.closest("[data-filter]")?.dataset.filter;
  if (step !== undefined) {
    calendarOffset = step === "0" ? 0 : calendarOffset + Number(step);
    if (step === "0") calendarDay = todayKey();
  } else if (day) {
    calendarDay = day;
    const [y, m] = day.split("-").map(Number);
    const t = manilaToday();
    calendarOffset = (y - t.year) * 12 + (m - 1 - t.month);
    // All of that day's transactions in their own tab. Opened without "noopener" so the
    // new tab inherits this tab's unlocked session (sessionStorage is copied).
    const tab = window.open(`day.html?d=${encodeURIComponent(day)}`, "_blank");
    if (!tab) showToast("Your browser blocked the new tab. Allow pop-ups for this site to open a day in its own tab.");
  } else if (filter) {
    if (calendarFilters.has(filter)) calendarFilters.delete(filter); else calendarFilters.add(filter);
  } else return;
  renderBookingCalendar();
});
$(".booking-day")?.addEventListener("click", (event) => {
  const bookingId = event.target.closest("[data-edit-booking]")?.dataset.editBooking;
  const personId = event.target.closest("[data-pay-details]")?.dataset.payDetails;
  if (bookingId) { const booking = state.bookings.find((entry) => entry.id === bookingId); if (booking) openBookingDialog(booking); }
  else if (personId) { const person = state.people.find((entry) => entry.id === personId); if (person) openPaymentDetails(person); }
});
$("#add-booking")?.addEventListener("click", () => openBookingDialog(null));
$("#booking-form")?.addEventListener("submit", handleBookingSubmit);
$("#booking-delete")?.addEventListener("click", handleBookingDelete);
$("#reauth-form")?.addEventListener("submit", handleReauth);
$("#reauth-pin")?.addEventListener("input", (event) => {
  event.target.value = event.target.value.replace(/\D/g, "").slice(0, 6);
  if (event.target.value.length === 6) $("#reauth-form").requestSubmit();
});
$("#offline-banner-button")?.addEventListener("click", askPinToSync);
if ("serviceWorker" in navigator && location.protocol !== "file:") navigator.serviceWorker.register("sw.js").catch(() => {});
if (elements.loginDialog) {
  elements.loginDialog.addEventListener("cancel", (event) => event.preventDefault());
  $("#login-form").addEventListener("submit", handleLogin);
  $("#login-pin").addEventListener("input", (event) => {
    event.target.value = event.target.value.replace(/\D/g, "").slice(0, 6);
    if (event.target.value.length === 6) $("#login-form").requestSubmit();
  });
}
// Search pill in the header: types into the current page's own search box.
const PAGE_SEARCH = { clients: "#client-search", client: "#people-search", people: "#all-people-search", sales: "#sales-search" };
function syncGlobalSearch(page) {
  const input = $("#global-search");
  if (!input) return;
  const target = PAGE_SEARCH[currentPage] && $(PAGE_SEARCH[currentPage]);
  input.placeholder = page?.search || (currentPage === "client" ? "Search people..." : "Search here...");
  input.value = target ? target.value : "";
}
$("#global-search").addEventListener("input", (event) => {
  const target = PAGE_SEARCH[currentPage] && $(PAGE_SEARCH[currentPage]);
  if (!target) return;
  target.value = event.target.value;
  target.dispatchEvent(new Event("input", { bubbles: true }));
});
$("#global-search").addEventListener("keydown", (event) => {
  if (event.key !== "Enter" || PAGE_SEARCH[currentPage]) return;
  const query = event.target.value;
  window.location.hash = "people";
  window.setTimeout(() => {
    $("#all-people-search").value = query;
    $("#global-search").value = query;
    renderPeoplePage();
  });
});

// Lock: sign out and go back to the PIN page.
function lockNow() {
  try { sessionStorage.removeItem("hugger-unlocked"); } catch {}
  saveOfflineCopy();
  const leave = () => window.location.replace("index.html");
  window.setTimeout(leave, 3000); // don't wait forever for the server when offline
  Promise.resolve(sb?.auth.signOut({ scope: "local" })).catch(() => {}).finally(leave);
}
$("#lock-button").addEventListener("click", lockNow);

// Auto-lock: no taps, clicks or typing for HUGGER_IDLE_LOCK_MINUTES → back to the PIN page.
if (useSupabase) {
  const idleMs = (Number(window.HUGGER_IDLE_LOCK_MINUTES) || 15) * 60 * 1000;
  let lastActive = Date.now();
  for (const type of ["pointerdown", "keydown", "wheel", "touchstart"]) {
    window.addEventListener(type, () => { lastActive = Date.now(); }, { passive: true, capture: true });
  }
  // Checked on a timer and when the tab comes back, so a sleeping laptop also locks.
  const checkIdle = async () => {
    if (!appStarted || Date.now() - lastActive < idleMs) return;
    lockNow();
  };
  window.setInterval(checkIdle, 30 * 1000);
  document.addEventListener("visibilitychange", () => { if (!document.hidden) checkIdle(); });
}

// Small bridge so website.js (online orders & products) can reuse the app's
// Supabase session, toasts and People records.
window.HuggerApp = {
  signedIn: false,
  get sb() { return sb; },
  get state() { return state; },
  get mode() { return mode; },
  showToast, escapeHtml, peso, numberFormat, newId, normalizePerson, replaceById, addActivity, persist, render
};

showPage();
$("#footer-year").textContent = new Date().getFullYear();
setSyncNote(mode);
setupChartTooltips();
render();
if (inWebApp) connectCloud();
else if (!useSupabase) window.setTimeout(hideSplash, 300);
else if (useSupabase) connectSupabase();
}
