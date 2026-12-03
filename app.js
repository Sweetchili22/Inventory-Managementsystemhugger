"use strict";
{
const STORAGE_KEY = "hugger-tailoring-inventory-v1";
// Excel report layout and business details (letterhead) live in excel-report.js.
const { BUSINESS, XL, addReportSheet, addInvoiceSheet, describeWorkbook, brandImages } = window.HuggerExcel;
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
  itemDialog: $("#item-dialog"), itemForm: $("#item-form"),
  adjustDialog: $("#adjust-dialog"), adjustForm: $("#adjust-form"),
  clientDialog: $("#client-dialog"), clientForm: $("#client-form"),
  inventoryBody: $("#inventory-body"), emptyState: $("#empty-state"),
  search: $("#search-input"), categoryFilter: $("#category-filter"),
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
    gcashRef: String(person.gcashRef ?? ""), receiptNo: String(person.receiptNo ?? ""), notes: String(person.notes ?? ""),
    createdAt: number(person.createdAt, Date.now())
  };
}
const GARMENT_STATUSES = ["Received", "Pending", "Not received"];
const statusKey = (status) => status === "Received" ? "received" : status === "Not received" ? "not-received" : "pending";
const statusPill = (person) => `<span class="garment-pill garment-${statusKey(person.status)}">${escapeHtml(person.status)}</span>`;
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
  activity: []
});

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
      activity: parsed.activity.slice(0, ACTIVITY_LIMIT)
    };
  } catch (error) {
    console.error("Could not load saved inventory.", error);
    window.setTimeout(() => showToast("Couldn't read saved inventory; showing starter data. Check browser storage and reload to try again."));
    return cloneSeeds();
  }
}

let state = mode === "local" ? loadLocalState() : { items: [], clients: [], people: [], activity: [] };
let activeFilter = "all";
const lastShown = { inventory: [], clients: [], people: [], client: [], activity: [], sales: [], analysis: [] };
let activeClientType = "all";
let movementDirection = "in";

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
    activity: () => {
      const { text, type, at } = state.activity[0];
      return supabaseCall(sb.from("activity").insert({ text, type, at }));
    }
  }
};

// Saves the current change plus its newest activity entry.
async function persist(ops) {
  if (mode === "local") return saveLocalState();
  const writer = writers[mode];
  if (!writer) {
    showToast("Still connecting to your saved data. Try again in a moment.");
    return false;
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
  people: (rows) => rows.map((row) => normalizePerson({
    id: toText(row.id), clientId: toText(row.client_id), name: toText(row.name), course: row.course, size: row.size,
    quantity: row.quantity, unit: row.unit, measurements: row.measurements, payment: row.payment_method,
    amountDue: row.amount_due, amountPaid: row.amount_paid, gcashRef: row.gcash_ref, receiptNo: row.receipt_no, notes: row.notes, createdAt: row.created_at,
    status: row.status
  })).filter(isValidPerson)
};
// JS record → Supabase columns, for tables whose names differ.
const toRows = {
  clients: ({ projectAmount, amountCollected, ...rest }) => ({ ...rest, project_amount: projectAmount || 0, amount_collected: amountCollected || 0 }),
  people: (person) => ({
    id: person.id, client_id: person.clientId || null, name: person.name, course: person.course, size: person.size,
    quantity: person.quantity, unit: person.unit, measurements: person.measurements, payment_method: person.payment,
    amount_due: person.amountDue, amount_paid: person.amountPaid, gcash_ref: person.gcashRef, receipt_no: person.receiptNo, notes: person.notes, created_at: person.createdAt, status: person.status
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
  try {
    await Promise.all(["items", "clients", "activity"].map(refreshTable));
    // People is newer: if its table isn't set up yet, keep the rest of the app working.
    await refreshTable("people").catch((error) => {
      console.warn("People table not available yet.", error);
      state.people = [];
      if (!refreshAll.warned) showToast("To save people, run npm run db:setup once (adds the People table).");
      refreshAll.warned = true;
    });
    if (mode === "connecting") mode = "supabase";
    setSyncNote("supabase");
  } catch (error) {
    console.error("Could not load data from Supabase.", error);
    setSyncNote("slow");
    showToast(`Couldn't load data from Supabase: ${error.message || "check your connection"}`);
  }
  render();
}

const refreshTimers = {};
function scheduleRefresh(table) {
  window.clearTimeout(refreshTimers[table]);
  refreshTimers[table] = window.setTimeout(async () => {
    try {
      await refreshTable(table);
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
  const low = state.items.filter(isLowStock).length;
  const owed = state.people.reduce((sum, person) => sum + balanceOf(person), 0);
  const notes = [low ? `${plural(low, "material")} running low` : "", owed ? `${peso.format(owed)} still to collect` : ""].filter(Boolean);
  window.setTimeout(() => showToast(`Welcome back to Hugger Tailoring ’76.${notes.length ? ` ${notes.join(" · ")}.` : ""}`), 500);
}
window.setTimeout(hideSplash, 9000); // never leave the loading screen up if the network is slow

// ---- 6-digit PIN lock ----
// The PIN is the password of one shared staff account in Supabase (HUGGER_STAFF_EMAIL in supabase-config.js),
// so the data itself is locked: without the PIN, Supabase returns nothing.
let supabaseStarted = false;
async function onSignedIn() {
  if (supabaseStarted) return;
  supabaseStarted = true;
  if (elements.loginDialog?.open) elements.loginDialog.close();
  document.body.classList.remove("locked");
  $("#lock-button").hidden = false;
  await refreshAll();
  hideSplash();
  const channel = sb.channel("hugger-changes");
  for (const table of ["items", "clients", "activity", "people"]) {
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

async function connectSupabase() {
  setSyncNote("connecting");
  sb = window.supabase.createClient(window.SUPABASE_URL, window.SUPABASE_PUBLISHABLE_KEY, window.HUGGER_AUTH);
  sb.auth.onAuthStateChange((event, session) => {
    if (event === "SIGNED_OUT") window.location.replace("index.html");
    else if (session) window.setTimeout(onSignedIn);
  });
  const { data } = await sb.auth.getSession();
  if (data.session) onSignedIn();
  else showLogin();
}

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
    offline: "Online storage unavailable · saved on this device"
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

const isLowStock = (item) => item.quantity <= item.minimum;
const safeType = (type) => CLIENT_TYPES.includes(type) ? type : "Other";

function updateCategories() {
  const selected = elements.categoryFilter.value;
  const categories = [...new Set(state.items.map((item) => item.category))].sort((a, b) => a.localeCompare(b));
  elements.categoryFilter.innerHTML = '<option value="all">All categories</option>' +
    categories.map((category) => `<option value="${escapeHtml(category)}">${escapeHtml(category)}</option>`).join("");
  elements.categoryFilter.value = categories.includes(selected) ? selected : "all";
}

function updateStats() {
  const lowCount = state.items.filter(isLowStock).length;
  const value = state.items.reduce((total, item) => total + item.quantity * item.cost, 0);
  const active = state.clients.filter((client) => client.status === "Active");
  const count = (type) => active.filter((client) => safeType(client.type) === type).length;
  const hospitals = count("Hospital");
  const schools = count("School");
  const collected = state.people.reduce((sum, person) => sum + person.amountPaid, 0);
  const owed = state.people.reduce((sum, person) => sum + balanceOf(person), 0);
  $("#stat-collected").textContent = currency.format(collected);
  $("#stat-owed").textContent = currency.format(owed);
  $("#stat-items").textContent = numberFormat.format(state.items.length);
  $("#stat-value").textContent = currency.format(value);
  $("#stat-low").textContent = numberFormat.format(lowCount);
  $("#stat-clients").textContent = numberFormat.format(active.length);
  $("#stat-clients-foot").textContent = active.length
    ? `${hospitals} ${hospitals === 1 ? "hospital" : "hospitals"} · ${schools} ${schools === 1 ? "school" : "schools"} · ${active.length - hospitals - schools} other`
    : "Hospitals, schools & more";
  $("#nav-item-count").textContent = numberFormat.format(state.items.length);
  $("#nav-client-count").textContent = numberFormat.format(state.clients.length);
  $("#nav-people-count").textContent = numberFormat.format(walkIns().length);
  $("#nav-sales-count").textContent = numberFormat.format(salesEntries().length);
  $("#all-count").textContent = numberFormat.format(state.items.length);
  $("#low-count").textContent = numberFormat.format(lowCount);
  $("#notification-dot").hidden = lowCount === 0;
}

function getVisibleItems() {
  const query = elements.search.value.trim().toLocaleLowerCase();
  const category = elements.categoryFilter.value;
  return state.items.filter((item) => {
    const searchable = [item.name, item.variant, item.category, item.location].join(" ").toLocaleLowerCase();
    return (activeFilter !== "low" || isLowStock(item)) &&
      (category === "all" || item.category === category) && (!query || searchable.includes(query));
  }).sort((a, b) => a.name.localeCompare(b.name));
}

function renderInventory() {
  const items = getVisibleItems();
  lastShown.inventory = items;
  elements.inventoryBody.innerHTML = items.map((item, index) => {
    const low = isLowStock(item);
    const max = Math.max(item.minimum * 2, item.quantity, 1);
    const meterWidth = Math.min(100, item.quantity / max * 100);
    const swatch = swatches[index % swatches.length];
    return `<tr>
      <td><div class="material-cell"><span class="material-swatch" style="background:${swatch}">${escapeHtml(item.name.slice(0, 1).toUpperCase())}</span><span class="material-copy"><strong>${escapeHtml(item.name)}</strong><span>${escapeHtml(item.variant || item.category)}</span></span></div></td>
      <td><span class="category-pill">${escapeHtml(item.category)}</span></td>
      <td class="location-cell">${escapeHtml(item.location || "—")}</td>
      <td><span class="stock-value">${numberFormat.format(item.quantity)} <small>${escapeHtml(item.unit)}</small></span><div class="stock-meter${low ? " low" : ""}"><span style="width:${meterWidth}%"></span></div></td>
      <td>${currency.format(item.cost)}</td>
      <td><span class="status-pill ${low ? "status-low" : "status-in-stock"}">${low ? "Running low" : "In stock"}</span></td>
      <td><div class="row-actions"><button class="row-action" type="button" data-adjust="${escapeHtml(item.id)}" aria-label="Adjust stock for ${escapeHtml(item.name)}" title="Receive or use stock"><svg class="btn-icon" viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M7 4v16M3.5 7.5 7 4l3.5 3.5M17 20V4M13.5 16.5 17 20l3.5-3.5"/></svg> Stock</button><button class="row-action edit-action" type="button" data-edit="${escapeHtml(item.id)}" aria-label="Edit ${escapeHtml(item.name)}" title="Edit material"><svg class="btn-icon" viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg></button></div></td>
    </tr>`;
  }).join("");
  elements.emptyState.hidden = items.length > 0 || mode === "connecting";
  $("#table-count").textContent = mode === "connecting" ? "Loading materials…" : items.length === state.items.length
    ? `Showing ${numberFormat.format(items.length)} ${items.length === 1 ? "material" : "materials"}`
    : `Showing ${numberFormat.format(items.length)} of ${numberFormat.format(state.items.length)} materials`;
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
      <td class="to-make-cell">${client.quantity ? `<strong>${numberFormat.format(client.quantity)}</strong> <small>pcs</small>` : '<span class="muted-dash">—</span>'}</td>
      <td>${projectCell(client)}</td>
      <td><div class="contact-cell"><strong>${escapeHtml(client.contact || "—")}</strong><span>${escapeHtml(client.address)}</span></div></td>
      <td><div class="contact-cell"><strong>${escapeHtml(client.phone || "—")}</strong><span>${escapeHtml(client.email)}</span></div></td>
      <td><span class="status-pill ${statusClass}">${escapeHtml(client.status)}</span></td>
      <td><div class="row-actions"><a class="row-action" href="${clientHref(client.id)}" title="People, orders and payments">People <b>${numberFormat.format(peopleOf(client.id).length)}</b></a><button class="row-action edit-action" type="button" data-edit-client="${escapeHtml(client.id)}" aria-label="Edit ${escapeHtml(client.name)}" title="Edit client"><svg class="btn-icon" viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg></button></div></td>
    </tr>`;
  }).join("");
  elements.clientsEmpty.hidden = clients.length > 0 || mode === "connecting";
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
  const entries = state.activity.slice(0, 5);
  const icons = { out: "↓", add: "+", client: "◉" };
  elements.activityList.innerHTML = entries.length ? entries.map((entry) => {
    const klass = entry.type === "out" ? "out" : entry.type === "add" || entry.type === "client" ? "add" : "";
    return `<div class="activity-entry"><span class="activity-icon ${klass}" aria-hidden="true">${icons[entry.type] || "↑"}</span><div class="activity-copy">${escapeHtml(entry.text)}</div><time class="activity-time" datetime="${new Date(entry.at).toISOString()}">${formatTime(entry.at)}</time></div>`;
  }).join("") : '<div class="activity-empty">Your material and client updates will show up here.</div>';
  renderMovementChart();
  renderActivityLog();
}

// ---- Stock activity page: the full log, grouped by day ----
const ACTIVITY_FILTERS = [
  { id: "all", label: "All", test: () => true },
  { id: "in", label: "Received", test: (entry) => entry.type === "in" },
  { id: "out", label: "Used", test: (entry) => entry.type === "out" },
  { id: "materials", label: "Material changes", test: (entry) => entry.type === "add" || entry.type === "edit" },
  { id: "client", label: "Clients", test: (entry) => entry.type === "client" }
];
let activeActivityFilter = "all";

function renderActivityLog() {
  const log = $("#activity-log");
  if (!log) return;
  const filter = ACTIVITY_FILTERS.find((item) => item.id === activeActivityFilter) || ACTIVITY_FILTERS[0];
  $("#activity-tabs").innerHTML = ACTIVITY_FILTERS.map((item) =>
    `<button class="filter-tab${item === filter ? " active" : ""}" aria-pressed="${item === filter}" type="button" data-activity-filter="${item.id}">${item.label} <span>${numberFormat.format(state.activity.filter(item.test).length)}</span></button>`).join("");
  const entries = state.activity.filter(filter.test);
  lastShown.activity = entries;
  const icons = { out: "↓", add: "+", client: "◉", edit: "✎" };
  let lastDay = "";
  log.innerHTML = entries.length ? entries.map((entry) => {
    const date = new Date(entry.at);
    const day = date.toLocaleDateString(LOCALE, { weekday: "long", month: "long", day: "numeric", year: "numeric" });
    const heading = day === lastDay ? "" : `<div class="activity-day">${date.toDateString() === new Date().toDateString() ? "Today" : escapeHtml(day)}</div>`;
    lastDay = day;
    const klass = entry.type === "out" ? "out" : entry.type === "add" || entry.type === "client" ? "add" : "";
    return `${heading}<div class="activity-entry"><span class="activity-icon ${klass}" aria-hidden="true">${icons[entry.type] || "↑"}</span><div class="activity-copy">${escapeHtml(entry.text)}</div><time class="activity-time" datetime="${date.toISOString()}">${date.toLocaleTimeString(LOCALE, { hour: "numeric", minute: "2-digit" })}</time></div>`;
  }).join("") : `<div class="activity-empty">${state.activity.length ? "Nothing matches this filter yet." : "Your material and client updates will show up here."}</div>`;
  $("#activity-count").textContent = entries.length === state.activity.length ? plural(entries.length, "entry", "entries")
    : `${plural(entries.length, "entry", "entries")} of ${numberFormat.format(state.activity.length)}`;
}

// ---- Pages: each sidebar tab is its own page at #overview, #inventory, #clients, #activity ----
const PAGES = {
  overview: { title: "Overview", heading: "Hugger Tailoring ’76", eyebrow: "Welcome back", subtitle: "Payments, stock and clients at a glance.", search: "Search people..." },
  inventory: { title: "Inventory", eyebrow: "Workroom stock", subtitle: "Every fabric, thread and notion, with what's running low.", search: "Search materials..." },
  clients: { title: "Clients", eyebrow: "Who we sew for", subtitle: "Hospitals, schools and the other teams we dress.", search: "Search clients..." },
  people: { title: "Walk-in", eyebrow: "Walk-in customers", subtitle: "Walk-in orders and payments, kept separate from client projects.", search: "Search walk-ins..." },
  sales: { title: "Sales", eyebrow: "Walk-ins & clients", subtitle: "Every sale in one place, kept in separate sections for walk-in customers and client projects.", search: "Search sales..." },
  activity: { title: "Stock activity", eyebrow: "Live log", subtitle: "Every delivery, usage and change, newest first.", search: "Search people..." },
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
  if (currentPage === "overview") renderMovementChart();
  if (currentPage === "client") renderClientPage();
  if (currentPage === "people") renderPeoplePage();
  if (currentPage === "sales") { renderSalesPage(); renderSalesAnalysis(); }
  updatePersonButtons();
  const exportLabel = { overview: "Export all (Excel)", inventory: "Export materials", clients: "Export clients", people: "Export walk-ins", sales: "Export sales", client: "Export people", activity: "Export activity" }[currentPage] || "Export Excel";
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

function renderValueChart() {
  const groups = new Map();
  for (const item of state.items) {
    const group = groups.get(item.category) || { value: 0, count: 0 };
    group.value += item.quantity * item.cost;
    group.count += 1;
    groups.set(item.category, group);
  }
  const rows = [...groups].map(([name, group]) => ({ name, ...group })).sort((a, b) => b.value - a.value);
  const total = rows.reduce((sum, row) => sum + row.value, 0);
  const max = rows[0]?.value || 1;
  $("#value-title").textContent = !rows.length ? "No materials yet"
    : `${rows[0].name} holds ${percent(rows[0].value, total)} of your ${currency.format(total)} stock`;
  $("#value-chart").innerHTML = rows.length ? rows.map((row) => `
    <div class="hbar-row" data-tip="${tip(row.name, `${currency.format(row.value)} · ${percent(row.value, total)} of stock value`, plural(row.count, "material"))}">
      <span class="hbar-label">${escapeHtml(row.name)}<small>${row.count}</small></span>
      <span class="hbar-track"><span class="hbar-fill" style="width:${row.value / max * 100}%"></span></span>
      <span class="hbar-value">${currency.format(row.value)}</span>
    </div>`).join("") : '<div class="chart-empty">Add materials to see where your money sits.</div>';
  $("#value-table").innerHTML = tableHtml(["Category", "Materials", "Stock value", "Share"],
    rows.map((row) => [row.name, row.count, currency.format(row.value), percent(row.value, total)]), [1, 2, 3]);
}

function renderCoverChart() {
  const rows = state.items.map((item) => ({ item, ratio: item.minimum > 0 ? item.quantity / item.minimum : null }))
    .sort((a, b) => (a.ratio ?? Infinity) - (b.ratio ?? Infinity) || a.item.name.localeCompare(b.item.name));
  const lowCount = state.items.filter(isLowStock).length;
  const shown = rows.slice(0, 8);
  $("#cover-title").textContent = !rows.length ? "No materials yet"
    : lowCount ? `${plural(lowCount, "material")} at or below minimum` : "Every material is above its minimum";
  $("#cover-chart").innerHTML = rows.length ? shown.map(({ item, ratio }) => {
    const low = isLowStock(item);
    const width = ratio === null ? 100 : Math.min(ratio / 2, 1) * 100;
    const reorder = Math.max(0, Math.round((item.minimum * 2 - item.quantity) * 100) / 100);
    const advice = ratio === null ? "No minimum set"
      : low ? `Order about ${numberFormat.format(reorder)} ${item.unit} to reach 2× minimum`
      : `${numberFormat.format(Math.round(ratio * 10) / 10)}× the minimum`;
    return `<div class="hbar-row" data-tip="${tip(item.name, `${numberFormat.format(item.quantity)} ${item.unit} in stock · minimum ${numberFormat.format(item.minimum)}`, advice)}">
      <span class="hbar-label">${escapeHtml(item.name)}</span>
      <span class="hbar-track"><span class="hbar-fill${low ? " low" : ""}" style="width:${width}%"></span>${ratio === null ? "" : '<span class="hbar-min"></span>'}</span>
      <span class="hbar-value">${numberFormat.format(item.quantity)}<small> / ${numberFormat.format(item.minimum)} ${escapeHtml(item.unit)}</small>${low ? '<span class="low-flag">▲ Low</span>' : ""}</span>
    </div>`;
  }).join("") + (rows.length > shown.length ? `<p class="chart-more">+ ${plural(rows.length - shown.length, "more material")} with healthy stock · see the full list in the table</p>` : "")
    : '<div class="chart-empty">Add materials and a minimum stock level to track cover.</div>';
  $("#cover-table").innerHTML = tableHtml(["Material", "In stock", "Minimum", "Cover", "Status"],
    rows.map(({ item, ratio }) => [item.name, `${numberFormat.format(item.quantity)} ${item.unit}`, `${numberFormat.format(item.minimum)} ${item.unit}`,
      ratio === null ? "—" : `${numberFormat.format(Math.round(ratio * 10) / 10)}×`, isLowStock(item) ? "Running low" : "In stock"]), [1, 2, 3]);
}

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

// Receipts and usages per day for the last 14 days, as grouped columns.
function movementDays() {
  const days = [];
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  for (let offset = 13; offset >= 0; offset -= 1) {
    const day = new Date(today);
    day.setDate(today.getDate() - offset);
    days.push({ date: day, received: 0, used: 0 });
  }
  const first = days[0].date.getTime();
  for (const entry of state.activity) {
    if (entry.at < first) continue;
    const kind = entry.type === "in" && entry.text.startsWith("Received ") ? "received"
      : entry.type === "out" && entry.text.startsWith("Used ") ? "used" : null;
    if (!kind) continue;
    const day = days[Math.floor((entry.at - first) / 86400000)];
    if (day) day[kind] += 1;
  }
  return days;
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

function renderMovementChart() {
  const box = $("#movement-chart");
  if (!box) return;
  const days = movementDays();
  const received = days.reduce((sum, day) => sum + day.received, 0);
  const used = days.reduce((sum, day) => sum + day.used, 0);
  $("#movement-title").textContent = received + used
    ? `${plural(received, "delivery", "deliveries")} received and ${plural(used, "usage")} recorded`
    : "No stock movements in the last 14 days";
  const W = box.clientWidth || 600;
  const H = box.clientHeight || 190;
  const m = { top: 8, right: 4, bottom: 22, left: 26 };
  const plotW = W - m.left - m.right;
  const plotH = H - m.top - m.bottom;
  const yMax = niceMax(Math.max(...days.map((day) => Math.max(day.received, day.used))));
  const y = (value) => m.top + plotH - value / yMax * plotH;
  const band = plotW / days.length;
  const barW = Math.max(3, Math.min(14, (band - 8) / 2));
  const narrow = W < 520;
  const ticks = [0, yMax / 2, yMax];
  let svg = ticks.map((tick) => `<line x1="${m.left}" x2="${W - m.right}" y1="${y(tick)}" y2="${y(tick)}" stroke="var(--c-grid)" stroke-width="1"/>
    <text x="${m.left - 6}" y="${y(tick) + 3}" text-anchor="end">${numberFormat.format(tick)}</text>`).join("");
  days.forEach((day, index) => {
    const center = m.left + band * index + band / 2;
    const base = y(0);
    svg += `<path d="${columnPath(center - barW - 1, base, barW, base - y(day.received))}" fill="var(--c-received)"/>`;
    svg += `<path d="${columnPath(center + 1, base, barW, base - y(day.used))}" fill="var(--c-used)"/>`;
    const showLabel = !narrow || index % 2 === 1 || index === days.length - 1;
    if (showLabel) {
      const label = index === days.length - 1 ? "Today"
        : day.date.getDate() === 1 || index === 0 || (narrow && index === 1) ? day.date.toLocaleDateString(LOCALE, { month: "short", day: "numeric" })
        : String(day.date.getDate());
      svg += `<text x="${center}" y="${H - 6}" text-anchor="middle">${escapeHtml(label)}</text>`;
    }
    const dateLabel = day.date.toLocaleDateString(LOCALE, { weekday: "short", month: "short", day: "numeric" });
    svg += `<rect class="hit" x="${m.left + band * index}" y="${m.top}" width="${band}" height="${plotH}" rx="4" data-tip="${tip(dateLabel, `Received: ${day.received}`, `Used: ${day.used}`)}"/>`;
  });
  box.innerHTML = `<svg viewBox="0 0 ${W} ${H}" preserveAspectRatio="none">${svg}</svg>` +
    (received + used ? "" : '<p class="chart-overlay">Use <b>± Stock</b> on any material to record deliveries and usage. Each day\'s count shows up here.</p>');
  $("#movement-table").innerHTML = tableHtml(["Day", "Received", "Used"],
    days.map((day) => [day.date.toLocaleDateString(LOCALE, { weekday: "short", month: "short", day: "numeric" }), day.received, day.used]), [1, 2]);
}

// ---- Overview widgets (hero, mini bars, latest people, calendar, clients) ----
const initials = (name) => name.trim().split(/\s+/).slice(0, 2).map((part) => part[0] || "").join("").toUpperCase() || "?";

function renderMiniBars() {
  const box = $("#mini-bars");
  if (!box) return;
  const items = [...state.items].sort((a, b) => (a.quantity / Math.max(a.minimum, 1)) - (b.quantity / Math.max(b.minimum, 1))).slice(0, 7);
  if (!items.length) { box.innerHTML = '<p class="mini-empty">Add materials to see stock levels.</p>'; return; }
  box.innerHTML = items.map((item) => {
    const cover = item.minimum > 0 ? item.quantity / (item.minimum * 2) : 1;
    const height = Math.max(8, Math.min(1, cover) * 100);
    const low = isLowStock(item);
    const label = item.name.split(/\s+/)[0].slice(0, 8);
    const tip = `${item.name}: ${numberFormat.format(item.quantity)} ${item.unit} (minimum ${numberFormat.format(item.minimum)})${low ? " · running low" : ""}`;
    return `<div class="mini-bar${low ? " low" : ""}" title="${escapeHtml(tip)}"><span style="height:${height.toFixed(0)}%"></span><small>${escapeHtml(label)}</small></div>`;
  }).join("");
  box.setAttribute("aria-label", items.map((item) => `${item.name} ${numberFormat.format(item.quantity)} ${item.unit}${isLowStock(item) ? ", low" : ""}`).join("; "));
}

function renderRecentPeople() {
  const box = $("#recent-people");
  if (!box) return;
  const people = [...state.people].sort((a, b) => b.createdAt - a.createdAt).slice(0, 5);
  if (!people.length) {
    box.innerHTML = `<div class="list-empty">No people yet. Open a client and add the people you are sewing for.<br><a class="button button-quiet" href="#clients">Go to clients</a></div>`;
    return;
  }
  box.innerHTML = people.map((person) => {
    const client = state.clients.find((entry) => entry.id === person.clientId);
    const owed = balanceOf(person);
    const pill = person.amountDue === 0 && !person.amountPaid ? '<span class="state-pill state-none">No amount</span>'
      : owed === 0 ? '<span class="state-pill state-paid">Paid</span>'
      : `<span class="state-pill state-owed">${peso.format(owed)} due</span>`;
    return `<a class="person-line" href="${client ? clientHref(client.id) : "#people"}">
      <span class="avatar-chip">${escapeHtml(initials(person.name))}</span>
      <span class="person-main"><strong>${escapeHtml(person.name)}</strong><small>${escapeHtml(person.course || "—")}</small></span>
      <span class="person-client">${escapeHtml(client ? client.name : "Walk-in")}</span>
      <span class="person-pay">${statusPill(person)} <small>${escapeHtml(person.payment)} · ${numberFormat.format(person.quantity)} pcs</small></span>
      ${pill}
    </a>`;
  }).join("");
}

function renderClientList() {
  const box = $("#client-list");
  if (!box) return;
  const order = { Active: 0, Prospect: 1, Inactive: 2 };
  const clients = [...state.clients].sort((a, b) => (order[a.status] ?? 3) - (order[b.status] ?? 3) || a.name.localeCompare(b.name)).slice(0, 5);
  if (!clients.length) { box.innerHTML = '<p class="list-empty">No clients yet.</p>'; return; }
  box.innerHTML = clients.map((client) => {
    const people = state.people.filter((person) => person.clientId === client.id);
    const pieces = people.reduce((sum, person) => sum + person.quantity, 0);
    const target = Number(client.quantity) || 0;
    const done = target > 0 && pieces >= target;
    const klass = client.status === "Active" ? "is-active" : client.status === "Prospect" ? "is-prospect" : "is-inactive";
    return `<a class="team-line" href="${clientHref(client.id)}">
      <span class="avatar-chip avatar-${klass}">${escapeHtml(initials(client.name))}</span>
      <span class="team-main"><strong>${escapeHtml(client.name)}</strong><small class="${klass}">${escapeHtml(client.status)} · ${escapeHtml(safeType(client.type))}</small></span>
      <span class="team-count${done ? " done" : ""}" title="Pieces entered of the total to make">${numberFormat.format(pieces)}<small>/${target ? numberFormat.format(target) : "—"}</small></span>
    </a>`;
  }).join("");
}

const manilaToday = () => {
  const parts = Object.fromEntries(new Intl.DateTimeFormat("en-US", { timeZone: "Asia/Manila", year: "numeric", month: "numeric", day: "numeric" })
    .formatToParts(new Date()).map((part) => [part.type, Number(part.value)]));
  return { year: parts.year, month: parts.month - 1, day: parts.day };
};
let calendarOffset = 0;
function renderCalendar() {
  const box = $("#calendar");
  if (!box) return;
  const today = manilaToday();
  const view = new Date(today.year, today.month + calendarOffset, 1);
  const year = view.getFullYear(), month = view.getMonth();
  const startDay = view.getDay();
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const prevDays = new Date(year, month, 0).getDate();
  const busy = new Set(state.activity.map((entry) => { const d = new Date(entry.at); return d.getFullYear() === year && d.getMonth() === month ? d.getDate() : 0; }));
  const cells = [];
  for (let i = startDay - 1; i >= 0; i--) cells.push(`<span class="cal-day muted">${prevDays - i}</span>`);
  for (let day = 1; day <= daysInMonth; day++) {
    const isToday = calendarOffset === 0 && day === today.day;
    cells.push(`<span class="cal-day${isToday ? " today" : ""}${busy.has(day) ? " busy" : ""}"${isToday ? ' aria-current="date"' : ""}>${day}</span>`);
  }
  for (let day = 1; cells.length % 7 || cells.length < 42; day++) cells.push(`<span class="cal-day muted">${day}</span>`);
  const title = view.toLocaleDateString(LOCALE, { month: "long", year: "numeric" });
  box.innerHTML = `<header class="cal-head">
      <button class="cal-nav" type="button" data-cal="-1" aria-label="Previous month">‹</button>
      <strong>${escapeHtml(title)}</strong>
      <button class="cal-nav" type="button" data-cal="1" aria-label="Next month">›</button>
      <button class="cal-today" type="button" data-cal="0">Today</button>
    </header>
    <div class="cal-grid">${["Sun", "Mon", "Tue", "Wed", "Th", "Fri", "Sat"].map((d) => `<span class="cal-dow">${d}</span>`).join("")}${cells.join("")}</div>
    <p class="cal-key"><i></i> Days with stock activity</p>`;
}

function renderDashboard() {
  renderMiniBars();
  renderRecentPeople();
  renderClientList();
  renderCalendar();
  renderValueChart();
  renderCoverChart();
  renderClientsChart();
  renderMovementChart();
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
  const movementObserver = new ResizeObserver(() => renderMovementChart());
  movementObserver.observe($("#movement-chart"));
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
      <div class="stat-foot">${numberFormat.format(people.filter((person) => person.status === "Received").length)} received · ${plural(new Set(people.map((person) => person.course).filter(Boolean)).size, "field / course", "fields / courses")}</div>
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
function personRow(person, withClient) {
  const owed = balanceOf(person);
  const payState = person.amountDue === 0 ? (person.amountPaid ? `Paid ${peso.format(person.amountPaid)}` : "No amount set")
    : owed === 0 ? `Paid ${peso.format(person.amountPaid)}` : `Balance ${peso.format(owed)}`;
  const client = withClient ? state.clients.find((entry) => entry.id === person.clientId) : null;
  const course = `<td>${person.course ? `<span class="category-pill">${escapeHtml(person.course)}</span>` : '<span class="muted-dash">—</span>'}</td>`;
  const qty = `<td class="to-make-cell"><strong>${numberFormat.format(person.quantity)}</strong> <small>pcs</small></td>`;
  const clientCell = `<td>${client ? `<a class="client-link client-link-small" href="${clientHref(client.id)}">${escapeHtml(client.name)}</a>` : '<span class="muted-dash">Unknown client</span>'}</td>`;
  return `<tr>
    <td><div class="material-cell"><span class="material-swatch client-swatch">${escapeHtml(person.name.slice(0, 1).toUpperCase())}</span><span class="material-copy"><strong>${escapeHtml(person.name)}</strong><span>${escapeHtml(person.notes || "—")}</span></span></div></td>
    ${withClient ? clientCell + qty + course : course + qty}
    <td><div class="pay-cell"><span class="pay-pill pay-${person.payment.toLowerCase()}">${escapeHtml(person.payment)}</span><span class="${owed > 0 ? "owed" : "settled"}">${escapeHtml(payState)}</span>${person.receiptNo ? `<span class="receipt-no">Receipt #${escapeHtml(person.receiptNo)}</span>` : ""}</div></td>
    <td>${statusPill(person)}</td>
    <td><div class="row-actions"><button class="row-action edit-action" type="button" data-edit-person="${escapeHtml(person.id)}" aria-label="Edit ${escapeHtml(person.name)}" title="Edit person"><svg class="btn-icon" viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg></button></div></td>
  </tr>`;
}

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
    (!query || [person.name, person.course, person.notes, person.gcashRef, person.receiptNo].join(" ").toLocaleLowerCase().includes(query)));
  const tab = PEOPLE_TABS.find((item) => item.id === activePeopleTab) || PEOPLE_TABS[0];
  $("#all-people-tabs").innerHTML = PEOPLE_TABS.map((item) =>
    `<button class="filter-tab${item === tab ? " active" : ""}" aria-pressed="${item === tab}" type="button" data-people-tab="${item.id}">${item.label} <span>${numberFormat.format(base.filter(item.test).length)}</span></button>`).join("");
  const shown = base.filter(tab.test).sort((x, y) => y.createdAt - x.createdAt);
  lastShown.people = shown;
  $("#all-people-body").innerHTML = shown.map((person) => personRow(person, false)).join("");
  $("#all-people-empty").hidden = shown.length > 0 || mode === "connecting";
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
    ? `<button class="row-action" type="button" data-invoice-client="${escapeHtml(sale.id)}" title="Create an invoice for ${escapeHtml(sale.name)}">Invoice</button><a class="row-action" href="${clientHref(sale.id)}" title="Open client">Open</a>`
    : `<button class="row-action edit-action" type="button" data-edit-person="${escapeHtml(sale.id)}" aria-label="Edit ${escapeHtml(sale.name)}" title="Edit walk-in"><svg class="btn-icon" viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg></button>`;
  return `<tr>
    <td><div class="material-cell"><span class="material-swatch client-swatch">${escapeHtml(sale.name.slice(0, 1).toUpperCase())}</span><span class="material-copy">${nameHtml}<span>${kindPill}${sale.receiptNo ? ` <span class="receipt-no">Receipt #${escapeHtml(sale.receiptNo)}</span>` : ""}</span></span></div></td>
    <td class="sale-desc">${escapeHtml(sale.description || "—")}${sale.payment ? ` <span class="pay-pill pay-${sale.payment.toLowerCase()}">${escapeHtml(sale.payment)}</span>` : ""}</td>
    <td class="num">${peso.format(sale.amount)}</td>
    <td class="num">${peso.format(sale.collected)}</td>
    <td class="num">${sale.balance > 0 ? `<b class="owed">${peso.format(sale.balance)}</b>` : `<span class="settled">${paidState}</span>`}</td>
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
  $("#people-body").innerHTML = shown.map((person) => personRow(person, false)).join("");
  $("#people-empty").hidden = !client || shown.length > 0 || mode === "connecting";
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
  const status = GARMENT_STATUSES.includes(text("status")) ? text("status") : "Pending";
  const existing = state.people.find((entry) => entry.id === $("#person-id").value);
  const person = normalizePerson({
    id: existing?.id || newId("person"), clientId: client ? client.id : "", name, course: text("course"), size: existing?.size || "", quantity,
    unit: existing?.unit || "in", measurements: existing?.measurements || {}, payment, status, amountDue, amountPaid,
    gcashRef: payment === "GCash" ? text("gcashRef") : "", receiptNo: text("receiptNo"), notes: text("notes"), createdAt: existing?.createdAt || Date.now()
  });
  state.people = replaceById(state.people, person);
  addActivity(!client ? (existing ? `Updated walk-in customer ${person.name}` : `Added walk-in customer ${person.name}`)
    : existing ? `Updated ${person.name} for ${client.name}` : `Added ${person.name} to ${client.name}${person.course ? ` (${person.course})` : ""}`, "client");
  elements.personDialog.close();
  render();
  const saved = await persist([{ op: "upsert", table: "people", record: person }]);
  if (saved) showToast(existing ? "Person updated." : `${person.name} added.`);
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
  updateCategories();
  updateStats();
  renderInventory();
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

function openItemDialog(item) {
  elements.itemForm.reset();
  $("#item-id").value = item ? item.id : "";
  $("#item-dialog-title").textContent = item ? "Edit material" : "Add a material";
  $("#save-item-button").textContent = item ? "Save changes" : "Save material";
  if (item) {
    $("#item-name").value = item.name;
    $("#item-category").value = item.category;
    $("#item-variant").value = item.variant;
    $("#item-quantity").value = item.quantity;
    $("#item-unit").value = item.unit;
    $("#item-minimum").value = item.minimum;
    $("#item-cost").value = item.cost;
    $("#item-location").value = item.location;
  } else {
    $("#item-minimum").value = "0";
    $("#item-cost").value = "0";
  }
  elements.itemDialog.showModal();
  $("#item-name").focus();
}

function openAdjustmentDialog(item) {
  elements.adjustForm.reset();
  $("#adjust-item-id").value = item.id;
  $("#adjust-item-name").textContent = item.name;
  $("#adjust-available").textContent = `${numberFormat.format(item.quantity)} ${item.unit}`;
  $("#adjust-unit").textContent = item.unit;
  $("#adjust-error").hidden = true;
  setMovement("in");
  elements.adjustDialog.showModal();
  $("#adjust-quantity").focus();
}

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

function setMovement(direction) {
  movementDirection = direction;
  $("#adjust-direction").value = direction;
  document.querySelectorAll(".movement-option").forEach((button) => {
    button.classList.toggle("active", button.dataset.movement === direction);
  });
  $("#adjust-submit").textContent = direction === "in" ? "Record receipt" : "Record usage";
}

function replaceById(list, record) {
  const index = list.findIndex((entry) => entry.id === record.id);
  return index >= 0 ? list.map((entry, i) => i === index ? record : entry) : [...list, record];
}

async function handleItemSubmit(event) {
  event.preventDefault();
  const form = new FormData(elements.itemForm);
  const name = String(form.get("name")).trim();
  const item = {
    id: $("#item-id").value || newId("item"),
    name,
    category: String(form.get("category")),
    variant: String(form.get("variant")).trim(),
    location: String(form.get("location")).trim(),
    quantity: Number(form.get("quantity")),
    unit: String(form.get("unit")),
    minimum: Number(form.get("minimum") || 0),
    cost: Number(form.get("cost") || 0)
  };
  if (!isValidItem(item) || !name) {
    showToast("Enter a name and valid, non-negative quantities and costs.");
    return;
  }
  const existing = state.items.some((entry) => entry.id === item.id);
  state.items = replaceById(state.items, item);
  addActivity(existing ? `Updated ${item.name} details` : `Added ${item.name} to your workroom`, existing ? "edit" : "add");
  elements.itemDialog.close();
  render();
  const saved = await persist([{ op: "upsert", table: "items", record: item }]);
  if (saved) showToast(existing ? "Material details saved." : "Material added to your inventory.");
}

async function handleAdjustmentSubmit(event) {
  event.preventDefault();
  const item = state.items.find((entry) => entry.id === $("#adjust-item-id").value);
  const quantity = Number($("#adjust-quantity").value);
  const error = $("#adjust-error");
  const fail = (message) => { error.textContent = message; error.hidden = false; };
  if (!item) return fail("This material could not be found. Close this window and try again.");
  if (!Number.isFinite(quantity) || quantity <= 0) return fail("Enter a quantity greater than zero.");
  if (movementDirection === "out" && quantity > item.quantity) {
    return fail(`Only ${numberFormat.format(item.quantity)} ${item.unit} available. Enter a smaller quantity.`);
  }
  const updated = { ...item, quantity: Math.round((item.quantity + (movementDirection === "in" ? quantity : -quantity)) * 100) / 100 };
  state.items = replaceById(state.items, updated);
  const note = $("#adjust-note").value.trim();
  const phrase = movementDirection === "in" ? "Received" : "Used";
  addActivity(`${phrase} ${numberFormat.format(quantity)} ${item.unit} of ${item.name}${note ? ` · ${note}` : ""}`, movementDirection);
  const direction = movementDirection;
  elements.adjustDialog.close();
  render();
  const saved = await persist([{ op: "update", table: "items", id: item.id, patch: { quantity: updated.quantity } }]);
  if (saved) showToast(direction === "in" ? "Stock receipt recorded." : "Stock usage recorded.");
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

async function exportCsv() {
  const rows = [
    ["Material", "Variant", "Category", "Location", "Quantity", "Unit", "Minimum stock", "Unit cost", "Stock value", "Status"],
    ...state.items.map((item) => [
      item.name, item.variant, item.category, item.location, item.quantity, item.unit,
      item.minimum, item.cost, (item.quantity * item.cost).toFixed(2), isLowStock(item) ? "Running low" : "In stock"
    ])
  ];
  const csv = "﻿" + rows.map((row) => row.map((value) => `"${String(value).replace(/"/g, '""')}"`).join(",")).join("\r\n");
  const saved = await saveFile(`hugger-inventory-${todayStamp()}.csv`, new Blob([csv], { type: "text/csv;charset=utf-8" }));
  showToast(saved ? "Inventory CSV exported." : "The CSV wasn't saved.");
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
function materialsReport(items, filterNote) {
  const total = items.reduce((sum, item) => sum + item.quantity * item.cost, 0);
  return {
    name: "Materials", title: "Materials & stock", filterNote,
    figures: [["Materials", items.length, XL.int], ["Stock value", money2(total), XL.peso], ["Running low", items.filter(isLowStock).length, XL.int]],
    columns: [
      { header: "Material", width: 28, bold: true }, { header: "Variant", width: 22 }, { header: "Category", width: 13 },
      { header: "Location", width: 20 }, { header: "In stock", width: 10, format: XL.num }, { header: "Unit", width: 8 },
      { header: "Minimum", width: 10, format: XL.num }, { header: "Unit cost", width: 13, format: XL.peso },
      { header: "Stock value", width: 14, format: XL.peso }, { header: "Status", width: 13, flag: (value) => value === "Running low" }
    ],
    rows: items.map((item) => [item.name, item.variant, item.category, item.location, item.quantity, item.unit, item.minimum, item.cost,
      money2(item.quantity * item.cost), isLowStock(item) ? "Running low" : "In stock"]),
    totals: ["Total", "", "", "", "", "", "", "", money2(total), ""]
  };
}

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
    { header: "Name", width: 24, bold: true }, { header: "Field / course", width: 20, wrap: true },
    { header: "Qty (pcs)", width: 9, format: XL.int }, { header: "Status", width: 13, align: "center" },
    { header: "Payment", width: 10, align: "center" }, { header: "Amount due", width: 13, format: XL.peso },
    { header: "Amount paid", width: 13, format: XL.peso }, { header: "Balance", width: 13, format: XL.peso, flag: (value) => value > 0 },
    { header: "Receipt no.", width: 14 }, { header: "GCash ref", width: 17 }, { header: "Notes", width: 26, wrap: true }
  ];
  const rows = people.map((person) => [
    ...(withClient ? [clientNameOf(person.clientId) || "Walk-in"] : []),
    person.name, person.course, person.quantity, person.status,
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

function activityReport(entries, filterNote) {
  return {
    name: "Activity", title: "Stock activity", filterNote,
    figures: [["Entries", entries.length, XL.int]],
    columns: [{ header: "Date", width: 22, format: XL.date }, { header: "Activity", width: 70, wrap: true }, { header: "Type", width: 12 }],
    rows: entries.map((entry) => [new Date(entry.at), entry.text,
      { in: "Received", out: "Used", add: "Added", edit: "Edited", client: "Client", remove: "Removed" }[entry.type] || entry.type]),
    totals: null
  };
}

// Short description of the filters in use, printed under the title.
function filterNoteFor(page) {
  const parts = [];
  const pick = (selector, all = "all") => { const el = $(selector); return el && el.value !== all ? el.options?.[el.selectedIndex]?.text || el.value : ""; };
  const search = (selector) => { const value = $(selector)?.value.trim(); return value ? `search "${value}"` : ""; };
  if (page === "inventory") parts.push(activeFilter === "low" ? "Running low only" : "", pick("#category-filter"), search("#search-input"));
  if (page === "clients") parts.push(activeClientType !== "all" ? TYPE_PLURALS[activeClientType] : "", pick("#client-status-filter"), search("#client-search"));
  if (page === "people") parts.push(activePeopleTab !== "all" ? PEOPLE_TABS.find((tab) => tab.id === activePeopleTab)?.label : "",
    pick("#all-people-course"), pick("#all-people-payment"), pick("#all-people-status"), search("#all-people-search"));
  if (page === "client") parts.push(activeCourse !== "all" ? activeCourse : "", pick("#people-payment-filter"), pick("#people-status-filter"), search("#people-search"));
  if (page === "sales") parts.push(activeSalesTab !== "all" ? (SALE_KINDS.find((kind) => kind.id === activeSalesTab)?.label || "") : "",
    pick("#sales-payment"), search("#sales-search"));
  if (page === "activity") parts.push(activeActivityFilter !== "all" ? ACTIVITY_FILTERS.find((item) => item.id === activeActivityFilter)?.label : "");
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
  if (currentPage === "inventory") {
    reports = [materialsReport([...lastShown.inventory].sort(byName), note)];
    filename = "hugger-materials";
    message = `Exported ${plural(lastShown.inventory.length, "material")}.`;
  } else if (currentPage === "clients") {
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
  } else if (currentPage === "activity") {
    reports = [activityReport(lastShown.activity, note)];
    filename = "hugger-activity";
    message = `Exported ${plural(lastShown.activity.length, "activity entry", "activity entries")}.`;
  } else {
    reports = [materialsReport([...state.items].sort(byName)), clientsReport([...state.clients].sort(byName)),
      peopleReport(sortPeople(state.people)), salesReport(salesEntries()), activityReport(state.activity)];
    filename = "hugger-all";
    message = "Exported everything: Materials, Clients, People, Sales and Activity sheets.";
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
  const people = [...peopleOf(client.id)].filter((person) => person.amountDue > 0 || person.amountPaid > 0)
    .sort((x, y) => x.course.localeCompare(y.course) || x.name.localeCompare(y.name))
    .map((person) => ({
      name: person.name,
      detail: [
        person.course,
        `${numberFormat.format(person.quantity)} pcs`,
        person.notes,
        person.amountPaid > 0 ? `Paid by ${person.payment}${person.receiptNo ? `, receipt #${person.receiptNo}` : ""}${person.payment === "GCash" && person.gcashRef ? `, ref. ${person.gcashRef}` : ""}` : "",
        person.status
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
  const total = items.length ? client.projectAmount : money2(people.reduce((sum, p) => sum + p.due, 0));
  const paid = money2(clientPaid + people.reduce((sum, p) => sum + p.paid, 0));
  return {
    source: items.length ? "Project amount" : plural(people.length, "person's order", "people's orders"),
    items, people, clientPaid, total, paid
  };
}

let invoiceClientId = "";
const dateInput = (date) => `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
function openInvoiceDialog(client) {
  const invoice = invoiceFor(client);
  if (!invoice.items.length && !invoice.people.length) {
    showToast("Nothing to bill yet: add a project amount with Edit client, or amounts for this client's people.");
    return;
  }
  invoiceClientId = client.id;
  const total = invoice.total;
  const due = Math.max(0, money2(total - invoice.paid));
  const today = new Date();
  const initials = client.name.split(/\s+/).filter((w) => /^[A-Za-z0-9]/.test(w)).map((w) => w[0].toUpperCase()).join("").slice(0, 4) || "CL";
  $("#invoice-client-name").textContent = client.name;
  $("#invoice-number").value = `INV-${dateInput(today).replace(/-/g, "")}-${initials}`;
  $("#invoice-date").value = dateInput(today);
  $("#invoice-due").value = dateInput(new Date(today.getFullYear(), today.getMonth(), today.getDate() + 15));
  $("#invoice-notes").value = "";
  $("#invoice-error").hidden = true;
  $("#invoice-preview").innerHTML = `
    <div><span>Billed from</span><strong>${escapeHtml(invoice.source)}</strong></div>
    <div><span>Total</span><strong>${peso.format(total)}</strong></div>
    <div><span>Paid</span><strong>${peso.format(invoice.paid)}</strong></div>
    <div class="${due > 0 ? "owe" : "paid"}"><span>Balance due</span><strong>${peso.format(due)}</strong></div>`;
  $("#invoice-dialog").showModal();
  $("#invoice-number").focus();
}

async function handleInvoiceSubmit(event) {
  event.preventDefault();
  const client = state.clients.find((entry) => entry.id === invoiceClientId);
  const error = $("#invoice-error");
  const fail = (message) => { error.textContent = message; error.hidden = false; };
  if (!client) return fail("This client could not be found.");
  if (!window.ExcelJS) return fail("Excel export couldn't load. Check your internet connection and reload the page.");
  const number = $("#invoice-number").value.trim();
  const date = new Date(`${$("#invoice-date").value}T00:00:00`);
  const dueDate = new Date(`${$("#invoice-due").value}T00:00:00`);
  if (!number) return fail("Enter an invoice number.");
  if (Number.isNaN(date.getTime()) || Number.isNaN(dueDate.getTime())) return fail("Enter the invoice date and due date.");
  if (dueDate < date) return fail("The due date can't be before the invoice date.");
  const days = Math.round((dueDate - date) / 86400000);
  const { items, people, clientPaid } = invoiceFor(client);
  const button = $("#invoice-submit");
  button.disabled = true;
  try {
    const workbook = new ExcelJS.Workbook();
    describeWorkbook(workbook, `Invoice ${number} — ${client.name}`);
    const images = await brandImages(workbook, await logoBase64());
    const { due } = addInvoiceSheet(workbook, images, {
      number, date, dueDate, terms: days === 0 ? "Due on receipt" : `Due in ${days} days`,
      client: { name: client.name, contact: client.contact, address: client.address, phone: client.phone, email: client.email },
      items, people, clientPaid, notes: $("#invoice-notes").value.trim()
    });
    const blob = new Blob([await workbook.xlsx.writeBuffer()], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const saved = await saveFile(`${fileSlug(number)}-${fileSlug(client.name)}.xlsx`, blob);
    if (!saved) return fail("The invoice file wasn't saved. Try again.");
    $("#invoice-dialog").close();
    showToast(`Invoice ${number} downloaded · balance due ${peso.format(due)}.`);
  } catch (err) {
    console.error("Invoice export failed.", err);
    fail("Couldn't create the invoice. Please try again.");
  } finally {
    button.disabled = false;
  }
}
$("#invoice-form").addEventListener("submit", handleInvoiceSubmit);
$("#invoice-current-client").addEventListener("click", () => { const client = currentClient(); if (client) openInvoiceDialog(client); });
$("#sales-body").addEventListener("click", (event) => {
  const id = event.target.closest("[data-invoice-client]")?.dataset.invoiceClient;
  const client = id && state.clients.find((entry) => entry.id === id);
  if (client) openInvoiceDialog(client);
});

document.querySelectorAll("[data-open-item]").forEach((button) => button.addEventListener("click", () => openItemDialog()));
document.querySelectorAll("[data-open-client]").forEach((button) => button.addEventListener("click", () => openClientDialog()));
document.querySelectorAll("[data-close-dialog]").forEach((button) => button.addEventListener("click", () => button.closest("dialog").close()));
elements.itemForm.addEventListener("submit", handleItemSubmit);
elements.adjustForm.addEventListener("submit", handleAdjustmentSubmit);
elements.clientForm.addEventListener("submit", handleClientSubmit);
$("#client-delete").addEventListener("click", handleClientDelete);
elements.search.addEventListener("input", renderInventory);
elements.categoryFilter.addEventListener("change", renderInventory);
elements.clientSearch.addEventListener("input", renderClients);
elements.clientStatusFilter.addEventListener("change", renderClients);
elements.clientTabs.addEventListener("click", (event) => {
  const button = event.target.closest("[data-client-type]");
  if (!button) return;
  activeClientType = button.dataset.clientType;
  renderClients();
});
$("#export-button").addEventListener("click", exportCsv);
document.querySelectorAll("[data-export-excel]").forEach((button) => button.addEventListener("click", exportExcel));
document.querySelectorAll("[data-filter]").forEach((button) => button.addEventListener("click", () => {
  activeFilter = button.dataset.filter;
  document.querySelectorAll("[data-filter]").forEach((tab) => { tab.classList.toggle("active", tab === button); tab.setAttribute("aria-pressed", String(tab === button)); });
  renderInventory();
}));
document.querySelectorAll(".movement-option").forEach((button) => button.addEventListener("click", () => setMovement(button.dataset.movement)));
elements.inventoryBody.addEventListener("click", (event) => {
  const button = event.target.closest("button");
  if (!button) return;
  const item = state.items.find((entry) => entry.id === (button.dataset.edit || button.dataset.adjust));
  if (!item) return;
  if (button.dataset.edit) openItemDialog(item);
  if (button.dataset.adjust) openAdjustmentDialog(item);
});
elements.clientsBody.addEventListener("click", (event) => {
  const button = event.target.closest("[data-edit-client]");
  const client = button && state.clients.find((entry) => entry.id === button.dataset.editClient);
  if (client) openClientDialog(client);
});
$(".notification-button").addEventListener("click", () => {
  activeFilter = "low";
  document.querySelectorAll("[data-filter]").forEach((tab) => { tab.classList.toggle("active", tab.dataset.filter === "low"); tab.setAttribute("aria-pressed", String(tab.dataset.filter === "low")); });
  renderInventory();
  window.location.hash = "inventory";
});
$("#activity-tabs").addEventListener("click", (event) => {
  const button = event.target.closest("[data-activity-filter]");
  if (!button) return;
  activeActivityFilter = button.dataset.activityFilter;
  renderActivityLog();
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
if (elements.loginDialog) {
  elements.loginDialog.addEventListener("cancel", (event) => event.preventDefault());
  $("#login-form").addEventListener("submit", handleLogin);
  $("#login-pin").addEventListener("input", (event) => {
    event.target.value = event.target.value.replace(/\D/g, "").slice(0, 6);
    if (event.target.value.length === 6) $("#login-form").requestSubmit();
  });
}
// Search pill in the header: types into the current page's own search box.
const PAGE_SEARCH = { inventory: "#search-input", clients: "#client-search", client: "#people-search", people: "#all-people-search", sales: "#sales-search" };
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
$("#calendar").addEventListener("click", (event) => {
  const step = event.target.closest("[data-cal]")?.dataset.cal;
  if (step === undefined) return;
  calendarOffset = step === "0" ? 0 : calendarOffset + Number(step);
  renderCalendar();
});

// Lock: sign out and go back to the PIN page.
$("#lock-button").addEventListener("click", async () => {
  try { await sb?.auth.signOut(); } finally { window.location.replace("index.html"); }
});

// Auto-lock: no taps, clicks or typing for HUGGER_IDLE_LOCK_MINUTES → back to the PIN page.
if (useSupabase) {
  const idleMs = (Number(window.HUGGER_IDLE_LOCK_MINUTES) || 15) * 60 * 1000;
  let lastActive = Date.now();
  for (const type of ["pointerdown", "keydown", "wheel", "touchstart"]) {
    window.addEventListener(type, () => { lastActive = Date.now(); }, { passive: true, capture: true });
  }
  // Checked on a timer and when the tab comes back, so a sleeping laptop also locks.
  const checkIdle = async () => {
    if (!supabaseStarted || Date.now() - lastActive < idleMs) return;
    try { await sb?.auth.signOut({ scope: "local" }); } finally { window.location.replace("index.html"); }
  };
  window.setInterval(checkIdle, 30 * 1000);
  document.addEventListener("visibilitychange", () => { if (!document.hidden) checkIdle(); });
}

// ---- Hugger AI guide: chat panel → Edge Function "hugger-assistant" (the AI key stays on the server) ----
const aiTurns = [];
let aiBusy = false;
function aiFormat(text) {
  return escapeHtml(text)
    .replace(/\*\*(.+?)\*\*/g, "<b>$1</b>")
    .replace(/`([^`]+)`/g, "<code>$1</code>")
    .replace(/\n/g, "<br>");
}
function aiAdd(role, text) {
  const bubble = document.createElement("div");
  bubble.className = `ai-msg ai-${role}`;
  bubble.innerHTML = role === "user" ? escapeHtml(text).replace(/\n/g, "<br>") : aiFormat(text);
  $("#ai-log").append(bubble);
  $("#ai-log").scrollTop = $("#ai-log").scrollHeight;
  return bubble;
}
function aiGreeting() {
  $("#ai-log").innerHTML = "";
  aiAdd("assistant", "Hi! I'm Hugger AI. Ask me how to do anything in the system, like adding a walk-in, recording stock or checking who still owes.");
  $("#ai-suggest").hidden = false;
}
// A few totals so the guide can give useful next steps (no names or contact details are sent).
function aiSnapshot() {
  const sales = salesSum(salesEntries());
  return [
    `${state.items.length} materials, ${state.items.filter(isLowStock).length} running low`,
    `${state.clients.length} clients`,
    `${walkIns().length} walk-in customers`,
    `${state.people.filter((p) => balanceOf(p) > 0).length} people with a balance`,
    `sales ${peso.format(sales.amount)}, collected ${peso.format(sales.collected)}, balance ${peso.format(sales.balance)}`
  ].join("; ");
}
async function aiAsk(question) {
  question = question.trim();
  if (!question || aiBusy) return;
  if (!sb) { aiAdd("assistant", "The AI guide works when the system is connected online."); return; }
  aiBusy = true;
  $("#ai-send").disabled = true;
  $("#ai-suggest").hidden = true;
  aiAdd("user", question);
  aiTurns.push({ role: "user", content: question });
  const waiting = aiAdd("assistant", "Thinking…");
  waiting.classList.add("ai-wait");
  try {
    const { data, error } = await sb.functions.invoke("hugger-assistant", {
      body: { messages: aiTurns, page: (PAGES[currentPage] || PAGES.clients).title, snapshot: aiSnapshot() }
    });
    let reply = data?.reply;
    if (error) {
      const detail = await error.context?.json?.().catch(() => null);
      reply = detail?.error || (error.name === "FunctionsFetchError" || error.context?.status === 404 || /not found|404/i.test(error.message)
        ? "The AI guide isn't set up yet. Deploy the hugger-assistant function in Supabase (see README)." : "The AI guide couldn't answer right now. Try again.");
      aiTurns.pop();
    } else {
      aiTurns.push({ role: "assistant", content: reply });
    }
    waiting.classList.remove("ai-wait");
    waiting.innerHTML = aiFormat(reply || "Sorry, no answer came back. Try again.");
  } catch {
    aiTurns.pop();
    waiting.classList.remove("ai-wait");
    waiting.textContent = "Couldn't reach the AI guide. Check your internet connection.";
  } finally {
    aiBusy = false;
    $("#ai-send").disabled = false;
    $("#ai-log").scrollTop = $("#ai-log").scrollHeight;
  }
}
function aiToggle(open) {
  $("#ai-panel").hidden = !open;
  $("#ai-open").setAttribute("aria-expanded", String(open));
  $("#ai-open").classList.toggle("open", open);
  if (open) {
    if (!$("#ai-log").children.length) aiGreeting();
    $("#ai-input").focus();
  }
}
$("#ai-open").addEventListener("click", () => aiToggle($("#ai-panel").hidden));
$("#ai-close").addEventListener("click", () => aiToggle(false));
$("#ai-clear").addEventListener("click", () => { aiTurns.length = 0; aiGreeting(); $("#ai-input").focus(); });
$("#ai-suggest").addEventListener("click", (event) => { const b = event.target.closest("button"); if (b) aiAsk(b.textContent); });
$("#ai-form").addEventListener("submit", (event) => {
  event.preventDefault();
  const input = $("#ai-input");
  const text = input.value;
  input.value = "";
  input.style.height = "";
  aiAsk(text);
});
$("#ai-input").addEventListener("keydown", (event) => {
  if (event.key === "Enter" && !event.shiftKey) { event.preventDefault(); $("#ai-form").requestSubmit(); }
});
$("#ai-input").addEventListener("input", (event) => { const t = event.target; t.style.height = ""; t.style.height = `${Math.min(t.scrollHeight, 120)}px`; });
document.addEventListener("keydown", (event) => { if (event.key === "Escape" && !$("#ai-panel").hidden && !document.querySelector("dialog[open]")) aiToggle(false); });
window.addEventListener("hugger:signedin", () => { $("#ai-open").hidden = false; });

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
