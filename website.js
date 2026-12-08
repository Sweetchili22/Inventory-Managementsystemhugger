"use strict";
// =====================================================================
// Hugger Tailoring '76 — WEBSITE page of the management system
//
//  • Orders & quotes: everything customers send from the public website
//    (table web_orders). Staff set status, payment, final total and notes,
//    and can copy an order into People (walk-ins).
//  • Products on website: the catalogue the website shows (table web_products)
//    — prices, ready-made sizes, out-of-stock sizes, photos, show / hide.
//
// Needs the tables from supabase/website.sql (npm run db:setup).
// Reuses the signed-in Supabase session from app.js via window.HuggerApp.
// =====================================================================
{
const H = () => window.HuggerApp;
const $ = (s) => document.querySelector(s);
const esc = (v) => H().escapeHtml(v == null ? "" : String(v));
const money = (n) => H().peso.format(Number(n) || 0);
const num = (n) => H().numberFormat.format(Number(n) || 0);

const ORDER_STATUSES = ["New", "Confirmed", "In production", "Ready", "Completed", "Cancelled"];
const PAY_LABELS = { gcash: "GCash", bank: "Bank transfer", cash: "Cash" };
const PAY_SHORT = { gcash: "GCash", bank: "Bank", cash: "Cash" };
const plural = (n, one, many = one + "s") => `${num(n)} ${n === 1 ? one : many}`;
const STANDARD_SIZES = { uniforms: "XS, S, M, L, XL, 2XL, 3XL", custom: "S, M, L, XL, 2XL" };
const BUCKET = "product-images";
// Website measurement labels → People measurement keys (app.js MEASUREMENTS)
const MEASURE_KEYS = { "Neck": "neck", "Shoulder width": "shoulder", "Chest / Bust": "chest", "Waist": "waist", "Hip": "hip",
  "Sleeve length": "sleeve", "Top length": "topLength", "Pants / skirt length": "pantsLength" };

const web = { orders: [], products: [], payments: [], ready: false, missing: false };
let tab = "orders";
let orderStatus = "all";
let productFilter = "all";
let openOrderId = null;
let editProduct = null;
let photos = [];

const orderTotal = (o) => o.final_total != null ? Number(o.final_total) : Number(o.total) || 0;
const orderBalance = (o) => Math.max(0, orderTotal(o) - (Number(o.amount_paid) || 0));
const itemCount = (o) => (o.items || []).reduce((s, i) => s + (Number(i.qty) || 0), 0);
const fmtDate = (ms) => new Date(Number(ms)).toLocaleString("en-PH", { month: "short", day: "numeric", year: "numeric", hour: "numeric", minute: "2-digit" });
const statusClass = (s) => "web-status-" + String(s).toLowerCase().replace(/\s+/g, "-");
const itemLine = (i) => {
  const opt = i.option === "ready" ? `Ready-made${i.size ? ` · ${i.size}` : ""}` : i.option === "custom"
    ? `Custom-made · ${i.measurements ? "measurements sent" : "measure at shop"}` : "";
  return `${i.name} × ${i.qty || 1}${opt ? ` (${opt})` : ""}`;
};

// ---------------- Loading & live updates ----------------
async function loadTable(table) {
  const sb = H().sb;
  const query = table === "web_products"
    ? sb.from(table).select("*").order("featured", { ascending: true })
    : sb.from(table).select("*").order("created_at", { ascending: false }).limit(table === "web_orders" ? 1000 : 2000);
  const { data, error } = await query;
  if (error) throw error;
  web[{ web_orders: "orders", web_products: "products", web_payments: "payments" }[table]] = data || [];
}

async function loadAll() {
  try {
    await Promise.all([loadTable("web_orders"), loadTable("web_products")]);
    // Payment proofs are newer: keep the page working if that table isn't set up yet
    await loadTable("web_payments").catch((error) => {
      console.warn("web_payments not available yet.", error);
      web.payments = [];
      web.paymentsMissing = true;
    });
    web.missing = false;
  } catch (error) {
    console.warn("Website tables not available.", error);
    web.missing = /PGRST205|42P01|does not exist|schema cache/i.test(`${error.code} ${error.message}`);
    if (!web.missing) H().showToast(`Couldn't load website orders: ${error.message}`);
  }
  web.ready = true;
  renderAll();
}

const timers = {};
function scheduleReload(table) {
  clearTimeout(timers[table]);
  timers[table] = setTimeout(async () => {
    try { await loadTable(table); renderAll(); } catch (e) { console.error(e); }
  }, 250);
}

function start() {
  if (start.done || !H()?.sb) return;
  start.done = true;
  loadAll();
  H().sb.channel("hugger-website")
    .on("postgres_changes", { event: "*", schema: "public", table: "web_orders" }, (payload) => {
      if (payload.eventType === "INSERT" && payload.new) {
        const o = payload.new;
        H().showToast(`New website ${o.kind === "quote" ? "quote request" : "order"} from ${o.name} · ${o.id}`);
      }
      scheduleReload("web_orders");
    })
    .on("postgres_changes", { event: "*", schema: "public", table: "web_products" }, () => scheduleReload("web_products"))
    .on("postgres_changes", { event: "*", schema: "public", table: "web_payments" }, (payload) => {
      if (payload.eventType === "INSERT" && payload.new) {
        const p = payload.new;
        H().showToast(`Payment proof received for ${p.order_id}${p.reference ? ` · Ref ${p.reference}` : ""}`);
      }
      scheduleReload("web_payments");
    })
    .subscribe();
}
window.addEventListener("hugger:signedin", start);
if (H()?.signedIn) start();

// ---------------- Rendering ----------------
function renderAll() {
  const newCount = web.orders.filter((o) => o.status === "New").length;
  const badge = $("#nav-web-count");
  badge.textContent = num(newCount);
  badge.hidden = newCount === 0;
  $("#web-setup").hidden = !web.missing;
  renderStats();
  renderUnmatchedProofs();
  renderOrders();
  renderProducts();
  if (openOrderId && $("#web-order-dialog").open) fillOrderDetails(web.orders.find((o) => o.id === openOrderId));
}

function renderStats() {
  const active = web.orders.filter((o) => o.status !== "Cancelled");
  const monthStart = new Date(); monthStart.setDate(1); monthStart.setHours(0, 0, 0, 0);
  const thisMonth = active.filter((o) => Number(o.created_at) >= monthStart.getTime());
  const toCollect = active.filter((o) => o.payment_status !== "Paid").reduce((s, o) => s + orderBalance(o), 0);
  const collected = active.reduce((s, o) => s + (Number(o.amount_paid) || 0), 0);
  const fresh = web.orders.filter((o) => o.status === "New");
  const shown = web.products.filter((p) => p.visible).length;
  const proofWaiting = (web.payments || []).filter((p) => !p.checked).length;
  $("#web-stats").innerHTML = `
    <article class="stat-card${fresh.length ? " stat-card-alert" : ""}">
      <div class="stat-top"><span class="stat-label">New from website</span></div>
      <div class="stat-value">${num(fresh.length)}</div>
      <div class="stat-foot">${fresh.length ? `${plural(fresh.filter((o) => o.kind === "order").length, "order")} · ${plural(fresh.filter((o) => o.kind === "quote").length, "quote request")} waiting` : "All caught up"}</div>
    </article>
    <article class="stat-card">
      <div class="stat-top"><span class="stat-label">This month</span></div>
      <div class="stat-value">${num(thisMonth.length)}</div>
      <div class="stat-foot">${num(thisMonth.reduce((s, o) => s + itemCount(o), 0))} pieces ordered online</div>
    </article>
    <article class="stat-card">
      <div class="stat-top"><span class="stat-label">Online payments</span></div>
      <div class="stat-value">${money(collected)}</div>
      <div class="stat-foot">${money(toCollect)} still to collect${proofWaiting ? ` · <b>${plural(proofWaiting, "proof")} to check</b>` : ""}</div>
    </article>
    <article class="stat-card">
      <div class="stat-top"><span class="stat-label">Products on website</span></div>
      <div class="stat-value">${num(shown)}<small class="stat-of"> / ${num(web.products.length)}</small></div>
      <div class="stat-foot">${num(web.products.length - shown)} hidden</div>
    </article>`;
}

function renderOrders() {
  const tabs = ["all", ...ORDER_STATUSES];
  const count = (s) => s === "all" ? web.orders.length : web.orders.filter((o) => o.status === s).length;
  $("#web-order-tabs").innerHTML = tabs.map((s) =>
    `<button class="filter-tab${orderStatus === s ? " active" : ""}" type="button" data-web-status="${esc(s)}" aria-pressed="${orderStatus === s}">${s === "all" ? "All" : esc(s)} <span>${num(count(s))}</span></button>`).join("");

  const q = $("#web-order-search").value.trim().toLowerCase();
  const kind = $("#web-order-kind").value;
  const list = web.orders.filter((o) =>
    (orderStatus === "all" || o.status === orderStatus) &&
    (kind === "all" || o.kind === kind) &&
    (!q || [o.id, o.name, o.phone, o.email, o.org, ...(o.items || []).map((i) => i.name)].join(" ").toLowerCase().includes(q)));

  $("#web-orders-body").innerHTML = list.map((o) => {
    const items = o.items || [];
    const first = items[0] ? itemLine(items[0]) : (o.kind === "quote" ? "Quote request" : "—");
    const total = orderTotal(o);
    const totalCell = total ? money(total) : '<span class="muted-dash">Quote</span>';
    const pay = o.kind === "quote" ? '<span class="muted-dash">—</span>'
      : `<div class="pay-cell"><span class="pay-pill pay-${o.payment === "gcash" ? "gcash" : "cash"}" title="${esc(PAY_LABELS[o.payment] || "")}">${esc(PAY_SHORT[o.payment] || o.payment || "—")}</span><span class="${o.payment_status === "Paid" ? "settled" : orderBalance(o) > 0 ? "owed" : ""}">${esc(o.payment_status)}</span>${proofTag(o)}</div>`;
    return `<tr class="web-order-row${o.status === "New" ? " is-new" : ""}" data-open-order="${esc(o.id)}">
      <td><div class="material-copy"><strong>${esc(o.id)}</strong><span>${o.kind === "quote" ? "Quote request" : "Order"} · ${esc(fmtDate(o.created_at))}</span></div></td>
      <td><div class="material-copy"><strong>${esc(o.name)}</strong><span>${esc([o.phone, o.org].filter(Boolean).join(" · ") || "—")}</span></div></td>
      <td><div class="material-copy"><strong>${esc(first)}</strong><span>${items.length > 1 ? `+${items.length - 1} more · ` : ""}${num(itemCount(o))} pcs${o.delivery === "delivery" ? " · Delivery" : " · Pickup"}</span></div></td>
      <td class="num">${totalCell}</td>
      <td>${pay}</td>
      <td><span class="web-status ${statusClass(o.status)}">${esc(o.status)}</span></td>
      <td><div class="row-actions"><button class="row-action" type="button" data-open-order="${esc(o.id)}">Open</button></div></td>
    </tr>`;
  }).join("");
  $("#web-orders-empty").hidden = list.length > 0;
  $("#web-orders-count").textContent = `${num(list.length)} ${list.length === 1 ? "entry" : "entries"}`;
}

function sizesOf(p) {
  if (Array.isArray(p.sizes)) return p.sizes.length ? p.sizes : null;
  return STANDARD_SIZES[p.collection].split(", ");
}

function renderProducts() {
  const tabs = [["all", "All"], ["uniforms", "Uniforms"], ["custom", "Men & Women"], ["hidden", "Hidden"]];
  const match = (p, f) => f === "all" || (f === "hidden" ? !p.visible : p.collection === f);
  $("#web-product-tabs").innerHTML = tabs.map(([v, l]) =>
    `<button class="filter-tab${productFilter === v ? " active" : ""}" type="button" data-web-pfilter="${v}" aria-pressed="${productFilter === v}">${l} <span>${num(web.products.filter((p) => match(p, v)).length)}</span></button>`).join("");

  const q = $("#web-product-search").value.trim().toLowerCase();
  const list = web.products.filter((p) => match(p, productFilter) && (!q || `${p.name} ${p.category} ${p.note}`.toLowerCase().includes(q)));
  $("#web-products-body").innerHTML = list.map((p) => {
    const sizes = sizesOf(p);
    const sold = Array.isArray(p.sold_out) ? p.sold_out : [];
    const sizeHtml = sizes ? sizes.map((s) => sold.includes(s) ? `<s title="Out of stock">${esc(s)}</s>` : esc(s)).join(" · ")
      + (p.custom ? ' <span class="muted-dash">+ custom</span>' : "") : '<span class="muted-dash">Custom-made only</span>';
    const thumb = /^https?:/.test(p.image || "")
      ? `<img class="wp-thumb" src="${esc(p.image)}" alt="" loading="lazy">`
      : `<span class="material-swatch client-swatch">${esc((p.name || "?").slice(0, 1).toUpperCase())}</span>`;
    return `<tr>
      <td><div class="material-cell">${thumb}<span class="material-copy"><strong>${esc(p.name)}</strong><span>${esc(p.note || "—")}</span></span></div></td>
      <td><span class="category-pill">${esc(p.category)}</span> <small class="muted-dash">${p.collection === "uniforms" ? "Uniforms" : "Custom"}</small></td>
      <td class="num">${Number(p.price) ? `${money(p.price)}${p.unit ? ` <small>/ ${esc(p.unit)}</small>` : ""}` : '<span class="muted-dash">On quotation</span>'}</td>
      <td class="wp-sizes-cell">${sizeHtml}</td>
      <td><button class="web-toggle${p.visible ? " on" : ""}" type="button" data-toggle-product="${esc(p.id)}" aria-pressed="${!!p.visible}" title="${p.visible ? "Shown — click to hide" : "Hidden — click to show"}"><i></i>${p.visible ? "Shown" : "Hidden"}</button></td>
      <td><div class="row-actions"><button class="row-action edit-action" type="button" data-edit-product="${esc(p.id)}" aria-label="Edit ${esc(p.name)}" title="Edit product"><svg class="btn-icon" viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg></button></div></td>
    </tr>`;
  }).join("");
  $("#web-products-empty").hidden = list.length > 0;
  $("#web-products-count").textContent = `${num(list.length)} ${list.length === 1 ? "product" : "products"}`;
  $("#wp-categories").innerHTML = [...new Set(web.products.map((p) => p.category))].map((c) => `<option value="${esc(c)}">`).join("");
}

// ---------------- Order dialog ----------------
// ---------------- Payment proofs (reference no. / receipt photo) ----------------
const proofsFor = (o) => (web.payments || []).filter((p) => p.order_id === String(o.id).toUpperCase());
function proofTag(o) {
  const list = proofsFor(o);
  if (!list.length) return "";
  const waiting = list.filter((p) => !p.checked).length;
  return `<span class="proof-tag${waiting ? " waiting" : ""}" title="${waiting ? "Payment proof to check" : "Payment proof checked"}">${waiting ? `Proof to check${list.length > 1 ? ` (${list.length})` : ""}` : "Proof ✓"}</span>`;
}
function proofsHtml(o) {
  const list = proofsFor(o);
  if (!list.length) return o.kind === "order" && o.payment !== "cash"
    ? `<div class="web-proofs empty"><span class="web-label">Payment proof</span><p>None yet. Customers can send it from their confirmation screen or the website's <b>Send payment proof</b> page.</p></div>` : "";
  return `<div class="web-proofs"><span class="web-label">Payment proof from customer</span>
    ${list.map((p) => `
      <div class="web-proof${p.checked ? " is-checked" : ""}">
        ${p.proof_path ? `<a class="web-proof-photo" data-proof-path="${esc(p.proof_path)}" target="_blank" rel="noopener" title="Open full size"><span>Loading photo…</span></a>` : `<span class="web-proof-photo no-photo">No photo</span>`}
        <div class="web-proof-info">
          <strong>${p.reference ? `Ref ${esc(p.reference)}` : "No reference number"}</strong>
          <span>${esc(PAY_LABELS[p.method] || p.method || "—")} · ${esc(fmtDate(p.created_at))}</span>
          ${p.note ? `<span>${esc(p.note)}</span>` : ""}
          <button type="button" class="row-action" data-check-proof="${esc(p.id)}">${p.checked ? "✓ Checked" : "Mark as checked"}</button>
        </div>
      </div>`).join("")}
  </div>`;
}
// Receipt photos are private: show them through short-lived signed links
async function loadProofPhotos(root = document.getElementById("web-order-details")) {
  for (const a of root.querySelectorAll("[data-proof-path]")) {
    const { data, error } = await H().sb.storage.from("payment-proofs").createSignedUrl(a.dataset.proofPath, 3600);
    if (error || !data?.signedUrl) { a.innerHTML = "<span>Photo unavailable</span>"; continue; }
    a.href = data.signedUrl;
    a.innerHTML = `<img src="${esc(data.signedUrl)}" alt="Payment receipt">`;
  }
}
async function toggleProofChecked(id) {
  const p = (web.payments || []).find((x) => x.id === id);
  if (!p) return;
  const { error } = await H().sb.from("web_payments").update({ checked: !p.checked }).eq("id", id);
  if (error) return H().showToast(`Couldn't update: ${error.message}`);
  p.checked = !p.checked;
  renderStats();
  renderUnmatchedProofs();
  renderOrders();
  if (openOrderId) fillOrderDetails(web.orders.find((o) => o.id === openOrderId));
}

// Proofs whose order number doesn't match any order (e.g. mistyped by the customer)
function renderUnmatchedProofs() {
  const box = document.getElementById("web-unmatched");
  if (!box) return;
  const ids = new Set(web.orders.map((o) => String(o.id).toUpperCase()));
  const list = (web.payments || []).filter((p) => !p.checked && !ids.has(p.order_id));
  box.hidden = !list.length;
  if (!list.length) { box.innerHTML = ""; return; }
  box.innerHTML = `<strong>${plural(list.length, "payment proof")} with an unknown order number</strong>
    <p>The customer may have mistyped it. Match it by name or reference number, then mark it as checked.</p>
    <div class="web-proofs">${list.map((p) => `
      <div class="web-proof">
        ${p.proof_path ? `<a class="web-proof-photo" data-proof-path="${esc(p.proof_path)}" target="_blank" rel="noopener"><span>Loading photo…</span></a>` : `<span class="web-proof-photo no-photo">No photo</span>`}
        <div class="web-proof-info">
          <strong>Order typed: ${esc(p.order_id)}</strong>
          <span>${p.reference ? `Ref ${esc(p.reference)} · ` : ""}${esc(PAY_LABELS[p.method] || p.method || "—")} · ${esc(fmtDate(p.created_at))}</span>
          ${p.note ? `<span>${esc(p.note)}</span>` : ""}
          <button type="button" class="row-action" data-check-proof="${esc(p.id)}">Mark as checked</button>
        </div>
      </div>`).join("")}</div>`;
  loadProofPhotos(box);
}

function fillOrderDetails(o) {
  if (!o) return;
  const items = o.items || [];
  $("#web-order-kind-label").textContent = o.kind === "quote" ? "QUOTE REQUEST FROM WEBSITE" : "ORDER FROM WEBSITE";
  $("#web-order-title").textContent = o.id;
  const rows = items.map((i) => `
    <tr>
      <td><strong>${esc(i.name)}</strong><span class="web-item-sub">${esc(itemLine(i).replace(`${i.name} × ${i.qty || 1}`, "").replace(/^ \(|\)$/g, "") || "—")}</span>
        ${Array.isArray(i.measurements) && i.measurements.length ? `<div class="web-measure">${i.measurements.map(esc).join(" · ")}</div>` : ""}</td>
      <td class="num">${num(i.qty || 1)}</td>
      <td class="num">${Number(i.price) ? money(i.price * (i.qty || 1)) : '<span class="muted-dash">Quote</span>'}</td>
    </tr>`).join("");
  $("#web-order-details").innerHTML = `
    <div class="web-detail-grid">
      <div><span class="web-label">Customer</span><strong>${esc(o.name)}</strong>
        ${o.phone ? `<a href="tel:${esc(o.phone.replace(/\s/g, ""))}">${esc(o.phone)}</a>` : ""}
        ${o.email ? `<a href="mailto:${esc(o.email)}">${esc(o.email)}</a>` : ""}
        ${o.org ? `<span>${esc(o.org)}${o.sector ? ` · ${esc(o.sector)}` : ""}</span>` : ""}</div>
      <div><span class="web-label">${o.delivery === "delivery" ? "Delivery to" : "Pickup"}</span>
        <span>${o.delivery === "delivery" ? esc(o.address || "—") : "At the Kalibo shop"}</span>
        ${o.needed_by ? `<span>Needed by <strong>${esc(o.needed_by)}</strong></span>` : ""}</div>
      <div><span class="web-label">Placed</span><span>${esc(fmtDate(o.created_at))}</span>
        ${o.kind === "order" ? `<span>Pays by <strong>${esc(PAY_LABELS[o.payment] || o.payment || "—")}</strong></span>` : ""}</div>
    </div>
    ${items.length ? `<table class="web-items"><thead><tr><th>ITEM</th><th class="num">QTY</th><th class="num">AMOUNT</th></tr></thead><tbody>${rows}</tbody>
      <tfoot>
        <tr><td>Subtotal</td><td></td><td class="num">${money(o.subtotal)}</td></tr>
        <tr><td>${o.delivery === "delivery" ? "Delivery fee" : "Pickup"}</td><td></td><td class="num">${o.delivery_fee == null ? "To confirm" : Number(o.delivery_fee) ? money(o.delivery_fee) : "Free"}</td></tr>
        <tr class="web-total"><td>Website total${o.has_quote ? " <small>(to be confirmed)</small>" : ""}</td><td></td><td class="num">${money(o.total)}</td></tr>
      </tfoot></table>` : ""}
    ${o.message ? `<div class="web-message"><span class="web-label">Message from customer</span><p>${esc(o.message).replace(/\n/g, "<br>")}</p></div>` : ""}
    ${proofsHtml(o)}`;
  loadProofPhotos();
  const toPeople = $("#web-order-to-people");
  toPeople.textContent = o.person_id ? "In Walk-in ✓" : "Add to Walk-in";
  toPeople.disabled = !!o.person_id;
}

function openOrder(id) {
  const o = web.orders.find((x) => x.id === id);
  if (!o) return;
  openOrderId = id;
  $("#web-order-status").innerHTML = ORDER_STATUSES.map((s) => `<option${s === o.status ? " selected" : ""}>${s}</option>`).join("");
  $("#web-order-paystatus").value = o.payment_status || "Unpaid";
  $("#web-order-paid").value = Number(o.amount_paid) || "";
  $("#web-order-final").value = o.final_total ?? "";
  $("#web-order-notes").value = o.admin_notes || "";
  $("#web-order-delete-confirm").hidden = true;
  fillOrderDetails(o);
  $("#web-order-dialog").showModal();
}

async function saveOrder(event) {
  event.preventDefault();
  const o = web.orders.find((x) => x.id === openOrderId);
  if (!o) return;
  const final = $("#web-order-final").value.trim();
  const patch = {
    status: $("#web-order-status").value,
    payment_status: $("#web-order-paystatus").value,
    amount_paid: Math.max(0, Number($("#web-order-paid").value) || 0),
    final_total: final === "" ? null : Math.max(0, Number(final) || 0),
    admin_notes: $("#web-order-notes").value.trim().slice(0, 500),
  };
  if (patch.payment_status === "Paid" && !patch.amount_paid) patch.amount_paid = patch.final_total ?? (Number(o.total) || 0);
  const prevStatus = o.status;
  const { error } = await H().sb.from("web_orders").update(patch).eq("id", o.id);
  if (error) return H().showToast(`Couldn't save: ${error.message}`);
  Object.assign(o, patch);
  if (patch.status !== prevStatus) {
    H().addActivity(`Website ${o.kind} ${o.id} (${o.name}) → ${patch.status}`, "client");
    H().persist([]);
  }
  $("#web-order-dialog").close();
  renderAll();
  H().showToast(`${o.id} saved.`);
}

async function deleteOrder() {
  const confirm = $("#web-order-delete-confirm");
  if (confirm.hidden) { confirm.hidden = false; return; }
  const id = openOrderId;
  const { error } = await H().sb.from("web_orders").delete().eq("id", id);
  if (error) return H().showToast(`Couldn't delete: ${error.message}`);
  web.orders = web.orders.filter((o) => o.id !== id);
  $("#web-order-dialog").close();
  renderAll();
  H().showToast(`${id} deleted.`);
}

// Copy a website order into People (walk-ins) to track the garment and payment there
async function orderToPeople() {
  const o = web.orders.find((x) => x.id === openOrderId);
  if (!o || o.person_id) return;
  const items = o.items || [];
  const measurements = {};
  let unit = "in";
  for (const i of items) for (const line of (Array.isArray(i.measurements) ? i.measurements : [])) {
    const m = /^(.+?):\s*([\d.]+)\s*(in|cm)?/.exec(line);
    if (m && MEASURE_KEYS[m[1]]) { measurements[MEASURE_KEYS[m[1]]] = Number(m[2]); if (m[3]) unit = m[3]; }
  }
  const ready = items.find((i) => i.option === "ready" && i.size);
  const person = H().normalizePerson({
    id: H().newId("person"), clientId: "", name: o.name, course: o.org || "Website order",
    size: ready ? ready.size : "", quantity: Math.max(1, itemCount(o)), unit, measurements,
    payment: o.payment === "gcash" ? "GCash" : "Cash", status: "Pending",
    amountDue: orderTotal(o), amountPaid: Number(o.amount_paid) || 0, gcashRef: "",
    receiptNo: o.id, phone: o.phone || "", notes: items.map(itemLine).join("; ").slice(0, 140) || (o.kind === "quote" ? "Website quote request" : ""),
    createdAt: Date.now()
  });
  const app = H();
  app.state.people = app.replaceById(app.state.people, person);
  app.addActivity(`Added walk-in customer ${person.name} from website ${o.kind} ${o.id}`, "client");
  app.render();
  const saved = await app.persist([{ op: "upsert", table: "people", record: person }]);
  if (!saved) return;
  await app.sb.from("web_orders").update({ person_id: person.id }).eq("id", o.id);
  o.person_id = person.id;
  fillOrderDetails(o);
  app.showToast(`${person.name} added to Walk-in (receipt ${o.id}).`);
}

// ---------------- Product dialog ----------------
const listFrom = (text) => text.split(/[,;]+/).map((s) => s.trim()).filter(Boolean);

function drawPhotos() {
  $("#wp-photos").innerHTML = photos.length ? photos.map((src, i) => `
    <figure class="wp-photo${i === 0 ? " main" : ""}">
      ${/^https?:/.test(src) ? `<img src="${esc(src)}" alt="">` : `<span class="wp-local" title="Photo file in the website's images folder">${esc(src)}</span>`}
      <figcaption>
        <button type="button" data-photo-move="${i}" data-dir="-1" ${i === 0 ? "disabled" : ""} aria-label="Move left">◀</button>
        <button type="button" data-photo-remove="${i}" aria-label="Remove photo">✕</button>
        <button type="button" data-photo-move="${i}" data-dir="1" ${i === photos.length - 1 ? "disabled" : ""} aria-label="Move right">▶</button>
      </figcaption>
      ${i === 0 ? "<em>Main</em>" : ""}
    </figure>`).join("") : '<p class="field-hint">No photos yet — the website shows a neutral placeholder.</p>';
}

function openProduct(p) {
  editProduct = p || null;
  const f = $("#web-product-form");
  f.reset();
  $("#web-product-title").textContent = p ? "Edit product" : "Add a product";
  $("#web-product-save").textContent = p ? "Save changes" : "Save product";
  $("#web-product-delete").hidden = !p;
  $("#web-product-delete-confirm").hidden = true;
  $("#web-product-error").hidden = true;
  $("#web-product-id").value = p?.id || "";
  $("#wp-name").value = p?.name || "";
  $("#wp-collection").value = p?.collection || (productFilter === "custom" ? "custom" : "uniforms");
  $("#wp-category").value = p?.category || "";
  $("#wp-featured").value = p ? p.featured : (Math.max(0, ...web.products.map((x) => Number(x.featured) || 0)) + 1);
  $("#wp-price").value = p && Number(p.price) ? p.price : "";
  $("#wp-unit").value = p?.unit || "";
  $("#wp-note").value = p?.note || "";
  $("#wp-sizes").value = !p || p.sizes == null ? "" : p.sizes.length ? p.sizes.join(", ") : "none";
  $("#wp-sizes").placeholder = STANDARD_SIZES[$("#wp-collection").value];
  $("#wp-soldout").value = p && Array.isArray(p.sold_out) ? p.sold_out.join(", ") : "";
  f.querySelector(`input[name="custom"][value="${p && p.custom === false ? "no" : "yes"}"]`).checked = true;
  $("#wp-measure").value = p?.measure || "full";
  $("#wp-visible").checked = p ? !!p.visible : true;
  photos = p ? [p.image, ...(Array.isArray(p.gallery) ? p.gallery : [])].filter(Boolean) : [];
  drawPhotos();
  $("#web-product-dialog").showModal();
}

async function uploadPhotos(files) {
  const sb = H().sb;
  const folder = ($("#web-product-id").value || "new").replace(/[^a-z0-9-]/gi, "");
  const label = document.querySelector(".wp-upload");
  for (const file of files) {
    if (!file.type.startsWith("image/")) { H().showToast(`${file.name} isn't an image.`); continue; }
    if (file.size > 5 * 1024 * 1024) { H().showToast(`${file.name} is over 5 MB.`); continue; }
    label.classList.add("busy");
    const path = `${folder}/${Date.now()}-${file.name.toLowerCase().replace(/[^a-z0-9.]+/g, "-")}`;
    const { error } = await sb.storage.from(BUCKET).upload(path, file, { contentType: file.type, upsert: false });
    label.classList.remove("busy");
    if (error) { H().showToast(`Upload failed: ${error.message}`); continue; }
    photos.push(sb.storage.from(BUCKET).getPublicUrl(path).data.publicUrl);
    drawPhotos();
  }
}

async function saveProduct(event) {
  event.preventDefault();
  const fail = (m) => { const e = $("#web-product-error"); e.textContent = m; e.hidden = false; };
  const name = $("#wp-name").value.trim();
  const category = $("#wp-category").value.trim();
  if (!name) return fail("Enter the product name.");
  if (!category) return fail("Enter a category, e.g. School, Medical, Barong.");
  const sizesText = $("#wp-sizes").value.trim();
  const sizes = !sizesText ? null : /^none$/i.test(sizesText) ? [] : listFrom(sizesText);
  const custom = new FormData($("#web-product-form")).get("custom") !== "no";
  if (sizes && !sizes.length && !custom) return fail("A product needs ready-made sizes or the custom-made option.");
  const id = editProduct?.id || `p-${Date.now().toString(36)}`;
  const row = {
    id, name, category,
    collection: $("#wp-collection").value,
    featured: Math.max(0, parseInt($("#wp-featured").value, 10) || 0),
    price: Math.max(0, Number($("#wp-price").value) || 0),
    unit: $("#wp-unit").value.trim(), note: $("#wp-note").value.trim(),
    sizes, sold_out: listFrom($("#wp-soldout").value), custom,
    measure: $("#wp-measure").value, visible: $("#wp-visible").checked,
    image: photos[0] || "", gallery: photos.slice(1),
    created_at: editProduct?.created_at || Date.now(),
  };
  const { error } = await H().sb.from("web_products").upsert(row);
  if (error) return fail(`Couldn't save: ${error.message}`);
  web.products = [...web.products.filter((p) => p.id !== id), row].sort((a, b) => a.featured - b.featured);
  H().addActivity(`${editProduct ? "Updated" : "Added"} website product ${name}`, "item");
  H().persist([]);
  $("#web-product-dialog").close();
  renderAll();
  H().showToast(`${name} ${editProduct ? "updated" : "added"} — live on the website within 2 minutes.`);
}

async function deleteProduct() {
  const confirm = $("#web-product-delete-confirm");
  if (confirm.hidden) { confirm.hidden = false; return; }
  const p = editProduct;
  const { error } = await H().sb.from("web_products").delete().eq("id", p.id);
  if (error) return H().showToast(`Couldn't delete: ${error.message}`);
  web.products = web.products.filter((x) => x.id !== p.id);
  $("#web-product-dialog").close();
  renderAll();
  H().showToast(`${p.name} removed from the website.`);
}

async function toggleProduct(id) {
  const p = web.products.find((x) => x.id === id);
  if (!p) return;
  const visible = !p.visible;
  const { error } = await H().sb.from("web_products").update({ visible }).eq("id", id);
  if (error) return H().showToast(`Couldn't update: ${error.message}`);
  p.visible = visible;
  renderAll();
  H().showToast(`${p.name} is now ${visible ? "shown on" : "hidden from"} the website.`);
}

// ---------------- Events ----------------
function setTab(next) {
  tab = next;
  document.querySelectorAll("[data-web-tab]").forEach((b) => {
    const on = b.dataset.webTab === tab;
    b.classList.toggle("active", on);
    b.setAttribute("aria-selected", on);
  });
  document.querySelectorAll("[data-web-panel]").forEach((p) => { p.hidden = p.dataset.webPanel !== tab; });
}

document.querySelector(".web-switch").addEventListener("click", (e) => {
  const b = e.target.closest("[data-web-tab]"); if (b) setTab(b.dataset.webTab);
});
$("#web-order-tabs").addEventListener("click", (e) => {
  const b = e.target.closest("[data-web-status]"); if (!b) return;
  orderStatus = b.dataset.webStatus; renderOrders();
});
$("#web-product-tabs").addEventListener("click", (e) => {
  const b = e.target.closest("[data-web-pfilter]"); if (!b) return;
  productFilter = b.dataset.webPfilter; renderProducts();
});
$("#web-order-search").addEventListener("input", renderOrders);
$("#web-order-kind").addEventListener("change", renderOrders);
$("#web-product-search").addEventListener("input", renderProducts);
$("#web-orders-body").addEventListener("click", (e) => {
  const row = e.target.closest("[data-open-order]"); if (row) openOrder(row.dataset.openOrder);
});
$("#web-products-body").addEventListener("click", (e) => {
  const t = e.target.closest("[data-toggle-product]");
  if (t) return toggleProduct(t.dataset.toggleProduct);
  const ed = e.target.closest("[data-edit-product]");
  if (ed) openProduct(web.products.find((p) => p.id === ed.dataset.editProduct));
});
$("#web-add-product").addEventListener("click", () => openProduct(null));
$("#web-order-form").addEventListener("submit", saveOrder);
$("#web-order-delete").addEventListener("click", deleteOrder);
$("#web-order-to-people").addEventListener("click", orderToPeople);
$("#web-order-dialog").addEventListener("close", () => { openOrderId = null; });
$("#web-unmatched").addEventListener("click", (e) => {
  const b = e.target.closest("[data-check-proof]"); if (b) toggleProofChecked(b.dataset.checkProof);
});
$("#web-order-details").addEventListener("click", (e) => {
  const b = e.target.closest("[data-check-proof]"); if (b) toggleProofChecked(b.dataset.checkProof);
});
$("#web-product-form").addEventListener("submit", saveProduct);
$("#web-product-delete").addEventListener("click", deleteProduct);
$("#wp-collection").addEventListener("change", (e) => { $("#wp-sizes").placeholder = STANDARD_SIZES[e.target.value]; });
$("#wp-file").addEventListener("change", async (e) => { await uploadPhotos([...e.target.files]); e.target.value = ""; });
$("#wp-photos").addEventListener("click", (e) => {
  const rm = e.target.closest("[data-photo-remove]");
  if (rm) { photos.splice(Number(rm.dataset.photoRemove), 1); return drawPhotos(); }
  const mv = e.target.closest("[data-photo-move]");
  if (mv) {
    const i = Number(mv.dataset.photoMove), j = i + Number(mv.dataset.dir);
    if (j < 0 || j >= photos.length) return;
    [photos[i], photos[j]] = [photos[j], photos[i]];
    drawPhotos();
  }
});
}
