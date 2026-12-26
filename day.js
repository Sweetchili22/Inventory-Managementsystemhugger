// One day of the workroom calendar, opened in its own tab from the Overview.
// Read-only: it shows the copy of the data that the workroom tab keeps on this device,
// and updates by itself when that tab saves a change.
(() => {
  const LOCALE = "en-PH";
  const OFFLINE_DATA_KEY = "hugger-offline-data-v1";
  const LOCAL_KEY = "hugger-tailoring-inventory-v1";
  const peso = new Intl.NumberFormat(LOCALE, { style: "currency", currency: "PHP", maximumFractionDigits: 2 });
  const count = new Intl.NumberFormat(LOCALE, { maximumFractionDigits: 2 });
  const plural = (n, one, many = `${one}s`) => `${count.format(n)} ${n === 1 ? one : many}`;
  const $ = (selector) => document.querySelector(selector);
  const escapeHtml = (value) => String(value ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const TYPES = { walkin: "Walk-in order", client: "Client order", payment: "Payment", ready: "Ready for pick-up", booking: "Booking" };
  const usesSupabase = Boolean(window.SUPABASE_URL && window.SUPABASE_PUBLISHABLE_KEY);

  const dayKey = (date) => `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
  const todayKey = () => {
    const parts = Object.fromEntries(new Intl.DateTimeFormat("en-US", { timeZone: "Asia/Manila", year: "numeric", month: "numeric", day: "numeric" })
      .formatToParts(new Date()).map((part) => [part.type, Number(part.value)]));
    return dayKey(new Date(parts.year, parts.month - 1, parts.day));
  };
  const keyToDate = (key) => { const [y, m, d] = key.split("-").map(Number); return new Date(y, m - 1, d); };
  const validKey = (key) => /^\d{4}-\d{2}-\d{2}$/.test(key || "") && !Number.isNaN(keyToDate(key).getTime());

  let day = new URLSearchParams(location.search).get("d");
  if (!validKey(day)) day = todayKey();

  function readData() {
    try {
      const raw = JSON.parse(localStorage.getItem(usesSupabase ? OFFLINE_DATA_KEY : LOCAL_KEY) || "null");
      if (!raw || typeof raw !== "object") return null;
      return {
        clients: Array.isArray(raw.clients) ? raw.clients : [],
        people: Array.isArray(raw.people) ? raw.people : [],
        activity: Array.isArray(raw.activity) ? raw.activity : [],
        bookings: Array.isArray(raw.bookings) ? raw.bookings : [],
        savedAt: Number(raw.savedAt) || 0
      };
    } catch { return null; }
  }

  function eventsFor(data, key) {
    const onDay = (at) => Number.isFinite(Number(at)) && dayKey(new Date(Number(at))) === key;
    const clientName = (id) => data.clients.find((client) => client.id === id)?.name || "Client";
    const personName = (id) => data.people.find((person) => person.id === id)?.name;
    const events = [];
    for (const person of data.people) {
      if (!onDay(person.createdAt)) continue;
      const walkIn = !person.clientId;
      const due = Number(person.amountDue) || 0, paid = Number(person.amountPaid) || 0;
      events.push({
        type: walkIn ? "walkin" : "client", at: Number(person.createdAt), title: person.name,
        detail: [walkIn ? "Walk-in" : clientName(person.clientId), person.course, plural(Math.round(Number(person.quantity) || 1), "pc", "pcs"),
          person.payment, person.status === "Ready" ? "Ready for pick-up" : person.status].filter(Boolean).join(" · "),
        amount: due, note: due ? (paid >= due ? "Paid in full" : `${peso.format(Math.max(0, due - paid))} balance`) : "",
        pcs: Math.round(Number(person.quantity) || 1)
      });
    }
    for (const entry of data.activity) {
      if (!onDay(entry.at)) continue;
      const text = String(entry.text || "");
      if (entry.type === "payment") {
        const paid = text.match(/^Payment (.+?) from (.+?)(?: \((.+)\))?$/);
        events.push({ type: "payment", at: Number(entry.at), title: paid ? paid[2] : text, detail: paid?.[3] ? `Paid by ${paid[3]}` : "Payment received",
          amount: paid ? Number(paid[1].replace(/[^\d.]/g, "")) || 0 : 0, note: "" });
      } else if (/^Told .+ ready for pick-up/.test(text)) {
        const via = text.match(/\(([^)]+)\)$/)?.[1];
        events.push({ type: "ready", at: Number(entry.at), title: text.replace(/^Told /, "").replace(/ their order is ready for pick-up.*$/, ""),
          detail: via ? `Told it's ready by ${via}` : "Told it's ready", amount: null, note: "" });
      }
    }
    for (const booking of data.bookings) {
      if (!onDay(booking.at)) continue;
      events.push({ type: "booking", at: Number(booking.at), title: `${booking.type || "Booking"}: ${personName(booking.personId) || booking.title || "No customer"}`,
        detail: booking.notes || "", amount: null, note: "" });
    }
    return events.sort((a, b) => a.at - b.at);
  }

  function render() {
    const date = keyToDate(day);
    $("#dayp-title").textContent = date.toLocaleDateString(LOCALE, { weekday: "long", month: "long", day: "numeric", year: "numeric" });
    document.title = `${date.toLocaleDateString(LOCALE, { month: "short", day: "numeric", year: "numeric" })} · Hugger Tailoring '76`;
    const box = $("#dayp-content");

    if (usesSupabase) {
      let unlocked = false;
      try { unlocked = sessionStorage.getItem("hugger-unlocked") === "1"; } catch {}
      if (!unlocked) {
        $("#dayp-sub").textContent = "";
        box.innerHTML = `<p class="dayp-empty">This page is locked. <a href="index.html">Enter your PIN</a>, then open the day from the Overview calendar.</p>`;
        return;
      }
    }
    const data = readData();
    if (!data) {
      $("#dayp-sub").textContent = "";
      box.innerHTML = `<p class="dayp-empty">No saved data on this device yet. Open the <a href="app.html#overview">workroom</a> first.</p>`;
      return;
    }

    const events = eventsFor(data, day);
    const orders = events.filter((e) => e.type === "walkin" || e.type === "client");
    const payments = events.filter((e) => e.type === "payment");
    const ready = events.filter((e) => e.type === "ready");
    const bookings = events.filter((e) => e.type === "booking");
    const sum = (list) => list.reduce((total, e) => total + (e.amount || 0), 0);
    $("#dayp-sub").textContent = events.length ? `${plural(events.length, "entry", "entries")} on this day` : "Nothing on this day";

    const icon = (paths) => `<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${paths}</svg>`;
    const tiles = [
      { kind: "orders", label: "Orders", value: count.format(orders.length), small: orders.length ? `${plural(orders.reduce((n, e) => n + e.pcs, 0), "pc", "pcs")} · ${peso.format(sum(orders))}` : "None",
        icon: icon('<path d="M8 4l-4 3 2 4 2-1v10h8V10l2 1 2-4-4-3a4 4 0 0 1-8 0z"/>') },
      { kind: "payments", label: "Payments received", value: peso.format(sum(payments)), small: payments.length ? plural(payments.length, "payment") : "None",
        icon: icon('<rect x="3" y="6" width="18" height="12" rx="2"/><circle cx="12" cy="12" r="2.5"/><path d="M6.5 9.5v5M17.5 9.5v5"/>') },
      { kind: "ready", label: "Ready for pick-up", value: count.format(ready.length), small: ready.length ? "Customers told" : "None",
        icon: icon('<path d="M5 8h14l-1 12H6z"/><path d="M9 8V6a3 3 0 0 1 6 0v2"/><path d="M9.5 14l2 2 3.5-3.5"/>') },
      { kind: "bookings", label: "Bookings", value: count.format(bookings.length), small: bookings.length ? "Fittings, measurements, pick-ups" : "None",
        icon: icon('<rect x="4" y="5" width="16" height="15" rx="2"/><path d="M4 10h16M9 3v4M15 3v4"/>') }
    ];
    const rows = events.map((e) => `<li class="dayp-row ev-${e.type}">
        <time class="dayp-time" datetime="${new Date(e.at).toISOString()}">${escapeHtml(new Date(e.at).toLocaleTimeString(LOCALE, { hour: "numeric", minute: "2-digit" }))}</time>
        <span class="dayp-type"><i class="ev-dot"></i>${TYPES[e.type]}</span>
        <div class="dayp-copy"><strong>${escapeHtml(e.title)}</strong>${e.detail ? `<small>${escapeHtml(e.detail)}</small>` : ""}</div>
        <div class="dayp-amount">${e.amount ? `<strong>${peso.format(e.amount)}</strong>` : ""}${e.note ? `<small>${escapeHtml(e.note)}</small>` : ""}</div>
      </li>`).join("");
    const saved = usesSupabase && data.savedAt ? `<p class="dayp-saved">Last updated ${escapeHtml(new Date(data.savedAt).toLocaleString(LOCALE, { month: "short", day: "numeric", hour: "numeric", minute: "2-digit" }))}. This page refreshes when the workroom tab saves.</p>` : "";
    box.innerHTML = `<section class="dayp-tiles" aria-label="Day totals">${tiles.map((t) => `<div class="dayp-tile dayp-tile-${t.kind}"><i class="dayp-tile-icon">${t.icon}</i><span>${t.label}</span><strong>${t.value}</strong><small>${escapeHtml(t.small)}</small></div>`).join("")}</section>
      <section class="dayp-list" aria-label="All transactions">
        <h2>All transactions</h2>
        ${events.length ? `<ol>${rows}</ol>` : `<p class="dayp-empty">No orders, payments, pick-ups or bookings on this day.</p>`}
      </section>${saved}`;
  }

  function go(step) {
    if (step === 0) day = todayKey();
    else { const d = keyToDate(day); d.setDate(d.getDate() + step); day = dayKey(d); }
    history.replaceState(null, "", `?d=${day}`);
    render();
  }
  document.querySelector(".dayp-head .bc-nav").addEventListener("click", (event) => {
    const step = event.target.closest("[data-step]")?.dataset.step;
    if (step !== undefined) go(Number(step));
  });
  $("#dayp-print").addEventListener("click", () => window.print());
  // Back: this tab was opened from the calendar, so close it and return to that tab.
  // If it can't close (opened some other way), go to the calendar here instead.
  $("#dayp-back").addEventListener("click", () => {
    if (window.opener && !window.opener.closed) {
      try { window.opener.focus(); } catch {}
      window.close();
    }
    window.setTimeout(() => { if (!window.closed) location.href = "app.html#overview"; }, 150);
  });
  window.addEventListener("storage", (event) => {
    if (event.key === OFFLINE_DATA_KEY || event.key === LOCAL_KEY || event.key === null) render();
  });
  render();
})();
