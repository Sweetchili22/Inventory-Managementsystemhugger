// One day of the workroom calendar: totals and every transaction of that day.
// Used by app.js for the in-app day view (#day/YYYY-MM-DD).
(() => {
  const LOCALE = "en-PH";
  const peso = new Intl.NumberFormat(LOCALE, { style: "currency", currency: "PHP", maximumFractionDigits: 2 });
  const count = new Intl.NumberFormat(LOCALE, { maximumFractionDigits: 2 });
  const plural = (n, one, many = `${one}s`) => `${count.format(n)} ${n === 1 ? one : many}`;
  const escapeHtml = (value) => String(value ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const TYPES = { walkin: "Walk-in order", client: "Client order", payment: "Payment", ready: "Ready for pick-up" };

  const dayKey = (date) => `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
  const todayKey = () => {
    const parts = Object.fromEntries(new Intl.DateTimeFormat("en-US", { timeZone: "Asia/Manila", year: "numeric", month: "numeric", day: "numeric" })
      .formatToParts(new Date()).map((part) => [part.type, Number(part.value)]));
    return dayKey(new Date(parts.year, parts.month - 1, parts.day));
  };
  const keyToDate = (key) => { const [y, m, d] = key.split("-").map(Number); return new Date(y, m - 1, d); };
  const validKey = (key) => /^\d{4}-\d{2}-\d{2}$/.test(key || "") && !Number.isNaN(keyToDate(key).getTime());

  function eventsFor(data, key) {
    const onDay = (at) => Number.isFinite(Number(at)) && dayKey(new Date(Number(at))) === key;
    const clientName = (id) => data.clients.find((client) => client.id === id)?.name || "Client";
    const events = [];
    for (const person of data.people) {
      if (!onDay(person.createdAt)) continue;
      const walkIn = !person.clientId;
      const due = Number(person.amountDue) || 0, paid = Number(person.amountPaid) || 0;
      events.push({
        type: walkIn ? "walkin" : "client", at: Number(person.createdAt), title: person.name, personId: String(person.id),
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
    return events.sort((a, b) => a.at - b.at);
  }

  // Returns the heading, the sub line and the HTML for one day.
  function build(data, key) {
    if (!validKey(key)) key = todayKey();
    const date = keyToDate(key);
    const events = eventsFor(data, key);
    const orders = events.filter((e) => e.type === "walkin" || e.type === "client");
    const payments = events.filter((e) => e.type === "payment");
    const ready = events.filter((e) => e.type === "ready");
    const sum = (list) => list.reduce((total, e) => total + (e.amount || 0), 0);

    const icon = (paths) => `<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${paths}</svg>`;
    const tiles = [
      { kind: "orders", label: "Orders", value: count.format(orders.length), small: orders.length ? `${plural(orders.reduce((n, e) => n + e.pcs, 0), "pc", "pcs")} · ${peso.format(sum(orders))}` : "None",
        icon: icon('<path d="M8 4l-4 3 2 4 2-1v10h8V10l2 1 2-4-4-3a4 4 0 0 1-8 0z"/>') },
      { kind: "payments", label: "Payments received", value: peso.format(sum(payments)), small: payments.length ? plural(payments.length, "payment") : "None",
        icon: icon('<rect x="3" y="6" width="18" height="12" rx="2"/><circle cx="12" cy="12" r="2.5"/><path d="M6.5 9.5v5M17.5 9.5v5"/>') },
      { kind: "ready", label: "Ready for <span class=\"nowrap\">pick-up</span>", value: count.format(ready.length), small: ready.length ? "Customers told" : "None",
        icon: icon('<path d="M5 8h14l-1 12H6z"/><path d="M9 8V6a3 3 0 0 1 6 0v2"/><path d="M9.5 14l2 2 3.5-3.5"/>') }
    ];
    const rows = events.map((e) => `<li class="dayp-row ev-${e.type}">
        <time class="dayp-time" datetime="${new Date(e.at).toISOString()}">${escapeHtml(new Date(e.at).toLocaleTimeString(LOCALE, { hour: "numeric", minute: "2-digit" }))}</time>
        <span class="dayp-type"><i class="ev-dot"></i>${TYPES[e.type]}</span>
        <div class="dayp-copy"><strong>${escapeHtml(e.title)}</strong>${e.detail ? `<small>${escapeHtml(e.detail)}</small>` : ""}</div>
        <div class="dayp-amount">${e.amount ? `<strong>${peso.format(e.amount)}</strong>` : ""}${e.note ? `<small>${escapeHtml(e.note)}</small>` : ""}${e.personId ? `<button class="row-action" type="button" data-pay-details="${escapeHtml(e.personId)}">Details</button>` : ""}</div>
      </li>`).join("");
    return {
      key,
      title: date.toLocaleDateString(LOCALE, { weekday: "long", month: "long", day: "numeric", year: "numeric" }),
      sub: events.length ? `${plural(events.length, "entry", "entries")} on this day` : "Nothing on this day",
      html: `<section class="dayp-tiles" aria-label="Day totals">${tiles.map((t) => `<div class="dayp-tile dayp-tile-${t.kind}"><i class="dayp-tile-icon">${t.icon}</i><span>${t.label}</span><strong>${t.value}</strong><small>${escapeHtml(t.small)}</small></div>`).join("")}</section>
        <section class="dayp-list" aria-label="All transactions">
          <h2>All transactions</h2>
          ${events.length ? `<ol>${rows}</ol>` : `<p class="dayp-empty">No orders, payments or pick-ups on this day.</p>`}
        </section>`
    };
  }
  const shift = (key, step) => { if (step === 0) return todayKey(); const d = keyToDate(key); d.setDate(d.getDate() + step); return dayKey(d); };
  window.HuggerDay = { build, shift, validKey, todayKey };
})();
