// Supabase connection for Hugger Inventory.
// The publishable key is safe in browser code. Never put the secret / service_role key here.
window.SUPABASE_URL = "https://gymudxjhzkujdmzkamkm.supabase.co";
window.SUPABASE_PUBLISHABLE_KEY = "sb_publishable_tJNDBhAUmXZKpofRgqbb9Q_NKNF5LCB";

// Shared staff account. Staff only type the 6-digit PIN, which is this account's password.
// Created (and its PIN set) by: npm run db:setup
window.HUGGER_STAFF_EMAIL = "staff@hugger.example";

// Security: the PIN sign-in lasts only for this browser tab. Closing the tab or browser
// locks the system, so opening it again always asks for the PIN.
window.HUGGER_AUTH = { auth: { storage: window.sessionStorage, persistSession: true, autoRefreshToken: true } };
// Remove sign-ins saved permanently by older versions (they skipped the PIN).
try {
  for (const key of Object.keys(localStorage)) if (/^sb-.*-auth-token/.test(key)) localStorage.removeItem(key);
} catch {}
// Auto-lock after this many minutes with no taps, clicks or typing.
window.HUGGER_IDLE_LOCK_MINUTES = 15;
