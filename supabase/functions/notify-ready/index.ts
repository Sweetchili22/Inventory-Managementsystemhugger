// Supabase Edge Function: tells a customer their order is ready for pick-up.
// Sends an SMS and/or an email (Brevo), depending on what's saved for the person.
// SMS goes out from the shop's own Android phone and SIM (SMS Gateway for Android, sms-gate.app) when that's
// set up, otherwise through Semaphore. Called by the app with the signed-in staff session.
// The keys live only here, as function secrets:
//   SMSGATE_USERNAME, SMSGATE_PASSWORD  (from the phone app's "Cloud server" section; texts come from that phone's number)
//   SEMAPHORE_API_KEY      (optional backup SMS) SEMAPHORE_SENDER_NAME (optional, must be approved by Semaphore)
//   BREVO_API_KEY          (required for email) BREVO_SENDER_EMAIL    (a sender verified in Brevo)
//   BREVO_SENDER_NAME      (optional, default "Hugger Tailoring '76")
import { withSupabase } from "npm:@supabase/server@1";

const BUSINESS = "Hugger Tailoring '76";
const json = (body: unknown, status = 200) => Response.json(body, { status });

// 0917 123 4567 / +63 917 123 4567 / 9171234567  ->  09171234567
function philippineMobile(raw: unknown): string {
  let digits = String(raw ?? "").replace(/\D/g, "");
  if (digits.startsWith("63")) digits = "0" + digits.slice(2);
  if (digits.length === 10 && digits.startsWith("9")) digits = "0" + digits;
  return /^09\d{9}$/.test(digits) ? digits : "";
}
const validEmail = (value: unknown) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(value ?? "").trim());

// Texts from the shop's own phone through SMS Gateway for Android (cloud mode). The phone must be on and online.
async function sendFromPhone(number: string, message: string): Promise<string | null> {
  const user = Deno.env.get("SMSGATE_USERNAME");
  const pass = Deno.env.get("SMSGATE_PASSWORD");
  if (!user || !pass) return "Phone SMS isn't set up (SMSGATE_USERNAME / SMSGATE_PASSWORD missing)";
  const response = await fetch("https://api.sms-gate.app/3rdparty/v1/messages", {
    method: "POST",
    headers: { authorization: `Basic ${btoa(`${user}:${pass}`)}`, "content-type": "application/json" },
    // 09171234567 -> +639171234567 (the gateway wants international format)
    body: JSON.stringify({ textMessage: { text: message }, phoneNumbers: [`+63${number.slice(1)}`] })
  });
  if (response.ok) return null;
  return `SMS failed: ${(await response.text().catch(() => "")).slice(0, 200) || `HTTP ${response.status}`}`;
}
const phoneSmsReady = () => Boolean(Deno.env.get("SMSGATE_USERNAME") && Deno.env.get("SMSGATE_PASSWORD"));

async function sendSms(number: string, message: string): Promise<string | null> {
  if (phoneSmsReady()) return sendFromPhone(number, message);
  const apikey = Deno.env.get("SEMAPHORE_API_KEY");
  if (!apikey) return "SMS isn't set up (no phone gateway or SEMAPHORE_API_KEY)";
  const form = new URLSearchParams({ apikey, number, message });
  const sender = Deno.env.get("SEMAPHORE_SENDER_NAME");
  if (sender) form.set("sendername", sender);
  const response = await fetch("https://api.semaphore.co/api/v4/messages", { method: "POST", body: form });
  const result = await response.json().catch(() => null);
  // Success is a list of queued messages; errors come back as an object of messages.
  if (response.ok && Array.isArray(result) && result.length) return null;
  return `SMS failed: ${result ? JSON.stringify(result).slice(0, 200) : `HTTP ${response.status}`}`;
}

async function sendEmail(to: string, name: string, message: string): Promise<string | null> {
  const key = Deno.env.get("BREVO_API_KEY");
  const from = Deno.env.get("BREVO_SENDER_EMAIL");
  if (!key || !from) return "Email isn't set up (BREVO_API_KEY / BREVO_SENDER_EMAIL missing)";
  const response = await fetch("https://api.brevo.com/v3/smtp/email", {
    method: "POST",
    headers: { "api-key": key, "content-type": "application/json", accept: "application/json" },
    body: JSON.stringify({
      sender: { email: from, name: Deno.env.get("BREVO_SENDER_NAME") || BUSINESS },
      to: [{ email: to, name }],
      subject: `Your order is ready for pick-up · ${BUSINESS}`,
      textContent: message
    })
  });
  if (response.ok) return null;
  return `Email failed: ${(await response.text().catch(() => "")).slice(0, 200) || `HTTP ${response.status}`}`;
}

export default {
  fetch: withSupabase({ auth: "user" }, async (req, ctx) => {
    if (req.method !== "POST") return json({ error: "Use POST." }, 405);

    // Only the staff account may send (same rule as the database).
    const { data: isStaff } = await ctx.supabase.rpc("is_staff");
    if (isStaff !== true) return json({ error: "Staff only." }, 403);

    let body: { personId?: unknown; message?: unknown };
    try { body = await req.json(); } catch { return json({ error: "Bad request." }, 400); }
    const personId = String(body?.personId ?? "");
    const message = String(body?.message ?? "").trim().slice(0, 600);
    if (!personId || !message) return json({ error: "personId and message are required." }, 400);

    // Phone and email are read from the database, never taken from the request.
    const { data: person, error } = await ctx.supabase.from("people").select("id, name, phone, email").eq("id", personId).maybeSingle();
    if (error) return json({ error: `Couldn't read the person: ${error.message}` }, 500);
    if (!person) return json({ error: "Person not found." }, 404);

    const phone = philippineMobile(person.phone);
    const email = validEmail(person.email) ? String(person.email).trim() : "";
    if (!phone && !email) return json({ error: "no_contact", message: "No valid mobile number or email saved for this person." }, 422);

    const smsReady = phoneSmsReady() || Boolean(Deno.env.get("SEMAPHORE_API_KEY"));
    const emailReady = Boolean(Deno.env.get("BREVO_API_KEY") && Deno.env.get("BREVO_SENDER_EMAIL"));
    if ((!phone || !smsReady) && (!email || !emailReady)) {
      return json({ error: "not_configured", message: "Automatic sending isn't set up for this person's contact details yet." }, 503);
    }

    const sent: string[] = [];
    const problems: string[] = [];
    const attempt = async (label: string, send: () => Promise<string | null>) => {
      try {
        const problem = await send();
        if (problem) problems.push(problem); else sent.push(label);
      } catch (err) {
        problems.push(`${label} failed: ${err instanceof Error ? err.message : String(err)}`);
      }
    };
    if (phone && smsReady) await attempt("SMS", () => sendSms(phone, message));
    if (email && emailReady) await attempt("email", () => sendEmail(email, person.name, message));

    if (sent.length) {
      const at = Date.now();
      await ctx.supabase.from("people").update({ notified_at: at, notified_via: sent.join(" + ") }).eq("id", person.id);
      await ctx.supabase.from("activity").insert({ text: `Told ${person.name} their order is ready for pick-up (${sent.join(" + ")})`, type: "client", at });
    }
    return json({ sent, problems }, sent.length ? 200 : 502);
  })
};
