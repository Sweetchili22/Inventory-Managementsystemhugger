// Hugger AI guide: answers staff questions about using the workroom system.
// Runs as a Supabase Edge Function so the Anthropic API key stays on the server.
// Only signed-in staff (a valid PIN session) can call it.
//
// Secret needed (Supabase dashboard → Edge Functions → Secrets):
//   ANTHROPIC_API_KEY = your key from console.anthropic.com
import { withSupabase } from "npm:@supabase/server@1";
import Anthropic from "npm:@anthropic-ai/sdk";

const anthropic = new Anthropic({ apiKey: Deno.env.get("ANTHROPIC_API_KEY") });

const GUIDE = `You are "Hugger AI", the built-in guide inside the workroom system of Hugger Tailoring '76,
a uniform and custom tailoring shop in the Philippines (est. 1976). Staff ask you how to do things in the
system and what to do next. Answer in the language the staff member writes in (English, Filipino or Taglish).
Keep answers short and practical: a sentence or two, or a few numbered steps naming the exact buttons and tabs.
Money is in Philippine pesos (₱). Never invent features; if the system can't do something, say so and suggest
the closest thing it can do. You can't see or change data yourself; you only guide.

How the system works:
- Sign-in: staff type a shared 6-digit PIN. The system locks when the tab or browser is closed, after 15 minutes
  with no activity, or with "Lock" at the bottom of the menu. The PIN can only be changed by whoever runs
  "npm run db:setup" on the office computer.
- Menu tabs: Overview, Inventory, Clients, Walk-in, Sales, Stock activity, Website. The search box at the top
  searches the page you are on (press "/" to jump to it).
- Overview: money collected and still owed, materials summary and low stock, latest people, calendar,
  active clients and charts. "Export Excel" there exports everything (Materials, Clients, People, Sales, Activity).
- Inventory (materials: fabric, thread, notions): "Add material" (name, category, variant, unit, quantity,
  minimum, cost, location). Each row has "↑ Receive stock" (delivery) and "↓ Use stock" (used in production),
  saved with "Record movement". A material is "running low" when its quantity is at or below its minimum.
  Filter tabs show all or low-stock only. Export as Excel or CSV.
- Clients (schools, hospitals, universities, clinics, hotels, restaurants, corporate, government):
  "Add client" with type, status (Active, Prospect, Inactive), contact person, phone, email, address, what we
  make, total pieces to make, and "Project amount" (total worth) and "Amount collected". Collected can't be
  more than the project amount. Click a client's name to open its page.
- Client page: the people under that client (e.g. each nurse or student). "Add person": name, field/course,
  quantity, payment method (Cash or GCash, with GCash reference no.), receipt no., amount due, amount paid,
  status (Received, Pending, Not received) and notes. Tabs filter by course. "Edit client" changes the client.
- Walk-in: customers who come in on their own, separate from clients. "Add walk-in" uses the same form as a
  person (no client). Tabs: Everyone, With balance, Fully paid; filters for course, payment and status.
- Sales: walk-in orders and client projects together, in separate sections with subtotals. A client's sale uses
  its project amount and amount collected; if none is set, it adds up that client's people payments. Tabs:
  All sales, Walk-in, Clients; filter paid/unpaid. "Export sales" downloads Excel.
- Stock activity: a live log of deliveries, usage and changes (latest 200).
- Website: orders and quote requests from the public website, website payment proofs (GCash/receipt photos,
  "Mark as checked"), and "Products on website" ("Add product" with photos and prices). "Add to Walk-in" copies a
  website order into Walk-in so its garment and payment can be tracked.
- Every page has an Excel export of what is shown, with the business letterhead.
- To remove something, open it with the pencil/edit button and use Delete or Remove in the form.

If a question is not about the shop or this system, answer briefly if it's about tailoring work, otherwise steer
back to how you can help with the system.`;

const MAX_TURNS = 20;
const MAX_CHARS = 2000;

type Turn = { role: "user" | "assistant"; content: string };

function cleanMessages(input: unknown): Turn[] | null {
  if (!Array.isArray(input) || input.length === 0) return null;
  const turns = input.slice(-MAX_TURNS).map((m) => ({
    role: m?.role === "assistant" ? "assistant" : "user",
    content: String(m?.content ?? "").slice(0, MAX_CHARS).trim(),
  })).filter((m) => m.content) as Turn[];
  while (turns.length && turns[0].role !== "user") turns.shift();
  return turns.length && turns[turns.length - 1].role === "user" ? turns : null;
}

export default {
  fetch: withSupabase({ auth: "user" }, async (req) => {
    if (req.method !== "POST") return Response.json({ error: "Use POST." }, { status: 405 });
    if (!Deno.env.get("ANTHROPIC_API_KEY")) {
      return Response.json({ error: "The AI guide isn't set up yet: add the ANTHROPIC_API_KEY secret in Supabase." }, { status: 503 });
    }
    let body: { messages?: unknown; page?: unknown; snapshot?: unknown };
    try { body = await req.json(); } catch { return Response.json({ error: "Bad request." }, { status: 400 }); }
    const messages = cleanMessages(body.messages);
    if (!messages) return Response.json({ error: "Type a question first." }, { status: 400 });

    // Where the staff member is and a few totals, so the guide can point at the right place.
    const page = String(body.page ?? "").slice(0, 40);
    const snapshot = String(body.snapshot ?? "").slice(0, 600);
    const context = `Staff member is on the "${page || "Overview"}" page.${snapshot ? ` Current totals: ${snapshot}` : ""}`;

    try {
      const response = await anthropic.beta.messages.create({
        model: "claude-opus-5-5",
        max_tokens: 4000,
        betas: ["server-side-fallback-2026-07-01"],
        fallbacks: "default",
        output_config: { effort: "low" },
        system: [
          { type: "text", text: GUIDE, cache_control: { type: "ephemeral" } },
          { type: "text", text: context },
        ],
        messages,
      });
      if (response.stop_reason === "refusal") {
        return Response.json({ reply: "Sorry, I can't help with that one. Ask me how to do something in the system." });
      }
      const reply = response.content
        .filter((block) => block.type === "text")
        .map((block) => (block as { text: string }).text)
        .join("\n")
        .trim();
      return Response.json({ reply: reply || "Sorry, I couldn't come up with an answer. Try asking another way." });
    } catch (error) {
      if (error instanceof Anthropic.RateLimitError) {
        return Response.json({ error: "The AI guide is busy. Wait a moment and try again." }, { status: 429 });
      }
      if (error instanceof Anthropic.AuthenticationError) {
        return Response.json({ error: "The AI key in Supabase isn't valid. Check the ANTHROPIC_API_KEY secret." }, { status: 502 });
      }
      if (error instanceof Anthropic.APIError) {
        console.error("Anthropic API error", error.status, error.message);
        return Response.json({ error: "The AI guide couldn't answer right now. Try again." }, { status: 502 });
      }
      console.error(error);
      return Response.json({ error: "Something went wrong. Try again." }, { status: 500 });
    }
  }),
};
