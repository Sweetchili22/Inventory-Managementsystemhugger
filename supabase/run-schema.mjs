// Runs supabase/schema.sql on your Supabase database.
// Usage (VS Code terminal, in the project folder):  npm run db:setup
// It asks for your database password; the password is not saved anywhere.
import { readFile } from "node:fs/promises";
import { createInterface } from "node:readline";
import pg from "pg";

// Session pooler (works on normal IPv4 internet; the direct db.… address needs IPv6).
const HOST = "aws-1-ap-northeast-1.pooler.supabase.com";
const USER = "postgres.gymudxjhzkujdmzkamkm";

function askHidden(question) {
  return new Promise((resolve) => {
    const rl = createInterface({ input: process.stdin, output: process.stdout, terminal: true });
    rl._writeToOutput = (text) => {
      if (text.includes(question)) rl.output.write(text);
      else rl.output.write("*".repeat(text.length ? 1 : 0));
    };
    rl.question(question, (answer) => {
      rl.close();
      process.stdout.write("\n");
      resolve(answer);
    });
  });
}

const password = process.env.SUPABASE_DB_PASSWORD || await askHidden("Supabase database password: ");
if (!password) {
  console.error("No password entered. Find or reset it in Supabase → Project Settings → Database.");
  process.exit(1);
}

// Staff account for the PIN screen (email comes from supabase-config.js).
const config = await readFile(new URL("../supabase-config.js", import.meta.url), "utf8");
const staffEmail = config.match(/HUGGER_STAFF_EMAIL\s*=\s*"([^"]+)"/)?.[1];
// Only this account may use the data: put its email into the database's staff check.
const sqlLiteral = (text) => `'${String(text).replace(/'/g, "''")}'`;
const sql = (await readFile(new URL("./schema.sql", import.meta.url), "utf8"))
  .replace("= 'staff@hugger.example' $$", () => `= ${sqlLiteral(staffEmail || "staff@hugger.example")} $$`);
const staffPin = (process.env.HUGGER_STAFF_PIN ?? await askHidden("Staff PIN, 6 digits (Enter to keep the current one): ")).trim();
if (staffPin && !/^\d{6}$/.test(staffPin)) {
  console.error("The staff PIN must be exactly 6 digits. Nothing was changed.");
  process.exit(1);
}

// Creates the staff user (already confirmed), or updates its PIN if it exists.
async function saveStaffUser(db) {
  const existing = await db.query("select id from auth.users where email = $1", [staffEmail]);
  if (existing.rows.length) {
    await db.query(
      `update auth.users
         set encrypted_password = extensions.crypt($2, extensions.gen_salt('bf')),
             email_confirmed_at = coalesce(email_confirmed_at, now()), updated_at = now()
       where id = $1`, [existing.rows[0].id, staffPin]);
    return "PIN updated";
  }
  const created = await db.query(
    `insert into auth.users (instance_id, id, aud, role, email, encrypted_password, email_confirmed_at,
                             raw_app_meta_data, raw_user_meta_data, created_at, updated_at,
                             confirmation_token, recovery_token, email_change, email_change_token_new)
     values ('00000000-0000-0000-0000-000000000000', gen_random_uuid(), 'authenticated', 'authenticated', $1,
             extensions.crypt($2, extensions.gen_salt('bf')), now(),
             '{"provider":"email","providers":["email"]}', '{}', now(), now(), '', '', '', '')
     returning id`, [staffEmail, staffPin]);
  const id = created.rows[0].id;
  await db.query(
    `insert into auth.identities (id, user_id, provider_id, identity_data, provider, last_sign_in_at, created_at, updated_at)
     values (gen_random_uuid(), $1::uuid, $3::text, jsonb_build_object('sub', $3::text, 'email', $2::text, 'email_verified', true),
             'email', now(), now(), now())`, [id, staffEmail, String(id)]);
  return "created";
}


const client = new pg.Client({
  host: HOST, port: 5432, database: "postgres", user: USER, password,
  ssl: { rejectUnauthorized: false }, connectionTimeoutMillis: 15000
});

try {
  await client.connect();
  console.log("Connected. Creating tables…");
  await client.query(sql);
  // Website connection: online orders, quotes and the website catalogue.
  await client.query(await readFile(new URL("./website.sql", import.meta.url), "utf8"));
  console.log("Website tables ready: web_orders, web_products (+ product-images storage).");
  const { rows } = await client.query(`
    select t.table_name,
           (select count(*) from information_schema.columns c where c.table_name = t.table_name and c.table_schema = 'public') as columns
    from information_schema.tables t
    where t.table_schema = 'public' and t.table_name in ('items', 'clients', 'activity')
    order by t.table_name`);
  const counts = await client.query(`select (select count(*) from items) as items, (select count(*) from clients) as clients`);
  console.log("Tables ready:", rows.map((row) => row.table_name).join(", "));
  console.log(`Rows: ${counts.rows[0].items} materials, ${counts.rows[0].clients} clients`);
  if (staffPin && staffEmail) {
    await client.query("begin");
    const result = await saveStaffUser(client);
    await client.query("commit");
    console.log(`Staff account ${result}: ${staffEmail} (PIN set)`);
  } else {
    console.log("Staff PIN unchanged.");
  }
  console.log("Done. Open index.html with Live Server, then Staff login.");
} catch (error) {
  await client.query("rollback").catch(() => {});
  console.error("\nSetup failed:", error.message);
  if (error.code === "28P01") console.error("Wrong password. Reset it in Supabase → Project Settings → Database → Reset database password.");
  process.exitCode = 1;
} finally {
  await client.end().catch(() => {});
}
