// POST /api/lead — stores a sign-up or demo request in the D1 database bound as DB.
// Accepts JSON (from /lead.js) or a normal form post (when JavaScript is off).

const TYPES = new Set(['signup', 'demo']);
const FIELDS = { name: 120, email: 200, company: 160, phone: 40, team_size: 40, role: 40, plan: 40, message: 2000, page: 300 };
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;

export const SCHEMA = `CREATE TABLE IF NOT EXISTS leads (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  type TEXT NOT NULL,
  name TEXT,
  email TEXT NOT NULL,
  company TEXT,
  phone TEXT,
  team_size TEXT,
  role TEXT,
  plan TEXT,
  message TEXT,
  page TEXT,
  country TEXT,
  user_agent TEXT,
  created_at TEXT NOT NULL DEFAULT (strftime('%Y-%m-%dT%H:%M:%SZ', 'now'))
)`;

const json = (body, status = 200) =>
  new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json', 'cache-control': 'no-store' } });

export async function onRequestPost({ request, env }) {
  const isJson = (request.headers.get('content-type') || '').includes('application/json');
  let data;
  try {
    data = isJson ? await request.json() : Object.fromEntries(await request.formData());
  } catch {
    return json({ ok: false, error: 'Could not read the form.' }, 400);
  }

  const done = (type) => (isJson ? json({ ok: true }) : Response.redirect(new URL(`/thanks/?type=${type}`, request.url), 303));

  // Honeypot: real people never fill this hidden field. Pretend it worked.
  if (data.website) return done('demo');

  const type = String(data.type || '').trim();
  if (!TYPES.has(type)) return json({ ok: false, error: 'Unknown form.' }, 400);

  const v = {};
  for (const [k, max] of Object.entries(FIELDS)) v[k] = String(data[k] ?? '').trim().slice(0, max);
  v.email = v.email.toLowerCase();

  if (!v.name) return json({ ok: false, error: 'Please enter your name.' }, 400);
  if (!EMAIL_RE.test(v.email)) return json({ ok: false, error: 'Please enter a valid work email.' }, 400);

  if (!env.DB) return json({ ok: false, error: 'Storage is not set up yet.' }, 500);

  await env.DB.prepare(SCHEMA).run();
  await env.DB.prepare(
    `INSERT INTO leads (type, name, email, company, phone, team_size, role, plan, message, page, country, user_agent)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
  ).bind(
    type, v.name, v.email, v.company, v.phone, v.team_size, v.role, v.plan, v.message, v.page,
    request.cf?.country || '', (request.headers.get('user-agent') || '').slice(0, 300)
  ).run();

  return done(type);
}
