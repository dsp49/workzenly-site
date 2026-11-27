// GET /api/leads — lists stored sign-ups and demo requests for the /admin/ page.
// Requires the ADMIN_TOKEN secret: send it as "Authorization: Bearer <token>".
// Add ?format=csv to download a spreadsheet; ?type=signup or ?type=demo to filter.

import { SCHEMA } from './lead.js';

const COLS = ['id', 'created_at', 'type', 'name', 'email', 'company', 'phone', 'team_size', 'role', 'plan', 'message', 'page', 'country'];

const safeEqual = (a, b) => {
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
};

const csvCell = (val) => {
  let s = String(val ?? '');
  if (/^[=+\-@\t\r]/.test(s)) s = "'" + s; // stop spreadsheet formula injection
  return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
};

export async function onRequestGet({ request, env }) {
  const token = (request.headers.get('authorization') || '').replace(/^Bearer\s+/i, '');
  if (!env.ADMIN_TOKEN || !safeEqual(token, env.ADMIN_TOKEN)) {
    return new Response(JSON.stringify({ ok: false, error: 'Wrong or missing admin token.' }), {
      status: 401, headers: { 'content-type': 'application/json', 'cache-control': 'no-store' },
    });
  }
  if (!env.DB) return new Response(JSON.stringify({ ok: false, error: 'Storage is not set up yet.' }), { status: 500 });

  const url = new URL(request.url);
  const type = url.searchParams.get('type');
  await env.DB.prepare(SCHEMA).run();
  const stmt = type === 'signup' || type === 'demo'
    ? env.DB.prepare(`SELECT ${COLS.join(', ')} FROM leads WHERE type = ? ORDER BY id DESC LIMIT 5000`).bind(type)
    : env.DB.prepare(`SELECT ${COLS.join(', ')} FROM leads ORDER BY id DESC LIMIT 5000`);
  const { results } = await stmt.all();

  if (url.searchParams.get('format') === 'csv') {
    const csv = [COLS.join(','), ...results.map((r) => COLS.map((c) => csvCell(r[c])).join(','))].join('\r\n');
    return new Response(csv, {
      headers: {
        'content-type': 'text/csv; charset=utf-8',
        'content-disposition': `attachment; filename="workzenly-leads-${new Date().toISOString().slice(0, 10)}.csv"`,
        'cache-control': 'no-store',
      },
    });
  }
  return new Response(JSON.stringify({ ok: true, leads: results }), {
    headers: { 'content-type': 'application/json', 'cache-control': 'no-store' },
  });
}
