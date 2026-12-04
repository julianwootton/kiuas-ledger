// Outpost (outpostsauna.co.uk): its own booking app (Lovable, on a Supabase backend).
//
// The public booking page book.outpostsauna.co.uk does this for every visitor, without login:
//   GET  <api>/rest/v1/locations?...                  -> location ids
//   POST <api>/rest/v1/rpc/get_session_options         -> each session's seats_total / seats_left / price
// with only a Supabase *publishable* key (sb_publishable_..., designed to be public) in the apikey header.
// We read the API base URL and that key from the page's own JavaScript each run rather than storing them,
// so a key rotation or new deploy doesn't break us. Full sessions are returned (status "full", seats_left 0).
//
// config: { page: 'https://book.outpostsauna.co.uk/', locationSlug: 'kingston-riverside', include?: regex on booking_type }

import { USER_AGENT, getJson, session } from '../lib.mjs';

async function discover(page) {
  const headers = { 'User-Agent': USER_AGENT };
  const html = await (await fetch(page, { headers, signal: AbortSignal.timeout(30_000) })).text();
  const srcs = [...new Set([...html.matchAll(/(?:src|href)="([^"]+\.js)"/g)].map((m) => m[1]))];
  // The entry bundle (index-*.js) holds the config; check it first.
  srcs.sort((a, b) => (/\/index-/.test(b) ? 1 : 0) - (/\/index-/.test(a) ? 1 : 0));
  for (const s of srcs) {
    const js = await (await fetch(new URL(s, page).href, { headers, signal: AbortSignal.timeout(30_000) })).text();
    const key = js.match(/sb_publishable_[A-Za-z0-9_-]+/)?.[0];
    const api = js.match(/https:\/\/[a-z0-9-]+(?:-prod\.lovable\.cloud|\.supabase\.co)/)?.[0];
    if (key && api) return { key, api };
  }
  throw new Error('Could not find the booking API URL and publishable key in the page scripts');
}

export async function scrape({ page, locationSlug, include = '^shared$' }, { dates }) {
  const { key, api } = await discover(page);
  const headers = { apikey: key, 'Content-Type': 'application/json' };
  const locations = await getJson(`${api}/rest/v1/locations?select=id,slug&active=eq.true`, { headers });
  const loc = locations.find((l) => l.slug === locationSlug);
  if (!loc) throw new Error(`Location "${locationSlug}" not found (have: ${locations.map((l) => l.slug).join(', ')})`);

  const from = new Date(`${dates[0]}T00:00:00Z`);
  from.setUTCHours(from.getUTCHours() - 2); // cover London midnight in BST
  const to = new Date(`${dates.at(-1)}T23:59:59Z`);
  const rows = await getJson(`${api}/rest/v1/rpc/get_session_options`, {
    method: 'POST', headers,
    body: JSON.stringify({ _location_id: loc.id, _party: 1, _from: from.toISOString(), _to: to.toISOString() }),
  });
  const keep = new RegExp(include, 'i');
  return rows
    .filter((s) => keep.test(s.booking_type ?? '') && s.seats_total > 0)
    .map((s) => {
      const start = new Date(s.start_time);
      return session({
        id: s.session_id,
        start,
        durationMin: Math.round((new Date(s.end_time) - start) / 60000),
        name: s.session_type,
        capacity: s.seats_total,
        booked: s.seats_total - Math.max(0, s.seats_left ?? s.seats_total),
        price: Number.isFinite(s.price_pence) ? s.price_pence / 100 : null,
      });
    });
}
