// Checkfront (Skuna Boats). Checkfront's public API returns, for one item on one day, every
// timeslot with A (units still free to start then) and B (units in use then):
//   GET https://<host>/api/3.0/item/<id>?start_date=YYYY-MM-DD&end_date=YYYY-MM-DD
// No key is needed. Ask for one day at a time: a date range drops the per-slot counts.
//
// The list mixes real departures with in-between times that only exist to block a boat
// while it is out. Departures carry `rate_weight`; a departure that can't be sold has none
// but has B > 0. We keep those two kinds and drop slots where A + B is 0 (closed).
//
// What a row means:
// - capacity = A + B, booked = B. For a private boat item the unit is a boat; for a shared
//   item it is a seat.
// - B counts units *in use* at that time, not bookings that start then. A 2-hour private
//   hire therefore shows as booked on each departure it overlaps. That is the right
//   measure of "could a customer still book this departure", but summing B over a day
//   overcounts bookings.
// - price is per person: per-boat prices (priced at the 4-guest minimum, param
//   `noofguestsmin4`) are divided by 4, which matches Skuna's own "From £x p.p." labels.
//
// config: { host, itemId, durationMin, product }

import { fromLondon, getJson, session } from '../lib.mjs';

const MIN_GUESTS = 4;

function pricePerPerson(price) {
  if (!price || typeof price !== 'object') return null;
  if (Number.isFinite(Number(price.guests))) return Number(price.guests);
  if (Number.isFinite(Number(price.noofguestsmin4))) return Number(price.noofguestsmin4) / MIN_GUESTS;
  return null;
}

export async function scrape({ host, itemId, durationMin, product }, { dates }) {
  const out = [];
  for (const date of dates) {
    const j = await getJson(`https://${host}/api/3.0/item/${itemId}?start_date=${date}&end_date=${date}`);
    const day = j.item?.rate?.dates?.[date.replaceAll('-', '')];
    if (!day) continue;
    const price = pricePerPerson(day.price);
    for (const t of day.timeslots ?? []) {
      const a = Number(t.A ?? 0);
      const b = Number(t.B ?? 0);
      if (!t.start_time || !(t.rate_weight || b > 0) || a + b === 0) continue;
      const [h, m] = t.start_time.split(':').map(Number);
      out.push(session({
        id: `${itemId}:${date}T${t.start_time}`,
        start: fromLondon(date, h, m),
        durationMin,
        name: product,
        capacity: a + b,
        booked: b,
        price,
      }));
    }
    await new Promise((r) => setTimeout(r, 300)); // be gentle: one small request per item-day
  }
  return out;
}
