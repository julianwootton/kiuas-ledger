// Wix Bookings sites (class-type services with a shared capacity).
//
// The site's own booking calendar does exactly this, as an anonymous visitor:
//   1. GET  <site>/_api/v1/access-tokens        -> per-app visitor "instance" tokens (no login)
//   2. POST <site>/_api/bookings/v2/services/query          -> services (name, price, type)
//   3. POST <site>/_api/service-availability/v2/time-slots/event -> each slot's totalCapacity / remainingCapacity
// includeNonBookable: true keeps full (sold-out) slots in the response, so they aren't lost.
//
// config: { site: 'https://www.example.co.uk', include?: regex source on service name,
//           exclude?: regex source on service name }

import { USER_AGENT, fromLondon, getJson, session } from '../lib.mjs';

const BOOKINGS_APP = '13d21c63-b5ec-5912-8397-c3a5ddb27a97';

export async function scrape({ site, include, exclude }, { dates }) {
  const tokens = await getJson(`${site}/_api/v1/access-tokens`);
  const auth = tokens.apps?.[BOOKINGS_APP]?.instance;
  if (!auth) throw new Error('No Wix Bookings visitor token (is Wix Bookings installed on this site?)');
  const post = (path, body) => getJson(`${site}${path}`, {
    method: 'POST',
    headers: { Authorization: auth, 'Content-Type': 'application/json', 'User-Agent': USER_AGENT },
    body: JSON.stringify(body),
  });

  const { services = [] } = await post('/_api/bookings/v2/services/query', {
    query: { filter: { appId: BOOKINGS_APP, type: { $in: ['CLASS'] }, 'onlineBooking.enabled': true }, paging: { limit: 100 } },
  });
  const keep = include ? new RegExp(include, 'i') : null;
  const drop = exclude ? new RegExp(exclude, 'i') : null;
  const wanted = services.filter((s) => (!keep || keep.test(s.name)) && !(drop && drop.test(s.name)));
  if (!wanted.length) return [];
  const byId = Object.fromEntries(wanted.map((s) => [s.id, s]));

  const slots = [];
  let cursor;
  for (let i = 0; i < 20; i++) {
    const body = cursor
      ? { cursorPaging: { limit: 500, cursor } }
      : {
          timeZone: 'Europe/London',
          fromLocalDate: `${dates[0]}T00:00:00`,
          toLocalDate: `${dates.at(-1)}T23:59:59`,
          serviceIds: wanted.map((s) => s.id),
          includeNonBookable: true,
          eventFilter: {},
          cursorPaging: { limit: 500 },
        };
    const res = await post('/_api/service-availability/v2/time-slots/event', body);
    slots.push(...(res.timeSlots ?? []));
    cursor = res.pagingMetadata?.cursors?.next;
    if (!res.pagingMetadata?.hasNext || !cursor) break;
  }

  return slots
    .filter((t) => byId[t.serviceId] && t.totalCapacity > 0)
    .map((t) => {
      const svc = byId[t.serviceId];
      const [d, hm] = t.localStartDate.split('T');
      const [hh, mm] = hm.split(':').map(Number);
      const start = fromLondon(d, hh, mm);
      const [d2, hm2] = t.localEndDate.split('T');
      const [eh, em] = hm2.split(':').map(Number);
      const end = fromLondon(d2, eh, em);
      const price = Number(svc.payment?.fixed?.price?.value ?? svc.payment?.varied?.minPrice?.value);
      return session({
        id: `${t.serviceId.slice(0, 8)}:${t.localStartDate}`,
        start,
        durationMin: Math.round((end - start) / 60000),
        name: (t.eventInfo?.eventTitle ?? svc.name).replace(/\s+/g, ' ').trim(),
        capacity: t.totalCapacity,
        booked: t.totalCapacity - (t.remainingCapacity ?? t.totalCapacity),
        waitlist: t.eventInfo?.waitingList ? (t.eventInfo.waitingList.totalCapacity - t.eventInfo.waitingList.remainingCapacity) : '',
        price: Number.isFinite(price) ? price : null,
      });
    });
}
