const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { readExport, sync } = require('../sync');

// In-memory nep-Google-agenda: gedraagt zich als calendar.events van googleapis
function fakeCalendar() {
  const store = new Map();
  const err = code => Object.assign(new Error(`HTTP ${code}`), { code });
  const calendar = { events: {
    async list() { return { data: { items: [...store.values()].filter(e => e.status !== 'cancelled') } }; },
    async insert({ requestBody: b }) { if (store.has(b.id)) throw err(409); store.set(b.id, { ...b }); },
    async update({ eventId, requestBody: b }) { if (!store.has(eventId)) throw err(404); store.set(eventId, { ...b }); },
    async delete({ eventId }) { store.get(eventId).status = 'cancelled'; }
  } };
  return { calendar, store };
}

const sample = path.join(__dirname, 'sample.ics');
const opts = { calendarId: 'test', maxDeleteRatio: 0.5 };

test('insert, idempotent, update/delete, restore via 409', async () => {
  const { calendar, store } = fakeCalendar();
  const exp = readExport(sample);

  assert.deepEqual(await sync(calendar, exp, opts), { insert: 5, update: 0, unchanged: 0, delete: 0 });
  assert.deepEqual(await sync(calendar, exp, opts), { insert: 0, update: 0, unchanged: 5, delete: 0 });

  // Titel van 24 dec wijzigt en het exemplaar van 29 dec verdwijnt
  const exp2 = readExport(sample);
  const standup = exp2.vevents.find(e => e.rrule);
  const d29 = new Date('2026-12-29T08:00:00Z');
  standup.exdate = standup.exdate || {};
  standup.exdate[d29.toISOString().slice(0, 10)] = d29;
  standup.exdate[d29.toISOString()] = d29;
  exp2.vevents.find(e => e.uid === 'AAAA-allday').summary = 'Vrij (kerst)';
  assert.deepEqual(await sync(calendar, exp2, opts), { insert: 0, update: 1, unchanged: 3, delete: 1 });

  // Verwijderd event komt terug -> insert geeft 409 -> update met status confirmed
  assert.deepEqual(await sync(calendar, exp, opts), { insert: 0, update: 2, unchanged: 3, delete: 0 });

  const events = [...store.values()].map(e => [e.start.dateTime || e.start.date, e.summary, e.transparency, e.status || 'active']);
  assert.deepEqual(events.sort(), [
    ['2026-12-01T08:00:00.000Z', 'Standup', 'opaque', 'active'],
    ['2026-12-15T10:00:00.000Z', 'Standup (verschoven)', 'opaque', 'active'],
    ['2026-12-22T08:00:00.000Z', 'Standup', 'opaque', 'active'],
    ['2026-12-24', 'Vrij', 'transparent', 'active'],
    ['2026-12-29T08:00:00.000Z', 'Standup', 'opaque', 'confirmed']
  ]);
});

test('cancelled events and EXDATE are skipped', () => {
  const { buildWanted } = require('../sync');
  const wanted = [...buildWanted(readExport(sample)).values()];
  assert.ok(!wanted.some(b => (b.summary || '').startsWith('Geannuleerd')));
  assert.ok(!wanted.some(b => b.start.dateTime === '2026-12-08T08:00:00.000Z'));
});

test('empty export stops without --force', async () => {
  const { calendar } = fakeCalendar();
  const exp = { ...readExport(sample), vevents: [] };
  await assert.rejects(sync(calendar, exp, opts), /geen afspraken/);
});
