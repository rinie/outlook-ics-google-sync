const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { readExport, sync } = require('../sync');

// In-memory fake Google Calendar: behaves like googleapis calendar.events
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

  // Title of 24 Dec changes and the 29 Dec occurrence disappears
  const exp2 = readExport(sample);
  const standup = exp2.vevents.find(e => e.rrule);
  const d29 = new Date('2026-12-29T08:00:00Z');
  standup.exdate = standup.exdate || {};
  standup.exdate[d29.toISOString().slice(0, 10)] = d29;
  standup.exdate[d29.toISOString()] = d29;
  exp2.vevents.find(e => e.uid === 'AAAA-allday').summary = 'Vrij (kerst)';
  assert.deepEqual(await sync(calendar, exp2, opts), { insert: 0, update: 1, unchanged: 3, delete: 1 });

  // Deleted event comes back -> insert returns 409 -> update with status confirmed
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
  await assert.rejects(sync(calendar, exp, opts), /no appointments/);
});

test('cleanup removes only old ICS imports inside the window', async () => {
  const { cleanupImported, isOldImport } = require('../sync');
  const { calendar, store } = fakeCalendar();
  const at = (id, iCalUID, day, extra = {}) => store.set(id, {
    id, iCalUID, summary: id,
    start: { dateTime: `2026-12-${day}T09:00:00Z` }, end: { dateTime: `2026-12-${day}T10:00:00Z` }, ...extra
  });
  at('md5', '0eb13e5fa127fd99d6d19c4fdb178aab', 10);
  at('raw', '6fefd1e070faf48cf45867455b95ec58010000000083691DEE5E4E84F896411969C370B98', 11);
  at('classic', '040000008200E00074C5B7101A82E00800000000A0B1C2D3', 12);
  at('own', 'abcdefghijklmnopqrstuvwxyz@google.com', 13);
  at('synced', 'd2f0aa@google.com', 14, { extendedProperties: { private: { source: 'outlook-ics' } } });
  at('outside', '1403a3f8d7c44c87276a575d0ad49840', 31);

  assert.equal(isOldImport(store.get('own')), false);
  const from = new Date('2026-12-01T00:00:00Z');
  const to = new Date('2026-12-31T00:00:00Z');
  assert.equal(await cleanupImported(calendar, 'test', from, to, true), 3);
  assert.ok([...store.values()].every(e => !e.status), 'dry run deletes nothing');

  assert.equal(await cleanupImported(calendar, 'test', from, to, false), 3);
  const left = [...store.values()].filter(e => e.status !== 'cancelled').map(e => e.id).sort();
  assert.deepEqual(left, ['outside', 'own', 'synced']);
});

test('withRetry retries rate-limit errors and passes others through', async () => {
  const { withRetry } = require('../sync');
  let calls = 0;
  const flaky = { events: {
    async list() { calls++; if (calls < 3) throw Object.assign(new Error('Rate Limit Exceeded'), { code: 403 }); return { data: { items: [] } }; },
    async insert() { throw Object.assign(new Error('Forbidden'), { code: 403 }); },
    async update() {}, async delete() {}
  } };
  const cal = withRetry(flaky, { baseMs: 1 });
  assert.deepEqual(await cal.events.list({}), { data: { items: [] } });
  assert.equal(calls, 3);
  await assert.rejects(cal.events.insert({}), /Forbidden/);
});

test('raw Outlook UIDs get the same ids as fix-ics UIDs', async () => {
  const { normalizeUid } = require('../sync');
  const { createHash } = require('node:crypto');
  const { calendar } = fakeCalendar();
  const raw = path.join(__dirname, 'raw-outlook.ics');

  // Same export as fix-ics.js wrote it: first UID line replaced by its md5
  const fixed = readExport(raw);
  const text = require('node:fs').readFileSync(raw, 'utf8');
  const firstLine = new Map([...text.matchAll(/^UID:(\S+)\r?\n[\t ](\S+)/gm)].map(m => [m[1] + m[2], m]));
  for (const ev of fixed.vevents) {
    const [, head, rest] = firstLine.get(ev.uid);
    ev.uid = createHash('md5').update(head).digest('hex') + rest;
    assert.equal(normalizeUid(ev.uid), ev.uid, 'already hashed UIDs stay as they are');
  }

  assert.deepEqual(await sync(calendar, fixed, opts), { insert: 3, update: 0, unchanged: 0, delete: 0 });
  assert.deepEqual(await sync(calendar, readExport(raw), opts), { insert: 0, update: 0, unchanged: 3, delete: 0 });
});

test('override without a title gets the title of its series', () => {
  const { buildWanted } = require('../sync');
  const wanted = [...buildWanted(readExport(path.join(__dirname, 'raw-outlook.ics'))).values()];
  const moved = wanted.find(b => b.start.dateTime === '2027-01-07T15:00:00.000Z');
  assert.equal(moved.summary, 'Team update');
});
