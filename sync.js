// Outlook ICS export -> Google Calendar (one-way)
// Usage: node sync.js [export.ics] [--dry-run] [--force] [--cleanup-import]
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const ical = require('node-ical');

const mapping = JSON.parse(fs.readFileSync(path.join(__dirname, 'mapping.json'), 'utf8'));

const sha1 = s => crypto.createHash('sha1').update(s).digest('hex');
const val = v => (v && typeof v === 'object' && 'val' in v) ? v.val : v;

// Raw Outlook UIDs get the form fix-ics.js gave them: md5 of the first folded line
// (71 characters after "UID:") plus the rest. Raw and preprocessed exports of the
// same event then share one Google event id.
const RAW_OUTLOOK_UID = /^040000008200E0[0-9A-F]+$/i;
const UID_FIRST_LINE = 71;

function normalizeUid(uid) {
  if (!RAW_OUTLOOK_UID.test(uid)) return uid;
  const head = crypto.createHash('md5').update(uid.slice(0, UID_FIRST_LINE)).digest('hex');
  return head + uid.slice(UID_FIRST_LINE);
}

function parseIcsDate(s) {
  const m = /^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2}))?Z?$/.exec(s || '');
  if (!m) return null;
  return new Date(Date.UTC(+m[1], m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)));
}

function localDate(d) {
  // YYYY-MM-DD in the calendar time zone, for all-day events
  return new Intl.DateTimeFormat('sv-SE', { timeZone: mapping.timeZone }).format(d);
}

function readExport(file) {
  const data = ical.sync.parseFile(file);
  const cal = data.vcalendar || {};
  const from = parseIcsDate(cal.CALSTART);
  const to = parseIcsDate(cal.CALEND);
  if (!from || !to) throw new Error('No X-CALSTART/X-CALEND in export; export with a date range.');
  const vevents = Object.values(data).filter(e => e && e.type === 'VEVENT');
  return { from, to, vevents };
}

function shouldSkip(ev) {
  const status = String(val(ev.status) || '').toUpperCase();
  const summary = String(val(ev.summary) || '');
  return mapping.skip.status.includes(status) ||
    mapping.skip.summaryPrefix.some(p => summary.startsWith(p));
}

function toGoogleBody(inst, series) {
  const ev = inst.event;
  const body = {};
  for (const [gField, icsField] of Object.entries(mapping.fields)) {
    const v = val(ev[icsField]);
    if (v) body[gField] = String(v);
  }
  // Outlook can leave the title out of an override; use the title of the series
  if (!body.summary && val(series.summary)) body.summary = String(val(series.summary));
  if (inst.isFullDay) {
    body.start = { date: localDate(inst.start) };
    body.end = { date: localDate(inst.end) };
  } else {
    body.start = { dateTime: inst.start.toISOString(), timeZone: mapping.timeZone };
    body.end = { dateTime: inst.end.toISOString(), timeZone: mapping.timeZone };
  }
  const busy = String(val(ev[mapping.busyStatus.property]) || '').toUpperCase();
  body.transparency = mapping.busyStatus.transparent.includes(busy) ? 'transparent' : 'opaque';
  return body;
}

// All wanted Google events within the export range: Map<googleId, body>
function buildWanted({ from, to, vevents }) {
  const wanted = new Map();
  for (const ev of vevents) {
    const uid = normalizeUid(ev.uid);
    if (ev.recurrenceid && !ev.rrule) continue; // standalone override, handled via its series
    for (const inst of ical.expandRecurringEvent(ev, { from, to })) {
      if (shouldSkip(inst.event)) continue;
      // Key: UID + original start, so a moved occurrence keeps its id
      const original = inst.isOverride ? inst.event.recurrenceid : inst.start;
      const key = (inst.isRecurring || inst.isOverride) ? `${uid}|${original.toISOString()}` : uid;
      const id = sha1(key);
      const body = toGoogleBody(inst, ev);
      const hash = sha1(JSON.stringify(body));
      body.id = id;
      body.extendedProperties = { private: { source: mapping.sourceTag, hash } };
      wanted.set(id, body);
    }
  }
  return wanted;
}

function fullyInside(ev, from, to) {
  const s = new Date(ev.start.dateTime || ev.start.date);
  const e = new Date(ev.end.dateTime || ev.end.date);
  return s >= from && e <= to;
}

async function listExisting(calendar, calendarId, from, to) {
  const existing = new Map();
  let pageToken;
  do {
    const res = await calendar.events.list({
      calendarId,
      timeMin: from.toISOString(),
      timeMax: to.toISOString(),
      privateExtendedProperty: `source=${mapping.sourceTag}`,
      singleEvents: true,
      showDeleted: false,
      maxResults: 2500,
      pageToken
    });
    for (const ev of res.data.items || []) existing.set(ev.id, ev);
    pageToken = res.data.nextPageToken;
  } while (pageToken);
  return existing;
}

async function upsert(calendar, calendarId, body) {
  try {
    await calendar.events.insert({ calendarId, requestBody: body });
    return 'insert';
  } catch (e) {
    // 409: id already exists (also when deleted earlier) -> update and make it active again
    if (e.code !== 409) throw e;
    await calendar.events.update({ calendarId, eventId: body.id, requestBody: { ...body, status: 'confirmed' } });
    return 'update';
  }
}

async function sync(calendar, exp, opts = {}) {
  const { calendarId, dryRun, force, maxDeleteRatio } = opts;
  const wanted = buildWanted(exp);
  if (wanted.size === 0 && !force) throw new Error('Export has no appointments within the range; stopped (use --force to delete anyway).');

  const existing = await listExisting(calendar, calendarId, exp.from, exp.to);
  const stats = { insert: 0, update: 0, unchanged: 0, delete: 0 };

  for (const [id, body] of wanted) {
    const cur = existing.get(id);
    if (cur && cur.extendedProperties?.private?.hash === body.extendedProperties.private.hash) {
      stats.unchanged++;
      continue;
    }
    if (dryRun) { stats[cur ? 'update' : 'insert']++; console.log(`  ${cur ? 'UPDATE' : 'INSERT'} ${body.start.dateTime || body.start.date} ${body.summary || ''}`); continue; }
    if (cur) {
      await calendar.events.update({ calendarId, eventId: id, requestBody: body });
      stats.update++;
    } else {
      stats[await upsert(calendar, calendarId, body)]++;
    }
  }

  const toDelete = [...existing.values()].filter(ev => !wanted.has(ev.id) && fullyInside(ev, exp.from, exp.to));
  if (existing.size > 0 && toDelete.length / existing.size > maxDeleteRatio && !force) {
    throw new Error(`${toDelete.length} of ${existing.size} appointments would be deleted; stopped (use --force if this is right).`);
  }
  for (const ev of toDelete) {
    if (dryRun) { console.log(`  DELETE ${ev.start.dateTime || ev.start.date} ${ev.summary || ''}`); stats.delete++; continue; }
    await calendar.events.delete({ calendarId, eventId: ev.id });
    stats.delete++;
  }
  return stats;
}

// Is this event from an earlier manual ICS import (not a sync event, iCalUID matches mapping.oldImport)?
function isOldImport(ev) {
  if (ev.extendedProperties?.private?.source === mapping.sourceTag) return false;
  return mapping.oldImport.iCalUID.some(p => new RegExp(p).test(ev.iCalUID || ''));
}

// Removes events from earlier ICS imports (Google import, fix-ics.js) within the export range.
// Per occurrence, so recurrences outside the range are kept.
async function cleanupImported(calendar, calendarId, from, to, dryRun) {
  let removed = 0;
  let pageToken;
  do {
    const res = await calendar.events.list({
      calendarId, timeMin: from.toISOString(), timeMax: to.toISOString(),
      singleEvents: true, showDeleted: false, maxResults: 2500, pageToken
    });
    for (const ev of res.data.items || []) {
      if (!isOldImport(ev) || !fullyInside(ev, from, to)) continue;
      console.log(`  ${dryRun ? 'WOULD DELETE' : 'DELETED'} (old import) ${ev.start.dateTime || ev.start.date} ${ev.summary || ''}`);
      if (!dryRun) await calendar.events.delete({ calendarId, eventId: ev.id });
      removed++;
    }
    pageToken = res.data.nextPageToken;
  } while (pageToken);
  return removed;
}

// Retries Calendar API calls on rate limiting (403/429) with exponential backoff
function withRetry(calendar, { tries = 6, baseMs = 1000 } = {}) {
  const events = {};
  for (const name of ['list', 'insert', 'update', 'delete']) {
    events[name] = async (params) => {
      for (let attempt = 0; ; attempt++) {
        try {
          return await calendar.events[name](params);
        } catch (e) {
          const limited = (e.code === 403 || e.code === 429) && /rate limit/i.test(e.message || '');
          if (!limited || attempt >= tries - 1) throw e;
          await new Promise(r => setTimeout(r, baseMs * 2 ** attempt));
        }
      }
    };
  }
  return { events };
}

async function getCalendar(config) {
  const { google } = require('googleapis');
  const tokenPath = path.join(__dirname, config.tokenFile);
  const credPath = path.join(__dirname, config.credentialsFile);
  let auth;
  if (fs.existsSync(tokenPath)) {
    auth = google.auth.fromJSON(JSON.parse(fs.readFileSync(tokenPath, 'utf8')));
  } else {
    const { authenticate } = require('@google-cloud/local-auth');
    auth = await authenticate({ keyfilePath: credPath, scopes: ['https://www.googleapis.com/auth/calendar.events'] });
    const keys = JSON.parse(fs.readFileSync(credPath, 'utf8'));
    const key = keys.installed || keys.web;
    fs.writeFileSync(tokenPath, JSON.stringify({
      type: 'authorized_user',
      client_id: key.client_id,
      client_secret: key.client_secret,
      refresh_token: auth.credentials.refresh_token
    }, null, 2));
  }
  return withRetry(google.calendar({ version: 'v3', auth }));
}

async function main() {
  // config.json is only read here, so tests can load sync.js without a local config
  const config = JSON.parse(fs.readFileSync(path.join(__dirname, 'config.json'), 'utf8'));
  const args = process.argv.slice(2);
  const flags = new Set(args.filter(a => a.startsWith('--')));
  const icsFile = args.find(a => !a.startsWith('--')) || config.icsFile;
  const dryRun = flags.has('--dry-run');
  const force = flags.has('--force');
  const cleanupImport = flags.has('--cleanup-import');

  if (!fs.existsSync(icsFile)) throw new Error(`File not found: ${icsFile}`);

  const statePath = path.join(__dirname, config.stateFile);
  const state = fs.existsSync(statePath) ? JSON.parse(fs.readFileSync(statePath, 'utf8')) : {};
  const mtime = fs.statSync(icsFile).mtimeMs;
  if (state.lastMtime && mtime <= state.lastMtime && !force) {
    console.log('Export is not newer than the last sync; nothing to do (use --force to sync anyway).');
    return;
  }

  const exp = readExport(icsFile);
  console.log(`Export: ${icsFile}`);
  console.log(`Range: ${exp.from.toISOString()} to ${exp.to.toISOString()}${dryRun ? '  [DRY RUN]' : ''}`);

  const calendar = await getCalendar(config);

  if (cleanupImport) {
    const n = await cleanupImported(calendar, config.calendarId, exp.from, exp.to, dryRun);
    console.log(`Old import: ${n} event(s) ${dryRun ? 'found' : 'deleted'}`);
  }

  const stats = await sync(calendar, exp, {
    calendarId: config.calendarId, dryRun, force, maxDeleteRatio: config.maxDeleteRatio
  });
  console.log(`New: ${stats.insert}  Changed: ${stats.update}  Unchanged: ${stats.unchanged}  Deleted: ${stats.delete}`);

  if (!dryRun) fs.writeFileSync(statePath, JSON.stringify({ lastMtime: mtime, lastRun: new Date().toISOString() }, null, 2));
}

module.exports = { readExport, normalizeUid, buildWanted, sync, isOldImport, cleanupImported, withRetry };

if (require.main === module) {
  main().catch(err => { console.error('ERROR:', err.message); process.exit(1); });
}
