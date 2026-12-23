# outlook-ics-google-sync

One-way sync from an Outlook (Microsoft 365) calendar export (`.ics`) to a separate Google Calendar, via the Google Calendar API. Use it when Microsoft Graph and published ICS URLs are blocked by tenant policy: export the calendar from Outlook desktop (*Save Calendar*, full details, with a date range) and run the sync.

- Expands recurring events (including Windows time zones, EXDATE and moved occurrences) with `node-ical`.
- Stable Google event ids derived from the Outlook UID, so re-runs are idempotent. Raw Outlook UIDs and UIDs already hashed by the older `fix-ics.js` step map to the same id.
- Inserts, updates and deletes only events it created itself (tagged `source=outlook-ics`), only within the export's date range.
- Safety brakes: stops on an empty export, on too many deletions (`maxDeleteRatio`), or when the export is not newer than the last sync. `--force` overrides.

## Setup

1. Create a Google Cloud OAuth client of type *Desktop app* with the Calendar API enabled, and save it as `credentials.json`.
2. `cp config.example.json config.json` and fill in the target `calendarId`.
3. `npm install`

`credentials.json`, `token.json`, `config.json`, `state.json` and your `.ics` exports are git-ignored. Never commit them.

## Usage

```
node sync.js path/to/export.ics --dry-run
node sync.js path/to/export.ics
```

Flags: `--dry-run`, `--force`, `--cleanup-import` (removes, within the export range, events from earlier manual ICS imports, recognised by the iCalUID patterns in `mapping.json` `oldImport`; events created in Google itself are kept). On Windows, `sync.cmd` does the same.

Field mapping, time zone and skip rules live in `mapping.json`.

## Development

```
npm run lint
npm test
```

Tests run against an in-memory fake Google Calendar and the synthetic `test/sample.ics`; no network or credentials needed.

## License

MIT
