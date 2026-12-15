# outlook-ics-google-sync

Eenrichtings-sync van een Outlook (M365) agenda-export (.ics-bestand) naar een aparte Google Calendar via de Google Calendar API. Graph en een gepubliceerde ICS-URL vallen af (tenant/beleid); input is een handmatige export uit Outlook desktop ("Agenda opslaan", volledige details, met datumbereik).

## Bestanden
- `sync.js` — alle logica. Exporteert `readExport`, `buildWanted`, `sync` voor tests.
- `mapping.json` — veldmapping ICS → Google, tijdzone, skip-regels, busy-status. Mappings blijven in dit bestand, niet in code.
- `config.json` (lokaal, niet in git) / `config.example.json` — bestandspaden, calendarId, maxDeleteRatio.
- `sync.cmd` — starter voor Windows (CMD, geen PowerShell).
- `test/sample.ics`, `test/sync.test.js` — Outlook-achtige testexport en tests (`npm test`) met een in-memory nep-Google-agenda.
- Niet committen: `credentials.json`, `token.json`, `state.json`, `*.ics` (behalve test/).

## Ontwerp
- Parsen en herhalingen uitklappen met `node-ical` (`expandRecurringEvent`, handelt Windows-tijdzones, EXDATE en RECURRENCE-ID af).
- Venster = exportbereik uit `X-CALSTART`/`X-CALEND` (node-ical: `vcalendar.CALSTART`/`CALEND`). Zonder die headers stopt het script.
- Google event-id = SHA-1 hex van `UID` (enkel event) of `UID|oorspronkelijke start ISO` (exemplaar van reeks; voor overrides de RECURRENCE-ID). Hex valt binnen Google's toegestane id-tekens `0-9a-v`.
- Events dragen `extendedProperties.private.source=outlook-ics` en `hash` (SHA-1 van de body).
- Per run: bestaande events in venster ophalen (filter op source) → ontbrekend: insert (409 → update met `status: confirmed`, herstelt eerder verwijderde) → hash anders: update → gelijk: overslaan → in Google maar niet in export én volledig binnen venster: delete.
- Remmen: stop bij lege export, bij > `maxDeleteRatio` verwijderingen, bij export niet nieuwer dan `state.json.lastMtime`. `--force` overrulet.
- `--cleanup-import`: verwijdert events uit de eerdere Google-import van fix-ics.js (iCalUID = md5(UID), ook md5(UID + "\r") voor de variant die \r meehashte).
- Vlaggen: `--dry-run`, `--force`, `--cleanup-import`. Eerste positionele argument = pad naar .ics.

## Status
- Getest tegen de nep-agenda in `test/sync.test.js` (insert, idempotente tweede run, update, delete, herstel via 409). Nog niet getest tegen echte Google API of een echte export.
- OAuth via `@google-cloud/local-auth` (Desktop-client, scope `calendar.events`), refresh token in `token.json`.

## Volgende stappen
1. `credentials.json` neerzetten, calendarId in `config.json`, `npm install`.
2. `sync.cmd "<export>.ics" --dry-run --cleanup-import --force` en uitvoer controleren.
3. Echte run; daarna eventueel automatisch starten bij een nieuwe export.

## Voorkeuren van de gebruiker
Node.js boven Python, CMD boven PowerShell/Bash, mappings gescheiden van code, direct en zonder omhaal antwoorden (Nederlands).
