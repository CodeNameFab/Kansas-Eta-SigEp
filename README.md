# Kansas Eta SigEp: Programming System

Automation and setup tooling for the VP of Programming at Sigma Phi Epsilon, Kansas Eta (Wichita State).
The handbook that explains the whole system lives in Google Drive:
`KS Eta SigEp Google Drive / 2. VP Programming / Programming System / 00 START HERE - Programming System Handbook`.

**This repository is public. It must never contain member names, emails, phone numbers, attendance, or Drive file IDs.**
All of that stays in the restricted Member Data sheet; the script reads file IDs from that sheet's Settings tab.

## Contents

| Path | What it is |
| --- | --- |
| `apps-script/ProgrammingSystem.gs` | Apps Script bound to the Member Data sheet. Imports Flare attendance PDFs, matches names to the roster, writes counts to the Programming Ledger, rolls up feedback, flags disengaged members. |
| `apps-script/appsscript.json` | Manifest (enables the Drive advanced service). |
| `tools/build_sheets.py` | Rebuilds the Ledger and Member Data spreadsheets as .xlsx (structure only, no data). |
| `tests/parser.test.js` | Tests for the PDF-text parser, roster matching and member summary, using invented names. |

## How the pieces connect

```
Google Calendar (dates)  ──Event ID──►  Programming Ledger (purpose, target, budget, outcomes; counts only)
        │                                     ▲             ▲
        ▼                                     │ counts      │ ratings
Flare (member-facing, check-in)               │             │
        │ full guest list PDF                 │             │
        ▼                                     │             │
Attendance Exports folder ──hourly script──► Member Data (restricted: roster, attendance, summary)
                                                            │
                                     Feedback Form ─────────┘ (prefilled with the Event ID)
```

The Event ID (`YYYY-MM-DD-short-name`) is the key that joins everything.

## Installing the script (one time, about 5 minutes)

1. Open the **Member Data (restricted)** sheet. Extensions > Apps Script.
2. Replace the contents of `Code.gs` with `apps-script/ProgrammingSystem.gs`.
3. Project Settings (gear) > tick "Show appsscript.json manifest file in editor", then paste `apps-script/appsscript.json`.
4. Save, reload the sheet. A **Programming** menu appears.
5. Programming > **Create feedback form (one time)**. Approve the permissions prompt (Drive, Sheets, Forms, Docs, Mail).
6. Programming > **Install hourly automation (one time)**.

Triggers run as the person who installed them. At handover, the next VPP repeats steps 4 and 6.

## Tests

```
node tests/parser.test.js
```

The parser is tuned against sample text until a real Flare export is checked. Parsing keywords live in the Settings tab so a format change does not need a code change.
