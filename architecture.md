# GeoFooter / AES / GURI — Architecture

How the suite is put together and why the pieces sit where they do.
`AGENTS.md` is the quick orientation; this file is the detail behind it.
Decisions and their rationale live in `adr.md`.

## The shape of the system

Four products share one install root and one version number:

| Component | Runs as | Responsibility |
| --------- | ------- | -------------- |
| **AES (GeoFooter)** | Outlook VBA add-in + out-of-process Python | Watch mail, scan it, stamp a risk banner and footer |
| **GURI** | Standalone PySide6 desktop app | Unique record ids, mail triage, deadlines, rules |
| **Aura** | Tab inside GURI | Data-broker opt-out / erasure request tracking |
| **AesRibbonHost** | Optional COM/ribbon host | Ribbon UI surface for AES inside Outlook |

They are separate processes on purpose. The only thing AES runs *inside*
Outlook is thin VBA glue; everything expensive happens elsewhere.

## The main path: a mail arrives

```text
Outlook
  │  NewMailEx / ItemAdd          (UI thread - must return immediately)
  ▼
MSCANEventHandlers ──▶ queue the EntryID, return
  │
  │  wscript nudge (generated .vbs, delayed)
  ▼
MSCANModQueueManager.ProcessQueue
  │  defers while composing and above the in-flight cap
  ▼
MSCANModule1.ProcessEmail
  │  export headers/body to %LOCALAPPDATA%\GeoFooter\
  ▼
aes\geolocate_headers.py          (separate process: compact | full | deep)
  │  geolocation, hops, timing, routes, links, attachments, threat intel
  │  writes a banner PNG + footer HTML, prints the footer path on stdout
  ▼
MSCANModule1.CompleteAsyncFooter
  │  strip any existing AES footer, insert exactly one, mark as scanned
  ▼
Outlook item (HTMLBody written once, ideally)
```

Footer actions are links of the form `aes://…`, handled by
`aes\action_handler.py`, registered as a protocol handler under `HKCU`.

### Why it is shaped like this

Outlook gives add-ins a **single UI thread**. Anything slow on it freezes
typing and scrolling for the user — not a metaphor, actual dropped keystrokes
(`docs/bug_tracker.md` BUG-006). So the design rule is: event handlers enqueue
and return; work happens later, out of process, and re-enters Outlook only to
write a result.

This Outlook build has no usable `Application.OnTime` and no `Application.Run`,
so "later" is implemented by writing a small `.vbs` and launching it with
`wscript`. It reads an inbox item, which fires `Application_ItemLoad`, which
calls back into `MSCANModule1.NudgeAsyncWork`. Ugly, but it is the only
reliable timer available. See `adr.md` ADR-0002.

## Process and trust boundaries

- **Outlook ↔ Python** — plain files plus one stdout line. The scanner prints
  *only* the footer path; anything else on stdout breaks the contract.
- **Python ↔ network** — geolocation, WHOIS, DNS and threat-intel lookups.
  All must be time-bounded; a scan that outlives its deadline is abandoned.
- **Secrets** — API keys are DPAPI-encrypted by `aes\secret_store.py` into
  per-user storage. Never in the repo, never in a settings file under version
  control.
- **Attachments** — exported to a sidecar directory for AV scanning
  (Defender / Norton) in full and deep modes, then released. Compact mode
  skips this entirely.

## Storage

| What | Where |
| ---- | ----- |
| Install root | `%LOCALAPPDATA%\GeoFooter\install_root.txt`, or `GEOFOOTER_ROOT` |
| Runtime data (logs, jobs, sender history, settings) | `%LOCALAPPDATA%\GeoFooter\` |
| GURI records | SQLite by default; PostgreSQL or MySQL optional |
| Local lists (recipients, important domains) | `datastore\` — gitignored |
| Scan output (banners, reports, footers) | `output\` — runtime, gitignored |

Nothing in the suite may hard-code `C:\GeoFooter`. Python resolves paths
through `geofooter\paths.py`, VBA through `VBA\MSCANPaths.bas`. The user sets
the root in GURI → Database → Install root.

## Invariants

These are the properties that must hold. Most of the suite's bug history is a
story of one of them being violated.

1. **Exactly one AES footer per message.** Footers inherited from earlier mail
   in a chain are stripped before a new one is inserted. Detection tolerates
   marker degradation: IMAP strips HTML comments, Word rewrites anchor ids, but
   the rendered heading survives.
2. **No heavy work on the Outlook UI thread.** No `DoEvents` spin loops — they
   re-enter the message pump and steal keystrokes. Sleep via kernel32 instead
   (`MSCANIdle.WaitMs`).
3. **Body writes are rare and deliberate.** Every `HTMLBody` write repaints the
   item. Operations must be idempotent so a rescan does not rewrite an
   unchanged body, and must never fire from a ribbon *paint* callback.
4. **Write to the message on screen once, and never fight for it.** A finished
   footer is applied even to the mail being read (since 1.4.12; waiting for the
   user to click away left the mail unfooted and the result expired). If the
   write conflicts because the item is busy, such as an open window with
   unsaved changes, `CompleteAsyncFooter` leaves it unfooted rather than
   repeating the apply, which only repaints the mail.
5. **VBA modules are pure ASCII** and must be re-imported into Outlook to take
   effect — editing a `.bas` on disk does nothing on its own.

## Observability

`VBA\MSCANHealth.bas` keeps session counters (commits, conflicts, duplicate and
missing footers, mark failures, job timeouts, queue peak, compose and on-screen
deferrals, UI stalls) and emits `HEALTH` lines into the VBA log. Thresholds warn
on a conflict storm, a queue backlog, or any operation holding the UI thread too
long.

`scripts\aes_log_health.py` parses that log and returns a verdict, so a symptom
can be checked against evidence rather than argued about. Observations go in
`performance.md`; confirmed defects in `docs\bug_tracker.md`.

## Extending it

- New Python goes in the matching package (`aes\`, `guri\`, `aura\`,
  `geofooter\`) — not loose at the root and not under `VBA\`.
- New **entry scripts** (launched by path from VBA, the ribbon host or a
  `.bat`) need the standard `sys.path` bootstrap: drop the script's own package
  folder, insert the install root, then import absolutely.
- New VBA modules must be added to `VBA\IMPORT.txt`, and any module that calls
  them has to be imported too.
- New cross-cutting decisions get an ADR in `adr.md`.
