# GeoFooter / AES / GURI — Work log

Append an entry **whenever meaningful code or project-doc changes are made**. Newest entries at the top.

## Format

```
### YYYY-MM-DD — short title
- What changed (files / modules)
- Why (user goal or bug)
- Follow-up (re-import VBA, restart Outlook, etc.) if any
```

---

### 2026-12-18 — 1.9.0: **Commit the AES Settings Version tab, log size floor and spin-box chevrons (1.9.0)**

- What: `aes/settings_dialog.py`, `aes/settings_panels.py`, `assets/icons/chevron_up.svg`, last edited 2026-09-30 and never committed.
  - `build_version_panel`: version, build stamp, `VERSION` file and ribbon host `<Version>` (red on mismatch), `git` commit / branch / dirty state (5 s timeout, no console window), release notes from `geofooter/version.py`. Added as a "Version" tab before Console, with a fallback label if the panel cannot be built.
  - Logging: `DEFAULT_LOGGING["max_mib"]` 0 → 16, `_normalize_logging` floors at 4 and reads 0 as 16, the spin box range starts at 4 and the "0 = unlimited" wording is gone.
  - Stylesheet: `QSpinBox` up/down buttons drawn as the chevron SVGs.
- Minor bump: a new tab, per the versioning rule.
- Changed today: a stylesheet comment that named a `_chevron_style()` function which does not exist.
- Checked: the panel and a spin box rendered to an image with the dialog's stylesheet (values and chevrons correct); `_normalize_logging` gives 16 for 0, 4 for 2, 16 for a non-number and for a missing key. Not checked: the full dialog opened from Outlook.
- Note: "uncommitted changes" on the Checkout line also counts untracked files, so it shows on this PC while `1.5.36`, `scripts/_vba_review.py` and `AesRibbonHost/bin/Release_1.5.63/` sit in the folder.
- Follow-up: none. No VBA re-import.

### 2026-12-18 — 1.8.24: **Commit architecture.md, adr.md and the AGENTS.md changes that point at them (1.8.24)**

- What: `architecture.md` and `adr.md` (written 2026-09-30, untracked), `AGENTS.md` (rule 10 on queued tasks, pointers to the two files and `performance.md`, the "which file does a note belong in" table, tables re-aligned), `.markdownlint.json` (line-length rule MD013 off).
- Why: the working `AGENTS.md` has been the one agents read; the committed copy lacked rule 10 and named no architecture files.
- Corrected before committing: `architecture.md` said `MSCANIdle.IsItemOnScreen` defers the footer while a mail is selected or open. Nothing calls that function now; since 1.4.12 `CompleteAsyncFooter` applies the footer to the mail on screen and leaves a busy item unfooted. The diagram line and invariant 4 say so.
- Not re-checked: the rest of both files against the code. They describe the suite as of 2026-09-30; the module and function names they cite still exist.
- Follow-up: none.

### 2026-12-18 — 1.8.23: **Commit the log-health artifact report, with its folder lookup corrected (1.8.23)**

- What: `scripts/aes_log_health.py`, last edited 2026-09-30 and never committed: a `job_timeout` counter ("passed its" deadline lines) and a "Scan artifacts on disk" section with a verdict line for each folder over its threshold.
- Corrected before committing: `artifact_locations` imported `install_root` from `geofooter.paths`, which does not exist (the function is `get_install_root`), and the script is run by path so `geofooter` was not importable anyway. The failure was swallowed and `output\` was looked for under `%LOCALAPPDATA%\GeoFooter`, so five of the seven rows never appeared. It now puts the install root on `sys.path`, calls `get_install_root`, and falls back to the script's parent folder.
- Run today (window 2026-12-18, 1540 lines): with the correction the report shows all seven rows. Logged from it: BUG-046 (output grows without limit), updates on BUG-036 and BUG-038 (one stall each), PERF-003 (tick script write failed twice after wake), PERF-004 (open mail left without a footer).
- Follow-up: BUG-046 needs a decision on risk reports, which older mail links to.

### 2026-12-18 — 1.8.22: **Commit the Ollama history.md support that gui.py already calls (1.8.22)**

- What: `guri/ollama_client.py`, last edited 2026-09-30 and never committed: `history_path`, `read_history`, `ensure_history_file`, `compose_system_prompt`, the three `history_*` config keys, and `chat(include_history=True)`.
- Why it mattered: `guri/gui.py` has called these since `6e3f211` (2026-10-08), so the repository's GURI had a history setting that could not work (BUG-044, closed by this commit).
- `.gitignore`: `/history.md`. It holds the user's own notes about people and projects.
- Checked: missing file and current template give an empty string; a filled-in file is appended between the "Standing context" markers; config keys round-trip through `load_config`. Not checked: a live Ollama request.
- Found: the `history.md` on this PC is from the earlier template and is sent as it stands (BUG-045, open). The file was left alone.
- Follow-up: BUG-045.

### 2026-12-18 — 1.8.21: **Commit the reply-need detection left in the working tree (1.8.21)**

- What: `guri/action_detector.py` and `tests/test_action_detector.py`, last edited 2026-09-30 and never committed. The user asked for everything outstanding to be committed.
- `analyse_reply_need` replaces "any `?` means reply": `strip_quoted_history` (only what this sender wrote), `looks_like_bulk_mail` (no-reply local parts, unsubscribe furniture), `classify_question` (direct / personal / open / rhetorical / courtesy), a 0-100 confidence with a threshold of 40, Cc damped to 60%. RSVP, approve and review wording no longer count on bulk mail. `DetectedMail` gains `reply_confidence`, `bulk`, `questions`.
- Added today: a `test_reply_need_cases` wrapper so pytest runs the 13 cases (it was a script only).
- Checked: 13/13 cases and the unit checks pass; 135 pass with `--ignore=tests/test_guri_import.py`. Not checked: the GURI window itself.
- Follow-up: none.

### 2026-12-18 — 1.8.20: **Footer strip keeps its layout in Outlook for Android (1.8.20)**

- Symptom (user screenshot, Android foldable, about 780 px): quip, AURA chip and copyright each on their own line at the left; A/E/S bunched at the top; rows wrapping to three lines; "ASPR / RN" under the buttons. Logged as BUG-042.
- Cause: Outlook for Android deletes `align` from `<table>` (hteumeuleu/email-bugs#111). Reproduced exactly in Edge by removing that attribute.
- Fix (`aes/geolocate_headers.py`, one markup for every client, no conditional comments because IMAP stores strip them):
  - `_footer_float` and the AURA chip table: `float:left|right` beside `align`.
  - Mirror spacer: `max-width:0vw; max-width:calc((100% - Npx) * 999)`, so it gives up its room when the centred text plus the side item do not fit on one line. `N` comes from the new `_flow_text_px`.
  - `flow_separators`: a label and its dot are one inline-block; `soft=True` (line 2 only) adds `<wbr>` after spaces and after the dots and colons of a long host name or address. Line 1 is left alone because VBA finds the footer by its heading text.
  - Quick actions: label, the five chips as a group, and the ASPR + RN run are inline-blocks; the row cell has `overflow-wrap:anywhere`.
  - Letters column: `height:100%` on the nested table and `height:1px` on its cell, so a browser spreads A/E/S down the strip.
- Word's engine, measured by pixel diff of a hidden Word render before and after at 1400 / 1000 / 700 / 500 px: it skips `float`, `display:inline-block`, `overflow-wrap`, the height pair, `calc()` and `vw`. It **obeys `max-width:0` and `0px` on a table** (the spacer vanished and rows 1 and 3 moved), which is why the fallback is in `vw`. Remaining difference: `<wbr>` moves two letters of the host name by one pixel (145, 0, 14 and 98 pixels of about a million).
- Checked: Edge with the app's limits applied at 344 / 412 / 600 / 780 px (780: strip 133 px tall, letters within 6 px of their row centres, nothing past the right edge); plain Edge at 1100 / 1500 px unchanged in structure. Tests: 3 added and 1 updated in `tests/test_report_attachment.py`; 134 pass with `--ignore=tests/test_guri_import.py`.
- Not checked: the Outlook for Android app itself, iOS Outlook, Gmail. At 344 px the strip is orderly but about 400 px tall; shrinking the logo column on small phones would need a `<style>` block and was left out.
- Also logged: BUG-043 (`tests/test_guri_import.py` aborts pytest collection).
- Follow-up: rescan a mail and look at it on the phone, then close BUG-042. No VBA re-import.

### 2026-11-19 — 1.8.19: **Importer: wait for File > Remove to be available (1.8.19)**

- Symptom: `Import_VBA_ViaUi.ps1` failed twice at "Removing MSCANAppBootstrap" with "Menu item is disabled: File > Remove"; the session was left on the per-send prompt as designed. A read-only check seconds later showed the command enabled.
- Fix (`scripts/Import_VBA_ViaUi.ps1`, `Remove-Module`): select the node, poll `MenuEnabled("File","Remove")` every 0.75 s for up to 20 s, then invoke.
- Checked: full import ran straight after: 20 modules, Compile OK, saved.
- Follow-up: none.

### 2026-11-19 — 1.8.18: **Make the BGP lookup dependable (1.8.18)**

- Symptom: first live mail on 1.8.16 showed `BGP scan: UNVERIFIED - no reply`.
- Measured from this PC: RIPEstat `network-info` for one address timed out at 5 s and at 20 s, then answered in 0.1 s; other endpoints answered in 0.1 s, then stalled on a later run. A verified TLS attempt fails first every time (HTTPS inspection) before the unverified retry.
- Fix (`aes/route_checks.py`):
  - `_dns_origin`: prefix and origin ASNs from Team Cymru's `origin.asn.cymru.com` / `origin6` TXT zone (dnspython, 4 s lifetime); RIPEstat `network-info` is the fallback.
  - `_ripestat`: three tries at (3 s connect, 4 s read); remembers that TLS verification fails so later calls skip the doomed attempt; stops at a per-scan deadline (`_DEADLINE`: 12 s Basic, 45 s Full) set by `check_bgp`.
  - `rpki_unknown` on a hop whose origin is known but whose RPKI status never arrived; `banner_note` then says `BGP scan: origin OK, RPKI unverified`.
- Checked live: three addresses resolved with RPKI status in 0.2-1.3 s each. Tests: two added (13 in `tests/test_route_integrity.py`).
- Not established: whether the stalls are RIPEstat's or local HTTPS inspection.
- Follow-up: none.

### 2026-11-19 — 1.8.17: **Count only the attachments a reader sees (1.8.17)**

- Symptom: top strip said `Attach: 9` on a reply whose only listed attachment was AES's own report; the rest were inline signature / quoted images.
- Cause: `BuildAttachmentSummary` counted every part except AES's own, and Python reported `len(results)` of everything exported for scanning.
- Fix:
  - `VBA\MSCANModule1.bas`: `IsInlineBodyAttachment` (hidden flag, or content id with the MHTML-ref flag, or content id on an image type, or an OLE object). The summary now carries `visible=N` beside `count=N`. Export and scanning are unchanged: inline parts are still scanned.
  - `aes/geolocate_headers.py`: `_visible_attachment_counts` shows `visible`, raised to the number of failed parts so an inline file with a bad verdict is never hidden. Without the field (older VBA) the count is unchanged.
- Tests: one added to `tests/test_report_attachment.py`. The VBA function is not exercised by a test (needs live attachments).
- Follow-up: **VBA re-import + Outlook restart.** Mails already scanned keep their old count until rescanned.

### 2026-11-19 — 1.8.16: **Always run the BGP scan and state its assessment in the strip (1.8.16)**

- Request: the strip must not say "BGP risks not checked"; check them, then say the scan was done and the assessment, briefly.
- `aes/route_checks.py`:
  - `check_bgp` (Basic/lite): uses the marked exit hop, else the first public hop, so a mail with any internet hop is always assessed. Marks `bgp_attempted` on each hop it asks about.
  - `_ripestat`: two tries per request; a failure is no longer cached, so the next scan asks again.
  - `integrity_summary` reports `bgp_attempted`.
  - `banner_note`: `BGP scan: no risks` / `no risks (N advisory)` / `RISK - ...` / `n/a - internal route` / `UNVERIFIED - no reply` (warns). "No risks" still requires an announcement to have been read.
- Tests: `tests/test_route_integrity.py` updated, three added (fallback hop, exit hop preferred, unanswered lookup retried and not cached).
- Follow-up: none.

### 2026-11-19 — 1.8.15: **Importer: retry the send-hold write and undo it when it fails (1.8.15)**

- Symptom: `Import_VBA_ViaUi.ps1` failed with "ThisOutlookSession code did not match after paste" at "Holding sends while modules are replaced". No restore ran. A second run succeeded.
- Cause: `$guardOn` was set after `Set-ThisOutlookSessionCode`. That function pastes, then verifies by copying the pane back; if the paste landed and the read-back lost the clipboard, the silent `Cancel = True` stub was live while the catch block reported "the send hold had not been placed".
- Fix (`scripts/Import_VBA_ViaUi.ps1`):
  - `Set-ThisOutlookSessionCode` retries the paste + read-back up to three times, logging each failed attempt.
  - `$guardOn = $true` is set before the write, so a failure goes through `Restore-AfterFailure`.
  - `Restore-AfterFailure`'s last resort reads the editor and reports the real state (previous code still there / per-send prompt in place / unknown) instead of always claiming sends are held.
- Checked: script parses; `-SelfTest FailBeforeRemove` run live: hold placed, failure raised, previous code restored, sync state restored. The retry branch itself was not forced.
- Follow-up: none. No VBA change.

### 2026-11-19 — 1.8.14: **Show the BGP result in the top status strip (1.8.14)**

- Request: the top banner should mention BGP risks, and say they were checked and none found when there are none.
- `aes/route_checks.py`: `banner_note(summary)` turns the existing `integrity_summary` into one phrase plus a warn flag. "Checked - none found" needs `bgp_checked > 0`; otherwise "BGP risks not checked". `bgp-rpki-invalid`, `bgp-multiple-origins` and `tromboning` are risks; `bgp-origin-mismatch` alone is an advisory count.
- `aes/geolocate_headers.py`: `_build_top_of_mail_banners` takes `route_integrity` and appends the note after the RiskTable note; a BGP risk sets the amber warn style.
- Note: a Basic (compact) scan checks BGP on the sending exit hop only, so the strip reports that hop.
- Tests: four added to `tests/test_route_integrity.py`.
- Follow-up: none.

### 2026-11-19 — 1.8.13: **Keep the right-hand border on the top status strip (1.8.13)**

- Symptom: the status strip at the top of a mail (seen quoted in a reply) had top and bottom borders but no right-hand one.
- Cause (likely, not reproduced in Outlook): `_render_status_banner_png` drew the border on pixel column `width - 1`. Word sizes images in half points, so an odd pixel width loses its last column. The top edge already had a `clip_guard_top` for the same engine.
- Fix (`aes/geolocate_headers.py`): `clip_guard_right = 4` white columns after the bordered strip; background and border are drawn to `strip_w`, the image is `strip_w + 4` wide.
- Checked: rendered a sample strip; border at x = strip_w - 1 followed by four white columns.
- Follow-up: none. Already-scanned mails keep their old image until rescanned.

### 2026-11-19 — 1.8.12: **Remove footers quoted through a reply (1.8.12)**

- Symptom: a received reply showed two AES footers, the quoted one directly above the new one. No `HEALTH | footer count` warning was logged.
- Cause: `CountAesScanResults` / `StripAllAesScanResults` (`VBA\MSCANModule1.bas`) matched `id='aes-footer-start'`, `id="aes-footer-start"` and the heading with plain spaces. After a round trip through Outlook's reply editor the quoted footer has no comments, no end anchor, `<a name="aes-footer-start">` inside a spacer table, and the heading as `Aliniant&nbsp;AES&nbsp;Scan&nbsp;Result` - which is also how the scanner has written it since the heading moved to `_nb_text`. So the heading fallback had been dead since then: count 1, nothing stripped.
- Fix:
  - `FindAesHeading` matches the heading with spaces, `&nbsp;`, `&#160;` or U+00A0; `FindAesAnchorTag` matches the bare anchor name in any attribute spelling.
  - `CountAesScanResults` counts whole (bounded) footers, sets them aside, then counts leftover headings / start anchors.
  - `StripAllAesScanResults` removes a marker-less footer by the outermost enclosing table carrying the footer colour (`AES_STRIP_COLOUR`, must match `AES_STRIP_BG`), then `RemoveOrphanFooterAnchors` clears leftover anchors and Word's empty spacer table.
  - `EnclosingTableStart` tracks tables as a stack. The old `FooterContainerStart` took the last `<div`/`<table` before the hit even if it had already closed, which could delete the sender's block; it is gone, and nothing is removed unless it is a footer-coloured table.
  - `FindAesFooterBounds` pairs an end anchor with the nearest start anchor, so an orphan quoted start cannot swallow the text between it and the new footer.
  - The plain-summary comment (`AES-Plain-Summary`) is ignored when counting and stripped with the footer.
- Tests: `tests/test_vba_footer_strip.py` (8) lifts the VBA functions into VBScript and runs them under cscript. Also run against the real two-footer message: count 2 -> 0, sender content intact.
- Not changed: an outgoing reply still quotes the one footer of the mail being answered.
- Follow-up: **VBA re-import + Outlook restart.** Existing two-footer mails are collapsed on their next scan.

### 2026-11-18 — 1.8.11: **Stop GURI's auto scrape freezing Outlook (1.8.11)**

- Symptom: Outlook "freezing regularly" with no AES scan or footer work in the log and no hang recorded (the window kept answering WM_NULL probes).
- Diagnosis: a one-second trace of Outlook's per-thread CPU plus helper-process CPU showed the UI thread at 90-100% for 12-39 s every five minutes (xx:x2:53 / xx:x7:54), each burst coinciding with CPU in the GURI process. That is `scrape_timer` -> `_start_outlook_scrape(manual=False)` -> `scrape_outlook_inboxes`, which walked `Items.Restrict(...)` and read ~12 properties per message over cross-process COM. Each `Item(n)` also fired `Application_ItemLoad`, running AES's VBA handler per message (the repeated "resuming after compose window closed" log lines).
- Fix (`guri/outlook_scraper.py`): `_iter_inbox_rows_since` + `_mail_from_row` read headers with `Folder.GetTable("")`, sorted by ReceivedTime descending, paged 50 rows at a time, stopping at the first row older than the window. Entry IDs come from PR_LONGTERM_ENTRYID_FROM_TABLE (the table's own EntryID column is a short-term id), sender SMTP from PR_SENDER_SMTP_ADDRESS, conversation id from PR_CONVERSATION_ID. Used whenever the body is not requested (auto and manual scrapes); the item walk remains as the fallback.
- Measured live: whole auto scrape 1.7 s for 241 mails across 5 stores (was 12-39 s); 17 sampled mails field-for-field identical to the item path.
- Tests: `tests/test_scrape_table.py` (9).
- Not changed: the manual-only important-sender pass and `scrape_inbox_for_search` still use DASL filters and item walks; they run only on an explicit click.
- Follow-up: GURI must be restarted to load the new code. No VBA change, no re-import.

### 2026-11-18 — 1.8.10: direct WHOIS fallback
- `aes/geolocate_headers.py`: `WhoisService._port43_whois` and `_port43_query`; `get_whois_info` checks for `whois.whois` first. `tests/test_whois_fallback.py` (3 tests).
- Why: user asked why a Zoom report had no registrar.
- Found: the venv has both `python-whois 0.9.6` and `whois 1.20240129.2`. Both install a module named `whois`, and the second has overwritten the first, so `whois.whois` does not exist and every classic WHOIS lookup raised AttributeError. Reports only had registrars because RDAP worked for most TLDs.
- Verified live: zoom.us 1.2s, coleago.com (RDAP) 0.9s, bbc.co.uk (Nominet RDAP).
- Follow-up: the venv itself is not repaired. `pip uninstall whois` then `pip install --force-reinstall python-whois` would restore the library; not done without the user's say-so. What installed `whois` is unknown; `requirements.txt` lists only `python-whois`.

### 2026-11-18 — 1.8.9: shared-copy note inside the card
- `aes/geolocate_headers.py`: `write_shareable_report` inserts the note after `<div class="wrap">`, falling back to `<body>`. 1 test.
- Why: same user screenshot as 1.8.8.
- Verified with a headless Edge screenshot of a shared copy built from the reported message.

### 2026-11-18 — 1.8.8: report page overflow
- `aes/geolocate_headers.py`: report page CSS in `_write_full_scan_report_file` gains `overflow-wrap: anywhere` on the card and its cells, `max-width: 100%` on tables, and normal breaking on the first cell of each row.
- Why: user screenshot of an attached report for a Zoom message.
- Verified by applying the new CSS to that exact report and screenshotting it in headless Edge at 1500px: everything stays inside the card. My first version let labels break mid-word ("Locatio / n"); fixed before committing.
- Applies to reports written from now on. Reports already attached to mail keep the old styling.

### 2026-11-17 — 1.8.7: origin fields from the first mail server
- `aes/geolocate_headers.py`: `origin_from_hops`; `_prepare_display_data` uses it when there is no sender IP and geolocation failed; the footer's "Sender IP" falls back the same way. 2 tests.
- Why: user screenshot of a report for an internal Exchange Online message with four "Unknown" rows while the Route row named Amsterdam and Dublin datacentres. The headers have `AuthAs: Internal` and no client address; the first hop's public address is 2603:10a6:208:140::11.
- Verified: unit tests, and `origin_from_hops` on that message's real headers gives the Amsterdam server, AS8075, Microsoft. NOT verified: a full rescan showing the four rows filled.
- Limit: this is the mail server, not the person. Exchange Online does not record the sender's own IP for internal mail, so that cannot be recovered.

### 2026-11-17 — 1.8.6: footer rows centred on one line
- `aes/geolocate_headers.py`: `_footer_flow_row` takes `right_px`; row 2 pins the AURA float to the logo block's width with no spacer; row 3's spacer is 3px wider.
- Why: user screenshot of a real 1.8.4 footer. Row 2 was using the quip's width for its left spacer while its right-hand item was the 78px AURA chip.
- Verified in Outlook's editor on a discarded draft at 1900px: rows 1, 2 and 3 are each within half a pixel of the strip's centre.
- That screenshot also confirmed 1.8.2 on a real message: the rescanned mail now shows the plain orange A.

### 2026-11-17 — 1.8.5: safety net for a failed VBA update
- `scripts/Import_VBA_ViaUi.ps1`: `Restore-AfterFailure`, `Get-ThisOutlookSessionCodeFromEditor`; the previous code and state file are captured before the send hold; `Get-GuardCode -Failed` now asks per send; `-SelfTest`.
- Why: user approved a safety net after sends were held for 10 minutes. I had described it as "put the previous working code back"; that is only possible before modules are removed, because afterwards the old modules exist nowhere but the saved project file, which only a restart reloads. The second path (ask per send) is the fallback I chose for that case.
- Policy note: the ask-per-send path lets mail leave unclassified if the user answers Yes. That is a deliberate exception to "never send unmarked mail", limited to a session where AES is already broken.
- Verified live with both self-tests: the previous code and state file came back after a failure before removal; the after-failure code compiles. Outlook restarted afterwards; AES started with 5 watchers.
- Not verified: the ask-per-send prompt appearing on a real send; a failure after modules are removed.

### 2026-11-17 — 1.8.4: copyright line lowered 2px
- `aes/geolocate_headers.py`: `mso-text-raise:-2px` on the copyright span.
- Why: user request.
- Verified in Outlook's editor on a discarded draft: text rows 50-57 before, 52-59 after; buttons span rows 47-63; strip still 68px.

### 2026-11-17 — 1.8.3: importer retries after a failed update left sends held
- `scripts/Import_VBA_ViaUi.ps1`: `Invoke-EditCommand` retries a failed command until its deadline; the final `ThisOutlookSession` write retries 3 times; `Import-Module-File` asks for the dialog 4 times.
- What happened (12:10-12:20): the import for 1.8.2 failed at "Edit > Select All" on the last step, so sends were held with the explanatory message. Three re-runs then failed because that Outlook session would no longer open the editor's Import File dialog at all: no window appeared, while Tools > Options still opened. Cause unknown. Sends were held for about 10 minutes.
- Recovery: Outlook restarted, answering No to "save the VBA project?" so the half-built project was discarded; the add-in's startup import then succeeded in the fresh session; a second restart loaded it.
- The retries address the first failure. They would NOT have fixed the dead Import dialog; only a restart did.
- Open problems: (1) a failed import leaves sends held until someone restarts Outlook; (2) Outlook's Quit is blocked by the VBA save prompt, which only a person or a script answering No clears.

### 2026-11-17 — 1.8.2: rescans replace an outdated footer logo
- `aes/geolocate_headers.py`: `_versioned_mark_path`, used by `_footer_mark_html`. `VBA/MSCANModule1.bas`: `AesMarkFileAttached`; `EmbedAesFooterMark` re-attaches when the file name differs and attaches under the real file name. 2 tests.
- Why: user screenshot of a 1.8.0 footer still showing the 1.7.2 striped A. VBA only checked that an attachment with the mark's Content-ID existed.
- Verified: unit tests; VBA imported, compiles, AES starts with 5 watchers. NOT verified: a rescan of that message actually swapping the logo.
- Follow-up: a message keeps its old logo until it is rescanned.

### 2026-11-17 — 1.8.1: line through the footer buttons
- `aes/geolocate_headers.py`: `chip()` drops the border and the 1px text raise.
- Why: user screenshot of a real 1.8.0 footer. The same line was in my own 1.8.0 renders; I did not zoom in on the buttons before committing.
- Tried in order: no raise (line moved from bottom to top), border in the chip's own colour (hairline gap at one end of some chips), no border (clean).
- Verified zoomed 4x in Outlook's editor at 1900 and 700px. When buttons wrap, the two lines of buttons touch with no gap.

### 2026-11-17 — 1.8.0: reflowing footer strip
- `aes/geolocate_headers.py`: `flow_separators`, `_nb_text`, `_flow_clean`, `_footer_float`, `_footer_flow_row`, `_footer_status_flow`; chips and the Quick Actions run rebuilt as inline text; the row section of `_build_html` rewritten. `strip_separators` is no longer used by the strip. `tests/test_report_attachment.py`: 3 tests, one failing if anything but the logo and AURA chip gets a fixed width or `nowrap`.
- Why: user asked for the footer to scale with page width. At 900px the right side was cut off. Prototyped outside the scanner first, shown at four widths, then built on the user's go-ahead and committed after they saw the built renders.
- Dead ends worth knowing: a break is forbidden beside a non-breaking space, so nbsp-padded chips need a zero-width space between them; auto-width cells did not shrink the quip; fixed-width floats still pinned the width.
- Verified in Outlook's editor on discarded drafts at 1900, 1100, 700 and 520px. Wide view: logo 6/6, letters A 4/3, E 4/4, S 5/4, strip 68px.
- Not verified: top-row text alignment by measurement; a real scanned message; narrow reading-pane widths below 520px.
- Known rough edges when wrapped: A/E/S letters do not track the rows, lines end with a separator dot, wrapped button lines are about 2px apart.
- MINOR bump: new behaviour, per AGENTS.md.

### 2026-11-17 — 1.7.17: footer A centred again
- `aes/geolocate_headers.py`: mark cell back to `valign` middle, `AES_STRIP_MARK_PAD_TOP` 1.
- Why: user request, with the plain-orange change.
- Verified in Outlook's editor on a discarded draft.

### 2026-11-17 — 1.7.16: footer A back to plain orange
- `scripts/build_footer_strip_images.py`: `build_mark` uses the brand A as is; `_add_outline` removed. Rebuilt `assets/icons/aes_mark_footer.png`.
- Why: user request. Shimmer (1.5.70), scanlines (1.7.2), fringes (1.7.7) and outline (1.7.13) have each been tried and dropped.
- Note: the logo is attached to each message when it is scanned, so mail scanned under an earlier version keeps that version's A until it is rescanned. The user's screenshot showed the 1.7.2 scanline A for that reason.

### 2026-11-17 — 1.7.15: ASPR and RN indicators on the footer
- `aes/geolocate_headers.py`: `aspr_active`, `readnotify_category`, `_footer_status_cells`, appended in `_build_quick_actions_row_html`. Two tests added to `tests/test_report_attachment.py`.
- Why: user request; they confirmed the indicators should show their own settings.
- ReadNotify has no standing switch, so RN shows the choice saved from the most recent send (`classify_result.json`): OFF, TRACKING, or the option names (Invisible, Self-Destruct, Certified, Ensured, No-Print, Translate).
- Verified: unit tests, live values (ASPR active, RN off), and a render in Outlook's editor on a discarded draft; strip height unchanged at 68px.
- Follow-up: the values are a snapshot from scan time and do not update in footers already written.

### 2026-11-17 — 1.7.14: footer A moved up 4px
- `aes/geolocate_headers.py`: mark cell `valign` top, `AES_STRIP_MARK_PAD_TOP` 2.
- Why: user request, after the 1.7.8 centring.
- Verified in Outlook's editor on a discarded draft, trying padding 3, 2 and 1: 2 gives exactly 4px up (orange starts at row 3) and leaves all three letters at 4/4. The A is no longer centred: 3px above, 11px below.

### 2026-11-17 — 1.7.13: footer A: orange with a cyber-blue outline
- `scripts/build_footer_strip_images.py`: `_add_outline` replaces `_add_cyber` and `_tinted`. Rebuilt `assets/icons/aes_mark_footer.png`.
- Why: user request, third iteration of the A's look today.
- Verified in Outlook's editor on a discarded draft. The thin slit inside the swoosh is narrower than two outlines, so it fills with blue.

### 2026-11-17 — 1.7.12: Links row wording
- `aes/geolocate_headers.py`: `_format_link_summary` appends the sentence after the heuristic result.
- Why: user request, wording as given.
- Verified by printing both variants. Not seen in a real scanned message.
- Note: `pytest tests` as a whole stops at collection with `SystemExit: 1` from an existing test file; the suites for today's changes were run by name.

### 2026-11-17 — 1.7.11: BGP and tromboning evidence identified by hop
- `aes/route_checks.py`: findings carry `kind` and `hops`; tromboning flags all three hops; `integrity_summary`. `aes/geolocate_headers.py`: `_route_integrity_html`, summary passed through display data. `tests/test_route_integrity.py` (4 tests).
- Why: user asked that any BGP spoofing or tromboning evidence be identified. The checks and scoring existed; the evidence was only a small flag inside one table cell.
- Limits stated in the block itself: a Basic scan checks BGP on the sending exit hop only (Full checks up to six), and "clean" is only claimed when at least three relays were located or a BGP check ran.
- Verified: unit tests with synthetic hops and a stubbed BGP lookup. Not seen on a real scanned message.

### 2026-11-17 — 1.7.10: host name on the report's IP line
- `aes/geolocate_headers.py`: `hostname_for_ip`; `_prepare_display_data` fills `ip_display` once the hops are parsed. 3 tests added to `tests/test_report_attachment.py`.
- Why: user asked for the host name on the IP line whenever available. It already appeared when the Received header named one; it was blank when AES fell back to the geolocated IP.
- Verified: unit tests and one live lookup (8.8.8.8 -> dns.google, 0.01s). Not checked on a real scanned message.
- Follow-up: the footer's "Sender IP" line is unchanged, to keep that row short.

### 2026-11-17 — 1.7.9: full scan report attached to each scanned email
- `aes/geolocate_headers.py`: `write_shareable_report`, `report_attachment_enabled`, an `AES-Report-Attach` marker in the compact footer payload. `VBA/MSCANModule1.bas`: `AttachAesReport` on both footer-apply paths, `IsAesReportAttachment`. `VBA/MSCANModSenderRules.bas`: quarantine skips AES's own report. `tests/test_report_attachment.py`.
- Why: user wants the full scan available to people without AES, attached to each email. I offered attach-on-forward and a hidden attachment as alternatives; the user did not pick, so this follows the original instruction.
- Consequence: every scanned message shows a paperclip and matches "has attachment" filters. A rescan keeps the first report rather than replacing it (BUG-030 pattern).
- Verified: 3 Python tests; VBA imported and compiles; AES starts. NOT tested: an actual attach, because scanning is OFF and I did not scan the user's mail. Not tested: what a recipient sees after a forward.
- Found, not fixed: `IsAesScannedLite` treats any attachment named `aes_mark_*` as proof of a scan, so a sender can make AES skip a message by attaching a file with that name.
- Restart note: the Outlook relaunched 2s after exit hung on its splash and was gone 90s later; the next launch was normal. Same quick-relaunch suspicion as 2026-11-04.

### 2026-11-17 — 1.7.8: footer A centred vertically
- `aes/geolocate_headers.py`: `AES_STRIP_MARK_PAD_TOP` 3 -> 1; `AES_STRIP_LETTER_DROP` S 2 -> 3.
- Why: user saw the A 3-4px low. Measured on a render with real buttons: 9px above, 5px below.
- Verified in Outlook's editor on a discarded draft: A 6/5; letters A 3/4, E 4/4, S 4/4; buttons unchanged at 78px with 71-73px clickable.
- Follow-up: the strip is 2px shorter. Top-row text alignment was not re-measured after this change; text and dots share one cell, so their relative positions should be unchanged.

### 2026-11-17 — 1.7.7: footer A back to solid orange, subtler
- `scripts/build_footer_strip_images.py`: `_add_cyber` now only adds the two fringes (0.8px, 55% and 45% strength) behind an untouched A. Rebuilt `assets/icons/aes_mark_footer.png`.
- Why: user found the 1.7.2 effect too much and asked for solid orange, a little more subtle.
- Verified in Outlook's editor on a discarded draft.
- Follow-up: none. Applies to newly scanned mail.

### 2026-11-17 — 1.7.6: whole footer button clickable
- `aes/geolocate_headers.py`: `_chip_link_label` pads each chip code inside its link; used by `chip()` in `_build_quick_actions_row_html`.
- Why: user reported only the text was clickable. Outlook's Word engine makes only a link's own text a target; a cell cannot be a link.
- Verified in Outlook's editor on a discarded draft by tinting the links: before 11-13px wide, after 71-73px by 16px, button size unchanged. Not verified by actually clicking one.
- Follow-up: applies to newly scanned mail. The AURA chip was already an image link.

### 2026-11-17 — 1.7.5: importer clipboard crash
- `scripts/Import_VBA_ViaUi.ps1`: `Save-ClipboardData` / `Restore-ClipboardData` use `ContainsText/GetText`, `GetFileDropList`, `GetImage` instead of copying every format.
- Why: the import for 1.7.3/1.7.4 died at 11:15:55 with exit 139 after "Holding sends". Event log: powershell.exe, clr.dll, 0xc0000005. Sends were held for about two minutes until the re-run at 11:16.
- Verified: the re-run completed end to end, including the first real run of the in-place save check. The crash itself was not reproduced, so the cause (a handle-based clipboard format) is inferred.
- Correction to 1.6.0 notes: the OTM timestamp did change on this save (11:17:45), so "saves never change the timestamp" is too strong. The content hash remains the check.
- Follow-up: a crash, unlike a caught error, skips the failure path, so a send hold placed before it stays silent. Whatever was on the clipboard at 11:15 was lost.

### 2026-11-17 — 1.7.4: footer write hold after wake and after slow saves
- `VBA/MSCANHealth.bas`: `NotePulse`, `FooterWritesOnHold`, `StartFooterHold`; `EndOp` starts a hold on a sleep-straddling operation or a `CommitMailHtml` of 4s+. `VBA/MSCANModule1.bas`: `ReconcileAsyncJobs` skips automatic jobs during a hold (checked per job, so one slow save stops the batch); `JobIsAutomatic`; pulse in `NudgeAsyncWork`.
- Why: review of Outlook stalls. Slow saves after wake are probably the mail stores reconnecting; that cause is inferred, not shown by the log.
- Verified: imported, compiles, AES starts. NOT observed: no hold has fired yet. It logs `HEALTH | automatic footer writes paused for Ns: reason`.
- Follow-up: held jobs still count as in flight, so no new automatic scans start during a hold.

### 2026-11-17 — 1.7.3: catch-up sweep time budget and idle gate
- `VBA/MSCANModQueueManager.bas`: `CATCHUP_BUDGET_MS`, `CATCHUP_INPUT_IDLE_MS`, `CATCHUP_MAX_DEFERRALS`, a cursor so a pass resumes at the next inbox, short heartbeat while a round is unfinished. `VBA/MSCANIdle.bas`: `MsSinceLastInput` made public. `VBA/MSCANHealth.bas`: `ElapsedSince`.
- Why: review of Outlook stalls; the sweep walked all five scanned inboxes in one go every 1.5-4 minutes and only deferred while a message was being composed.
- Verified: imported into Outlook, compiles, AES starts. NOT observed running: scanning was OFF, so no sweep ran. Watch `VBA_Log.txt` for "(round continues next pass)" and for `UI stall: CatchUpMissedInboxMail` no longer appearing.
- Follow-up: a full round of inboxes can now take several passes (up to ~7 minutes); read mail older than 20 minutes is still skipped, as before.

### 2026-11-17 — 1.7.2: cyber-style effect on the footer A
- `scripts/build_footer_strip_images.py`: `_add_cyber` replaces `_add_shimmer`; sizes are set in displayed pixels so the effect survives the 2x downscale. Rebuilt `assets/icons/aes_mark_footer.png` only.
- Why: user asked for the A's effect to look "slightly more cyber".
- Verified in Outlook's editor on a discarded draft. Scanline darkness eased from 0.66 to 0.72 after the first render.
- Follow-up: taste call; strength is three numbers in `_add_cyber` (scanline 0.72, fringe shift 1.2px, slice offsets). Applies to newly scanned mail.

### 2026-11-17 — 1.7.1: footer E and S letters centred
- `aes/geolocate_headers.py`: `AES_STRIP_LETTER_DROP` and a lowering span in `_footer_aes_letter_img`.
- Why: user saw the E about 2px off. Measured in an Outlook render: E had 2px above and 6px below, S 1px and 5px.
- Two approaches failed first: a taller gap row made the whole strip 2px taller, and padding inside the image did nothing because Word anchors the image by its bottom edge.
- Verified in Outlook's editor on a discarded draft: E 4/4, S 3/3, A unchanged at 5/4, strip still 67px.
- Follow-up: none. Applies to newly scanned mail. Version stamps for 1.6.0 and 1.7.0 were typed ahead of the clock by up to 30 minutes; stamps now come from the clock.

### 2026-11-17 — 1.7.0: lookalike sender domain check
- `aes/header_intel.py`: `lookalike_signals`, `reference_domains` and helpers; added to `run_all` after Identity. `tests/test_header_intel.py`: 12 new tests (38 pass).
- Why: user asked what more headers could give. My first answer listed signals that `header_intel.py` already had (thread hijack among them); lookalike domains were a real gap, and they catch an impostor replying into a real thread without needing thread participant memory.
- Tuned on the real sender history (483 sending hosts, 249 reference domains): first cut flagged 6, all false. "Same name, different ending" now scores only against own and contact domains, and everyday-word brand names (office, apple) are excluded from the extra-words rule. After tuning: 0 scored, 5 report-only rows. About 0.4 ms per host.
- Not tested: a real lookalike mail through a full Outlook scan. The check reaches the score through the same `apply_extra_factors` path as the other header sections.
- Follow-up: only 3 contact domains come from `recipients.txt`, so contact coverage is thin. Remaining header gaps: Microsoft antispam verdicts, ARC results, thread participant memory.

### 2026-11-17 — 1.6.0: live test of the importer fixes; two more fixes; minor bump
- Live import 1 (1.5.72 code): send guard, 20 modules, compile wait and save all ran; exit 0. Outlook restarted with the new DLL: AES started, startup backup logged "unchanged", `-IfStale` did nothing.
- Found in `VbaImport.log`: updates failed on 2026-11-05 16:09 and 2026-11-10 11:19 at `Edit > Select All` (code pane not focused yet). Added `Invoke-EditCommand`, which waits and re-opens the pane.
- Thought the save had not reached disk because the OTM timestamp stayed at 11-05. Wrong: the content hash changes on every save; only the timestamp does not. Added `Get-OtmStamp` (in-place SHA-256) as the save check.
- My first version of that check copied the OTM to `%TEMP%`. Norton quarantined 25 such copies (`aes_otm_*.tmp`, `aes_diag.tmp`) and the check failed live import 2 with a false "did not change". The saved project from that run is complete and compiled; `vba_sync_state.json` was set to current by hand.
- NOT tested end to end: the final in-place save check inside a full import (the function was tested alone against the open OTM). The user was composing mail, so no third import was run.
- Follow-up: user may delete the 25 temp entries from Norton's quarantine. DLL in `bin/Release` was built from 1.5.72 source; only the `<Version>` number differs.
- Minor bump requested by the user.

### 2026-11-17 — 1.5.72: fixes from the review of the VBA auto-update work
- Why: user asked for a flaw review of this month's changes, then for every finding to be fixed.
- `scripts/Import_VBA_ViaUi.ps1`: popup after lock release; "already running" notice; `InvokeWait` for Compile; full clipboard save/restore; duplicate module lines ignored; state marked `import-in-progress` during a run; send guard in `ThisOutlookSession` while modules are replaced.
- `AesRibbonHost/Connect.cs`: trims the root's trailing backslash; startup OTM backup that skips unchanged files; updated "button not found" text.
- `geofooter/outlook_com.py` (new): `attach_outlook`, `outlook_is_running`. Used by `guri/outlook_scraper.py`, `aura/automation.py`, `aes/diagnostics_dialog.py`, `aes/action_handler.py`, `aes/geolocate_headers.py`. Test fails if any other file dispatches Outlook itself.
- Tested offline: argument quoting, lock, clipboard (image, files, empty), duplicates, guard text, 6 Python tests, add-in build.
- NOT yet tested: a live import with the new send guard and compile wait, and the new DLL (not installed: Outlook was open with 3 item windows). Follow-up: run one import and restart Outlook when the user is free.

### 2026-11-04 — 1.5.71: View Logs moved into Diagnostics
- `AesRibbonHost/Ribbon.xml`, `Connect.cs`, `README.md`: removed the ribbon button and its handlers; corrected the Repair VBA tooltip.
- `aes/diagnostics_dialog.py`: "Open main log" renamed **View Logs**. It already opened `VBA_Log.txt`.
- Why: user asked for View Logs to live in Diagnostics rather than the top ribbon.
- Follow-up: left the VBA Add-ins toolbar's View Logs button and the legacy `MSCAN_Ribbon.xml` files alone.

### 2026-11-04 — 1.5.70: footer top row aligned; shimmer on the A
- `aes/geolocate_headers.py`: `strip_separators` raises the top row's dots 2px; quip is 12px on the title's baseline, replacing the 11px quip raised 2px in 1.5.53.
- `scripts/build_footer_strip_images.py`: `_add_shimmer` bakes the highlight into the mark. Only the mark was rebuilt.
- Why: user asked for all top-row text to align and a static shimmer. Measured from their screenshot: text centre 21, dots 23, quip 19.5.
- Verified by rendering in Outlook's editor on an unsent, discarded draft: text and dots all centre on one row, and the quip shares the baseline.
- Follow-up: none for VBA. Applies to newly scanned mail, not footers already in messages. Row 2's dots were not changed.

### 2026-11-04 — 1.5.69: VBA persistence verified; Norton mail certificates recorded
- Five controlled restarts (Explorer and direct, 300 ms and 15 s gaps): AES started every time with 5 watchers and no certificate prompts. The 10:21 startup miss did not recur and stays unexplained.
- `docs/bug_tracker.md`: BUG-040 fixed; new BUG-041.
- Not separately exercised: the ribbon Repair VBA button and Alt+F8 UpdateAesFromDisk. They launch the same importer as the tested startup path.
- Follow-up: after the Norton mail setting change, certificates are issued by the normal Norton root, so Norton still appears to intercept mail TLS. Watch for "Untrusted Root" returning.

### 2026-11-04 — 1.5.68: Norton exclusions verified; one AES startup miss still open
- `scripts/Import_VBA_ViaUi.ps1`: a run without `-Notify` no longer marks the daily quarantine notice as shown.
- Verified with the user's Norton exclusions: OTM and backup survive Outlook exit (no new quarantine entries in a 90 s watch); AES starts after restart; startup check reports no work when current; add-in auto-update ran end to end with AES running (20 modules, compile OK); a later direct-launch restart on that saved project started AES.
- Still open: Outlook opened from Explorer at 10:20:55, 5 s after the previous session ended, loaded the project and fired `NewMailEx`, but never ran `Application_Startup`, so no AES toolbar. Launch method or quick relaunch not yet separated. See PERF/BUG-040 note.
- Still open: certificate prompts return each Outlook start and stop Outlook exiting until answered; they stalled the trials.

### 2026-11-04 — 1.5.67: VBA auto-update works; the "wipe" is Norton quarantine
- Why: user needs the VBA auto-update to work. Modules kept disappearing and every earlier fix assumed Outlook was at fault.
- Found: Norton quarantine (`chest/index.xml`, `Cleaner.log`) holds `VbaProject.OTM` as `MO97:Downloader-YI [Trj]` at 2026-11-01 21:37, 11-02 14:11 and 11-04 09:56, plus my backup at 11-04 09:19 (7 s after writing). `Cleaner.log` also has it on 10-26 10:57, the minute AES stopped. Audit of `VBA\`: no HTTP client, no download code, no obfuscation; URLs are MAPI property names and `track.aliniant.net`. Likely a heuristic false positive on the WScript/PowerShell/ADODB.Stream helpers.
- Found: `Application.VBE` is `DISP_E_UNKNOWNNAME` on this build, even in a normal session, so Repair VBA and auto-sync could never work (60 of 60 logged attempts failed). `OnBeginShutdown` has never logged in 503 starts.
- Found: GURI's scrape started `OUTLOOK.EXE -Embedding` every 5 minutes while Outlook was closed (`_outlook_app` fell through to Dispatch).
- `scripts/Import_VBA_ViaUi.ps1`: rewritten on MSAA. First real run: 20 modules, compile OK, 3.1 MB OTM. Adds `-IfStale`, `-Notify`, Norton quarantine detection.
- `AesRibbonHost/Connect.cs`: starts the importer; removed VBE code. `VBA/MSCANSelfUpdate.bas`: no longer waits. `guri/outlook_scraper.py`, `guri/gui.py`: attach only. `tests/test_outlook_no_headless_launch.py`.
- Follow-up: the user adds the Norton exclusions (Claude does not change security settings), then Repair VBA and restart Outlook. Survival across a restart and updating with AES running are NOT yet verified. Worth reporting the false positive to Norton.

### 2026-11-03 — 1.5.66: VBA wipe — VBE blocked from add-in; guided+OTM path

- Confirmed: OTM missing every session; AccessVBOM=1 but `Application.VBE` is not on Outlook’s ApplicationClass (IDispatch + ExecuteMso nudge still fail). Auto SyncAesVbaFromDisk cannot import on this build.
- Offers Import_VBA_Guided once/day. Durable fix: Guided → Compile → **File > Save** → quit → Backup_VbaProject_OTM → Start_Outlook_AES restores OTM before launch.
- 1.5.64/65 installed the real DLL (was stuck on Oct-20 binary).

### 2026-11-03 — 1.5.64: fix VBA wipe — install real DLL + harder auto-sync

- Root cause of “deletes every script”: OTM never persists, and Outlook was still running **Oct 20** AesRibbonHost (1.5.63 never installed — DLL locked).
- Quit Outlook, `install.ps1`, LoadBehavior=3. Sync now runs when modules missing; rewrites ThisOutlookSession; backups OTM when Save actually creates it.
- Follow-up: start Outlook, confirm AesRibbonHost.log shows `SyncAesVbaFromDisk` / `VbaAesModulesPresent=False` then import; Alt+F11 should list MSCAN* modules.

### 2026-11-02 — 1.5.63: automate VBA reload via ribbon host + OTM ensure

- AesRibbonHost: `SyncAesVbaFromDisk` / Repair VBA button; auto-import if `MSCANPaths` missing; Save on shutdown.
- `Ensure_VbaProject_OTM.ps1` + `Start_Outlook_AES.bat` restore backed-up OTM before launch.
- Follow-up: quit Outlook, `AesRibbonHost\install.ps1`, set LoadBehavior=3, reopen; use Repair VBA once; quit; `Backup_VbaProject_OTM.bat`.

### 2026-11-02 — OTM missing explains empty VBA project

- Confirmed `VbaProject.OTM` absent; Project Explorer empty is reload-of-nothing, not live module deletion.
- Added `scripts/Backup_VbaProject_OTM.ps1` / `.bat` (Status / Backup / Restore). After a good import+Save+quit, back up OTM immediately.

### 2026-11-02 — 1.5.62: UI importer binds to Outlook VBE only

- First run lost focus because Excel VBA was also open (title match grabbed wrong IDE).
- `Import_VBA_ViaUi.ps1` now finds the VBE HWND owned by OUTLOOK.exe only.
- Follow-up: close Excel VBA if possible; remove any partial MSCAN* from the failed run; re-run `Import_VBA_ViaUi.bat`.

### 2026-11-02 — 1.5.61: UI VBA importer when Application.VBE blocked

- `scripts/Import_VBA_ViaUi.ps1` (+ `.bat`) drives Outlook VBE File > Import for all MSCAN modules.
- `MSCANSelfUpdate.UpdateAesFromDisk` launches that script when `Application.VBE` is Nothing (BUG-003/040).
- Follow-up: re-import `MSCANSelfUpdate.bas` once, or run `Import_VBA_ViaUi.bat` with Outlook open; then paste ThisOutlookSession.cls, Compile, Save, quit/reopen.

### 2026-11-01 — BUG-035 soft thaw; re-disable ribbon/add-ins

- User: freezes with suspects off; slowly self-unfroze; today milder. Ribbon had flipped to LB=3 without VBA → ShortScanEmail popup. Set AesRibbonHost + Acrobat/Drive/Meet back to LB=2.

### 2026-10-30 — BUG-035: safe mode clean; disable Google Apps Sync

- User: safe mode does not freeze → COM add-in. Set HKCU `GoogleAppsSync.Connect` LoadBehavior=2. Quit/relaunch Outlook normally to test. Acrobat/Drive still on if needed next.

### 2026-10-30 — BUG-035 major lockup; isolation ladder

- Capture `freeze_live_20261030_175327.txt`: soft lock + Outlook top CPU; AES still off. Documented COM isolation order on BUG-035 (safe mode → Google Apps Sync → Acrobat/Drive).

### 2026-10-29 — BUG-035 soft-lock capture (freeze again)

- Live capture during user-reported freeze: `freeze_live_20261029_093846.txt`. Soft lock again (WM_NULL OK); scanner also had hard hung streaks earlier (~08:34–08:42).
- Logged on BUG-035 + PERF-002. AES VBA empty, AesRibbonHost off — next isolation is Outlook restart then non-AES COM add-ins.

### 2026-10-28 — 1.5.60: SelfUpdate bootstraps without MSCANIdle

- Empty Outlook VBA project (BUG-040): importing SelfUpdate then running UpdateAesFromDisk failed with `Variable not defined` on `MSCANIdle.WaitMs`.
- `MSCANSelfUpdate.SleepMs` now uses kernel32 Sleep so the module compiles alone.
- Follow-up: remove old SelfUpdate from VBE if present, File > Import File the new `MSCANSelfUpdate.bas`, Alt+F8 > UpdateAesFromDisk, Compile, Save, quit Outlook.

### 2026-10-28 — 1.5.59: Align MSCANCore.GetVersion with suite VERSION

- Checked Outlook VBA vs disk: cannot open VBE from outside (known AccessVBOM/VBE null). Runtime proof that 1.5.56 CatchUp is loaded: VBA_Log 2026-10-26 shows idle heartbeat `240000 ms`.
- `MSCANCore.GetVersion` was still hard-coded `2.0.0` on disk (BUG-039) — now reads `VERSION` via `MSCANPaths.GetInstallRoot`.
- Follow-up: re-import `MSCANCore` only (for GetVersion). Freeze modules already match 1.5.56+.

### 2026-10-22 — 1.5.58: Diagnostics window 1800x1000

- `aes/diagnostics_dialog.py`: default `resize(1800, 1000)`.
- Follow-up: reopen Diagnostics.

### 2026-10-22 — 1.5.57: Diagnostics two-column layout

- `aes/diagnostics_dialog.py`: Live Controls in a left scroll column; tests + progress + result detail on the right. Default size 1120x720.
- Follow-up: reopen Diagnostics from Outlook (Python only).

### 2026-10-22 — 1.5.56: CatchUp freeze cleanse (BUG-036/037)

- Audit of VBA freeze risks + VBA_Log: ~9k CatchUp sweeps / 90s, `IsAesScanned` HTMLBody fallback, `Items.Count` on Restrict, StripSensitive SetProperty spam, CompleteAsyncFooter stalls (BUG-038 open).
- `MSCANModule1`: `IsAesScannedLite`; StripSensitive session skip after unsupported write.
- `MSCANModQueueManager`: CatchUp/post-send GetFirst/GetNext + Lite; idle heartbeat 240s; ItemAdd resets streak.
- Logged BUG-036 (fixed pending re-import), BUG-037 (fixed pending re-import), BUG-038 (open).
- Follow-up: re-import `MSCANModule1` + `MSCANModQueueManager`; start lockup scanner for remaining hard freezes.

### 2026-10-22 — 1.5.55: Outlook lockup scanner in Diagnostics

- `aes/outlook_lockup_scanner.py`: background watcher; probes Outlook UI with SendMessageTimeout; on confirmed hang writes freeze reports + event log under `%LOCALAPPDATA%\GeoFooter\Logs\`.
- `aes/diagnostics_dialog.py`: Live Controls Start/Stop lockup scanner, open freeze reports / events log; start also enqueues VBA `capture_start`.
- `VBA/MSCANModQueueManager.bas`: `CatchUpMissedInboxMail` BeginOp/EndOp so CatchUp stalls feed HEALTH uiStalls (PERF-002).
- Follow-up: re-import `MSCANModQueueManager` (or full VBA import); open Diagnostics → Start lockup scanner before reproducing a freeze; collect `Logs\lockup_scans\freeze_*.txt`.

### 2026-10-21 — 1.5.54: Footer chip tooltips; AURA opens broker for the sender

- `aes/geolocate_headers.py`: Quick Action chips and AURA get `title=` hover text. AURA href carries `sender` / `domain` / matched `broker`.
- `aes/action_handler.py` `open-aura`: forwards those as `--sender=` / `--domain=` / `--broker=` to `guri/gui.py`.
- `guri/gui.py`: CLI + single-instance IPC (`AURA\tquery`) pass provider into `show_aura_tab`.
- `aura/gui_tab.py` `focus_provider`: switch to Brokers, filter and select the catalog row (or filter by domain when unknown).
- Follow-up: rescan for tips/link; restart GURI once for IPC/CLI.

### 2026-10-21 — 1.5.53: Vertically centre the footer quip

- `aes/geolocate_headers.py`: quip wrapped in `<span style='mso-text-raise:2px'>`. The 11px quip shared the 12px title's baseline, so it sat low (Word render: cap-to-baseline midpoint 20 vs row centre 16.5 render px; now 17). Moving padding under the quip cell made the row 3px taller instead, so that was reverted.
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.52: Centre footer rows on the strip; centre AURA lettering

- `aes/geolocate_headers.py`: new `strip_row` helper. Each row is one content cell holding a two-cell table: a centre cell padded on the left by the right-hand width less the logo column, and a fixed-width right cell. Rows 1 and 2 share one side width (quip or AURA chip, whichever is wider); row 3 uses the copyright width. Rule rows drop `colspan='3'`. BUG-033.
- AURA chip: image is the full 76x16 interior (PNG rebuilt, cid `aesaurachip3`), inline not `display:block`, 1px font and normal line height in the chip cell. Word had baseline-aligned the 14px image (gap below), then with an exact 16px line clipped its top.
- Checked in a Word render: row text centres within 2 render px of the strip centre; AURA letters 13/14 px left/right and 3/4 px top/bottom; strip 69.3px tall (was 70.7px).
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.51: AURA chip single border, bigger lettering

- `scripts/build_footer_strip_images.py` `build_aura_chip`: image is the 76x14 interior (was 78x16 with its own frame, so the chip showed two borders). Letters sized to ~80% of the height and spread across ~80% of the width; gradient spans the lettering. `assets/icons/aes_aura_chip.png` rebuilt.
- `aes/geolocate_headers.py`: chip cid `aesaurachip` → `aesaurachip2`, because VBA skips re-attaching a cid already on the mail.
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.50: AURA chip on row 2; seamless A/E/S column

- `aes/geolocate_headers.py`: mid-row far-right AURA chip (78×16, rainbow glyph PNG). `aes/action_handler.py`: `aes://open-aura` launches `guri/gui.py --raise --aura`. A/E/S move to one `rowspan=5` column so rule rows never seam under E (BUG-031). `assets/icons/aes_aura_chip.png` + `scripts/build_footer_strip_images.py`.
- Follow-up: rescan (Python only; VBA already attaches `AES-Inline-Img`).

### 2026-10-21 — 1.5.49: Keep strip rules out of the A/E/S column

- `aes/geolocate_headers.py`: drop letter-cell `border-bottom` (Outlook painted it white through the E). Rule rows use a solid strip-coloured letter cell and draw the hairline only across the summary columns (BUG-031).
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.48: Align top-row text; paint out white under E

- `aes/geolocate_headers.py`: metric underlines use 1px `border-bottom` (not `text-decoration`); plain title spans get a matching strip-coloured bottom edge; fragments `vertical-align:middle`. Letter cells get `border-bottom:2px solid` strip bg (BUG-031 under E; BUG-032 title vs metrics).
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.47: Undo stacked Quick Actions label

- `aes/geolocate_headers.py`: restore `QUICK ACTIONS` inline with the chips (revert 1.5.45 two-line block). Keep 1.5.46 VBA attachment-skip fix.
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.46: Stop rescan attachment churn that flattens mail to text

- `VBA/MSCANModule1.bas`: `AesCidAttached` / `AesInlineCidsAttached`; `EmbedAesFooterMark` skips delete/re-add when mark + letter CIDs are already present. `ReplaceAesFooterInMail` aborts if the item is still dirty after `DiscardUnsavedChanges`. ASCII/CRLF. Seen on Nvidia RTX Spark rescans at 16:01–16:03 (BUG-030).
- Follow-up: re-import `MSCANModule1`; click away from any dirty mail without saving, then rescan once.

### 2026-10-21 — 1.5.45: Centre footer rows; Quick Actions above chips

- `_build_quick_actions_row_html` returns chips only. Footer builds a two-line centred block: `QUICK ACTIONS` then the chips, still balanced by the copyright-width spacer so the buttons sit on the strip centre.
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.44: Paint out white hairlines beside footer A/E letters

- `aes/geolocate_headers.py`: letter cells `border-right:2px solid` strip bg; top/mid summary cells matching `border-left`; `strip_separators` nested table gets strip `bgcolor`. Screenshot measure: 2px `#ffffff` at the A/E cell join only (S row fine). BUG-029.
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.43: Add 2px under footer bottom row

- `aes/geolocate_headers.py` bottom-row padding `1px 16px` → `1px 16px 3px 16px` on the actions cell; matching `1px 0 3px 0` on the letter-S and copyright side cells so the whole row grows under the content.
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.42: Centre footer top row and orange A in Outlook

- `aes/geolocate_headers.py`: mark back to `rowspan='5'` in one table (the 1.5.41 nested rows table made Word add ~6px after it and centre it, pushing row 1 down). Mark padding `3px 4px 0 12px` (`AES_STRIP_MARK_PAD_TOP`) so the mark cell, with Word's ~3px image descent, is no taller than the 62px rows. Top row back to 2px/2px padding. Copyright `v.{VERSION}`. Verified with a private Word render (PDF export): rows 20.7/20.7/21.3, strip 63.3, orange 4.0/2.7, letters 3-4px from row edges. Word ignores smaller top padding (row grows instead), so no per-row nudge.
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.41: Centre footer row text; prefix version with v.

- `aes/geolocate_headers.py`: mark is a side column, not `rowspan='5'` (rowspan stretched every content row to the chip row and Outlook top-aligned nested tables). `valign='middle'` on mid/actions/copy cells. Copyright `v. {VERSION}`. Also blank lines after lists in `CHANGELOG.md` (MD032).
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.40: Shorten footer top summary row by 5px

- `aes/geolocate_headers.py` `_build_html`: top centre `top_pad` and quip side cell padding 2px → 0. Line-height stays 16px. BUG-028.
- Follow-up: rescan (Python only).

### 2026-10-21 — 1.5.39: Equalise BB chip; show version on copyright

- `aes/geolocate_headers.py` quick-action `chip()`: dark border on every chip, width 78, no letter-spacing (blocked BB had been 79px vs 77px for white). Copyright uses `geofooter.version.VERSION`. BUG-027 fixed; BUG-028 logged (top row still ~5px tall).
- Follow-up: rescan; then shrink the top row (BUG-028).

### 2026-10-21 — 1.5.38: Move footer orange A 5px down

- `aes/geolocate_headers.py` `_build_html` logo cell padding `3px 4px 3px 12px` to `8px 4px 0 12px`. Outlook top-aligns the rowspan cell (screenshot: 3px above the mark, 8px below in a 67px strip), so the mark now sits 8px from the top; 56 + 8 fits inside the strip, so its height is unchanged in Outlook.
- Follow-up: rescan (no VBA re-import).

### 2026-10-21 — 1.5.37: Centre footer A/E/S letters horizontally

- `scripts/build_footer_strip_images.py`: each letter PNG is the 16px letter column wide (32px at 2x) with its ink centred, so A (16px ink) and E/S (11px ink) share one centre line. The HTML takes the width from the image, so `aes/geolocate_headers.py` is unchanged. Letter PNGs rebuilt.
- Follow-up: rescan (no VBA re-import).

### 2026-10-21 — 1.5.36: Centre 14px A/E/S letters in footer rows

- `aes/geolocate_headers.py` `_footer_aes_letter_cell`: no padding, no `font-size:1px`/exact line height; `AES_STRIP_LETTER_H` 14 (`AES_STRIP_AES_INSET` removed). Letter PNGs rebuilt at 28px (2x) via `scripts/build_footer_strip_images.py`. A Word-engine render (private `DispatchEx` Word, PDF export) showed the padded cell made rows 24–27px vs 21–24px without letters, leaving the gap under each letter. After: rows unchanged from the letterless strip, letters 14px with ~4px above/below. BUG-025 update.
- Follow-up: rescan (Python only; needs the 1.5.35 `MSCANModule1` import).

### 2026-10-21 — 1.5.35: Fix garbage Content-ID on footer letter images

- `VBA/MSCANModule1.bas` `EmbedAesInlineImages`: `SetProperty PR_ATTACH_CONTENT_ID, CStr(cid)`. A plain String variable went ByRef over late binding and the stored Content-ID was the reference bytes. A read-only COM check showed `aesfootermark` correct but the letters as `\u8d9c\u4c86...`. ASCII/CRLF. BUG-025 update.
- Follow-up: re-import `MSCANModule1`; rescan.

### 2026-10-21 — 1.5.34: Footer-mark job stops writing letters into mail

- `aes/geolocate_headers.py` `_embed_footer_mark_job`: back to mark-only, and exits if `aesfootermark` is already attached. The 1.5.32/1.5.33 letter attach rewrote `HTMLBody` and called `Save()` from a second process. On 14:58 rescans that caused a "message has been changed" conflict and left "Agency Isn't Authorization" as plain text with no footer (confirmed with the mark log, the VBA log and a read-only COM check). BUG-026. BUG-022 update: GURI processes predate the focus fix; restart needed.
- Follow-up: re-import `MSCANModule1` so VBA attaches the letters; restart GURI.

### 2026-10-21 — 1.5.33: Footer-mark job waits for the new footer

- `aes/geolocate_headers.py` `_embed_footer_mark_job`: only accept a mail whose body has both `cid:aesfootermark` and `cid:aesmarkletter`. It had matched the previous footer, found nothing missing, and the letters stayed broken. Confirmed with a read-only COM check: the body had the letter cids but only the mark and banner were attached. BUG-025 update.
- Follow-up: re-import `MSCANModule1` (VBA attaches the letters itself, no race); rescan.

### 2026-10-21 — 1.5.32: Compact footer strip with image A/E/S

- `aes/geolocate_headers.py`: rows locked to `AES_STRIP_ROW_H` 20px (text padding 2px, chip row 1px, side cells 2px; sender line `line-height:16px` exactly). Mark is 59x56 with 3px padding, so it fits 3 rows plus 2 rules (62px) and no longer sets the strip height. `_footer_aes_letter_cell` emits a 12px letter image with 4px padding and an `AES-Inline-Img: cid|path` marker. `_embed_footer_mark_job` attaches the mark and any missing `cid:aesmarkletter*` images.
- `scripts/build_footer_strip_images.py`: renders `aes_mark_footer.png` (2x, from `assets/brand/abyitself.ico`) and `aes_mark_letter_{a,e,s}.png` (Montserrat Bold, cropped to ink, 2x).
- `VBA/MSCANModule1.bas`: new `EmbedAesInlineImages`, called from `EmbedAesFooterMark` after the old `aes_mark_*` cleanup. ASCII/CRLF.
- Checked in headless Edge: the strip is 62px. BUG-025.
- Follow-up: re-import `MSCANModule1`; rescan a message.

### 2026-10-21 — 1.5.31: A/E/S fill the row without growing the strip

- `aes/geolocate_headers.py`: drop the 32px / `size=6` stretch. Row height locked to 26px (same as summary `5+16+5`); letters are 20px with a 3px inset and `mso-line-height-rule:exactly`. HTML `size=5` kept so Outlook still paints them larger than body text.
- Follow-up: rescan a message.

### 2026-10-21 — 1.5.30: Guard None utcoffset before total_seconds

- `aes/geolocate_headers.py` hop time parse: bind `offset = dt.utcoffset()` and only use `offset.total_seconds()` when it is not `None`. Pyright clean on that span; module imports.

### 2026-10-21 — 1.5.29: Much larger footer A/E/S letters

- `aes/geolocate_headers.py`: `AES_STRIP_AES_SIZE`/`COL` 22 → 32. Letter cell also sets HTML `font size=6`, `pt` sizes, and size on the `<b>` — Outlook often ignored the earlier px-only CSS. Summary-row centring picks up the wider column via `logo_col`.
- Follow-up: rescan a message; an old footer will still show the small letters.

### 2026-10-21 — 1.5.28: Read trusted inside isinstance branch

- `aes/geolocate_headers.py`: `block_state: Dict[str, Any] = {}` first; `trusted = bool(raw_block_state.get(...))` only after `isinstance`. Removes the `block_state.get` site that kept flagging. Pyright clean on that span; module imports.

### 2026-10-21 — 1.5.27: if/else narrow for block_state

- `aes/geolocate_headers.py`: replace the ternary assign with `if isinstance(...): block_state = raw else: block_state = {}`. Pyright no longer flags `block_state.get`. Module imports.

### 2026-10-21 — 1.5.26: Narrow block_state dict before .get

- `aes/geolocate_headers.py` footer HTML: `raw_block_state` then `block_state: Dict[str, Any] = ...`. Same isinstance-narrow pattern. Lint clean; module imports.

### 2026-10-21 — 1.5.25: Narrow RDAP contact dict before .get

- `aes/geolocate_headers.py` `_rdap_registrant_geo`: same pattern as objects — `raw_contact` then `contact: Dict[str, Any] = ...`. Lint clean; module imports.

### 2026-10-21 — 1.5.24: Type footer-mark COM helper as Any

- `aes/geolocate_headers.py` `_embed_footer_mark_job`: `_com_get(obj: Any, name: str) -> Any` so `insp.CurrentItem` / Selection access is not checked against plain `object`. Lint clean; module imports.

### 2026-10-21 — 1.5.23: Keep addr_decode narrowing in nested _host_loc

- `aes/geolocate_headers.py`: after `if addr_decode is None: return`, assign `ad = addr_decode` and use `ad` in `_host_loc` / decode calls. Nested defs do not inherit module None-narrowing. Lint clean; module imports.

### 2026-10-21 — 1.5.22: Narrow RDAP objects dict before .get

- `aes/geolocate_headers.py` `_rdap_registrant_geo`: bind `raw_objects` once, then `objects: Dict[str, Any] = raw_objects if isinstance(...) else {}`. Fixes `objects.get` typed against `None`. Lint clean; module imports.

### 2026-10-21 — 1.5.21: Coerce threat-intel HTML sort keys to str

- `aes/geolocate_headers.py` `_build_threat_intel_html`: `rank.get` / `kind_order.get` / `colours.get` / `labels.get` now take `str(...)` of the report fields, matching the typed `dict[str, ...]` keys. Lint clean; module imports.

### 2026-10-21 — 1.5.20: Guard None threat_intel in _run_threat_intel

- `aes/geolocate_headers.py`: early `if ti is None: return []` so the optional import is narrowed before `registrable_domain` / `ThreatIntel` / `PROVIDERS` use. Lint clean; module imports.

### 2026-10-21 — 1.5.19: Integer banner size in _render_status_banner_png

- `aes/geolocate_headers.py`: `text_w` and `text_h` use `math.ceil` on the `textbbox` floats, so `Image.new` gets an int size (fixes the type error). Lint clean; test render was 720x28.

### 2026-10-21 — 1.5.18: Fix possibly-unbound FuturesTimeout in WHOIS lookup

- `aes/geolocate_headers.py` `get_whois_info`: moved the `ThreadPoolExecutor` / `TimeoutError as FuturesTimeout` imports out of the `try` that catches `FuturesTimeout`. The linter flagged the name as possibly unbound. Lint clean; module imports.

### 2026-10-21 — 1.5.17: Larger footer A/E/S letters

- `aes/geolocate_headers.py`: `AES_STRIP_AES_SIZE` goes from 17 to 22. The column (`AES_STRIP_AES_COL`) widens from 18 to 22 to fit, and the row centring picks that up through `logo_col`. Line-height now equals the font size, so the rows are no taller than the 26px text rows.
- Follow-up: rescan a message to refresh its footer.

### 2026-10-21 — 1.5.16: Centre the footer summary rows

- `aes/geolocate_headers.py`: row 1 drops its `left_top` spacer table and gets `padding-left: 16 + fill_px` on a `colspan=2` centre cell. Outlook was not holding the empty spacer at its width. Row 2 gets `padding-right: 16 + logo_col` so it balances the logo and A/E/S column. Row 3 (quick actions, BB centred) is unchanged. BUG-024.
- Follow-up: rescan a message to refresh its footer. If rows still drift in Outlook, measure the logo column there; the balance assumes 91 + 18 px.

### 2026-10-21 — 1.5.15: Align footer A/E/S with the rules

- `aes/geolocate_headers.py`: the rule rows span the letter column too (`colspan=4`, no left inset), so each line starts at the letters' left edge. `_footer_aes_letter_cell` is left-aligned with no padding, 17px (`AES_STRIP_AES_SIZE`), `<b>`, colour `#5a6671`, set on both a `<font>` tag and the style because Outlook painted the span-only colour black. Removed the unused `_footer_aes_rule_cell`. Checked with a headless Edge render. BUG-023 update.
- Follow-up: rescan a message to refresh its footer.

### 2026-10-21 — 1.5.14: Footer AES letters (Montserrat Bold) and strip banding fix

- `aes/geolocate_headers.py`: A/E/S column beside the mark (`Montserrat`, weight 700, `#55616b`), aligned to the three content rows; rule rows get an empty letter cell. Left-side balance pads are empty spacers (no same-colour ghost text). `assets/icons/aes_mark_footer.png` background cleaned to solid `#46525c`. BUG-023.
- Follow-up: rescan a message to refresh its footer. Montserrat is used when installed (this PC has the variable font); otherwise Segoe UI.

### 2026-10-21 — 1.5.13: Stop GURI stealing focus (BUG-022)

- `guri/gui.py` `expand_to_screen(steal_focus=...)`: `raise_` / `activateWindow` / `_force_window_foreground` only when `steal_focus=True` (tray Open, ribbon `--raise` / Aura, first start). Single-instance IPC: bare second starts send `PING` instead of always `RAISE`; failed reads default to `PING`. `_force_window_foreground` no longer calls `ShowWindow(SW_SHOW)` on an already-visible window.
- Follow-up: restart GURI so the running process picks this up.

### 2026-10-20 — 1.5.12: Holding image fills the viewport height

- `index.html`: `--scene-h: min(100vh - text band, width-limited height from 1024/939 aspect)`. The stage and image use that height; paw trails stretch with it. On phones the reserved text band is a little taller.
- Published; live HTML matches the repo.

### 2026-10-20 — 1.5.11: Cache-bust the holding-page image

- Renamed `aliniant-shire.jpg` to `aliniant-village.jpg` and updated `index.html`, the nginx location and `deploy.sh` (which also removes the old file). Browsers had been holding the previous JPEG for up to 7 days (`expires 7d`). Live HTML now points at the new name; the old URL returns 404.

### 2026-10-20 — 1.5.10: New holding-page image and dark-grey panels

- Replaced `cloud/site/aliniant.net/aliniant-shire.jpg` with the operator's solarpunk Shire image (1024x939, 350 KB). `index.html`: page background `#2c2c2c`, cream text, warmer paw fill and link colour so they read on dark grey; image dimensions and alt text updated.
- Published with `deploy.sh` (one graceful reload). Page and image return 200; i-txone.com `/health` and track.aliniant.net `/healthz` unchanged.

### 2026-10-20 — 1.5.9: Holding page wording and dragon paw prints

- `cloud/site/aliniant.net/index.html`: heading "You've reached www.aliniant.net", a line linking www.aliniant.com, and a dragon's paw signature. The paw is an inline SVG `<symbol>` (pad plus three toes with curved claws), reused by `<use href="#paw">` in two alternating trails beside the image (`.trail.up` / `.trail.down`, sway via the `--sway` CSS variable, 22 px on screens under 640 px). Asset paths are relative so the file previews locally. Nothing external, so it still fits the CSP (`default-src 'none'`).
- Previewed with headless Edge at desktop width and inside a 390 px iframe (headless windows can't go that narrow). Published with `deploy.sh` (one graceful reload); the live page matches the local file, and the other names still answer as before.

### 2026-10-20 — 1.5.8: Keep cloud/ images binary in git

- `.gitattributes`: `cloud/**/*.jpg`, `*.png` and `*.ico` are marked `binary`, after the `cloud/** text eol=lf` rule. The holding page's JPEG and favicon were re-staged, and their blobs now match the files on disk. BUG-021.
- Why: the LF rule from 1.5.4 rewrote CRLF bytes inside both images in the 1.5.7 commit. The server copies were fine (copied from the working tree).

### 2026-10-20 — 1.5.7: aliniant.net holding page

- New `cloud/site/aliniant.net/`: `index.html` (centred image, fits any screen), `aliniant-shire.jpg` (the operator's watercolour, 1024x977, 401 KB, no EXIF), `favicon.ico` (16/32/48 px from `assets/brand/abyitself.ico`, 4.7 KB), stage-1/2 nginx files, and `deploy.sh` (same rules as the pixel: installs only missing packages, enabled as `zz-aliniant-net`, `nginx -t` + graceful reload). Stage 2: www and HTTP redirect to `https://aliniant.net`, CSP `default-src 'none'`, nosniff, no-referrer, 20 r/s per IP, and everything except `/`, the image and the favicon returns 404.
- Deployed on the VM: cert CN=aliniant.net (plus www), expires 2027-01-18, renewed by `certbot.timer`. In the before/after probe only aliniant.net and www.aliniant.net changed. Other `*.aliniant.net` names still fall through to workflow-api (the catch-all), as before.
- The probe fetches `/p/0…02.gif` on track.aliniant.net, so the server's opens DB has two test rows from 127.0.0.1 that match no send (ignored by GURI).

### 2026-10-20 — 1.5.6: Pixel endpoint deployed at track.aliniant.net

- DNS (20i/StackDNS, set by the operator): `aliniant.net` and `*.aliniant.net` A to 35.208.12.24, no AAAA, `v=spf1 -all`, `_dmarc` `p=reject`, no MX (the domain sends no mail).
- Ran `cloud/pixel/deploy.sh track.aliniant.net` on the VM, with the key piped from DPAPI via a Python subprocess (never echoed). Nothing was installed. The aes-pixel service is running (about 11 MB of 64 MB); certificate CN=track.aliniant.net expires 2027-01-18 and renews via the existing `certbot.timer`; the site is enabled as `zz-aes-pixel`.
- Before/after probe on the VM (http/https, `/` and `/health`, for i-txone.com, www.i-txone.com, aliniant.net, an unknown name and the bare IP, plus the cert per SNI and the listening sockets). Only `track.aliniant.net` changed, plus the new loopback socket 127.0.0.1:8791.
- End to end from this PC: the pixel returns a 43-byte GIF; `/opens` gives 401 without a key or with a wrong one; `poll()` stored the test open marked own (the test row was then deleted locally). `aes_pixel.ini` now has `enabled=1`.
- Follow-up: re-import `MSCANPixel`, `MSCANEventHandlers` and `MSCANModule1` so outgoing mail carries the pixel. Deploy copy kept in `~/aes-pixel-deploy` on the VM for re-runs.

### 2026-10-20 — 1.5.5: deploy.sh safe on the existing i-txone VM

- `cloud/pixel/deploy.sh`: installs only missing commands (nginx, certbot, python3 and curl are all present on the VM, so nothing is installed), enables the site as `sites-enabled/zz-aes-pixel`, and removes `default` only when nginx was just installed. The nginx file comments are updated to match. BUG-020 update.
- Why: the operator will host `track.aliniant.net` on the existing GCP VM (35.208.12.24), which becomes Aliniant.net's home after TXOne migrates off.
- Follow-up: A record `track.aliniant.net -> 35.208.12.24` at 20i; then deploy with the operator's go-ahead.

### 2026-10-20 — 1.5.4: Pixel endpoint moves to a dedicated VM at track.aliniant.net

- `DEFAULT_BASE_URL` in `VBA\MSCANPixel.bas` and `aes/pixel_tracking.py` is now `https://track.aliniant.net`. The nginx files are renamed to `cloud/pixel/nginx-track.aliniant.net*.conf` (TLS 1.2+). New `cloud/pixel/deploy.sh` sets up a fresh Ubuntu 24.04 VM: apt nginx/certbot (renewed by `certbot.timer`), `/opt/aes-pixel`, the env file written from a key on stdin, the systemd unit, the stage-1 site and certificate, then the stage-2 site and a `/healthz` check. `.gitattributes` gets `cloud/** eol=lf`.
- Why: the operator wants the pixel kept off the TXOne server ("just to keep it clean"), so it gets its own instance. TXOne config changes go only through Workflow Manager (Server Health → On-Server → Nginx Performance, on the VM). From the read-only TXOne review, for Workflow Manager to pick up: the live 100 r/m is rejecting the operator's own `POST /api/query`; the repo's 1000 r/m (1.65.227) was never deployed; and the repo `api_server/nginx.conf` lacks the server's `txeco-api.conf` include.
- Follow-up: the operator registers aliniant.net, creates the VM (static IP, HTTP/HTTPS allowed) and an A record `track.aliniant.net`. Then copy `cloud/pixel/` to it and run `deploy.sh` with the DPAPI `aes_pixel_key` on stdin, set `enabled=1` in `aes_pixel.ini`, and re-import `MSCANPixel`.

### 2026-10-20 — 1.5.3: Keep the pixel nginx site out of workflow-api's catch-all traffic

- `cloud/pixel/nginx-track.i-txone.com*.conf`: install name `sites-enabled/zz-aes-pixel` (after `workflow-api`, which has no `default_server` and so is the implicit catch-all). Removed `[::]` listens (the server has no global IPv6 and workflow-api has no IPv6 listeners) and added `limit_conn aes_pixel_conn 10`. BUG-020.
- Why: the operator asked for certainty that the two pipelines stay separate. Read-only `nginx -T` showed both risks.
- Follow-up: on deploy, check the include order with `nginx -T` before reload, then curl with Host `i-txone.com`, `www.i-txone.com`, by bare IP, and `track.i-txone.com`, comparing against the same requests made before the change.

### 2026-10-20 — 1.5.2: Pixel endpoint moved to track.i-txone.com

- `VBA\MSCANPixel.bas` and `aes/pixel_tracking.py` `DEFAULT_BASE_URL` changed to `https://track.i-txone.com`. The nginx files are renamed to `cloud/pixel/nginx-track.i-txone.com.http.conf` / `.conf`, with the new `server_name` and letsencrypt paths.
- Why: the operator said aliniant.com is a separate WordPress site, and i-txone.com already has the infrastructure. `*.i-txone.com` is a wildcard A record to 35.208.12.24 (StackDNS), so no DNS work is needed. Read-only check: the server has a single `workflow-api` site (`server_name i-txone.com`) and a single cert (`i-txone.com`), so a separate `track.i-txone.com` server block and cert do not overlap with it.
- Follow-up: deploy (ask before each `nginx -t` + reload), then set `enabled=1` in `aes_pixel.ini`. Re-import `MSCANPixel`.

### 2026-10-20 — 1.5.1: Scaredy-cat restore link on high-risk mitigated mail

- `VBA\MSCANModule1.bas` `ApplyHighRiskTextOnlyMail`: writes `BuildMitigatedHtml` (restore link in a `bgcolor` cell at the top, `NoticeToHtml` turning "Label:" plus URL lines into labelled links, sender text via `TextToHtml`/`HtmlEsc`) as HTML instead of `olFormatPlain`. Mitigation is still detected by the "AES HIGH RISK MITIGATION" text in `Body` everywhere (`BodyIsLockedAsText`, `_mail_is_locked_text`), so nothing re-footers it. Restore is unchanged (loads the `mitigated_html` backup). Logic checked with a Python port on the notice from the Substack screenshot.
- BUG-019 logged: aes:// in plain text is never clickable; Full No Trust is still affected.
- Follow-up: re-import `MSCANModule1`. Already-mitigated mail keeps the old plain text; its restore id is still in the body.

### 2026-10-20 — 1.5.0: AES read-tracking pixel for outgoing Aliniant mail

- New `VBA\MSCANPixel.bas`: `ApplyOwnPixel` (called from both `HandleItemSend` paths) adds a 1x1 `data-aes-pixel` img before `</body>` for `IsAliniantSend` HTML mail, using a CoCreateGuid hex id, and writes `%LOCALAPPDATA%\GeoFooter\pixels\<id>.json` (UTF-8 via ADODB). Earlier own pixels are stripped first. It never cancels a send; it is timed via `MSCANHealth` and controlled by `aes_pixel.ini` (default off). `CollectEmailBeacons` skips `IsOwnPixelTag`. Added to `IMPORT.txt` and `Import_VBA_to_Outlook.ps1`.
- New `aes/pixel_tracking.py`: ledger import (strips ReadNotify suffixes), `poll()` against `/opens` with `X-AES-Key` (DPAPI secret `aes_pixel_key`, already generated on this PC), own-IP exclusion including retro-marking, client classification, and summaries for GURI.
- `guri/gui.py`: Tracking tab (after AES Scores). Background poll every 5 min via `_PixelPollBridge`; GURI records are created on the UI thread with `generate_guri`.
- New `cloud/pixel/`: `aes_pixel_server.py`, `aes-pixel.service`, and nginx stage-1 (HTTP, ACME webroot) and stage-2 (HTTPS) site files.
- Hosting decision: i-txone.com (GCP, us-central1), chosen by the operator over AWS London. Constraint from the operator: do not disturb anything running there. Deploy adds only new files; the only shared touch is `nginx -t` then a graceful `systemctl reload nginx`, twice.
- Tests: `tests/test_pixel_tracking.py` (7). Offscreen smoke test of the Tracking tab passed.
- Follow-up: operator adds an A record `track.aliniant.com -> 35.208.12.24` at 20i; then deploy and set `enabled=1`. Re-import `MSCANPixel`, `MSCANEventHandlers` and `MSCANModule1`.

### 2026-10-20 — 1.4.30: Action buttons no longer truncated

- `aes/geolocate_headers.py` `_build_action_buttons_html`: one `styled_cell` helper for every button (the data-removal button had a copy), with `line-height:14px; mso-line-height-rule:exactly`, 5px bottom padding, 4px under each cell and an 8px spacer table under the row. BUG-017.
- Logged BUG-018 (open): blocked beacons point at a `file:///` pixel that Outlook won't load, so they show a red ✕ box.
- Follow-up: rescan older mail to refresh its footer.

### 2026-10-20 — 1.4.29: Shodan free-plan 403 reported plainly

- `aes/threat_intel.py`: `_shodan_ip` maps 403 to verdict unknown with "free plan can't look up this IP (needs Membership)" and 429 to "rate limited", instead of raising into "lookup failed (HTTPError)". `probe_provider('shodan')` adds a free-plan note. Verified live: 54.240.4.6 gives 403 on the oss plan, 8.8.8.8 gives 200.
- Logged as BUG-016 (closed).
- Follow-up: the Shodan key was echoed in a terminal traceback while diagnosing; operator to regenerate it at account.shodan.io.

### 2026-10-20 — 1.4.28: White background for the embedded full analysis

- `aes/geolocate_headers.py`: the embedded full analysis is wrapped in a `bgcolor='#ffffff'` table cell inside the existing footer `div`. Outlook's Word renderer drops `div` backgrounds, so the sender's body colour (green on an eschools mail) showed through every row. Markers unchanged; `MailHasFullFooter` only checks presence.
- Logged as BUG-015 (closed).
- Follow-up: none; mails footered before 1.4.28 keep the old look until rescanned.

### 2026-10-20 — 1.4.27: Bug tracker kept current with every bug seen

- `docs/bug_tracker.md`: added BUG-009 to BUG-014 (open/fixed-pending) and BUG-012 under Closed; dated update on BUG-005; "How to use" step 5 says every bug seen is logged straight away.
- `.cursor/rules/bug-tracker.mdc` (alwaysApply) makes that a standing agent rule. Left `AGENTS.md` alone because it has the operator's own uncommitted edits.
- Follow-up: BUG-013 and BUG-014 are logged but not fixed yet.

### 2026-10-20 — 1.4.26: VBA audit for loops and Outlook interruptions

- Audited every `Do` loop, `DoEvents`, `Sleep` and wait-on-exit shell call in `VBA\`. All loops are bounded and no DoEvents spins remain. No stray wscript processes were running. The catch-up heartbeat fires every 90 s and finishes inside a second, which is expected.
- `MSCANSettings`: the Python settings dialog was run with `shell.Run(cmd, 1, True)`, which froze Outlook for as long as the dialog was open. It now runs through `aes_settings_launch.vbs` (waits on the dialog, writes `aes_settings_result.done`, reads an inbox item). `NudgeAsyncWork` calls `ApplyPendingSettingsResult`, which costs one `Dir$` while pending. The InputBox fallback is unchanged. The send-time classification dialog still waits on purpose.
- `MSCANHealth.EndOp`: `GetTickCount` counts through Windows sleep, so ops interrupted by sleep logged 2-22 hour stalls. Readings over 300 s are logged as a probable sleep and excluded.
- Real stalls remaining in the log: `CompleteAsyncFooter` 4.6 s (8 Oct) and `CommitMailHtml` 1.2-1.4 s while saving HTMLBody. These come from the Outlook save itself.
- Follow-up: re-import `MSCANSettings`, `MSCANModule1` and `MSCANHealth` (plus the 1.4.24 modules if not yet done).

### 2026-10-20 — 1.4.25: No false "button not found" popup from the ribbon host

- ``AesRibbonHost.log`` at 15:59:32 had ``TryExecuteVbaButton: no matching button for tag=AES_SHORTSCAN`` in the same second ``VBA_Log`` logged ``ShortScanEmail: Processing 1 selected item(s)`` and a compact RESCAN, with the 9-button toolbar present. The same false popup is in the log on 24 Sep, 28 Sep and 16 Oct. ``TryExecuteOnBar`` wrapped ``ctl.Execute()`` in the same catch as the match test, so an exception thrown back after the macro started was treated as no match. ``Application.Run`` is not exposed on Outlook's interop, so every fallback missed and the popup showed. A matched control now returns true, and the Execute error is logged.
- Follow-up: fully quit Outlook (tray too), run ``AesRibbonHost\install.ps1``, then reopen Outlook.

### 2026-10-20 — 1.4.24: Commit pending VBA hygiene fixes (startup, logging, status nudge)

- ``MSCANAppBootstrap.ScheduleDeferredStartup``: removed the two ``DoEvents`` calls, so ``ItemLoad`` cannot run ``NudgeAsyncWork``/``ProcessQueue`` before ``InitializeQueueManager``/``BeginStartupQuietPeriod``.
- ``MSCANModLogging``: ``MaybeTrimLog`` checks the size every 200 lines; the handle is closed on error; ``max_mib`` 0 becomes 16 and under 4 becomes 4 (an uncapped log had reached 59 MiB); ``SaveLoggingSettings`` writes ``max_mib``.
- ``MSCANModStatus.RestorePersistentStatusIfDue``: no reschedule when not yet due.
- These edits were made on 2026-09-30 and left uncommitted.
- Follow-up: **re-import** ``MSCANAppBootstrap``, ``MSCANModLogging`` and ``MSCANModStatus`` into Outlook (``VBA\IMPORT.txt``), then restart Outlook.

### 2026-10-20 — 1.4.23: Conversation-hijack check

- `header_intel.thread_signals` hashes In-Reply-To/References IDs the same way `record_sender_email` does (`sha1(lower('<id>'))[:16]`) and looks them up in sender-history `seen`. `run_all` receives the history read before this message is recorded. A rescan subtracts the message's own Message-ID, so the result does not change on the second pass. A dry run over 221 stored headers first flagged 4 (a Substack newsletter and three ReadNotify receipts). Requiring a reply subject and skipping List-Unsubscribe/Auto-Submitted brought that to 0.
- Limit: history only records inbound mail, so a reply to a message you sent counts as unseen. Known contacts (`recipients.txt`) and own domains are exempt for that reason.
- Follow-up: rescan. No VBA import.

### 2026-10-20 — 1.4.22: Transport, sending client and bulk signals

- `header_intel.parse_tls` covers the Google, Postfix, Microsoft and Exim formats. `_extract_hop_details` stores `tls`/`tls_version` on each hop, and the Route Table shows `with ESMTPS (TLS 1.3 …)`. `transport_signals` ignores `by … with SMTP` lines with no `from` (Gmail's internal handoffs). `client_signals` and `bulk_signals` were added, and `unsubscribe_urls` are appended to the link scanner's text input.
- Follow-up: rescan. No VBA import.

### 2026-10-20 — 1.4.21: DKIM, alignment and DMARC policy depth

- `header_intel.signing_signals` parses every `DKIM-Signature` (`d`, `s`, `a`, `h`), the alignment of `smtp.mailfrom` and `d=` with From, and the DMARC `p`/`sp`/`pct` from Authentication-Results. When not `lite` it also resolves `{s}._domainkey.{d}` and `_dmarc.{domain}` through `dns_auth_cache.json` (24h TTL). Key size comes from `cryptography.load_der_public_key`, with a small DER walker for bare PKCS#1 keys.
- Installed `cryptography` in the project `.venv` and in `C:\Python313` (50.0.2); `C:\Python312` already had 46.0.3. These are the interpreters Outlook's launcher tries.
- Follow-up: rescan with Full Scan to see the key size and DMARC record. No VBA import.

### 2026-10-20 — 1.4.20: ESP and tenant fingerprinting

- `header_intel.esp_fingerprint` detects the platform and tenant. For SendGrid the account comes from `bounces+<id>-` in Return-Path, the base64 `from` token on the `ismtpd` hop, or the Feedback-ID. It annotates that hop (`decoded_location`, `asn_org`). Header intelligence now runs before `apply_route_path_risk`, so hops flagged `esp_trusted` are skipped. Tenant lists live in `aes_esp_tenants.json` (edited by hand for now; there is no UI).
- Follow-up: rescan. No VBA import.

### 2026-10-20 — 1.4.19: Identity mismatch checks (BEC / display-name spoofing)

- New `aes/header_intel.py`. Each check returns an `IntelSection` with report rows and `{label, points, note}` findings. `identity_signals` compares From display name and address with Reply-To, Return-Path and Sender, a brand list, and GURI's `important_domains.txt`. `_prepare_display_data` folds the findings into the score through `apply_extra_factors`, and `_build_full_details_html` renders each section as a row. Tests: `tests/test_header_intel.py`.
- Seen during the smoke test, not changed here: `WHOIS lookup failed ... module 'whois' has no attribute 'whois'` (the `python-whois` import is shadowed).
- Follow-up: rescan to see the Identity row. No VBA import.

### 2026-10-20 — 1.4.18: Hop ASN no longer taken from the receiving server

- `_fill_ip_registration` and `_apply_address_and_host_decoding` ran `provider_asn_for_host` over `by_host`. For `from o1.ptr8966.carto.com ([149.72.58.126]) by mx.google.com` that stamped AS15169 over SendGrid's AS11377. `by_host` is out of both loops, and the hostname map only replaces a blank ASN or the BGP transit ASN. Added `.sendgrid.net` → AS11377 in `aes/addr_decode.py`. Tests: `tests/test_hop_asn.py`.
- Follow-up: rescan to refresh a report. No VBA import.

### 2026-10-20 — 1.4.17: Wait until Recipients is finished before offering to add it

- `currentTextChanged` on the Create GURI Recipients combo was calling `_check_new_recipient`, so typing `c` opened "Would you like to add it?". The add prompt now runs on `editingFinished` (leave field or Enter). Subject suggestions still update while typing. Incomplete email fragments are ignored until they look like a full address.
- Follow-up: restart GURI. No VBA import.

### 2026-10-19 — 1.4.16: Soften the footer strip

- Strip background `#46525c` (was `#39444d`). The 1px rules moved with it to `#606d79`, and `assets/icons/aes_mark_footer.png` was recolored so the A tile is the same slate.
- Follow-up: rescan a message to see the new strip. No VBA import.

### 2026-10-19 — 1.4.15: Internal same-domain mail shows its hop address and a lower score

- Coleago-to-Coleago headers carry Microsoft transport addresses as `(2603:…)`, which the public-IP patterns never matched, so the footer said Sender IP Unknown. The first origin-side address that is not link-local is now shown, and the place line reads "Internal within same domain" when every To/Cc address shares the sender domain.
- Missing SPF, DKIM, DMARC, origin geo, and route-hop reputation are not scored in that case. Those gaps are normal inside one organisation. Domain age and later link or attachment findings still count.
- Follow-up: rescan the message. No VBA import.

### 2026-10-08 — 1.4.14: Stop GURI forcing itself maximized

- `expand_to_screen` ran on launch, tray open, a second GURI start, and opening Aura. Each call set `WindowMaximized` and `showMaximized()`, so restoring the window never stuck.
- Those paths now show and raise the window only. The first open is 1280×800 (or smaller to fit the screen), centred. Later opens restore the saved size from `QSettings` (`Aliniant/GURI`).
- Follow-up: quit GURI and start it again. The copy already running is the old build.

### 2026-10-05 — 1.4.13: Quick Actions start a Short Scan

- BA, BB, TS, and NT saved the sender rule and then called `CommandBars.FindControl(Tag="AES_SHORTSCAN")`. From Python that returns the Task Pane control, so Execute never started a scan. The button is found by walking the toolbars for that tag. SL (the links report) starts the same scan after the report opens.
- A Full No Trust click still converts the message to text here only when the Short Scan button cannot be started. Otherwise the scan is the one writer.
- Follow-up: none for VBA. The next chip click uses this file. The 1.4.12 footer apply still needs `MSCANModule1.bas` re-imported if that has not been done.

### 2026-10-05 — 1.4.12: Apply the footer on the message being read

- Diagnostic at 10:18: in-flight scans 1, queue 0, and the log was `CompleteAsyncFooter: item is on screen; deferring footer` for every finished scan. Reconcile then fired continuously (`output found, completing job` dozens of times). At 90s the deadline failed the job: Kenable parcel at 10:03:31, Product Lead at 10:06:53. The footer file was ready both times.
- `CompleteAsyncFooter` no longer returns early for `IsItemOnScreen`. One write is the footer the user is waiting to see. The poll storm was the deferral putting the job back while the job script was still nudging.
- `ReconcileAsyncJobs` applies a ready footer even after the deadline. The deadline now fails only a job with no usable output, which is the case that used to hold the single scan slot.
- Follow-up: re-import `MSCANModule1.bas`. The Product Lead scan that was in flight at 10:20 will still be deferred until that import; short-scan it again afterwards.

### 2026-10-05 — 1.4.11: Review of the footer deferral

- Review of the 1.4.10 footer path. `CompleteAsyncFooter` removed the job and then returned when the mail was on screen, so the "apply it on the next nudge" branch never had a job left to apply.
- The waiting job is put back, logged once, and excluded from `PendingBlockingJobCount`, which is what the queue and the catch-up sweep now use. One open message no longer blocks every other scan.
- `CommitMailHtml` discards the unsaved edit before the retry. `DiscardUnsavedChanges` warns when `Saved` stays False: `Close olDiscard` does not reload a message that is still selected in the reading pane.
- `CaptionMatchesForeground` treats a window title that contains the Inspector or Explorer caption as the same window.
- `HtmlHasSenderContent` skips its regular expressions when the remaining HTML is over 40,000 characters. Confirmed separately that VBScript does honour `\u00A0` in that pattern, and that `ActiveInlineResponse` on the Inbox returns False rather than raising.
- Follow-up: re-import `MSCANModule1.bas`, `MSCANIdle.bas`, `MSCANModQueueManager.bas`.

### 2026-10-05 — 1.4.10: Idle drafts blocked AES; failed footer save emptied a mail body

- Reported as "hanging on appending the footer, and the body of the email has disappeared". Log: 977 compose deferrals 09:00-09:30, 60 mails queued and never drained, the 09:04 compact job for "Invoice PR-14673 due today" never completed or timed out. Live check: an unsent reply Inspector was open the whole time.
- The 09:30 Short Scan reconciled that stale job straight after the new export. `CommitMailHtml` failed twice with -2147221239, and Outlook's in-memory item came back with no body properties (241-char "Converted from text/plain" shell, `Saved=False`, AES PNGs attached). The 09:30:35 body sidecar shows the body was intact seconds earlier. Nothing saved after the failure, so the stored copy should be intact.
- `MSCANIdle.IsUserComposing`: requires input within 4s (`GetLastInputInfo`) and a compose Inspector / inline-response Explorer whose caption matches the foreground window.
- `MSCANModule1`: `SupersedeJobsForEntry` (called from `StartAsyncGeolocationJob`); `HtmlHasSenderContent` guard in `CommitMailHtml` and `ApplyHighRiskTextOnlyMail`; `DiscardUnsavedChanges` (`Close olDiscard`, skipped when open in an Inspector) after a failed commit. Insert/Replace use `MSCANModSenderRules.NeutralizeBeaconsInHtml` instead of the write+Save `NeutralizeBeaconsInMail`.
- Also ships the pending deadline-first `ReconcileAsyncJobs`, `ReleaseScanSidecars` and `PurgeMatching` changes that were on disk uncommitted.
- Logged as BUG-008.
- Follow-up: **re-import `MSCANIdle.bas`, `MSCANModule1.bas`, `MSCANModSenderRules.bas`** (plus the other modules pending from 1.4.9). The 1.4.9 on-screen deferral never fired today, so Outlook is running older VBA than the repo. For the affected mail: click a different message (or restart Outlook) and do not save it, so Outlook reloads the stored body.

### 2026-09-30 — 1.4.9: Codebase audit fixes (ribbon repaint, on-screen mail, beacon rewrites)

- From a full audit of the mail-mutation paths. Worst finding: ribbon *paint* callbacks could rewrite a message body via `IsScanBusy` -> `PendingAsyncJobCount` -> `ReconcileAsyncJobs` -> `CompleteAsyncFooter`. Split into a read-only `PendingAsyncJobCountFast` for all UI/diagnostic reads.
- `MSCANIdle.IsItemOnScreen` (reading-pane selection + open inspectors); `CompleteAsyncFooter` defers rather than rewriting what the user is looking at. Ribbon scans stay exempt.
- Beacon defanging was non-idempotent: the defanged tag still matched `IsLikelyTrackingBeacon`, so every scan rewrote the body. Tags are stamped `data-aes-defanged`, and an unchanged body is never written.
- `IsAesScanned` now falls back to body markers instead of answering False on a failed property read; `MarkAesScanned` returns success and logs failure; `NoteScanOutcome` gets the real outcome so the circuit breaker can trip; the synthesised start marker now gets its end marker.
- New counters: `onScreenDeferrals`, `markFailures`. Analyzer patterns added for both.
- Deferred (bigger refactor, noted for later): the mail queue stores live `MailItem` COM references rather than EntryIDs, which is the structural origin of the -2147221239 conflicts; the retry nesting can still reach 14 body writes for non-conflict failures; ribbon Full/Deep scan over a multi-selection bypasses the in-flight cap.
- Follow-up: re-import `MSCANModule1.bas`, `MSCANIdle.bas`, `MSCANHealth.bas`, `MSCANModSenderRules.bas`, `MSCANToolbar.bas`, `MSCANDiagnostics.bas`, `MSCANModQueueManager.bas`.

### 2026-09-30 — 1.4.8: Exactly one footer per email

- Requirement: a message must never carry more than one AES footer, and a footer inherited from a previous email in the chain must be removed.
- Both write paths already stripped before inserting, so the bug was in the stripping. `StripAllAesScanResults` exits as soon as `FindAesFooterBounds` cannot find an END marker, and IMAP strips HTML comments while Outlook/Word can rewrite the anchor ids. A marker-less footer survived and the new one was appended next to it.
- Added a structural fallback: `FindAesFooterTrace` (heading, then anchor), `FooterContainerStart` (anchor wins over the nearest div/table - the heading sits in a table nested inside the anchored div, so cutting the table alone left an empty shell), `TagNameAt`, and `RemoveEnclosingBlockAt` which matches nested same-name tags. Returns the body unchanged when no container is identifiable rather than risking sender content.
- Verified the algorithm with a throwaway Python port over 6 cases (simple div, nested divs, reply chain with two footers, nested tables, no container, no footer). The first run failed two cases and exposed the empty-shell bug, which is why the anchor takes priority.
- `CountAesScanResults` no longer early-returns on the first marker style; it takes the max across comments, anchors, and the visible heading.
- `ApplyFooterToMail` no longer skips a stamped message that holds more than one footer.
- Diagnostics: `CheckSingleFooter` on the finished body, `MSCANHealth.NoteFooterCount`, `dupFooters`/`missingFooters` in the snapshot, and two new patterns in `scripts/aes_log_health.py`.
- Note: the health lines in today's log confirm the VBA **is** imported and running 1.4.6+ (`VbaProject.OTM`'s timestamp is not updated live). This session: 13 commits, 0 conflicts, 0 UI stalls.
- Follow-up: re-import `MSCANModule1.bas` and `MSCANHealth.bas`.

### 2026-09-29 — 1.4.7: Purge stale scan job scripts

- A process check turned up 5 concurrent `wscript` nudges and 3290 `aes_geo_job_*.vbs` files in `%LOCALAPPDATA%\GeoFooter` (2521 older than a week, oldest 8 July). Each scan writes one and nothing deleted them.
- That folder is also where the delayed queue tick script is written, and today's log has one `could not write tick script` failure — a plausible contributor.
- `MSCANModule1.PurgeOldJobScripts` (called from `HandleStartup`) deletes job scripts older than 2 days. `scripts/aes_log_health.py` now counts them and flags the build-up.
- Follow-up: same VBA re-import as 1.4.6.

### 2026-09-29 — 1.4.6: Stop the footer-commit retry storm, add health logging

- Reported as "Outlook is flicking emails and not working at all". `scripts/aes_log_health.py --session` on the live log: 60 `CommitMailHtml` conflicts in 11 minutes, one message ("Anthropic IPO filing...") failing 6 full rounds on its own.
- Cause: `-2147221239` "the message has been changed" was treated as retryable at three nested levels — `CompleteAsyncFooter` (3 attempts) x `InsertFooterIntoMail`/`ReplaceAesFooterInMail` (banner then no-banner) x `CommitMailHtml` (5 attempts, 1s apart). Up to 30 `HTMLBody` writes and ~30s of repainting per message.
- Fix in `MSCANModule1`: `IsMessageChangedError` detection, `m_LastCommitConflict` flag, `CommitMailHtml` capped at 3 attempts (400ms apart) and bailing after one re-resolve on a conflict, and both outer layers skipping their retry when the item is busy. Worst case is now ~4 writes; the mail is left unfooted for a later pass.
- New `VBA\MSCANHealth.bas`: counters plus threshold warnings for conflict storms, queue backlogs over 25, and any operation holding the UI thread over 1.2s. Wired into `CommitMailHtml`, `CompleteAsyncFooter`, `ProcessQueue`, `NoteComposeDeferral`, and session start/end.
- `MSCANModLogging`: default log cap 16 MiB (was unlimited; the live file had reached 37 MiB).
- New `scripts/aes_log_health.py` summarises the log tail instead of reading tens of MiB by hand.
- Follow-up: **re-import the VBA** — new module `MSCANHealth.bas` plus `MSCANModule1`, `MSCANModQueueManager`, `MSCANEventHandlers`, `MSCANModLogging`. Note `VbaProject.OTM` was last written 2026-09-23, so 1.4.2-1.4.5 are not in the running Outlook either.

### 2026-09-25 — 1.4.5: Stop Outlook freezing while typing

- New `VBA\MSCANIdle.bas`: `WaitMs` (kernel32 Sleep, sliced) and `IsUserComposing` (compose Inspector or inline reply).
- Replaced every `DoEvents` spin loop on the UI thread: `PauseSeconds`, `CompleteAsyncFooter` retry, `CommitMailHtml` retry (up to 5s), `RunCommandAndCaptureOutput` (spun for the whole Python run), `YieldBriefly`, `SleepMs`, and the two send-conflict retries. A DoEvents spin re-enters Outlook's message pump, so keystrokes went to VBA instead of the editor.
- `NudgeAsyncWork`, `NudgeQueueWork`, and `ProcessQueue` now defer while a message is being written. Mail stays queued; the catch-up heartbeat resumes the drain when the window closes.
- Follow-up: **re-import the VBA** (new module `MSCANIdle.bas` plus `MSCANModule1`, `MSCANModQueueManager`, `MSCANModWatchers`, `MSCANEventHandlers`, `MSCANSelfUpdate`), Debug > Compile, File > Save, then quit and reopen Outlook. The running Outlook keeps the old code until then.

### 2026-09-25 — 1.4.4: Manual link threat ratings

- The Link Safety page can set each URL to Low, Medium, or High. The choice is stored in the user profile and applied on later scans, including the footer counts. Use scanner restores the scanner's level.
- Follow-up: rescan the message and open Show links. The page already open was written before this and has no rating column. Refresh after choosing a rating.

### 2026-09-25 — 1.4.3: Edit a witticism from the list

- Clicking a line copies it into the text box and turns Add into Edit. Edit replaces that line. Clearing the box returns the button to Add.
- Follow-up: close the open AES Settings window and use the new one.

### 2026-09-25 — 1.4.2: Test Poe, and open Settings without the VBA toolbar

- Witticisms: the model is a dropdown, and Test Connection checks the key against Poe's model list (including whether the chosen model is there).
- The ribbon Settings button starts `aes/settings_dialog.py` when the AES toolbar button is missing. An empty account list still opens the dialog.
- Follow-up: fully quit Outlook, then run `AesRibbonHost\install.ps1`, and reopen. Until that rebuild, reopen AES Settings from a fresh launch to see Test Connection. The dialog you already have open is the previous build.

### 2026-09-25 — 1.4.1: Nudge NOK and space the footer labels

- The red NOK count is raised 1px. Labels and values are separate cells with a 6px gap, because Outlook was dropping the space.
- Follow-up: rescan a mail.

### 2026-09-25 — 1.4.0: Witticisms tab

- AES Settings can add and remove the cheeky footer lines, per risk band. Suggest a new one calls Poe. The API key is saved with the other DPAPI secrets.
- Follow-up: open AES Settings, paste a key from poe.com/api/keys, then Save.

### 2026-09-25 — 1.3.44: Span the footer A across all three rows

- The logo was only in the top row. It is now one cell that runs the full height of the strip.
- Follow-up: rescan a mail. No VBA import.

### 2026-09-25 — 1.3.43: Align the Links counts

- Outlook was dropping the second coloured run inside the Links link. Each of “Links”, “OK”, and “NOK” is now its own cell, with one line of text and the same baseline as the rest of the row.
- Follow-up: rescan a mail. No VBA import.

### 2026-09-25 — 1.3.42: Centre the footer lines and align Links

- Coloured counts use the row baseline, so "NOK" no longer sits below the Links label.
- Each footer line is centred on the full strip. Equal side columns keep the logo, the quip, and the © notice from pulling that centre sideways.
- Follow-up: rescan a mail. No VBA import.

### 2026-09-25 — 1.3.41: Footer line 2, and copyright on the chips row

- The location note was HTML, then the whole second line was escaped, so Outlook showed the tags. The note is left as markup and the line is centred.
- The Quick Actions row keeps the chips in the middle and puts “Copyright 2026 Aliniant Labs” on the far right.
- Follow-up: rescan a mail. No VBA import.

### 2026-09-25 — 1.3.40: Attach the footer A in the reading pane

- The follow-up that adds the logo treated Outlook's explorer as a property. From Python it is a method, so the reading-pane message was never seen and the image was never attached.
- Follow-up: rescan, or leave the message selected for a few seconds.

### 2026-09-25 — 1.3.39: Longer funny footer asides

- The one-liners were cut too short. They are cheeky again, and `nowrap` still keeps each one on a single line.
- Follow-up: rescan a mail.

### 2026-09-25 — 1.3.38: One-line quips, aligned top row, real footer A

- Cheeky lines are short and `nowrap`, so Outlook cannot wrap them under the metrics.
- Every span and link on the top row is forced to the same 16px line, which was dropping "NOK" a couple of pixels.
- The blocky cell drawing of the A is gone. The footer uses the logo file again, and the follow-up attach looks for any open mail that already contains that image id.
- Follow-up: rescan and leave the message open for a few seconds so the A can attach.

### 2026-09-25 — 1.3.37: Tighten footer buttons, draw the A, add a quip

- The VML button shape was painting outside the chip border and made the pills too tall. Each chip is now one 16px cell: background and border on that cell only.
- The footer A was a cid image Outlook never attached, so it showed as an empty box. It is now a small table of orange cells taken from the logo.
- Top-right of the strip picks one cheeky line at random for Low, Raised, High, or the text-only band.
- Follow-up: rescan a mail. No VBA re-import.

### 2026-09-25 — 1.3.36: Stop a crashed or hung scan holding AES PROC

- `main` imported `sys` locally, so every scan died at startup and Outlook waited five minutes per mail. That import is gone.
- A compact scan now stops itself after 75 seconds (full 150, deep 210) and writes the `.fail` marker the job script already polls. DNS lookups are capped, and WHOIS gives up after 8 seconds.
- After three failed scans the queue waits two minutes. The "still in flight" log is written at most every 30 seconds.
- Closing GURI does not stop AES. The scan runs in `aes\geolocate_headers.py` and only pings an open GURI window when a scan finishes.
- Follow-up: the Python limits apply on the next scan. Re-import `VBA\MSCANModule1.bas` and `VBA\MSCANModQueueManager.bas` so Outlook's own waiter and the queue pause match. Until then the Python marker is what clears AES PROC.

### 2026-09-25 — 1.3.35: Sort Actions to take, pale timeline days

- Actions to take no longer follows the risk score. It opens sorted by When, newest first. Header clicks sort that column and the next click reverses the order. The chosen column is kept across a refresh.
- Timeline watermarks are 12% opacity and read with an ordinal suffix (24th, 25th).
- Follow-up: restart GURI.

### 2026-09-25 — 1.3.34: Vertically centre the footer top row

- Each top-row label and green dot is a 16px-tall cell with the same exact line-height, so Outlook cannot drop the dots or the links off the text line.
- Follow-up: rescan a mail.

### 2026-09-24 — 1.3.33: Embed the footer A so Outlook shows it

- The mark used a `file://` image. Outlook blocks that and paints an empty bar. The footer now references `cid:aesfootermark`, and after the footer is applied a short follow-up attaches `aes_status_mark.png` with that id.
- Follow-up: rescan the open message and leave it open for a few seconds.

### 2026-09-24 — 1.3.32: Footer A mark and faint row lines

- `assets/icons/aes_mark_footer.png` is the orange A composited on the strip colour. It sits in a left cell of the footer. Row separators are 1px cells (`#535f6a`), inset 16px, because Outlook drops a div border.
- Follow-up: re-import `VBA\MSCANModule1.bas` so the mark is embedded as a cid image. Rescan a mail to see it.

### 2026-09-24 — 1.3.31: Stop text/HTML flicker on footer buttons

- Button clicks were saving HTML into the open mail and starting a Short Scan together. Outlook logged "message has been changed" and the body flipped. Text-only mail (high-risk or Full No Trust) is now left as text. Other clicks start the scan only.
- Follow-up: re-import `VBA\MSCANModule1.bas`. The running Outlook project still calls TryRestoreMitigatedHtml, which the disk source no longer does.

### 2026-09-24 — 1.3.30: NT levels and footer replace on button click

- First NT click removes trust and blocks beacons. The NT chip stays the neutral white pill. Second click stores Full No Trust, blocks attachments, and converts the open mail to text with a restore link that is not followed. Later scans leave that text in place.
- BA, BB, TS, and the first NT click run AES Short Scan so the footer is replaced.
- Follow-up: re-import `VBA\MSCANModule1.bas` and `VBA\MSCANModSenderRules.bas`.

### 2026-09-24 — 1.3.29: Footer buttons override global beacon defaults

- Beacon Blocking settings stay the default. `allow_beacons` in `aes_sender_rules.json` turns blocking off for one sender; `block_beacons` turns it on. BB toggles against the effective state. VBA `ShouldBlockBeacons` honours the same order.
- Follow-up: re-import `VBA\MSCANModSenderRules.bas`. Rescan mail so the footer colour and blocked count follow the override.

### 2026-09-24 — 1.3.28: Blocked beacons match the detected count

- The export often still says `blocked=0` because Outlook strips the image after the scan. If beacon blocking covers the sender, the footer uses the detected count as blocked.
- Follow-up: rescan a mail.

### 2026-09-24 — 1.3.27: Whole HRE label is the link

- `HRE: N` is one link to the risk report. The number stays colour-coded.
- Follow-up: rescan a mail.

### 2026-09-24 — 1.3.26: HRE links to the breakdown; tighter rows

- `{{AES_HRE}}` is replaced with a coloured link to the risk report. Row padding is `5px 16px`.
- Follow-up: rescan a mail. No VBA re-import.

### 2026-09-24 — 1.3.25: Stop text/HTML flip on rescan

- `ApplyFooterToMail`, insert, and replace no longer call `TryRestoreMitigatedHtml`. A lower score on the plain-text body was restoring HTML, then the HTML scan mitigated it again.
- A mail that already contains the high-risk text notice is left as text.
- Follow-up: re-import `VBA\MSCANModule1.bas`.

### 2026-09-24 — 1.3.24: HRE count beside Links

- Footer line 1 appends `HRE: N` after Links. Colour is `#90EE90` at 0, `#FFC107` at 1–3, `#FF4444` above 3. The tally is the existing high-risk element count (risky links + beacons + bad attachments).
- Follow-up: rescan a mail.

### 2026-09-24 — 1.3.23: Even footer rows and a second hairline

- Each content row uses 10px vertical padding. The same inset rule sits between rows 1–2 and 2–3.
- Follow-up: rescan a mail.

### 2026-09-24 — 1.3.22: Coloured attachment counts

- The count is no longer plain white beside a coloured OK. Zero or all-clear is `N OK` in green; not-ok files are `N NOK` in red.
- Follow-up: rescan a mail.

### 2026-09-24 — 1.3.21: BB red when global beacon blocking applies

- `_sender_block_state` treats beacons as blocked when `aes_beacon_blocking.json` is enabled, `block_all` is on, and the sender domain is not whitelisted. Trusted senders stay exempt.
- Follow-up: rescan the Valla mail. No VBA re-import.

### 2026-09-24 — 1.3.20: Coloured risk statement, text above 75

- `high_max` is 75. LOW `#90EE90`, RAISED `#FFC107`, HIGH `#FF4444` on the footer risk label and score.
- Scores above 75 still convert the mail to text; the plain footer includes Restore original HTML.
- Follow-up: rescan a mail. No VBA re-import.

### 2026-09-24 — 1.3.19: Footer status colours for beacons and links

- Beacons: `0 Blocked` in `#90EE90`; any blocked count is `N Blocked` in `#FF4444`.
- Links: clear count is `N OK` in green; dangerous links add `N NOK` in red. Zero links is `0 OK`.
- Attachments unchanged: green OK when none or all files are fine.
- Follow-up: rescan a mail.

### 2026-09-24 — 1.3.18: Forced gap above the footer

- Outlook ignores padding on the footer div, so the strip stayed glued to the message. A 12px white table row (`height='12'`) is now the first thing in the footer.
- Follow-up: rescan a mail. No VBA re-import.

### 2026-09-24 — 1.3.17: Uniform top-row type

- Metric links (attachments, beacons, links) were 11px regular inside a 12px bold row. They are now 12px bold.
- Follow-up: rescan a mail.

### 2026-09-24 — 1.3.16: Status chip colours and email-coloured gap

- Blocked chips stay `#d92d20`. Trusted chips are `#5dce8a` with dark text. Click-time repaint uses the same colours.
- The footer wrapper uses 5px top padding on `#ffffff` so the gap matches the message background.
- Follow-up: rescan a mail. No VBA re-import.

### 2026-09-24 — 1.3.15: Segoe UI footer, real dot gaps

- Footer font is Segoe UI. Green-dot separators are table cells with a 5px spacer on each side, because Outlook drops padding on a span.
- Strip background `#39444d` (10% darker). Second line 12px. Chip padding `2px 0` (+4px height).
- Follow-up: rescan a mail. No VBA re-import.

### 2026-09-24 — 1.3.14: Footer spacing and grey slate

- Strip background `#3f4c55`. Separators are a green dot with 5px padding each side. Second line is 13px. Button row padding reduced by 5px above and below. Footer wrapper `margin-top: 5px`.
- Follow-up: rescan a mail. No VBA re-import.

### 2026-09-24 — 1.3.13: Max log file size

- AES Settings → Logging stores `max_mib` in `aes_logging.json` (default 0 = unlimited).
- `MSCANModLogging.WriteLogLevel` trims `VBA_Log.txt` to about 80% of that cap by dropping the oldest lines.
- Follow-up: re-import `VBA\MSCANModLogging.bas` into Outlook.

### 2026-09-24 — 1.3.12: Footer strip redesign

- `aes/geolocate_headers.py`: summary block is a single `#0f1f2a` table. Line 1 white 12px bold with a risk-coloured dot; line 2 muted 10px; hairline rule above the Quick Actions row. `strip_separators` swaps ` | ` for muted dividers. Chip defaults are white/slate, blocked `#d92d20`, trusted `#1b7a3d` (new `AES_STRIP_*` / `AES_CHIP_*` constants).
- `aes/action_handler.py`: `CHIP_*` constants mirror those colours so click-time repaint stays consistent.
- Follow-up: rescan a mail to see it. No VBA re-import.

### 2026-09-24 — 1.3.11: Selected tab shade

- Selected tab background is #e4eaee, a step darker than the window #f4f6f8.
- Follow-up: restart GURI.

### 2026-09-24 — 1.3.10: Timeline day watermark and midnight bar

- Email timeline paints the day of the month at 72pt and 20% opacity behind each day's hours.
- The column edge between 23:00 and 00:00 is a 3px dark bar.
- Follow-up: restart GURI.

### 2026-09-24 — 1.3.9: Quick Actions label contrast

- The label colour is chosen from the strip background (near-black on the green-to-red gradient, white only on a dark strip). White on low-risk green was about 2.8:1.
- Follow-up: rescan a mail to see it. No VBA re-import.

### 2026-09-24 — 1.3.8: Quick Action chips grouped with 20px gaps

- The footer row no longer stretches each chip across the bar. Quick Actions and the chips are one centred group, with a 20px spacer between chips.
- Follow-up: a new scan is required before an existing mail shows the tighter row. No VBA re-import.

### 2026-09-24 — 1.3.7: Centred clock on the top bar

- The connection bar shows `Now: 24 September 2026; 20:08:56`, centred between the status and the right-hand buttons, ticking every second.
- PostgreSQL and Database… moved off the top bar onto the Settings tab.
- Follow-up: restart GURI.

### 2026-09-24 — 1.3.6: One Refresh, Push/Pull pill, Settings tab

- Removed the Welcome Refresh buttons. One Refresh is on the top-right bar, next to a Push/Pull pill. Push waits for AES (`PUSH` on the GURI local socket). Pull keeps the Outlook poll timer.
- Settings is the last tab, after Ollama.
- Follow-up: restart GURI. No VBA re-import.

### 2026-09-24 — 1.3.5: AGS tray icon in Windows taskbar settings

- Tray tooltip and app identity are "AGS (Aliniant Geosense Suite)". After the icon is shown, the Windows 11 NotifyIconSettings entry for this process is set IsPromoted=1 so it can appear on the taskbar.
- Follow-up: quit and reopen GURI, then reopen the Taskbar settings page. No VBA re-import.

### 2026-09-24 — 1.3.4: Welcome Refresh reloads Outlook

- The Welcome Refresh buttons were wired to methods that reject the bool Qt sends with `clicked`, so the click did nothing and the panels stayed on the old scrape. They now call `_refresh_welcome_live`, which clears a stuck refresh, redraws, and starts an Outlook scrape.
- Follow-up: restart GURI to pick this up. No VBA re-import.

### 2026-09-24 — 1.3.3: Wider, evenly spaced Quick Action chips

- Quick Action buttons are ~78px (about 3x). "Quick Actions:" is the left slot of a full-width row; each chip gets an equal share so the set stays centred.
- Follow-up: rescan a message to see the new row. Re-import is not required.

### 2026-09-24 — 1.3.2: Footer quick actions and one scan per chain

- Footer summary gains a third row: Quick Actions `<SL>` `<BA>` `<BB>` `<TS>`/`<ST>` `<NT>` (white on green; blocked BA/BB red; trusted sender is green `<ST>`). Clicking an action repaints those chips.
- `VBA\MSCANModule1.bas` strips every earlier AES/GeoFooter scan block, including ones quoted in a reply, and writes the new result once before `</body>`. A quoted footer no longer counts as "already scanned".
- Follow-up: re-import `MSCANModule1.bas` into Outlook.

### 2026-09-24 — 1.3.1: Master installer

- Added `scripts/Install_GeoFooter.bat` and `scripts/Install-GeoFooter.ps1`. One run installs the AES email tool (`aes://`, VBA import, ribbon) and the GURI GUI (shared `.venv`, desktop shortcut). `Launch_GURI_GUI.bat` and `start_guri_gui.bat` prefer that venv.
- Why: a second PC needs both products from one installer, and GURI requires PostgreSQL. The script says so up front, checks for a local server, and copies the example config when `guri_postgres_config.json` is absent.
- Follow-up: run `scripts\Install_GeoFooter.bat`. Edit the postgres password before opening GURI. Reopen Outlook after the ribbon step.

### 2026-09-24 — 1.3.0: Aura email automation up to user review

- New `aura/automation.py` (prepare / sync_sent / regenerate / skip / open_draft, CLI `--prepare` / `--sync`) and `aura/settings.py` (`detect_since` 2026-09-24, send account, 30-day follow-up).
- `aura/store.py`: `draft_entry_id` column plus `latest_for_broker()`. `aura/pending.py`: filters on `received_at` against `detect_since`. `aes/geolocate_headers.py`: auto-queues broker hits from the mail's `Date:` header. `aes/action_handler.py`: reports mail outside the window.
- `aura/gui_tab.py`: Review sub-tab, background COM worker, auto-run on open and every 5 minutes, Send-from combo.
- Why: user asked for Aura to be fully automated up to reviewing the draft before pressing Send, for the whole catalogue, with no backdated mail.
- Tests: `tests/test_aura_automation.py`, added to the Conda workflow.
- Follow-up: fill in Aura Identity (full name + email) so drafting isn't blocked; no VBA re-import needed.

### 2026-09-24 — 1.2.10: CI conftest

- Added `tests/conftest.py`, which inserts the install root into `sys.path`; the GitHub runner couldn't import the packages (16 smoke tests failed with `ModuleNotFoundError`).
- Follow-up: confirm the Conda run is green.

### 2026-09-24 — 1.2.9: Unblock Conda CI (flake8 F821 in scripts/)

- Every Conda workflow run failed on flake8: `scripts/fix_duplicate_guris.py` used `os` without importing it. Added the import and switched the DB path to `geofooter.paths.datastore_path`.
- Follow-up: confirm the next GitHub Actions run is green.

### 2026-09-24 - 1.2.8: MSCANSelfUpdate when AccessVBOM is already 1

- What: `VBA\MSCANSelfUpdate.bas` now nudges Alt+F11 and retries `Application.VBE`; if still Nothing, shows a manual File > Import checklist (clipboard + open VBA folder) via `ShowAesImportChecklist`, without blaming AccessVBOM when it is already 1.

- Why: AccessVBOM=1 confirmed; VBE still Nothing in-process from `UpdateAesFromDisk` and from external COM.

- Follow-up: re-import `MSCANSelfUpdate.bas` then Alt+F11 + `UpdateAesFromDisk`, or use the checklist.
  
  ### 2026-09-24 — 1.2.7: CRLF for all VBA modules + .gitattributes

- What: Converted `VBA\MSCANModule1.bas` and `VBA\MSCANToolbar.bas` from LF-only to CRLF (ASCII preserved). Added `.gitattributes` locking `*.bas` / `*.cls` to `eol=crlf`. Bumped suite to 1.2.7.

- Why: Outlook File > Import chokes on LF-only `.bas` modules; the two large modules needed CRLF so `UpdateAesFromDisk` / File > Import can load them cleanly.

- Follow-up: Re-run `UpdateAesFromDisk` after this lands so the two large modules import cleanly.

### 2026-09-24 — 1.2.6: In-Outlook VBA updater (scanner still dead)

- The user reported the scanner is not firing, while GURI/Aura work. GURI/Aura only work because the reinstalled ribbon DLL launches `guri\gui.py` directly. The VBA is still yesterday's (`VbaProject.OTM` dated 2026-09-23 23:35), so `GetPythonScript` can't find `aes\geolocate_headers.py`.
- Running `Import_VBA_to_Outlook.bat` from a non-elevated shell: COM attach OK, AccessVBOM=1, Outlook restarted after the key was set, but `Application.VBE` is still null to external callers.
- Added `VBA/MSCANSelfUpdate.bas` (`UpdateAesFromDisk`). It reads the module list from `VBA\IMPORT.txt`, renames then removes each old component (Remove is deferred while a macro runs), imports the new one, and runs VBE Compile + Save. The ps1 and IMPORT.txt point to it.
- Follow-up: one-time manual import of `MSCANSelfUpdate.bas`, Alt+F8 `UpdateAesFromDisk`, restart Outlook, confirm the OTM timestamp changes and the `ProcessEmail: Starting async` / `StartAsyncGeolocationJob: launched` log lines appear.

### 2026-09-24 — 1.2.5: ASCII-only VBA modules (mojibake in Outlook dialogs)

- The user saw the old InputBox "AES Settings â€" Scan Accounts" dialog. `%APPDATA%\Microsoft\Outlook\VbaProject.OTM` was last saved 2026-09-23 23:35, so none of today's imports were saved. Outlook runs yesterday's code, which looks for the deleted `aes_settings_dialog.py`, so it falls back to the InputBox.
- Converted all `VBA\*.bas` / `*.cls` to pure ASCII (97 replacements of em-dashes, arrows, quotes). The VBA editor imports them as ANSI, which garbled the punctuation.
- Added `test_vba_modules_are_ascii` to `tests/test_ci_smoke.py`.
- Follow-up: re-run `scripts\Import_VBA_to_Outlook.bat`, confirm `File > Save: done` (or Ctrl+S in the VBA editor), then restart Outlook.

### 2026-09-24 — 1.2.4: VBA import compiles + saves (buttons ran stale code)

- Logs showed buttons firing but running pre-1.2.1 VBA ("guri_gui.py not found", "geolocate_headers.py not found"): the import was never saved, so an Outlook restart reloaded the old `VbaProject.OTM`.
- `scripts/Import_VBA_to_Outlook.ps1` now executes VBE Compile (control 578) and Save (control 3) after importing, with a loud manual fallback message.
- The ribbon host log also shows the old DLL (checks `guri_gui.py` only); `AesRibbonHost\install.ps1` must be re-run with Outlook closed. Outlook `Application` has no `Run`, so the ribbon's macro fallback never works; the CommandBar button path is the only one that does.
- Follow-up: re-run the import bat, quit Outlook fully, run `install.ps1`, reopen.

### 2026-09-24 — Ship 1.2.3: Conda CI, GURI cold-start, AES toolbar recovery

- Added `environment.yml` + fixed `.github/workflows/python-package-conda.yml` (was failing on missing env file).
- Ribbon GURI/Aura always launches `guri\gui.py --raise` (starts if not running); VBA sets cwd to install root.
- Added `RecoverAesUi`; clearer ribbon message after VBA re-import (Compile + recreate toolbar).
- AGENTS: bump SemVer on every meaningful patch commit.
- Follow-up: Alt+F11 Compile → Alt+F8 `CreateToolbar` or re-import MSCANToolbar then `RecoverAesUi` → restart Outlook; `AesRibbonHost\install.ps1`.

### 2026-09-24 - Import_VBA: AccessVBOM restart / Alt+F11 nudge

- Nudge Alt+F11 when VBE is unavailable; explain when AccessVBOM=1 but the running Outlook process still blocks VBE.

- Follow-up: fully quit Outlook (tray too), reopen, Alt+F11 once, re-run bat from a non-admin prompt.
  
  ### 2026-09-24 — Import_VBA: highlight elevated-shell COM failure

- When elevated=True, print a clear re-run-from-normal-prompt hint (MK_E_UNAVAILABLE).

### 2026-09-24 - Import_VBA: multi-path Outlook COM attach diagnostics

- Try GetActiveObject, VB GetObject, and New-Object; surface each failure instead of a generic bitness message.

- Follow-up: run DryRun/import with Outlook open; enable AccessVBOM if VBE still unavailable.
  
  ### 2026-09-24 — Import_VBA: resolve VBProject when ActiveVBProject is empty

- Fall back to VBE.VBProjects.Item(1); clearer Alt+F11 hint.

- Follow-up: user re-runs bat with Outlook open (Alt+F11 once if needed).

### 2026-09-24 — Import_VBA: attach via 32-bit Windows PowerShell 5.1

- Bat now prefers `SysWOW64\WindowsPowerShell\v1.0\powershell.exe` (bare `powershell` was PowerShell 7 with no `GetActiveObject`).
- Script detects incompatible host / 64-bit vs 32-bit Outlook and re-launches; clearer error when Outlook.exe is running but COM attach fails.
- Follow-up: re-run `scripts\Import_VBA_to_Outlook.bat -EnableAccessVBOM` with Outlook open.

### 2026-09-24 — Fix Import_VBA_to_Outlook.ps1 parse error

- Replaced broken here-string in Get-VbaProject; renamed -WhatIf to -DryRun to avoid CmdletBinding clash.
- Replaced UTF-8 em-dashes with ASCII hyphens so Windows PowerShell 5.1 (no BOM) does not misread `—` as a string-terminating quote.
- Follow-up: re-run scripts\Import_VBA_to_Outlook.bat -EnableAccessVBOM

### 2026-09-24 — Automated Outlook VBA import script (1.2.2)

- Added `scripts\Import_VBA_to_Outlook.ps1` + `.bat`: syncs all MSCAN modules from `VBA\` into the running Outlook project; optional `-SyncThisOutlookSession`; `-EnableAccessVBOM` sets the registry key when the Trust Center UI omits it.
- Documented in `VBA\IMPORT.txt`, README, AGENTS; bug_tracker workarounds updated.
- Follow-up: run the bat once on this machine after AccessVBOM (closes BUG-002 when done); Compile + Save in VBA editor.

### 2026-09-24 — Add docs/bug_tracker.md

- New living bug list under `docs\` (open/closed, severity, areas, template).
- Seeded BUG-001 (AccessVBOM missing from Trust Center UI) and BUG-002 (Outlook VBA still needs re-import after 1.2.1 package move).
- Follow-up: keep updating this file when bugs open/close; finish VBA auto-import script docs when that lands.

### 2026-09-24 — Reorganise Python into aes/ guri/ aura/ geofooter/ packages (1.2.1)

- **Moves:**
  - Root and `VBA\` Python → `aes/` (engine, checks, dialogs, `action_handler`, `secret_store`) and `aes/scanners/`.
  - `guri*.py` → `guri/` (`core`, `gui`, `gui_service`, …).
  - `broker_removal/` → `aura/`.
  - `geofooter_paths` / `version` / `aes_crashlog` → `geofooter/`.
- **Duplicates removed:** the root copies of the scanners and `aes_secrets` are gone; the `VBA\` copies were canonical, so the newer `link_scanner` now loads. `VBA\icons` and `VBA\pages` were merged into `assets\`.
- **Imports:** all imports are now absolute (`from guri.core import …`). Each entry script has a `sys.path` bootstrap because it is launched by file path.
- **GURI data:** recipients, important domains and email status now read from `datastore\`. The user's lists were migrated there after the previous tidy left GURI looking in the wrong folder.
- **Callers updated:**
  - VBA: `MSCANPaths` (`GetAesScript`, new script paths, `aes\` marker), Module1, Settings, Toolbar, ClassificationDialog, Diagnostics, ModSenderRules (blocked pixel via install root), AppBootstrap, ReadNotify comment.
  - Ribbon host `Connect.cs` (`guri\gui.py`; working directory is the install root).
  - `scripts\*.bat/.ps1`, `tests`, `diagnostics_dialog`, `geofooter.paths` discovery.
- **Verified:** every file compiles; every module imports; the geolocate optional modules are non-None; the entry scripts run by path from `VBA\` as working directory.
- **Follow-up:**
  - Re-import VBA: MSCANPaths, MSCANModule1, MSCANSettings, MSCANToolbar, MSCANClassificationDialog, MSCANDiagnostics, MSCANModSenderRules, MSCANAppBootstrap, MSCANReadNotify.
  - Re-run `AesRibbonHost\install.ps1` with Outlook closed.
  - Re-register `aes://` with `aes\action_handler.py --register`.

### 2026-09-24 — Tidy root: scripts/tests/docs/assets; drop Old/_archive

- Moved migrators/launchers → `scripts/`, ad-hoc tests → `tests/`, feature docs → `docs/`, brand/icons/forms/data → `assets/`.
- Removed tracked `Old/` and `_archive/` from the repo (gitignored going forward).
- Removed stale root `aes_classify_dialog.py` / `aes_diagnostics_dialog.py` (canonical under `VBA\`).
- Follow-up: none for layout; VBA re-import still needed for `MSCANPaths` if not done yet.

### 2026-09-24 — Move suite icons to assets/icons

- Corrected accidental `assets/icons_tmp` path from prior commit; icons live at `assets/icons/` (`geofooter_paths.icons_dir`).

### 2026-09-24 — AesRibbonHost verify: no false CoCreate FAIL

- `verify32.ps1` / `install.ps1`: success is CLSID + InprocServer32 present; CoCreate while Outlook holds the DLL is reported as skipped, not FAIL.
- Explicit CLSID fallback now uses the built DLL’s FileVersion (was hard-coded 1.0.0.0).
- Follow-up: none required if registry OK and Outlook already loads the add-in.

### 2026-09-24 — Configurable install root (relative paths)

- Added `geofooter_paths.py` + `VBA\MSCANPaths.bas`; GURI Database tab can set Install root.
- Pointer: `%LOCALAPPDATA%\GeoFooter\install_root.txt` (optional `GEOFOOTER_ROOT`).
- Suite dirs relative to root: `assets/`, `datastore/`, `debuglog/`, `crashlogs/`.
- Removed hard-coded `C:\GeoFooter` from live VBA/Python/ribbon host where practical.
- Follow-up: re-import `MSCANPaths.bas` first, then Module1/Toolbar/Settings; Save root once in GURI.

### 2026-09-24 — Correct suite version to 1.2.0 (patch-first SemVer)

- Suite is **1.2.0**, not 2.0.0 — SemVer MAJOR.MINOR.PATCH with ~90% patches.
- Commit messages must open with a caption of what was done (`AGENTS.md`).
- Retagged GitHub release `v1.2.0`; removed mistaken `v2.0.0`.

### 2026-09-24 — Suite versioning + public GitHub

- SemVer source of truth: `VERSION`, `version.py`, `CHANGELOG.md`, AesRibbonHost assembly version.
- Hardened `.gitignore` (DB configs, secrets, build junk). Published clean tree to https://github.com/youcangetjules/geofooter (no live credentials).
- Follow-up: rotate Postgres/MySQL passwords that existed in older local commits.

### 2026-09-24 — Create GURI must persist to database

- Root cause: `guri_records.avg_risk` was `VARCHAR(50)` but Create-GURI stores document file paths there — inserts failed silently while the UI still said success.
- Widened `avg_risk` to TEXT (Postgres migration on connect); `generate_guri` / `insert_guri` now raise on save failure.
- Accept common date formats (`YYYY/MM/DD …`); document-type radios share one exclusive group.
- Restart GURI GUI and Generate again to confirm the row appears under View Records.

### 2026-09-24 — VT multi-engine RiskTable scoring

- VirusTotal no longer treats a lone engine hit (e.g. 1/91 on Substack) as suspicious.
- Consensus thresholds: absolute count + % of engines; weak hits stay clean with “below RiskTable threshold” in the summary.
- Cached VT rows are re-scored on read so old 1/N verdicts do not stick.
- Files: `VBA\aes_threat_intel.py`. Rescan to refresh.

### 2026-09-24 — Threat intel OK hint

- All-OK Threat intelligence line now ends with: “Run Full or Deep scan to see these in full.”
- File: `VBA\geolocate_headers.py`. Rescan to refresh the footer.

### 2026-09-24 — RiskTable banner wording

- Banner note is now `{n} found on RiskTable` (was `{n} links disabled - found on RiskTable`).
- File: `VBA\geolocate_headers.py`. Rescan an email to refresh the strip.

### 2026-09-24 — Aura ribbon button (data-broker removal)

- New Home ribbon / Add-ins toolbar **Aura** (Aliniant Universal Removal Application).
- Opens GURI on the Aura tab (`guri_gui.py --raise --aura`); IPC `AURA` selects the tab on an existing instance.
- Icon `aes_aura.*` via `make_aes_icons.py`; VBA `ShowAuraGui` / tag `AES_AURA`.
- Follow-up: fully quit Outlook (tray too) → `AesRibbonHost\install.ps1` (DLL was locked mid-build) → re-import `MSCANToolbar.bas` → restart Outlook.

### 2026-09-24 — Clickable Attachments / Beacons / Links breakdowns

- Summary strip metrics are underlined links opening per-item HTML reports.
- New `aes://open-report?path=…` (Outlook-safe; `file://` is often blocked) in `aes_action_handler.py`.
- Beacons: None still gets a report page; Links summary now links to the links report.
- Follow-up: Short Scan to refresh the footer. `aes://` must stay registered (`python aes_action_handler.py --register` if clicks do nothing).

### 2026-09-24 — Rescan restore actually works (IMAP save conflicts)

- Root cause: rescan hit `#-2147221239 message has been changed` after banner `Attachments.Add`; IMAP also strips `<!-- AES -->` comments so replace fell into a failing append path — HTML never committed / looked like plain text.
- `CommitMailHtml`: HTMLBody+Save with re-resolve retries; re-resolve after banner embed before write.
- Footer bounds: durable `aes-footer-start/end` anchors + “Aliniant AES Scan Result” (not comments only).
- `TryRestoreMitigatedHtml`: detect mitigated body by content / `restore-html?id=` / subject; log skips.
- Never force `BodyFormat=HTML` on empty HTMLBody (that flattens Gmail/IMAP to text).
- Follow-up: **re-import `MSCANModule1.bas`**, close the reading pane on the mail, Short Scan again. Mitigated mails need a matching file under `%LOCALAPPDATA%\GeoFooter\mitigated_html\`.

### 2026-09-24 — Stop converting trusted mail to plain text

- Cause: score >70 mitigation (`AES-Mitigate: text-strip`) flattened HTML; false-positive link scores triggered it; rescans left mail as text.
- Trusted senders never get text-strip (Python marker + VBA `IsSenderTrusted` guard).
- Before a normal HTML footer apply, `TryRestoreMitigatedHtml` restores the saved backup when BodyFormat is still plain.
- Follow-up: **re-import** `MSCANModule1.bas`, then Short/Full rescan the affected mail (or use Restore original HTML if the backup id is in the plain body).

### 2026-09-24 — Status strip: “Links appear authentic”

- Banner note wording: `Links are authentic…` → `Links appear authentic - not found on RiskTable`.
- Follow-up: rescan to refresh the status strip.

### 2026-09-24 — Decode public hop IPs properly (allocation > BGP)

- Bug: RDAP/ipinfo BGP ASN (e.g. AS14618 Amazon) overwrote Sailthru allocation; Country/City/PTR stayed Unknown.
- RDAP now prefers registrant org + address (Sailthru, INC / Nashville US), allocation prefix (`192.64.236.0/22`), netname SAILTHRU; hostname map → AS18877.
- BGP transit kept as a decode note (`BGP transit AS14618 Amazon…`), not as Organisation.
- Fill registration **before** geo enrich; PTR falls back to Received FQDN; no Sailthru ASN on RFC1918 internal hops.
- Follow-up: rescan — exit hop should show AS18877 / Sailthru / US / mta237-62.sailthru.com.

### 2026-09-24 — Clean TI is not suspicious (scoring + UI)

- Root cause: newsletter ESP/Google redirects and real `google.com` hosts were scored medium/high; TI “OK” never cleared them → +122 High-risk elements on trusted mail.
- `link_scanner`: sender/ESP/official-brand redirects stay **low**; official brand domains are not lookalikes of themselves.
- TI annotation: clean URL/domain **demotes** heuristic medium/high → low before scoring.
- TI table: collapse OK wall to “All N indicators OK” (or “N OK hidden”); only show flagged/unknown rows.
- Follow-up: Short/Full rescan of the Telecoms newsletter — High-risk elements should drop sharply.

### 2026-09-24 — Threat intel: clean is not "suspicious"

- Verdict badge **clean** now displays as **OK** (not a threat tier next to suspicious).
- VirusTotal clean summary: `not flagged (N engines)` instead of `0 malicious, 0 suspicious…`.
- OTX below-threshold pulses: `weak community mention (below threshold)` instead of `in N threat pulse`.
- Follow-up: Short/Full/Deep rescan to refresh the Threat intelligence table.

### 2026-09-24 — Data broker removal (Incogni-style) v1

- New `broker_removal/` package: catalog (~40 brokers), local identity profile, SQLite request store, GDPR/CCPA/generic templates, AES pending queue.
- GURI **Data Brokers** tab: Identity / Brokers / Requests / AES inbox (Accept → draft; templates copy/export only — no auto-send).
- AES: catalog domain match adds a Data broker risk factor; footer **Queue data removal** → `aes://broker-removal` → `broker_pending_from_aes.json`.
- Follow-up: open GURI → Data Brokers; rescan broker mail to get the new footer button. No VBA re-import.

### 2026-09-23 — Diagnostics Live Controls + Outlook freeze relief

- Freeze: CatchUp no longer runs on every 2.5s queue tick (only heartbeat/quiet); skip CatchUp while queue/in-flight busy; VBS ItemLoad nudges cut 6→2 (queue) and 12→4 (geo job); diagnostics dialog launches **non-blocking** so Outlook stays responsive.
- `aes_diagnostics_dialog.py`: **Live Controls** — enact Queue tick / Catch-up / Heartbeat / Post-send; Info/Warning/Audit/Debug + Apply; Start/Stop **capture** (sidecar under Logs), live log tail.
- VBA: `aes_diag_commands.json` drained on every ItemLoad nudge; `MSCANModLogging` Save/Reload + capture APIs.
- Follow-up: **re-import** `MSCANModQueueManager`, `MSCANModLogging`, `MSCANDiagnostics`, `MSCANModule1` then Compile.

### 2026-09-23 — Auto-scan broken: NameError crashing every compact job

- Symptom: Outlook queued mail (ItemAdd/NewMailEx/CatchUp) but every Python job wrote `.fail` — no footers, CatchUp kept re-queueing.
- Cause: BGP prefix backfill called `HeaderAnalyzer._blank_reg` (class does not exist); `NameError` aborted report generation.
- Fix: use `self._blank_reg` on `HTMLReportGenerator`.
- Follow-up: next incoming mail (or CatchUp within ~90s) should apply footers again. No VBA re-import needed.

### 2026-09-23 — Trust button label: "Sender Trusted" (green)

- `VBA\geolocate_headers.py` / `aes_action_handler.py`: when the sender is on the trusted list, the footer button is solid green **"Sender Trusted ✓"** (was "Sender TRUSTED"). Live click refresh uses the same wording.
- Follow-up: click Trust on an open mail (or Short Scan) to refresh an old footer.

### 2026-09-23 — Route table: full IP registration (no more Prefix=NA)

- Cause: RDAP/`ipwhois` often returns the literal **"NA"** for Microsoft 365 IPv6 (`asn_cidr`), and that was stored as Prefix; compact also skipped geo/WHOIS on shared M365 hops; exit PTR only ran on deep.

- `VBA\geolocate_headers.py`: treat NA/Unknown as blank; RDAP → **RIPEstat network-info** → bounded WHOIS (8s) via `_fill_ip_registration`; exit hop always force-WHOIS + PTR; full/deep fill every thin public hop; BGP prefix back-filled after route checks; WHOIS only when prefix/ASN still empty (or exit), so shared relays stay fast.

- Follow-up: re-run Full/Deep (or Short) on the mail — Prefix should show real CIDRs (e.g. `2603:10b6::/32`), LinkedIn exit country/org from WHOIS/geo when available.

- `VBA\geolocate_headers.py` / `aes_action_handler.py`: footer action is always "Trust sender" (or "Sender TRUSTED" when already trusted).

- Follow-up: Short Scan to refresh existing footers.

### 2026-09-23 — Trust sender now clears beacon blocks (and refreshes footer)

- Bug: Trust removed only the exact `who` string from block lists. A domain-level (or mismatched) beacon entry could survive while attachments cleared; the footer is also baked at scan time so Beacons BLOCKED stayed red until rescan.
- `aes_action_handler.py`: Trust clears **email and domain** from both `block_attachments` and `block_beacons`; after save, rewrites the open/selected mail's AES action buttons (Beacons/Attachments back to outline, Trust → green TRUSTED).
- `VBA\geolocate_headers.py`: `_sender_block_state` — trusted wins (beacons/attachments forced off for footer); banner “B Blocked” ignores beacon hits when trusted.
- `VBA\aes_settings_panels.py`: same identity purge when trusting from Settings.
- Follow-up: click Trust again on the stuck mail (or Short Scan after Trust). No VBA re-import required for the handler; next scan picks up Python footer logic automatically.

### 2026-09-23 — Auto-scan catch-up + richer diagnostics

- Root cause: auto-scan works when `ItemAdd`/`NewMailEx` fire (log shows successful queue → ProcessQueue through 21:25), but some deliveries never raise those events; catch-up only ran after startup quiet and only looked at the 2 newest items / 20 min / 5 min if already read — so misses (e.g. LinkedIn invite scanned manually at 21:35) stayed unscanned.
- `VBA\MSCANModQueueManager.bas`: stronger `CatchUpMissedInboxMail` (15 newest/inbox, 90 min lookback, unread ≤120 min / read ≤20 min, skip reasons logged); periodic 90s catch-up heartbeat VBS (`aes_catchup_heartbeat.vbs`); catch-up also on due queue ticks; `GetAutoScanDiagnostics` / `GetQueueSize` / ItemAdd+NewMailEx timestamps.
- `VBA\MSCANEmailWatcher.cls` / `MSCANEventHandlers.bas`: richer NewMailEx skip logging (account OFF, non-scannable, GetItemFromID fail).
- Diagnostics: `MSCANDiagnostics.bas` embeds auto-scan pipeline + last ~40 auto-scan log lines (tail-only read); `aes_diagnostics_dialog.py` adds Auto-scan pipeline / Account SCAN-SKIP / Recent log checks.
- Follow-up: **re-import** `MSCANModQueueManager.bas`, `MSCANEmailWatcher.cls`, `MSCANEventHandlers.bas`, `MSCANDiagnostics.bas` (see `VBA\IMPORT.txt`); reopen Diagnostics → Run all.

### 2026-09-23 — Route maps plot every server; tromboning + BGP origin checks

- `VBA\geolocate_headers.py`: new `_route_map_points` feeds both deep-scan maps (Leaflet + offline SVG): each hop's sender **and** its receiving server (so the final mailbox, e.g. Dublin DU0, now appears), merged within 25 km, numbered stops, green origin / red relays / blue delivery, dashed marker border for approximate locations, popups name the decoded server role. `fitBounds` capped at zoom 7. Added `import math`.
- New `VBA\aes_route_checks.py`: (1) mail-path tromboning — path goes ≥3,000 km away and returns within 1,500 km of an earlier stop (+5, flagged on the far hop + journey); (2) BGP via RIPEstat (no key): announcing prefix/origin AS, RPKI status (invalid → +20 "possible hijack"), MOAS (+5), expected-vs-announced ASN (informational), origin's top upstreams → BGP Peers column (previously always empty). Compact: exit hop only, no upstream lookup; full/deep: up to 6 public hops. Scored under "Routing / BGP", capped at 25.
- Why: user asked whether we detect tromboning / hijack signals and whether deep-scan maps show every hop.
- Follow-up: rescan to verify; RIPEstat must be reachable (fails quietly if not).

### 2026-09-23 — Geo fallback fix: approximate IP-database city for exit hop

- `VBA\geolocate_headers.py`: `_try_ipinfo` no longer marks success on error / rate-limit / empty replies (that suppressed the ip-api geolocation fallback, leaving e.g. Sailthru 163.47.180.68 as Unknown instead of ~Nashville). ip-api fills a missing city when ipinfo gave only a country. New `GeoLocationResult.geo_source`.
- `_enrich_public_hop`: IP-database locations are tagged `location_source = "IP geolocation via … — approximate"` and `geo_confidence = low`; journey shows "(approx.)". A high/medium Microsoft-style hostname location now overrides an approximate IP-database city even within the same country.
- Follow-up: rescan to verify.

### 2026-09-23 — Route Journey narrative + EPF edge hosts

- `VBA\geolocate_headers.py`: new "Route Journey" block under the route table (`_build_route_journey_html`): one plain-English line per hop (who hands to whom, decoded role + city), flags waits ≥10s, backwards clocks, and country/continent crossings; closing line with final mailbox server, hop count and end-to-end time.
- `VBA\aes_addr_decode.py`: `decode_m365_host` handles `BL02EPF0002992C` (EPF = Edge Protection front end, 1–2 char DC number); tenant-MX rule now only applies when the first label is not a server name (EPF hosts live under `mail.protection.outlook.com`).
- Follow-up: rescan to verify.

### 2026-09-23 — Route table: full Microsoft 365 hostname breakdown (from + by)

- `VBA\aes_addr_decode.py`: new `decode_m365_host` / `describe_m365_host` — parses datacenter + DC number (AM7 → Amsterdam DC 7), server role + serial, environment, forest/pod label (EURP250, EURPRD08, eop-nam12, GBRP265…), region. New forms: `…PPF<hex>` (e.g. AM7PPF30B196146 — previously undecoded), EOP filtering nodes (`BN8NAM12FT012`), outbound EOP relays (`mail-am6eur05on2078`), tenant MX (`contoso-com.mail.protection.outlook.com`). `decode_host_location` uses it, so PPF hosts now fill Country/City. Added `2603:10a6::/32` (Exchange Online Europe forests).
- `VBA\geolocate_headers.py`: route-table note now decodes both hosts ("from: … → by: …"); dropped the duplicated raw "by HOST" note (already shown in the host cell); `NA`/`N/A` treated as blank so hostname org/location hints can fill them.
- Why: hop rows like `AM7PPF… by DU0P250MB0793…` showed only "Europe Pod 250" and Unknown location.
- Follow-up: rescan to verify (shell unavailable for tests).

### 2026-09-23 — GURI "AES Scores" tab: view / set / reset sender threat scores

- New `aes_score_history.py` (root): reads/edits `%LOCALAPPDATA%\GeoFooter\aes_sender_history.json` using the scanner's `.lock` protocol; set score, reset score (drop `score_ema`), forget sender, list senders at a domain, clear `threat_intel_cache.json` entries for a domain (+ subdomains / URLs on it).
- `guri_gui.py`: new "AES Scores" tab (after Inbox Search): filterable, numerically sortable table (sender, domain, stored score colour-banded, emails, first/last seen) with Set score… (also double-click), Reset score, Reset domain… (scores + threat-intel cache), Forget sender….
- Manually reset `reply@foreignpolicy.com` stored score 62 → 6 (inflated by the pre-fix Deep Scan of tracking links).
- Why: trialling/tuning needs a way to clear score memory after scoring bugs.
- Follow-up: restart GURI; not yet run-tested (shell unavailable).

### 2026-09-23 — Links: newsletter click-tracking to sender's own site is low risk

- `VBA\link_scanner.py` (+ root copy) — decodes redirect destinations (base64 path segments like Sailthru `/click/.../<b64>/...`, or `url=`/`u=`/`redirect=` params). Redirect is **low** ("Tracking redirect to sender's own site") only when the tracking host is on the sender's domain or a known ESP (Sailthru, Mailchimp, SendGrid…) **and** the destination is on the sender's domain. Unrelated destination → medium "Redirects to X (not the sender's domain)"; undecodable → medium as before. New `destination` field on findings
- `VBA\geolocate_headers.py` — threat intel also checks each redirect's decoded destination domain
- Why: Foreign Policy newsletter links (`link.foreignpolicy.com/click/...`) were all "medium", inflating risk score and HRE
- Follow-up: tests in agent store `test_link_redirects.py` — could not run (terminal hung); re-scan the FP mail to confirm links show low

### 2026-09-23 — Deep Scan: threat intelligence shown once

- `VBA\geolocate_headers.py` — the deep report showed the threat-intel table twice (appended under the route table and again in its own card). `_build_full_details_html(include_threat_intel=False)` for the deep report; full-scan footers/reports unchanged
- Follow-up: run a new Deep Scan

### 2026-09-23 — Report route map: replace blocked OSM tiles

- `VBA\geolocate_headers.py` — Leaflet map used `tile.openstreetmap.org`, which returns 403 "Access blocked" for `file://` reports (no Referer, per the OSM tile policy). Now uses CARTO Voyager tiles, falling back to Esri World Street Map if CARTO fails
- Follow-up: re-scan (or re-open a newly generated report); existing reports on disk keep the old tile URL

### 2026-09-23 — Text-only mitigation: all AES actions as plain links + restore HTML

- High-risk (>70) text-only mails now include the same footer actions as plain links (Show links, Block attachments/beacons, Trust / Not trusted, Restore original HTML)
- `VBA\geolocate_headers.py` — shared action specs; plain-text block in `AES-Plain-Summary`; RiskTable banner note when links checked
- `VBA\MSCANModule1.bas` — saves HTML backup under `mitigated_html\`, fills `aes://restore-html?id=…`, defangs RiskTable hrefs on HTML footers
- `aes_action_handler.py` — handles `restore-html` via Outlook COM
- Follow-up: re-import `MSCANModule1.bas`; ensure `aes://` protocol still registered (`python aes_action_handler.py --register`)

### 2026-09-23 — Compact scan: count Links (body was never exported)

- Root cause: compact auto-scan deferred body/beacon export (`Links: 0` / `Beacon: 0` even when the message had many hrefs)
- `VBA\MSCANModule1.bas` — compact now writes a capped (~400KB) body sidecar + beacon count from that file (no neutralize on auto-scan); full/deep still export full body
- `VBA\link_scanner.py` — also match unquoted `href=`
- Follow-up: re-import `MSCANModule1.bas` into Outlook (`VBA\IMPORT.txt`), then rescan — banner should show real Links / Beacon counts

### 2026-09-23 — Route Table: always WHOIS sending exit (Sailthru AS18877)

- `VBA\aes_addr_decode.py` — Sailthru `163.47.180.0/23` → AS18877 / Sailthru; `*.sailthru.com` host map
- `VBA\geolocate_headers.py` — compact geo budget no longer spent on Microsoft/Google inbound hops; first non-shared public hop (the sending exit, e.g. 163.47.180.68) is always geo+RDAP+WHOIS'd and tagged `[sending exit]`
- Follow-up: re-scan — that exit row should show AS18877 / Sailthru, Prefix 163.47.180.0/23, RIR ARIN

### 2026-09-23 — Route Table: RDAP for Prefix / RIR / ASN on every public hop

- `VBA\geolocate_headers.py` — RDAP (`ipwhois` depth=1) now runs for every public hop in compact as well as full/deep, filling ASN, organisation, Prefix (asn_cidr) and RIR; process-level cache avoids repeat lookups. Compact still skips reverse-DNS and the secondary AbuseIPDB call; geo stays capped at the first few public hops
- Follow-up: re-scan — Prefix/RIR should populate (e.g. ARIN + a CIDR for Microsoft hops)

### 2026-09-23 — Route Table: origin-first order + offline ASNs

- `VBA\geolocate_headers.py` — Route Table / maps now list hops oldest→newest (hop 1 = origin, last hop = delivery); delays recalculated for that order
- `VBA\aes_time_checks.py` — ordering / future-stamp / stamping-server checks updated for oldest-first
- `VBA\aes_addr_decode.py` — provider nets carry ASN (AS8075 Microsoft, AS15169 Google, AS16509 Amazon SES); hostname suffixes fill ASN when geo/RDAP leave it Unknown or Skipped (compact)
- Follow-up: re-scan to see reversed Route Table

### 2026-09-23 — Route Table: wider IP column, faint cell borders, military Created DTG

- `VBA\geolocate_headers.py` — IP column ~16% (was 9%); faint `#e4eaee` borders on every Route Table cell; Created stamp is now military Zulu `YYYYMMDDHHmmz` (e.g. `202609231812z`) in the Route Table footer, summary line 2, and sidecar reports; Sent on line 2 / Sent (local) also uses the same DTG (sender wall-clock kept as a grey note in the details row)
- Follow-up: re-scan to see the new table layout

### 2026-09-23 — Settings: dropdown chevron + urlscan row alignment

- `VBA\aes_settings_dialog.py` — all QComboBoxes use a flat chevron (`VBA\icons\chevron_down.svg`) instead of the native drop-down button
- `VBA\aes_settings_panels.py` — urlscan visibility row moved into the key grid so the dropdown lines up with the key fields
- Follow-up: reopen AES Settings

### 2026-09-23 — Threat intel wired into every scan

- `VBA\geolocate_headers.py` — `_run_threat_intel()` runs after link extraction for compact / full / deep: origin IP + up to 3 non-provider public hop IPs, sender + header domains (From/Reply-To/Return-Path/DKIM d=/Message-ID), link domains and URLs (compact: List-Unsubscribe etc. from headers; full/deep: body links), attachment SHA-256s. Findings scored under "Threat intel" (cap +60); flagged links get provider reasons and are raised to high/medium; Route Table Reputation cell lists provider verdicts and a malicious hop turns red; new indicator × provider table under the Route Table (full scan) and a "Threat intelligence" card (deep report)
- Time budgets: compact 8s, full 20s, deep 75s (urlscan submissions only in deep, using the Settings visibility)
- Why: user added keys for all providers and wants links / IPs checked against them
- Follow-up: NOT yet run — agent terminal wedged; run one Full Scan to verify

### 2026-09-23 — Settings: threat-intel API keys + trusted-sender table

- NEW `VBA\aes_settings_panels.py` — External APIs tab gains a key row per provider (Shodan, VirusTotal, Google Safe Browsing, GreyNoise, AlienVault OTX, abuse.ch, urlscan.io): paste → "Save & test" (DPAPI via `aes_secrets.set_secret`), Clear, live key probe; keyless InternetDB / domain-blocklist rows get a Test button; urlscan visibility (default Private) saved to `aes_api.json`
- Sender Status tab gains a table of trusted / untrusted senders (email count, first/last seen from sender history) with Move to Untrusted / Move to Trusted / Remove / Add as Trusted; writes `aes_sender_rules.json` immediately, same consistency rules as `aes_action_handler.py`
- `VBA\aes_settings_dialog.py` — mounts both panels; External APIs tab now scrolls
- Why: user wants all intel sources configurable, and a way to review/undo trust decisions
- Follow-up: NOT yet run/previewed — process creation stalled on the machine during testing; open AES Settings to verify

### 2026-09-23 — Threat intel module, timestamp checks, IP/host decoding

- NEW `VBA\aes_threat_intel.py` — IP / domain / URL / hash lookups across InternetDB (keyless), DNS blocklists DBL/SURBL/URIBL (keyless, queried at the lists' authoritative servers with a canary check), Shodan, VirusTotal (free-tier 4/min enforced across processes), Safe Browsing (batched), GreyNoise, OTX, URLhaus/ThreatFox/MalwareBazaar, urlscan (deep only). Per-mode time budget, disk cache `threat_intel_cache.json`, `score_reports()` → risk findings (cap +60). No uploads; hashes only. NOT yet called from the scan engine
- NEW `VBA\aes_time_checks.py` — Received ordering (older hop stamped later: +5, >1h +15), final hop in the future, hop UTC offset vs the stamping server's country (+10 decoded host / 2h+ gap, +3 GeoIP-only 1h), Date header after first hop (+10) or >72h before (+5), Date offset vs origin country (+10); cap +25; UTC and Google Pacific stamps exempt. Wired into `_prepare_display_data` as "Timestamps" risk category; flagged hops turn red with ⚠ notes in the Timestamp cell
- NEW `VBA\aes_addr_decode.py` wired into `_extract_hop_details`: bare IP literals (Gmail `by 2002:a05:…`) and Exchange `(2603:…)` parenthesised IPs now captured; 6to4/Teredo/NAT64/ULA/link-local/EUI-64/provider ranges decoded under the IP cell; 6to4-wrapped public IPv4 used for geo; hostname-derived location (M365 region-aware DC codes, AWS SES regions, Mimecast, IATA) fills Country/City and overrides provider-HQ registry geo (Redmond → Cardiff/London)
- `SecurityAssessor.apply_extra_factors()` — generic scored-findings hook
- FOUND: local DNS resolvers NXDOMAIN every blocklist query (even ZEN's 127.0.0.2 test entry), so the existing origin-IP DNSBL check has never listed anything. `_check_blocklists` now goes through `aes_threat_intel.dnsbl_lookup` (authoritative servers, canary-verified) and reports "Unavailable" instead of a false "Not Listed" when no path works (not yet run — see stall note above)
- Follow-up: none for VBA; Python applies on next scan

### 2026-09-23 — Risk Score Compilation: row colour by contribution

- `VBA\geolocate_headers.py` — each factor row is shaded by its points: 0 or negative = no background; linear fade from white to solid red (#d32f2f) at +25 and above; white text once the fill is dark. Colour is set per cell (`bgcolor` + CSS) because Outlook's Word renderer ignores `<tr>` backgrounds. Negative points now show as "−5" instead of "+-5"
- Why: make the biggest score drivers visible at a glance
- Follow-up: none (Python only); applies to new scans and re-scans

### 2026-09-22 — GURI Welcome stats / refresh look stuck

- `guri_gui.py` — Email Statistics now auto-updates from Outlook scrape cache (all AES / learning "my" addresses, not only Aliniant); Welcome rebuild stamps Last refresh; AES `--raise` / expand triggers UI refresh + scrape if stale (>2 min)
- Why: sidebar showed Last refresh 2026-08-25 while scrape cache was current (15:21); stats only ran on manual "Refresh Statistics" (10k DB rows)
- Follow-up: restart GURI (old process must quit) so the new code loads; AES GURI button will raise + refresh

### 2026-09-22 — GURI ribbon: bring existing window to front

- `AesRibbonHost\Connect.cs` — after launching/`--raise`, Outlook (click owner) finds the "GURI Database Viewer" HWND and `SetForegroundWindow` / restore; polls briefly on cold start
- `guri_gui.py` — RAISE IPC waits for payload; stronger restore + taskbar flash if focus steal is blocked
- Why: button logged successful `LaunchGuriGuiDirect` but GURI was already running; pythonw `--raise` exits after IPC and cannot steal focus from Outlook
- Follow-up: fully quit Outlook; re-run `AesRibbonHost\install.ps1`; restart. Optional: restart existing GURI so Python RAISE improvements load

### 2026-09-22 — Ribbon GURI without VBA toolbar button

- `AesRibbonHost\Connect.cs` — Home **GURI** no longer hard-fails when `AES_GURI` is missing on the CommandBar: try button → `Application.Run(ShowGuriGui)` → launch `guri_gui.py --raise` directly (same Python paths as VBA)
- Other ribbon actions also try `Application.Run` before showing the “button not found” dialog
- Why: Outlook still had an older AES bar (7 controls, no GURI) after ribbon GURI was added; click logged `no matching button for tag=AES_GURI`
- Follow-up: fully quit Outlook; `powershell -ExecutionPolicy Bypass -File C:\GeoFooter\AesRibbonHost\install.ps1`; restart. Optionally re-import `MSCANToolbar.bas` so Add-ins bar also shows GURI

### 2026-09-22 — Smooth threat score (less jumpy)

- `VBA\geolocate_headers.py` — three de-jitter changes:
  - Transient lookup failures no longer add risk: "security flag data unavailable" capped at +2 total (was +2 per flag, up to +8); WHOIS lookup errors now informational (was +5)
  - AbuseIPDB graded band replaces hard cliff (origin + route hops): +8 in threshold..threshold+14, +15 at threshold+15 or listed ASN (was 0→+15 at the threshold)
  - Per-sender score smoothing via `aes_sender_history.json` (`score_ema`): blends raw score with sender history (rise 0.6 / fall 0.4, ±3 deadband); raw ≥ 70 and forced-high signals (blocklist, domain <10 days) bypass and show immediately; adjustment appears in the score breakdown as "Score smoothing"
- Why: score bounced scan-to-scan on the same sender from API wobble and threshold cliffs, not real risk changes
- Follow-up: none for VBA; Python-only change, takes effect on next scan

### 2026-09-22 — Outlook freeze on new mail (latch + install)

- `VBA\MSCANModQueueManager.bas` — refuse early ItemLoad drain of queue tick (must wait `QUEUE_TICK_MIN_SEC`); delay 2.5s; max 1 in-flight; remove `DoEvents` from ProcessQueue; quieter VBS nudge (3x)
- `VBA\MSCANModule1.bas` — compact export headers-only (no HTMLBody/beacon/body sidecars); geo job nudges 12x/3s
- `AesRibbonHost\install.ps1` — no longer abort on Wow6432Node mirror; dual-register CLSID; always write Outlook Add-in key
- Why: logs showed ProcessQueue in the same second as ItemAdd (early latch drain); install died before Add-in key when mirror failed
- Follow-up: re-import `MSCANModQueueManager.bas` + `MSCANModule1.bas`; Compile; fully quit Outlook; re-run `AesRibbonHost\install.ps1` (already OK this session); reopen Outlook

### 2026-09-17 — AES large GURI icon → foreground GURI GUI

- `VBA\MSCANToolbar.bas` — large **GURI** button (`ShowGuriGui`) launches `guri_gui.py --raise`
- `guri_gui.py` — single-instance IPC: second launch / `--raise` brings existing window to foreground
- `make_aes_icons.py` + icons — `aes_guri.bmp` / mask / png in `icons\` and `VBA\icons\`
- `AesRibbonHost\Ribbon.xml` + `Connect.cs` — large Home ribbon **GURI** button
- Why: full-size AES control to surface GURI as the main analysis UI
- Follow-up: re-import `MSCANToolbar.bas`; quit Outlook fully; `powershell -ExecutionPolicy Bypass -File C:\GeoFooter\AesRibbonHost\install.ps1`; restart Outlook

### 2026-09-17 — Project agent docs + work log

- Added `AGENTS.md`, `SKILLS.md`, `.cursor/rules/agents-md.mdc`, `WORKLOG.md`
- Why: give Cursor persistent suite context, persona/skills, always-load rule, and a running change log
- Follow-up: none

### 2026-09-17 — Outlook freeze on new mail

- `VBA\MSCANModQueueManager.bas` — removed immediate `DeferredProcessQueue` on high-priority enqueue; shorter queue tick; no full-inbox Sort on Restrict failure
- `VBA\MSCANEmailWatcher.cls` — removed `DrainPostSendSubjects` from `ItemAdd`
- `VBA\MSCANModule1.bas` — compact export skips attachment SaveAsFile + beacon neutralize; body export capped; neutralize on footer apply
- `VBA\geolocate_headers.py` — compact lite (skip crt.sh/AV; light hop enrichment)
- Why: Outlook froze when new mail arrived because sync export ran on the UI event thread
- Follow-up: re-import `MSCANModQueueManager`, `MSCANEmailWatcher`, `MSCANModule1`, and `MSCANModSenderRules` (for `QuarantineAllAttachments`); Compile; restart Outlook

### 2026-09-07 — AES status banner + action buttons

- Banner PNG: border on image, clip-guard, extra top text padding; HTML avoid tall cream cells
- Action buttons: nested tables for Outlook; restored `border-radius: 3px`
- Why: banner height/alignment/clipping and jammed/sharp action buttons in Outlook
- Follow-up: Short Scan to refresh banner/footer
