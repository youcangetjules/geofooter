# GeoFooter / AES / GURI — Architecture decision record

Durable record of decisions that shape the suite: what was decided, why, and
what it cost. One entry per decision, newest at the top.

An ADR is written when a choice is **hard to reverse** or when future readers
would otherwise ask "why on earth is it done this way?". Day-to-day changes go
in `WORKLOG.md`; the resulting structure is described in `architecture.md`.

## How to use

1. Add an entry with the next free `ADR-NNNN` id.
2. Write it when the decision is made, not after it has been forgotten.
3. Never edit the reasoning of an accepted ADR. If the decision changes, add a
   new ADR and set the old one to `superseded by ADR-NNNN`.
4. Record the alternatives you actually considered and why they lost. That is
   the part which stops the same debate being reopened.

### Status

`proposed` · `accepted` · `superseded` · `deprecated`

### Entry template

```text
## ADR-NNNN — short decision title

- **Status:** accepted
- **Date:** YYYY-MM-DD

**Context.** The situation and constraints that forced a choice.

**Decision.** What was chosen, stated plainly.

**Alternatives.** What else was considered, and why it was rejected.

**Consequences.** What this buys, what it costs, and what it makes harder.
```

---

## ADR-0005 — Exactly one AES footer per message, enforced on every apply

- **Status:** accepted
- **Date:** 2026-09-30

**Context.** Replies and forwards carry the previous message's body, including
any footer AES added to it. Marker detection is unreliable in a different way
on every path: IMAP strips HTML comments, Outlook and Word rewrite anchor ids,
and a synthesised start marker once shipped without its end marker, so the
block could never be stripped. Footers accumulated down long threads.

**Decision.** Treat "exactly one footer" as an invariant checked on every
apply, not as a side effect of insertion. Count existing footers by taking the
maximum across three independent signals — HTML comment, anchor id, and the
rendered heading text — strip all of them, then insert one.

**Alternatives.** Trusting a single marker was what already existed and it
failed whenever that marker was rewritten. Only stripping on reply would miss
footers that arrive through other clients. A structural "remove enclosing
block" pass alone was too eager without an anchor to aim at.

**Consequences.** Detection survives marker degradation, because the visible
heading outlives every transformation tried against it. The cost is that the
strip path is now several fallbacks deep and needs its own tests. Counting
happens on text already in hand, so it adds no extra body reads.

## ADR-0004 — Health counters and a log analyzer instead of ad-hoc debugging

- **Status:** accepted
- **Date:** 2026-09-29

**Context.** A reading-pane flicker was reported. The VBA log had grown to
59 MB of undifferentiated lines, and the failure was intermittent, so there was
no way to distinguish "this is happening constantly" from "this happened once".

**Decision.** Count the things that matter during a session in
`VBA\MSCANHealth.bas` — commit conflicts, duplicate and missing footers, mark
failures, job timeouts, queue depth, UI stalls, deferrals — emit them as
greppable `HEALTH` lines, and ship `scripts\aes_log_health.py` to turn a log
into a verdict. Cap the log size by default.

**Alternatives.** More `WriteLog` calls would have made the volume problem
worse. An external telemetry service is unacceptable for a tool that reads
someone's mail.

**Consequences.** Symptoms can be checked against numbers instead of argued
about, and a threshold breach announces itself rather than waiting to be
noticed. Counters must be maintained as code changes, or they quietly lie.
`performance.md` exists to capture symptoms that the counters do not yet cover.

## ADR-0003 — Automatic scans are compact; full and deep stay heavy

- **Status:** accepted
- **Date:** 2026-07-01

**Context.** Every arriving mail triggers a scan. Full-fidelity analysis means
attachment export, AV scanning, deep hop and route checks, and multiple network
lookups — far too slow to run on every message, and the cost lands while the
user is trying to work.

**Decision.** Three modes. Automatic new-mail scans run **compact**: lighter
hop analysis, no attachment export, no AV. **Full** and **deep**, invoked
deliberately from the ribbon, keep the heavy fidelity.

**Alternatives.** One mode for everything was either too slow on arrival or too
shallow on demand. Deciding adaptively per message was more moving parts than
an explicit user-visible choice.

**Consequences.** Arrival stays cheap and the user gets depth when they ask for
it. The cost is three paths to maintain, and a scanner whose behaviour depends
on mode — timeouts in particular must fit the mode's deadline, which has been
a source of bugs.

## ADR-0002 — Delayed work via generated VBS nudges

- **Status:** accepted
- **Date:** 2026-06-15

**Context.** Queued work needs to run shortly after a mail arrives, but on the
Outlook UI thread and only when it is safe. `Application.OnTime` is not
reliably available on this Outlook build, and `Application.Run` is not usable
either. VBA has no timer that survives the conditions the add-in runs under.

**Decision.** Write a small `.vbs` to disk and launch it with `wscript`. It
waits, then touches an inbox item, which fires `Application_ItemLoad`, which
calls back into `MSCANModule1.NudgeAsyncWork` on the UI thread at a moment
Outlook chose.

**Alternatives.** A `DoEvents` wait loop re-enters the message pump and steals
keystrokes — this was tried and caused BUG-006. A Windows scheduled task is
heavier, needs separate install-time setup, and still has to get into Outlook's
process. A COM add-in timer would mean shipping a compiled component for what
VBA otherwise handles.

**Consequences.** It works, and the callback lands on the UI thread safely. In
return the design spawns short-lived `wscript` processes, leaves script files
behind that must be purged (3,290 orphans accumulated before this was fixed),
and can double-launch a heartbeat if relaunch is not guarded by elapsed time.

## ADR-0001 — Scanning runs out of process in Python

- **Status:** accepted
- **Date:** 2026-06-01

**Context.** Header geolocation, DNS, WHOIS, threat-intel lookups, link and
attachment analysis are slow, network-bound, and need libraries that do not
exist for VBA. Outlook gives an add-in one UI thread, and blocking it freezes
the application.

**Decision.** Keep only thin glue in VBA — events, queue, export, footer
injection. Do the analysis in Python (`aes\geolocate_headers.py`) in a separate
process, communicating through exported files and a single stdout line giving
the footer path.

**Alternatives.** Implementing the analysis in VBA was not realistic given the
library requirements. A long-running local service would add install and
lifecycle complexity for work that is naturally per-message and short-lived.

**Consequences.** Outlook stays responsive, and the scanners are testable and
debuggable on their own, in a language with the right ecosystem. The costs are
a process launch per scan, a Python runtime dependency, and a fragile contract:
the scanner must print **nothing** to stdout except the footer path, or VBA
reads the wrong value.
