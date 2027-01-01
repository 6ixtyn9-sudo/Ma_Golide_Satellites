# LANE TICKET TIMING — RED-TEAM AUDIT (all 29 registry lanes + magolide control)

Audit window: **2026-11-30 .. 2027-01-01** (every dated artefact in `localdata/`), November
archives where they exist. All ROI figures are flat 1-unit stakes on **deduplicated frozen
`ELIGIBLE_CLEAN` full-game legs** — one row per (league, date, game, market, selection, line,
model, book, price), so genuinely distinct book/model quotes on the same pick stay distinct
rows exactly as the candidate funnel sees them, while archive/state copies collapse; graded
through `card_grades()` (`scripts/clv_gate_report.py`), pushes excluded from stake. 95% CIs
are normal approximations on per-leg profit; legs sharing a game are correlated, so game
counts are stated beside n for the decisive cells (a game-clustered SE would be wider).
Read-only on `localdata/`; all analysis scripts ran from `/tmp`, none were added to the repo.

---

## 0. TL;DR — traffic light

**The claimed bug class does not generalise.** The NCAA_M "noon decision locks a no-bet before
lines exist" story is **falsified by the system's own frozen decision records on 28 of 30
December dates**: the noon scan held **6–129 priced candidate picks** (100% with point-in-time
prices). The no-bets on NCAA_M, NBA, NCAA_W and EuroLeague are the **second-layer gates doing
exactly what their evidence demands**: every one of those lanes' frozen eligible pools realised
**negative ROI** in December (NCAA_M −4.8%, CI −7.8..−1.8; NBA −6.3%; EuroLeague −9.2%).
"Fixing" their timing would admit the same losing pools at fresher prices.

The one real defect found — and the only thing patched — is a **reporting bug that manufactured
the timing-bug story**: no-bet cards are re-rendered on later runs with an *empty* current
funnel, so **all 285 no-bet cards across 17 lanes printed "no current forecasts were
generated"**, including 169 cards whose own frozen decision had recorded a non-empty candidate
pool. The tasking prompt itself was a casualty of this text.

| # | Lane | Pub policy (SAST) | Status | Verdict | Headline number |
|---|------|-------------------|--------|---------|-----------------|
| 1 | NBA | 12:00 | active | 🟡 TIMING-OK-BUT-GATE-BLOCKED | 30/31 decisions saw priced candidates; pool −6.3% (712 legs, CI −13.0..+0.3); 0 tickets — gates correct |
| 2 | WNBA | 12:00 | off-season | ⚪ OFF-SEASON | no data in window |
| 3 | EuroLeague | 12:00 | active | 🟡 TIMING-OK-BUT-GATE-BLOCKED | 12/12 decisions saw priced candidates; blocker = positive-EV (9/12); pool −9.2% (n=54) |
| 4 | EuroLeague_W | 12:00 | active | 🟢 low-volume, mechanism fires | 2 dates, 1 ticket (lost); pool +0.7% (n=6) |
| 5 | CBA | 12:00 | active | 🟢 WORKING (self-terminated) | 13 tickets 11-30..12-21, then its own ROI bands turned negative and closed it; tickets −19.2% P&L |
| 6 | NCAA_M | 12:00 | active | 🟡 TIMING-OK-BUT-GATE-BLOCKED | 28/30 noon decisions held 6–129 priced candidates; blocker = book-beating Brier (19/30) + ROI band (5/30); pool −4.8% (n=3158, CI −7.8..−1.8) |
| 7 | NCAA_W | 21:00 | active | 🟡 GATE-BLOCKED (+dead override, F2) | 21:00 hour fired on 1/29 dates only (matinees bind safety cutoff); pool −0.8% (n=557) |
| 8 | EuroCup | 12:00 | active | ⚪ DORMANT | 0 frozen rows in Dec (empty/failed slates); no decision locks |
| 9 | NBA G League | None (tip−120) | active | 🟢 WORKING | None policy live since 12-06; 7 tickets (+64.5% P&L, one acca); pool −6.1% (n=63) |
| 10 | BAL | 12:00 | retired 11-24 | ⚫ RETIRED | 0 games ever acquired |
| 11 | Australia NBL | 12:00 | active | 🟠 PARTIAL-EMPTY-AT-CUTOFF | 14/26 decisions saw **no** priced candidates (prices post late, provider-side); pool −14.9% (n=14) |
| 12 | Spain ACB | 12:00 | retired 11-24 | ⚫ RETIRED | 756 runs, 0 games |
| 13 | France LNB Pro A | 12:00 | retired 11-24 | ⚫ RETIRED | no compliant route |
| 14 | Germany BBL | 12:00 | retired 11-24 | ⚫ RETIRED | no compliant route |
| 15 | Italy LBA | 12:00 | retired 11-24 | ⚫ RETIRED | focus-day calendar only |
| 16 | Turkey BSL | 12:00 | retired 11-24 | ⚫ RETIRED | route points at wrong endpoint |
| 17 | Greece Basket League | 12:00 | active | 🟠 MIXED | 3/7 dates empty at cutoff; 1 ticket (+72%); pool +17.3% (n=16 — tiny, NS) |
| 18 | ABA League | 12:00 | active | 🟠 MIXED | 5/15 dates empty at cutoff; 2 tickets; pool −10.2% (n=31) |
| 19 | Israel Premier | 12:00 | active | 🟠 MIXED | 5/15 empty at cutoff; ROI-band blocked 10/15; pool +14.5% (n=21, CI −20.7..+49.8 — NS) |
| 20 | Japan B.League | 12:00 | active | ⚪ DORMANT | 0 forecasts ever (16 predictions / 871 runs); pool=0 on 16/16 dates |
| 21 | Japan B.One | 12:00 | active | ⚪ DORMANT | 0 predictions / 680 runs; pool=0 on 15/16 dates |
| 22 | South Korea KBL | 12:00 | retired 12-06 | ⚫ RETIRED | 738 runs, 0 games |
| 23 | Brazil NBB | 12:00 | retired 11-24 | ⚫ RETIRED | no compliant route |
| 24 | Argentina Liga Nacional | 12:00 | retired 11-24 | ⚫ RETIRED | no compliant route |
| 25 | China WCBA W | 12:00 | active | 🟠 PARTIAL-EMPTY-AT-CUTOFF | 15/30 dates empty at cutoff; pool −18.1% (n=35) |
| 26 | Lithuania NKL | 12:00 | active | ⚪ DORMANT | 1 frozen leg in window; pool=0 on 11/12 dates |
| 27 | Australia WNBL W | 12:00 | active | 🟠 PARTIAL-EMPTY-AT-CUTOFF | 9/21 dates empty at cutoff; pool −20.3% (n=18) |
| 28 | Israel Liga Leumit | 12:00 | retired 11-24 | ⚫ RETIRED | no results route can ever settle |
| 29 | (control) magolide cross-league | freeze grid 10/15/18/22/23/24/26h UTC | active | ✅ NO lock-in bug; coverage ceiling only | dense grid seats 59% of 4,772 priced eligible legs (41% orphaned); MODEL strategy −12.3% on 105 tickets |

**Patch summary:** 3 files, +231 lines — a reporting fix (F1), a measured config comment (F2),
and 4 new tests. **No timing, gate or publication change is justified by the realised record
anywhere in the tree.** Every proposed change that would raise ticket volume was evaluated and
rejected with numbers (§6).

---

## 1. The mechanism (verified against code)

- `ingestion/league_registry.py:143` — `ticket_publication_local_time: Optional[time] =
  time(hour=12)` (12:00 SAST default); `:146` `ticket_decision_policy`.
- `ingestion/adaptive_gate.py:59` `DECISION_LEAD_MINUTES = 120`; `:72`
  `TICKET_PUBLICATION_TIMEZONE = "Africa/Johannesburg"`; `:281–311` `_ticket_decision_cutoff` →
  `min(publication, first tip − 120m)`; `None` ⇒ safety cutoff only; `:882–889` the gate wakes
  the lane at/after the cutoff until an immutable decision exists.
- `forecasting/operator.py:142` `TICKET_DECISION_LEAD_TIME = 120 min`; `:323–420`
  `_ticket_decision_window` (slate tips in the lane timezone; `missed_pre_tip_window` only when
  *every* slate game has tipped); `:3386` `_freeze_no_bet_decision` (immutable
  `frozen_no_bet`, reason `no_qualifying_pre_tip_ticket_at_decision_cutoff`); `:3434`
  `_ticket_receipt` ("Neither decision can later be upgraded by a newly arriving bookmaker
  price").
- Second-layer gates: `forecasting/service.py:87` `CALIBRATED_VALUE_PAPER_LEAGUES = {NBA, WNBA,
  NCAA_M, NCAA_W}`, `:93` `STRICT_VALUE_TICKET_LEAGUES` (+EuroLeague), `:1590–1610` gate
  catalogue; `forecasting/accas.py:68` `PAPER_MIN_LEG_PROBABILITY = 0.60`, `:600–700` band
  docstring, `:1139–1159` cold-start + `roi_band_*` block reasons. NCAA_M uses
  `roi_band_granularity="market_period"` and `roi_history_eligible_only=True`
  (`service.py:1250–1256`): the band is (league, market, period) over prior settled **eligible**
  picks.

The mechanism is exactly as described in the tasking. What the mechanism *does not* say, and
what the data adds, is below.

## 2. Ground truth, NCAA_M — verified, then overturned

Verified facts (all 30 dated locks in `localdata/ncaa_m/auto_tickets_state.json`):

- cutoff = `10:00Z` (12:00 SAST) on **30/30** dates; publication bound every time (first tips
  17:00–19:00Z, safety cutoff later).
- no-bet frozen 10:51–11:03Z (12:51–13:03 SAST); reason
  `no_qualifying_pre_tip_ticket_at_decision_cutoff` on 30/30.
- `auto_tickets_performance.txt`: zero settled lane tickets ever. ✓
- All 30 rendered cards read `NO PAPER BET — no current forecasts were generated.` ✓
- 3,158 frozen `ELIGIBLE_CLEAN` priced full-game legs, **100% frozen after the lane cutoff**
  (median cutoff→first-freeze +6.0 h, cutoff→first-tip +7.0 h). ✓ — the "waste metric" is
  structurally 100% for publication-bound US lanes, because rows only freeze inside their own
  tip−120-minute windows.

**Overturned:** the rendered reason text is a **re-render artefact**. Every no-bet card is
rebuilt on each later run via `_render_empty_ticket_scan(candidate_funnel={}, …)`
(`operator.py`, no-bet refresh loop), and with an empty funnel the renderer's `scan_rows == 0`
branch always prints "no current forecasts were generated" — regardless of what the decision
actually saw. The frozen `no_bet_decision.paper_pick_filter` holds the truth:

| NCAA_M date | pool | priced | hard-gate survivors | qualified | filter status |
|---|---|---|---|---|---|
| 2026-12-05 | 125 | 125 | 16 | 0 | `no_positive_historical_roi_band` |
| 2026-12-12 | 69 | 69 | 0 | 0 | `no_book_beating_segment_candidates` |
| 2026-12-19 | 129 | 129 | 0 | 0 | `no_book_beating_segment_candidates` |
| 2026-12-27 | 0 | 0 | 0 | 0 | `no_eligible_candidate_picks` (post-Christmas; US books posted no overnight lines at 06:00 ET) |
| 2026-12-31 | 66 | 66 | 1 | 0 | `no_positive_historical_roi_band` |

Per-date census: **28/30 dates had a non-empty pool** (6–129 candidates, all carrying
point-in-time prices — ESPN-relayed DraftKings/BetMGM etc. exist at noon SAST for the evening
slate); 19/30 were blocked by the walk-forward book-beating Brier gate, 5/30 by the ROI-band
gate, 2/30 by the p/edge floors, 1/30 genuinely empty, 1/30 legacy (pre-compact-filter). The
claim "named-book lines don't exist at noon SAST" is true on **one** date (12-27), not
structurally.

**And the gates are vindicated by outcomes:** the NCAA_M frozen eligible pool realised
**−4.8% (n=3158, CI −7.8..−1.8)** at freeze prices — moneyline −2.6% (n=932), spread −11.2%
(n=836, CI −17.6..−4.7), total −2.4% (n=1390). A lane that ticketed this pool would have lost
paper money. Zero tickets is the correct output.

## 3. Per-lane census (active lanes; full numbers)

Method: merged `picks_lifecycle_archive_*.json` + `pick_lifecycle_state.json`, deduped by pick
identity; lane cutoffs from each lane's `auto_tickets_state.json` locks; decision-time pools
from frozen `paper_pick_filter` counters; grades via `card_grades()`; ticket P&L from
`auto_tickets_performance.json` histories. "pub/saf" = which bound `min()` chose; for the
G League's `None` policy "saf" is the policy itself.

| lane | dates | pub | saf | pool=0 | pool>0 | tickets | ticket P&L | eligible legs | leg ROI% (95% CI) | legs after cutoff | median cut→freeze |
|---|---|---|---|---|---|---|---|---|---|---|---|
| nba | 31 | 31 | 0 | 0 | 30 | 0 | — | 712 | −6.3 (−13.0..+0.3) | 712 | +12.8 h |
| ncaa_m | 30 | 30 | 0 | 1 | 28 | 0 | — | 3158 | −4.8 (−7.8..−1.8) | 3158 | +6.0 h |
| ncaa_w | 29 | 1 | 28 | 3 | 25 | 0 | — | 557 | −0.8 (−7.8..+6.2) | 557 | +1.0 h |
| euroleague | 12 | 12 | 0 | 0 | 12 | 0 | — | 54 | −9.2 (−29.1..+10.7) | 54 | +5.8 h |
| euroleague_w | 2 | 2 | 0 | 1 | 0 | 1 | −100% | 6 | +0.7 (−84.2..+85.5) | 6 | +5.3 h |
| nba_g_league | 26 | 6† | 20 | 10 | 8 | 7 | +64.5% | 63 | −6.1 (−28.9..+16.8) | 63 | +0.8 h |
| cba | 29 | 0 | 29 | 2 | 14 | 13 | −19.2% | 85 | +0.8 (−17.3..+18.9) | 85 | +0.2 h |
| australia_nbl | 26 | 0 | 26 | 14 | 7 | 5 | −36.6% | 14 | −14.9 (−62.6..+32.8) | 14 | +0.3 h |
| australia_wnbl_w | 21 | 0 | 21 | 9 | 10 | 1 | −100% | 18 | −20.3 (−57.8..+17.1) | 18 | +0.8 h |
| china_wcba_w | 30 | 0 | 30 | 15 | 14 | 1 | +110% | 35 | −18.1 (−43.9..+7.7) | 35 | +0.3 h |
| israel_premier | 15 | 12 | 3 | 5 | 10 | 0 | — | 21 | +14.5 (−20.7..+49.8) | 21 | +4.8 h |
| aba_league | 15 | 14 | 4 | 5 | 8 | 2 | +86% | 32 | −10.2 (−37.9..+17.6) | 31 | +4.8 h |
| greece | 7 | 4 | 4 | 3 | 3 | 1 | +72% | 16 | +17.3 (−42.0..+76.7) | 16 | +0.8 h |
| japan_b_league | 16 | 0 | 16 | 16 | 0 | 0 | — | 0 | — | 0 | — |
| japan_b_one | 16 | 0 | 16 | 15 | 0 | 0 | — | 0 | — | 0 | — |
| lithuania_nkl | 12 | 12 | 2 | 11 | 0 | 1 (pending) | 0.0% | 1 | — | 1 | +4.8 h |
| eurocup | 0 locks | — | — | — | — | 0 | — | 0 | — | 0 | — |

† G League's six 12:00-bound dates (11-30..12-05) predate the `None` policy going live on
12-06 — a historical artefact, not a regression.

Blocking-gate status census (frozen `paper_pick_filter.status`, no-bet dates only):

| lane | top blockers (dates) |
|---|---|
| nba | min-probability 17, plausible-edge 5, book-beating 3, ROI band 3, odds 1, rest-B2B 1 |
| ncaa_m | book-beating Brier 19, ROI band 5, plausible-edge 2, min-probability 2, empty pool 1 |
| ncaa_w | min-probability 13, plausible-edge 6, ROI band 4, empty pool 3, book-beating 1, EV 1 |
| euroleague | positive-EV 9, ROI band 2, no point-in-time price 1 |
| cba | ROI band 14 (after cold start ended), empty pool 2 |
| nba_g_league | empty pool 10, ROI band 8 |
| china_wcba_w | empty pool 15, ROI band 14 |
| australia_nbl | empty pool 14, ROI band 7 |
| australia_wnbl_w | ROI band 10, empty pool 9 |
| israel_premier | ROI band 10, empty pool 5 |
| aba_league | ROI band 8, empty pool 5 |
| greece | ROI band 3, empty pool 3 |
| japan x2, nkl | empty pool (no forecast lifecycle at all) |

No-bet reason census across all lanes: **284 `no_qualifying_pre_tip_ticket_at_decision_cutoff`
vs 1 `decision_window_missed_before_publication`** (japan_b_one, one date) — the gate/scheduler
reaches the cutoff window reliably; missed windows are not a systematic failure mode.

## 4. Red-team of the BROKEN-TIMING hypothesis — falsification attempts

Every check below was run against the data before any classification was accepted:

1. **"The slate was empty that day."** EuroCup: true zero-fixture/scan-failure slates in Dec
   (coverage-gap markers `scan_failed`, transport errors; 0 frozen rows). Japan x2 / NKL: no
   forecast lifecycle at all (0–16 provider predictions over 680–871 runs). These lanes are
   **DORMANT**, not mistimed — classified accordingly, no timing fix invented.
2. **"Provider outage vs structural."** NCAA_M 12-27 (pool=0) is the only empty-pool date for
   the lane: a one-off post-Christmas odds-posting gap. 28/30 dates had candidates ⇒ the
   pattern does not survive as structural for NCAA_M. For the 🟠 lanes (NBL 14/26, WCBA 15/30,
   WNBL 9/21, ABA 5/15, Israel 5/15), empty-at-cutoff repeats across many dates — but the
   binding constraint is **price posting time (provider-side)**, not the decision hour: these
   lanes are already safety-cutoff-bound (their first tip is 08:00–13:00 SAST), so the G-League
   `None` remedy changes nothing — `min(12:00, tip−120)` already equals `tip−120`. No
   publication-hour configuration can conjure prices that do not exist at tip−120.
3. **The inverse bug (matinee drags the cutoff before the evening slate).** Real and measured —
   but on NCAA_W, not NCAA_M: NCAA_W first tips are 09:00–12:15 ET matinees, so the safety
   cutoff bound **28/29** dates and the 21:00 override fired once (11-30). NCAA_M/NBA first
   tips (12:00–14:00 ET / late evening ET) never bind before 12:00 SAST (0/30, 0/31). The
   evening-slate legs the matinee date "loses" are, however, not a proven-profit pool
   (NCAA_W evening-eligible pool is inside the lane's −0.8% overall; see R2).
4. **SAST-vs-local date-boundary mixups.** None: `target_date` is the acquisition-timezone
   date; the 12:00 SAST publication is stamped on that date; slate membership filters by the
   lane timezone (`operator.py:375–380`). US night games correctly belong to the US date even
   though they tip the *following* SAST morning; all cutoffs and freezes are UTC internally.
5. **DST weeks.** None in window: US DST ended 2026-11-01, SAST has no DST, the ET↔SAST offset
   is constant (+7 h) across the whole audit window.
6. **Weekend afternoon slates.** Covered by (3): Saturday NCAA_M early games (12:00 ET) still
   leave the safety cutoff after 12:00 SAST — publication bound 30/30 including weekends.
7. **"Decisions stamped ~13:00 SAST are the run time, not the cutoff."** Correct: the locks
   record both (`decision_cutoff_utc` 10:00Z, `frozen_at` 10:51–11:03Z). The 12:55–13:01 SAST
   stamps in the prompt are `frozen_at`, i.e. the first gate-dispatched scan after the cutoff,
   not a second decision hour.
8. **"Frozen-after-cutoff legs are waste."** Reframed: for publication-bound lanes the metric
   is structurally 100% (rows only freeze inside tip−120 windows). It measures the freeze
   lifecycle, not lost bet value — the decision had its own same-day price evidence for the
   same games (the candidate pool). The only genuine "waste" question is whether noon prices
   differ from freeze prices in the lane's favour; the frozen rows carry no preserved noon
   quotes, and no lane shows freeze-price CLV evidence strong enough to claim a timing edge
   (§5).
9. **Survived:** the 🟠 partial-empty-at-cutoff pattern (repeat provider price-posting gaps on
   five aggregate-price lanes) and the F1 reporting defect. Everything else in the original
   hypothesis was falsified or re-attributed to the gate layer.
10. **Self-red-team of this audit's own first pass.** The initial per-leg table deduplicated
   one step too coarsely (one row per model per pick), which undercounted multi-book lanes
   (CBA showed 9 eligible legs instead of 85) and could let an earlier unpriced capture shadow
   the priced row of the same pick. It was caught by cross-checking per-lane counts against the
   independent census, and the table was rebuilt with the full (model, book, price) identity —
   the corrected universe is 4,772 legs. **The decisive cells were unaffected** (NCAA_M/NCAA_W
   totals legs are single-book ESPN-relay rows): NCAA_W totals +24.9% (n=113), NCAA_M totals
   −5.6% (n=272), NBA totals −19.1% (n=66) are identical on both universes.

## 5. Gate-by-gate block analysis (Task 4)

Universe: **4,772** deduped frozen `ELIGIBLE_CLEAN` priced full-game legs (dedup collapses only
true archive/state duplicates; distinct books, prices and models stay distinct rows, exactly as
the candidate funnel sees them). The successive-gate table below is the **CALIBRATED_VALUE
chain** (NBA/WNBA/NCAA_M/NCAA_W); the aggregate-price lanes (CBA, NBL, WCBA, …) run a laxer
funnel — no p ≥ 0.60 floor (CBA ticketed a 56.7% moneyline leg on 12-04) and no unconditional
Brier gate — where the binding gates are price availability and the ROI band. Strict-order
removals on the whole universe: calibrated −131, walk-forward Brier < 0.25 −1042,
**p ≥ 0.60 −2361**, odds ≥ 1.30 −719, EV > 0 −206, EV ≤ 15% cap −165 → **148 strict-final
legs**.

Marginal ROI of the surviving pool (decided legs), key cells:

| cell | all | after Brier | after p≥0.60 | after odds≥1.30 | after EV>0 | after EV≤15% cap |
|---|---|---|---|---|---|---|
| ncaa_m moneyline | −2.6% (932) | −2.6% (932) | −0.3% (745) | −3.0% (252) | −7.6% (135) | −8.6% (99) |
| ncaa_m spread | −11.2% (836) | −9.1% (687) | −8.0% (72) | −8.0% (72) | −8.0% (72) | −0.5% (15) |
| ncaa_m total | −2.4% (1390) | **+1.1% (703)** | **EMPTY** | — | — | — |
| ncaa_w total | +6.8% (182) | +7.3% (174) | +3.1% (13) | +3.1% (13) | +3.1% (13) | −4.5% (2) |
| nba moneyline | −3.2% (189) | −3.2% (187) | −8.0% (108) | −13.2% (51) | −12.4% (12) | +16.8% (9) |
| nba spread | −3.9% (311) | −2.3% (267) | −37.4% (6) | −37.4% (6) | −37.4% (6) | −6.1% (4) |
| nba_g_league moneyline | −6.1% (63) | −6.1% (63) | −10.0% (23) | −1.0% (16) | −2.7% (9) | +14.8% (4) |
| cba moneyline (strict chain, illustrative) | +0.8% (85) | −12.8% (64) | −7.6% (43) | −9.3% (17) | −19.1% (7) | −44.3% (3) |

Structural findings:

- **The p ≥ 0.60 floor excludes the totals market entirely** (totals calibrated probabilities
  live at 0.50–0.57): NCAA_M loses a 703-leg post-Brier pool (+1.1%) and NCAA_W a 174-leg pool
  (+7.3%) at this gate, every day. This is the single largest structural exclusion in the
  funnel (2,361 of 4,772 legs removed at that gate in strict order).
- **The market-level ROI-band gate (market_period granularity, eligible-only history) blocks
  whatever the p-floor would admit**: NCAA_M's (NCAA_M, total, full_game) band inherits the
  *all-totals* pool (−2.4% recency-weighted), so a totals p-floor change alone still yields
  zero tickets (`roi_band_negative_weighted_roi`). Two compounding changes would be needed —
  and the pool still is not profitable (below).
- **CLV ≠ ROI.** The project's own pre-registered CLV gate
  (`scripts/clv_gate_report.py`, min-n 100, LB ≥ +1.0pp, realized ≥ 0) passes exactly **one**
  cell in the tree: `ncaa_m / total / team_history_empirical` (n=234, 113 games, CLV +2.65pp,
  LB +2.31pp, realized +4.64pp). But the pool a totals-p-floor relaxation would actually admit
  — same cell, all other gates kept — realises **−5.6% (n=272 legs / 162 games, CI −17.0..+5.8;
  first half −16.2%, second half +0.7%)**. Beating the devigged market probability at freeze does not
  survive translation to profit at the taken odds. This is the decisive negative result for
  any NCAA_M totals change.
- **NCAA_W totals is the only nominally significant positive cell in the tree**: p≥0.50 +
  all other strict gates ⇒ **+24.9% (n=113 legs / 98 games, CI +8.1..+41.7)**, split-half
  +17.3%/+29.8%,
  positive on both OVER (+29.6%) and UNDER (+15.5%), one odds band (1.50–2.00), positive on 16
  of 24 dates. It is *not* recommended (R4): n=113 is one lane×market cell in one month among
  ~100 examined cells; the project's own conclusive bar
  (`docs/PERFORMANCE-2026-11-23.md`: ≥200 settled positions across ≥3 leagues, positive CLV,
  CI excluding zero *at that n*, Brier < 0.25 sustained) is not met, and the multiplicity
  correction alone erodes the nominal significance.
- **Every gate's marginal removal is ROI-improving or neutral except the odds floor on NCAA_M
  moneyline**: the excluded sub-1.30 favourites (p ≥ 0.60) sit at +1.05% (n=493, CI
  −1.7..+3.8) versus −3.0% for the survivors. That sub-pool is a post-hoc slice among ~100
  examined cells with a CI spanning zero, and minimum-odds floors exist for practical reasons
  (ticket ceiling arithmetic, vig drag on short prices) — it is noted, not acted on. The floor
  stays; strict lanes stay strict by default.
- Ticket-level reality check: the lanes that *did* ticket are net **+0.74u on 32 tickets**
  across the whole window — noise. CBA's cold-start window (13 tickets, −19.2% P&L) was closed
  by its own turning-negative ROI bands: the adaptive machinery self-terminated a losing lane
  exactly as designed.

## 6. Paper-money proof per proposed change (Task 5) and the rejected list

### Change shipped — F1: honest no-bet cards (reporting only, ROI-neutral)

Before/after on the **identical frozen decision set** (285 no-bet decisions across 17 lanes,
invoking the new `_no_bet_decision_filter_line` on each real `localdata` decision):

| | before | after |
|---|---|---|
| cards printing "no current forecasts were generated" | **285 / 285** (regrade artefact) | 6 (legacy decisions without compact-filter counters) |
| cards stating the decision-time pool/gate evidence | 0 | **279** |
| …of which had a non-empty candidate pool at the cutoff (previously self-contradicting) | — | **169** (ncaa_m 28, nba 30, ncaa_w 25, euroleague 12, cba 14, …) |
| cards accurately reporting "pool 0" with filter status | — | 110 |

No decision, receipt, bank, grade or scheduling path is touched: the change is confined to the
`scan_status` text branch of `_render_empty_ticket_scan` and only fires when the current funnel
carries no counts (the regrade path). Already-placed tickets and past no-bet locks are
unaffected (cards are a mutable audit view by design). Patch hunks: `forecasting/operator.py`
(helper + branch), `tests/test_operator.py` (4 tests).

### Rejected suggestions (each with its evidence)

- **R1 — Move NCAA_M/NBA publication later (or to `None`).** Rejected: the noon decision saw
  priced candidates on 28/30 (NCAA_M) and 30/31 (NBA) dates, so a later cutoff admits the same
  pools, whose realised ROI is −4.8% / −6.3%; no CLV evidence says later prices are better for
  the model (NCAA_M totals aside, every post-Brier cell is negative); and `None` is a no-op for
  lanes already publication-bound. A fix that produces more tickets on negative-ROI legs is a
  failure, not a fix.
- **R2 — Make NCAA_W's 21:00 override actually bind (e.g. decide at the later of publication
  and safety cutoff).** Rejected: measured matinee binding 28/29 dates; the evening-slate legs
  it would additionally admit sit inside a lane pool of −0.8% (n=557, CI −7.8..+6.2) with no
  significant positive sub-pool that is not already totals (see R4); and changing the min()
  semantics alters a documented safety invariant for zero provable profit. Documented in the
  registry comment instead (F2).
- **R3 — Totals-specific p-floor for NCAA_M.** Rejected on direct evidence: the admitted pool
  realises −5.6% (n=272, CI −17.0..+5.8) despite the one CLV-gate PASS cell; and the
  market_period ROI band would block it anyway (all-totals band −2.4%). No patch.
- **R4 — Totals-specific p-floor for NCAA_W.** The only nominally significant positive cell
  (+24.9%, n=113, CI +8.1..+41.7; split-half and selection-symmetric). Rejected *at this
  evidence level* per the project's own pre-registered conclusive bar (n < 200; one
  lane×market; one month; ~100 cells examined ⇒ expected false positives; also requires a
  second compounding change — band granularity or band history — before a single ticket could
  ever fire). Recommendation: keep accumulating; re-evaluate if the cell survives a second
  month and a multiplicity-corrected threshold. This is a policy decision for the operator
  (OQ2), not a silent gate change.
- **R5 — Add freeze-grid slots to the magolide card** (41% of priced eligible legs remain
  unseated under the dense grid). Rejected: the grid has no lock-in bug (slots fire *after*
  freezes; unseated legs yield "no bet", never a wrong immutable decision), and more seats
  means more tickets into strategies currently losing (MODEL −12.3% on 105 tickets, BANKER
  −11.8% on 48). Raising ticket count on a negative strategy is the failure mode the mission
  defines.
- **R6 — Loosen CALIBRATED_VALUE gates (Brier 0.25, ≥10-band, +2% adjusted ROI, p-floor).**
  Rejected: no candidate pool admitted by any relaxation is positive with a CI excluding zero
  — the NCAA_M moneyline base pool is −2.6%, its p≥0.60 slice −0.3% (CI spans zero), its
  sub-1.30-favourite slice +1.05% (CI −1.7..+3.8, a post-hoc cell), and its claimed-EV>0 slice
  −7.6%. One measured regularity points the *opposite* way from loosening: in NCAA_M moneyline
  the **claimed-EV filter is anti-predictive** — rows with positive calibrated EV realised
  −7.6% (n=135) while the EV≤0 rows realised +4.3% (n=117), consistent with the book-beating
  Brier gate excluding most NCAA_M segments. The gate layer that trusts claimed edge *least*
  (Brier, ROI band) is the protective one; strict lanes stay strict by default.

## 7. Cross-league (magolide) check (Task 6)

`scripts/magolide_ticket.py` composes EDGE/MODEL/BANKER/INVERTED cards from a freeze grid
(hours after 00:00 UTC of the slate date): four slots 10/15/23/24 through 12-20, dense grid
10/15/18/22/23/24/26 from 12-21 (`FREEZE_GRID_START`), one ticket per slot from "legs frozen by
then and still to tip".

- **No lock-in bug.** Slots fire strictly after the freezes they consume; a slot with no
  seatable leg renders "no bet — nothing frozen by HH:00 UTC was still to tip", which is a
  no-op, not an immutable wrong decision. There is no equivalent of the noon lock anywhere in
  the grid; the overnight slot (26) does not decide before evidence exists.
- **Coverage ceiling, quantified** on the same 4,772-leg universe: four-slot grid seats 1,862
  legs (39%, 61% orphaned), dense grid 2,826 (59%, 41% orphaned) — consistent with the script's
  own 40%→60% measurement on its 12-06..12-20 window. Remaining orphans are mostly NCAA_M legs
  freezing between slots (e.g. frozen 00:00→tip 02:00 UTC ×262; frozen 23:00→tip 00:00 ×235) —
  inherent to a 2-hour-slot grid against 2-hour freeze windows, not a defect. Adding slots is
  rejected (R5).
- **Performance read-back** (`localdata/magolide/auto_ticket_performance.txt`, 33 cards):
  EDGE 0 tickets (no cell has proven an edge at z ≥ 3 — consistent with §5), MODEL 105
  tickets −12.888u (−12.3%), BANKER 48 tickets −5.681u (−11.8%), INVERTED 46 tickets +12.385u
  (+26.9%). The cross-league system's own results independently corroborate the per-leg
  finding: the model's confident picks have no profitable edge in this window.

## 8. Numbered findings

- **F1 (HIGH — reporting integrity; PATCHED).** No-bet cards re-render with an empty funnel
  and print "no current forecasts were generated" regardless of decision-time evidence;
  169 of 285 cards contradicted their own frozen decision (before/after table in §6). This
  artefact is what the original bug report was written from. Patch: operator.py helper +
  render branch; 4 tests. No monetary paths touched.
- **F2 (MEDIUM — dead config, documented; PATCHED as comment).** NCAA_W's 21:00 SAST override
  fired on 1/29 December dates (matinee safety cutoff binds 28/29). The override is kept (it
  binds on matinee-free slates and the matinee-date no-bets are gate-blocked, not
  evidence-empty — 25/29 pools were priced), and the measured dead-letter fact plus the
  −0.8% lane ROI that forecloses a semantics change are now recorded on the spec
  (`ingestion/league_registry.py`, NCAA_W comment). No functional change: none is
  ROI-provable.
- **F3 (HIGH — the headline claim, falsified; no patch).** "NCAA_M/NBA decide at noon before
  lines exist" is false on 28/30 and 30/31 dates; the no-bets are gate verdicts on negative
  pools (NCAA_M −4.8% CI −7.8..−1.8; NBA −6.3%). Zero tickets on these lanes is the system
  working. No patch: insufficient evidence that any change helps.
- **F4 (MEDIUM — structural totals exclusion; no patch).** The p≥0.60 floor zeroes the totals
  market (2,361 of 4,772 legs removed at that gate in strict order). The only CLV-passing cell
  (NCAA_M totals) does not convert to ROI (−5.6%, n=272); NCAA_W totals (+24.9%, n=113) is
  below the project's conclusive bar. Rejected (R3/R4) with numbers; re-evaluation criteria
  stated (OQ2).
- **F5 (LOW — ticket P&L reality; no patch).** All settled lane tickets to date: +0.74u on 32
  tickets (noise). G-League's +64.5% is one acca. No lane has conclusive positive ticket ROI;
  nothing to amplify.
- **F6 (MEDIUM — magolide verified clean; no patch).** No lock-in bug in the freeze grid; 41%
  orphan ceiling quantified (dense grid, 4,772-leg universe); slot expansion rejected because
  MODEL/BANKER strategies are negative (R5).
- **F7 (LOW — historical artefact; no patch).** NBA_G_LEAGUE's six 12:00-bound locks
  (11-30..12-05) predate the `None` policy (live 12-06). Expected; nothing to fix.
- **F8 (LOW — dormant lanes; no patch).** Japan B.League/B.One, EuroCup, NKL produced no
  forecast lifecycle in the window (0–16 provider predictions over hundreds of runs; EuroCup
  slates empty/scan-failed). Their no-bet cards are empty-slate artefacts. Not timing bugs;
  reviving them is a source/provider project, not a config flip.
- **F9 (LOW — open question, flagged; no patch).** `theoddsapi` (validated named-book feed for
  NBA/WNBA/NCAA_M/NCAA_W) appears on **0 of 4,772** frozen eligible legs — every priced row
  carries `espn`-relay (4,383), `betexplorer_direct` (223) or `betexplorer` (166) — while the
  odds budget shows
  active permits issued as recently as 2027-01-01 (NBA + NCAA_M, h2h/totals/spreads). Either
  the feed is not returning joinable quotes or its quotes never win book selection. Needs a
  live smoke test with the API key; not decidable from `localdata`.

## 9. Test plan executed

Environment: Python 3.12 venv at `/tmp/venv` with `pytest`, `pyyaml`, `duckdb`, `requests`
(the repo is stdlib-first; `duckdb`/`requests` are required by existing tests/modules).
Working tree at `repo/` on `main` @ `3cdb322ce6`; `localdata/` untouched (read-only; any
pre-existing modified files were left alone; nothing committed or pushed).

```
# baseline (before patch), after installing duckdb/requests:
/tmp/venv/bin/python -m pytest tests/ -q \
  --ignore=tests/test_probe_cba_results.py --ignore=tests/test_recover_pick_ledgers.py
  -> 2003 passed, 4 deselected            (the 2 ignored modules need live-network fixtures)

# with the patch applied (same command):
  -> 2007 passed, 4 deselected            (baseline + the 4 new tests, 0 failures)

# targeted suites:
/tmp/venv/bin/python -m pytest tests/test_adaptive_gate.py -q
  -> 74 passed                            (run first, per the tasking; unchanged by the patch)
/tmp/venv/bin/python -m pytest tests/test_operator.py tests/test_ticket_card_bank_as_of.py \
  tests/test_operator_acceptance.py -q
  -> 210 passed

# patch hygiene:
git diff > lane-ticket-timing.patch
git stash && git apply --check lane-ticket-timing.patch  -> applies cleanly
git stash pop                                             -> working tree restored
```

Verification of F1 against real data (not fixtures): `_no_bet_decision_filter_line` was
executed over **all 285 frozen no-bet decisions** in `localdata/*/auto_tickets_state.json`;
the §6 before/after table is that run's output. A full end-to-end card re-render against real
lane stores was not possible in-sandbox (the DuckDB state assets are not in the repo), so the
renderer path is covered by the four new unit tests plus the helper-level sweep.

## 10. Risks, rollback, and open questions

**Risks of the patch.** F1 changes card *text* on 279 no-bet cards when they next re-render.
No code parses that string (grepped: only `operator.py` renders it; no test asserted it; the
publish scripts do not read card text). Decisions, receipts, banks, grades and gate wake logic
are untouched. F2 is a comment. **Rollback:** `git checkout -- forecasting/operator.py
ingestion/league_registry.py tests/test_operator.py` (or `git apply -R
lane-ticket-timing.patch`); no data migration exists to undo because no data path changed.
**Immutability preserved:** past no-bet decisions stay immutable; the patch changes how they
are *described*, never re-decides them, and applies going forward only in the sense that
re-renders happen on future runs.

**Open questions requiring a human/policy decision:**

1. **OQ1 — theoddsapi feed health (F9).** Smoke-test the validated feed against a live slate:
   are quotes returned, and do they lose book selection to fresher ESPN-relay quotes? 140
   hard-reserved credits/month are budgeted for a feed that has priced zero frozen legs.
2. **OQ2 — NCAA_W totals cell (F4/R4).** +24.9% (n=113, CI +8.1..+41.7) is the only candidate
   edge in the tree. Policy call: keep the strict gates until the cell survives a second month
   and the pre-registered conclusive bar with a multiplicity correction (recommended), or
   pre-register a totals-band experiment now with the stated thresholds. Any change needs both
   a p-floor mechanism and a band-granularity decision to ever fire a ticket — do not ship
   those silently.
3. **OQ3 — INVERTED outperforming MODEL (+26.9% vs −12.3%, magolide).** A model-quality signal,
   not a timing bug; the operator should decide whether the confidence ranking deserves a
   review before any ticket-volume decision.
4. **OQ4 — cold-start admission policy.** CBA's cold-start window produced 13 tickets at
   −19.2% before its own bands closed it; NBL/WCBA/WNBL pools are also negative. Whether cold
   start should admit further aggregate lanes as they mature is the operator's call; the
   current evidence argues for patience.
5. **OQ5 — 🟠 lanes' price posting.** NBL/WCBA/WNBL/ABA/Israel lose 43–58% of decision dates to
   prices not existing at tip−120 (provider-side). If a policy change is ever desired, the
   lever is a *later* decision bound (e.g. first tip − 90m) — but every measured pool is
   negative, so the honest recommendation is to change nothing until a lane shows positive
   settled-pick ROI.

---

*Every number in this report is reproducible from `localdata/` with the census scripts run
during the audit (kept out of the repo per the rules): per-date decision funnels from
`auto_tickets_state.json`, merged lifecycle archives for freeze timing and ROI, and
`card_grades()` for settlement. The patch contains only code + tests; this report is not part
of the patch, and neither file is committed.*

---

## 11. Appendix — `lane-ticket-timing.patch` (verbatim)

The full unified diff below is identical to the standalone `lane-ticket-timing.patch`
at repo root (`git diff` of the three modified files; 278 lines, 3 files, +231/−0).
It applies cleanly on a pristine tree (`git stash` → `git apply --check
lane-ticket-timing.patch` → `git stash pop`, verified) and contains only code +
tests changes — this report is not inside the patch.

```diff
diff --git a/forecasting/operator.py b/forecasting/operator.py
index e87a7036f5..a55699554b 100644
--- a/forecasting/operator.py
+++ b/forecasting/operator.py
@@ -5961,6 +5961,73 @@ def _render_segment_book_brier_section(
     return lines
 
 
+def _no_bet_decision_filter_line(no_bet_decision: Dict[str, Any]) -> Optional[str]:
+    """The frozen decision's own candidate counts, for its immutable card.
+
+    A no-bet card is re-rendered on every later run from an empty *current*
+    funnel, so the generic scan text described the regrade scan, not the
+    decision: through December 2026 every NCAA_M no-bet card read "no current
+    forecasts were generated" while its own frozen decision recorded 8-129
+    priced candidate picks at the noon cutoff on 28 of 30 dates (16 passed the
+    hard gates on 2026-12-05 and were refused by the ROI-band gate). The card
+    contradicted the decision it reported, and that contradiction read as a
+    timing bug. The frozen ``paper_pick_filter`` is the decision-time
+    evidence, so when its counters exist the card states them verbatim;
+    decisions older than the compact filter keep the previous text.
+    """
+
+    decision_filter = no_bet_decision.get("paper_pick_filter")
+    if not isinstance(decision_filter, dict):
+        return None
+    counts = {
+        name: decision_filter.get(name)
+        for name in (
+            "candidate_pool_pick_count",
+            "candidate_with_point_in_time_price_count",
+            "candidate_pick_count",
+            "qualifying_pick_count",
+        )
+    }
+    if not any(
+        isinstance(value, int) and not isinstance(value, bool)
+        for value in counts.values()
+    ):
+        return None
+    pool = counts["candidate_pool_pick_count"]
+    priced = counts["candidate_with_point_in_time_price_count"]
+    picks = counts["candidate_pick_count"]
+    qualifying = counts["qualifying_pick_count"]
+    status = str(decision_filter.get("status") or "").strip()
+    status_text = f" (filter status: {status})" if status else ""
+    priced_text = ""
+    if isinstance(priced, int) and not isinstance(priced, bool):
+        priced_text = f" ({priced} with point-in-time prices)"
+    if not isinstance(pool, int) or isinstance(pool, bool) or pool <= 0:
+        return (
+            "NO PAPER BET — the decision-time scan held no candidate picks for "
+            "the paper filter (candidate pool 0)" + status_text + "."
+        )
+    if not isinstance(picks, int) or isinstance(picks, bool) or picks <= 0:
+        return (
+            f"NO PAPER BET — {pool} candidate picks{priced_text} entered the "
+            "paper filter at the decision cutoff; none passed its gates"
+            + status_text
+            + "."
+        )
+    if not isinstance(qualifying, int) or isinstance(qualifying, bool) or qualifying <= 0:
+        return (
+            f"NO PAPER BET — {picks} of {pool} candidate picks{priced_text} "
+            "passed the paper filter's gates at the decision cutoff; none "
+            "qualified for a ticket" + status_text + "."
+        )
+    return (
+        f"NO PAPER BET — {qualifying} of {pool} candidate picks{priced_text} "
+        "qualified at the decision cutoff, but no ticket was placed"
+        + status_text
+        + "."
+    )
+
+
 def _render_empty_ticket_scan(
     *,
     league: League,
@@ -5995,6 +6062,24 @@ def _render_empty_ticket_scan(
             qualifying_pick_count = int(raw_qualifying_count)
     candidate_label = "candidate pick" if candidate_pick_count == 1 else "candidate picks"
 
+    # A no-bet card is re-rendered on every later run with an empty *current*
+    # funnel; only the frozen decision holds the decision-time evidence. When
+    # the current funnel still carries its own counts (the same-run render),
+    # it is richer than the frozen summary and keeps precedence.
+    current_filter = candidate_funnel.get("paper_pick_filter")
+    current_filter_has_counts = isinstance(current_filter, dict) and any(
+        isinstance(current_filter.get(name), int) and not isinstance(current_filter.get(name), bool)
+        for name in (
+            "candidate_pick_count",
+            "qualifying_pick_count",
+            "candidate_pool_pick_count",
+        )
+    )
+    decision_time_line = (
+        _no_bet_decision_filter_line(no_bet_decision)
+        if no_bet_decision is not None and not current_filter_has_counts
+        else None
+    )
     if historical_archive:
         scan_status = (
             "HISTORICAL SCAN ARCHIVE — preserved pick/shadow evidence regraded from "
@@ -6004,6 +6089,11 @@ def _render_empty_ticket_scan(
         scan_status = (
             "NO PAPER BET — the earlier ticket publication was withdrawn for model-integrity failure."
         )
+    elif decision_time_line is not None:
+        # The re-rendered no-bet card's status line must describe the decision
+        # it reports, not the empty regrade scan. See
+        # _no_bet_decision_filter_line for the measured failure.
+        scan_status = decision_time_line
     elif paper_single_count == 1:
         scan_status = (
             "NO PAPER BET — one ROI-qualified selection was present, but its preserved "
diff --git a/ingestion/league_registry.py b/ingestion/league_registry.py
index 90124aa807..5bfbecdaf1 100644
--- a/ingestion/league_registry.py
+++ b/ingestion/league_registry.py
@@ -413,6 +413,15 @@ _SPECS: Tuple[LeagueSpec, ...] = (
     # hours before spreads/totals existed; 21:00 SAST (14:00 ET) waits for
     # pre-tip lines while still honoring first-tip minus 120 minutes for any
     # earlier matinee.
+    # Measured over December 2026 (29 dated decisions): the first tip was a
+    # 09:00-12:15 ET matinee on 28 of 29 dates, so the min() bound always chose
+    # the safety cutoff and the 21:00 hour itself fired only once (2026-11-30).
+    # The override is kept deliberately: on a slate without a matinee it still
+    # moves the decision into the line-availability window, and the matinee-date
+    # no-bets are gate-blocked rather than evidence-empty (25 of 29 decision
+    # scans held priced candidates). No change is justified by the realised
+    # record: the lane's frozen eligible pool was -0.8% (557 legs, 95% CI
+    # -7.8..+6.2), so a later decision time admits no pool with proven profit.
     LeagueSpec(
         League.NCAA_W,
         "NCAA women",
diff --git a/tests/test_operator.py b/tests/test_operator.py
index 0a1e5fc938..63acb40a26 100644
--- a/tests/test_operator.py
+++ b/tests/test_operator.py
@@ -1678,6 +1678,138 @@ def test_empty_ticket_card_names_the_gate_that_stopped_the_acca():
     assert "no multi-leg acca was produced" in both_games
 
 
+def _no_bet_card(no_bet_decision, *, league=League.NCAA_M):
+    return _render_empty_ticket_scan(
+        league=league,
+        target_date=DATE,
+        generated_utc=AS_OF,
+        performance={
+            "paper_bank_units": 100.0,
+            "paper_free_units": 100.0,
+            "paper_committed_units": 0.0,
+        },
+        timezone_name="UTC",
+        # A no-bet card is re-rendered on every later run with an empty current
+        # funnel; only the frozen decision holds the decision-time evidence.
+        candidate_funnel={},
+        no_bet_decision=no_bet_decision,
+    )
+
+
+def test_no_bet_card_states_the_frozen_decision_funnel_not_the_regrade_scan():
+    """The no-bet status line must describe the decision, not the regrade scan.
+
+    Measured on NCAA_M 2026-12-05: the frozen no-bet recorded 125 candidate
+    picks at the 10:00Z cutoff (16 passed the hard gates, none qualified --
+    filter status no_positive_historical_roi_band), yet the re-rendered card
+    printed the empty-funnel text "no current forecasts were generated", which
+    contradicted the decision it reported and read as a timing bug.
+    """
+
+    text = _no_bet_card(
+        {
+            "schema_version": "magolide.no_bet_decision",
+            "status": "frozen_no_bet",
+            "frozen_at": AS_OF,
+            "reason": "no_qualifying_pre_tip_ticket_at_decision_cutoff",
+            "paper_pick_filter": {
+                "candidate_pool_pick_count": 125,
+                "candidate_with_point_in_time_price_count": 125,
+                "candidate_pick_count": 16,
+                "qualifying_pick_count": 0,
+                "status": "no_positive_historical_roi_band",
+            },
+        }
+    )
+    assert (
+        "NO PAPER BET — 16 of 125 candidate picks (125 with point-in-time prices) "
+        "passed the paper filter's gates at the decision cutoff; none "
+        "qualified for a ticket (filter status: no_positive_historical_roi_band)."
+    ) in text
+    assert "no current forecasts were generated" not in text
+
+
+def test_no_bet_card_states_empty_pool_when_the_decision_saw_no_candidates():
+    """A decision that genuinely held no candidates says so, with the filter status.
+
+    Measured on NCAA_M 2026-12-27: the noon scan's market report existed but
+    its candidate pool was 0 (US books posted no overnight lines the day after
+    Christmas), filter status no_eligible_candidate_picks.
+    """
+
+    text = _no_bet_card(
+        {
+            "schema_version": "magolide.no_bet_decision",
+            "status": "frozen_no_bet",
+            "frozen_at": AS_OF,
+            "reason": "no_qualifying_pre_tip_ticket_at_decision_cutoff",
+            "paper_pick_filter": {
+                "candidate_pool_pick_count": 0,
+                "candidate_with_point_in_time_price_count": 0,
+                "candidate_pick_count": 0,
+                "qualifying_pick_count": 0,
+                "status": "no_eligible_candidate_picks",
+            },
+        }
+    )
+    assert (
+        "NO PAPER BET — the decision-time scan held no candidate picks for the "
+        "paper filter (candidate pool 0) (filter status: no_eligible_candidate_picks)."
+    ) in text
+    assert "no current forecasts were generated" not in text
+
+
+def test_no_bet_card_keeps_legacy_text_without_frozen_filter_counts():
+    """Decisions older than the compact filter keep the previous generic text."""
+
+    text = _no_bet_card(
+        {
+            "schema_version": "magolide.no_bet_decision",
+            "status": "frozen_no_bet",
+            "frozen_at": AS_OF,
+            "reason": "no_qualifying_pre_tip_ticket_at_decision_cutoff",
+            "paper_pick_filter": {"status": "applied"},
+        }
+    )
+    assert "NO PAPER BET — no current forecasts were generated." in text
+
+    text = _no_bet_card(
+        {
+            "schema_version": "magolide.no_bet_decision",
+            "status": "frozen_no_bet",
+            "frozen_at": AS_OF,
+            "reason": "no_qualifying_pre_tip_ticket_at_decision_cutoff",
+        }
+    )
+    assert "NO PAPER BET — no current forecasts were generated." in text
+
+
+def test_no_bet_card_counts_candidates_that_passed_no_gates():
+    """Pool > 0 with zero hard-gate survivors names the gate status, not 'no forecasts'."""
+
+    text = _no_bet_card(
+        {
+            "schema_version": "magolide.no_bet_decision",
+            "status": "frozen_no_bet",
+            "frozen_at": AS_OF,
+            "reason": "no_qualifying_pre_tip_ticket_at_decision_cutoff",
+            "paper_pick_filter": {
+                "candidate_pool_pick_count": 58,
+                "candidate_with_point_in_time_price_count": 58,
+                "candidate_pick_count": 0,
+                "qualifying_pick_count": 0,
+                "status": "no_book_beating_segment_candidates",
+            },
+        }
+    )
+    assert (
+        "NO PAPER BET — 58 candidate picks (58 with point-in-time prices) entered "
+        "the paper filter at the decision cutoff; none passed its gates "
+        "(filter status: no_book_beating_segment_candidates)."
+    ) in text
+    assert "no current forecasts were generated" not in text
+
+
 def test_pick_buckets_render_latest_logical_rows_and_audit_excludes_same_day(tmp_path):
     rows = [
         forecast(1),
```
