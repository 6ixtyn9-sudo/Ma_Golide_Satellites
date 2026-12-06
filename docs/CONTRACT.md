# Data and forecasting contract

This document defines the implemented headless contract. DuckDB and its
CSV.GZ materializations are the system of record. Reports, assays, and
notifications are derived outputs and may be regenerated.

## 1. Canonical evidence

The warehouse stores six tables:

1. `games` — schedule identity and reconciled official results;
2. `predictions` — provider/model observations in immutable pre/post slots;
3. `book_snapshots` — attributed bookmaker markets, lines, and decimal prices;
4. `team_aliases` — explicit identity aliases;
5. `provider_health` — acquisition attempts, successes, coverage, and gaps;
6. `pipeline_runs` — operational stage reports with bounded retention.

Each sports row also retains a complete JSON payload column. This is a DuckDB
column for lossless round trips, not a JSON-file datastore. Typed columns and
SQL views expose observed facts without deriving missing provider values.

Prediction evidence and bookmaker evidence have different primary keys and
freeze sets. A predicted winner or expected total never becomes a bookmaker
price or line.

## 2. Time and identity

All timestamps are parsed as timezone-aware UTC values and normalized to ISO
8601. A trailing `Z` alone is not accepted as proof of validity.

For any forecast at `as_of`:

- evidence must have `observed_utc <= as_of`;
- pre-tip evidence must have `observed_utc < scheduled_utc`;
- observations exactly at tip are excluded;
- historical prediction/book rows must belong to the immutable pre-tip freeze;
- only `FINAL` games with a reconciled official result are graded;
- a result is available to later training only four hours after scheduled tip
  by default.

Game joins prefer provider IDs. Team/time matching is a guarded fallback, not
permission to merge contradictory IDs, names, dates, or scores. Existing
provider-event mappings cannot be replaced by a different event through a
name-only match. Schedule rediscovery cannot erase an already reconciled final.

## 3. Market semantics

### Full-game moneyline and price role

Full-game moneyline forecasts are emitted independently from every valid
provider prediction visible at the forecast cutoff, plus the empirical history
model's full-game margin distribution. Provider priority controls stable output
ordering only; one provider no longer suppresses other valid providers. Each
provider/model retains its own source identity and calibration profile; the
service does not average provider probabilities. Providers with only score,
total, or margin expectations can contribute to the corresponding hybrid line
forecasts, but not to moneyline forecasts without a coherent home/away pair.
The empirical surface requires no provider prediction and can be reconstructed
at each historical tip for walk-forward calibration.

Sources and calibration profiles remain separate. No surface inherits another's
samples or probabilities, and exact ties within a surface produce no selection
from that surface. Full-game selections are two-way (`home` or `away`); an
empirical simulated draw is not mapped to a two-way book selection.

If an exact full-game moneyline book has both prices, the provider forecast also
reports whether the selected side is the `favorite` or `underdog` by decimal
price. This is a role on the provider forecast, not a separate prediction model.
A missing book leaves research forecasts but no bettable selections.

### Full-game and quarter totals

Full-game totals use the provider's expected score/total as a baseline when
available, adjusted with strictly historical empirical residuals. Quarter
baselines use recency-weighted, shrunk team scoring rates and quarter-specific
residuals.

The over/under decision is evaluated against the **posted bookmaker line**.
The provider expected total is never copied into `Forecast.line`. Without an
exact total snapshot for the requested period, no total wager is emitted.

### Spread lines

All spread lines (full game and sub-periods) are stored home-oriented. The
home-side handicap is `line`; the away-side handicap is `-line`. For example,
a stored line of `-27.5` means the home team is laying 27.5 and the away team
is receiving `+27.5`. Grading uses the home cover value
`home_score + line - away_score`. Human-readable reports must display the
selected side's handicap, not the canonical home-oriented line beside an away
selection. The exact period and both side prices are required for acca
eligibility.

### First-half 1X2

The first-half margin distribution produces `home`, `draw`, and `away`
probabilities. The selected outcome must have a matching first-half h2h book.
A selected draw specifically requires `draw_price_decimal`; home/away prices
alone are insufficient.

### Highest quarter

A highest-quarter forecast compares four empirical quarter-total simulations
and selects Q1, Q2, Q3, or Q4. Historical grading treats “highest or tied for
highest” as a research win. Bookmaker dead-heat settlement may differ, so an
unpriced highest-quarter forecast is never acca eligible. No current book
adapter fabricates this market.

## 4. History-only model

`HistoryModel` builds baselines from every reconciled final strictly before
the target and available under the result delay. There is no default league-wide
200-game training cap; a finite `training_window` is available only when an
operator explicitly configures one. Prefix indexes make league and team
lookups efficient across the full chronological history. Team rates are
recency weighted with a half-life and shrunk toward the league mean. Margin and
total residual samples use the most recent configured residual scenarios, but
each residual's own baseline can use all earlier available games.

The distribution is empirical. Probabilities are counts over residual
scenarios, not claims from a fitted sportsbook or a certified probability
model. Exact probability ties are not broken arbitrarily. Totals and spreads
report push probability separately.

### Availability-adjusted empirical surface (context_availability)

ESPN injury and prior-minutes evidence drives one additional independent
surface on ESPN-covered leagues. For each team, the window-average scoring
contribution of every player is estimated from prior ESPN boxscores as
appearance rate times per-appearance points. Players a point-in-time injury
snapshot reports as Out / Out For Season / Inactive are confirmed out, so
their window-average contribution is the estimated scoring loss; expected
points are scaled by ``1 - lost_share``, bounded by
``ContextAdjustmentConfig.max_scale``. The scale applies only to full-game
moneyline, total, and spread forecasts reconstructed from the empirical
history surface, under the source
``context_availability+team_history_empirical`` with its own calibration
version. It is never blended into the base or provider surfaces, and provider
expectations — which may already internalize availability — are never scaled
again.

The surface emits forecasts only when a point-in-time injury snapshot exists,
both teams carry sufficient window evidence (asymmetric evidence is rejected,
never half-applied), and at least one scale is below 1.0; a zero adjustment
emits nothing rather than duplicating the base surface. Missing injury entries
remain unknown and are never read as healthy. The full candidate record stays
published in the report for audit. Recent form/ATS context, BPI auxiliary
metrics, standings, and book movement remain non-inputs: the first two would
double-count information already reflected in reconciled history and posted
lines, and the last two have no pre-tip snapshot semantics.

Full-game moneyline has both the provider-probability surface described above
and a historical/residual surface. The other market families are
historical/residual forecasts; full-game totals may combine a provider baseline
with historical residuals. Every forecast identifies its model source and
evidence timestamps. Because the empirical full-game surface needs only prior
finals, lack of a frozen provider-prediction archive does not prevent its
prequential calibration.

## 5. Walk-forward reliability harness

For each reconciled final, the service simulates a forecast at that game's
tip:

1. remove later and unavailable finals;
2. select only frozen pre-tip prediction/book evidence;
3. generate all market forecasts possible at that cutoff;
4. fit reliability profiles from earlier graded records only;
5. calibrate the simulated forecast;
6. grade it against the official result and append it for later rounds.

Books are deduplicated to one observation per game/model/market/source in the
training rows, preventing a game with many books from dominating a segment.
History-based rows that fail the team-specific evidence guard are also excluded
from their segment's reliability fit, so fallback rows cannot manufacture an
ACCA-eligible sample count. Unreconciled finals and ungradeable rows are
excluded. Pushes do not count as wins or losses in the reliability adjustment.

Profiles are segmented by `(league, market, period, source,
calibration_version)`. History-model forecasts stamp a deterministic fingerprint
of `MODEL_VERSION` and all prediction-affecting `ForecastConfig` fields.
Provider-prediction forecasts fingerprint provider/model identity and the
`model_version`. Payload-derived `produced_by` labels remain provenance for
display but are excluded from segmentation because they may vary per row. A
closed Predixsport normalization recognizes only its exact `earlyseason` and
``mature` model-phase suffixes, preserving that known distinction without
fingerprinting arbitrary text. Hardwood carries an artifact version; ESPN BPI
and Predixsport use explicit adapter-owned versions because their feeds do not
expose a stable model release. Bump those adapter versions when a known
provider-model or normalization change occurs. They cannot reveal a silent
upstream change on
their own. Per-game source revisions and observation times are deliberately
excluded. Hybrid history/provider forecasts include both configurations.
Previously stored rows without a calibration version retain the explicit
`legacy` segment tag and never merge with stamped history.
A version change starts a separate calibration sample rather than borrowing
another version's evidence. For a segment with `n` non-push outcomes:

```text
observed adjustment = observed win rate - mean raw predicted probability
shrink weight        = n / (n + 30)
applied adjustment   = shrink weight * observed adjustment
calibrated p         = clamp(raw p + applied adjustment, 0.01, 0.99)
```

The report includes segment sample size, observed win rate, mean raw
probability, adjustment, one-sided Wilson lower bound, Brier score, and log
loss. Raw and prequential-calibrated overall metrics are reported separately.
These are diagnostics, not certification. The default minimum for acca use is
30 graded non-push samples in the exact segment.

Once a segment holds at least `platt_min_samples` (150) graded non-push
samples, the additive rule is replaced by a regularised directional Platt
map on the logit. Below that floor the three-parameter map over-fits segment
noise: over the 2,539 graded frozen rows of 2026-11-20..12-05 the Platt layer
worsened out-of-sample Brier by ≈0.007 in every segment-size bin under 150
(raw 56 % vs 56 % realised, pulled to 51 %) and was neutral above, so the
floor is a measured correction, not a tuning preference. `minimum_samples`
(30) still governs acca sufficiency; the two floors are distinct.

`walk_forward.replay_diagnostics` reports the replay funnel separately from the
settled-pick audit: eligible final inventory, generated and ungradeable replay
forecasts, forecasts withheld by the result-availability delay, and calibration
population counts after the epoch and team-history filters. Its segment rows
use the exact `(league, market, period, source, calibration_version)` key and
show the current forecast count, replayed/available counts, epoch exclusions,
team-history diagnostic-pool samples, pushes, resulting `profile_n`, and a
`zero_n_reason` when the exact segment has no non-push sample. Pushes are shown
but never counted in `n`; team-history fallback samples are diagnostic-only.
These fields explain profile construction only and do not relax the sample
minimum, exact-price, eligibility, or ROI policies. The rolling settled-pick
audit remains a separate input to the individual-pick performance gate, not a
source of calibration samples.

The same `walk_forward` object includes `shadow_challenger`: raw, champion, and
recency-decayed challenger Brier/log-loss metrics, coverage, effective sample
size, the challenger fingerprint, and the result-availability delay. Historical
rows are evaluated prequentially with the service's exact calibration epoch,
champion settings, and result delay. Current forecast explanations may include
a separate shadow candidate probability, status, sample count, and effective
sample size. Evaluation or annotation failure marks the shadow result
`unavailable` while preserving the normal champion report. Shadow fields remain
diagnostic only: `build_accas` never consumes challenger probabilities. Its
strict mode uses champion `calibrated_probability` and the existing eligibility
flag; the service's paper-only mode also checks champion calibration status and
eligibility reasons solely to recognize the sample-only exception.

### NBA G League empirical readiness

NBA G League has a narrower approved evidence path: date-bounded ESPN
`basketball/nba-development` schedule/results, no validated external pre-tip
predictor, ESPN BPI, deep event-index history, or named-book price lane. Its
normal CLI acquisition plan requests at most 56 preceding calendar days and 56
scoreboard requests to bootstrap retained reconciled results after a cold start.
That plan uses only the approved date endpoint; it is not proof of complete
history and does not change `ForecastConfig`, calibration weights, sample
minimums, eligibility, paper-ticket policy, or any accuracy claim.

For that lane only, reports include `empirical_lane_readiness`. It makes the
existing evidence boundary inspectable: reconciled final count, the nominal
`min_history_games + min_residual_games` floor before a first empirical
forecast can be produced, current forecasts with sufficient team history,
current forecasts with a sufficient exact-segment calibration profile, graded
prequential empirical rows, and explicit blockers. With the defaults, the
first two sequential history gates have a 40-final floor, each team still needs
at least eight effective games, and calibration still needs 30 non-push
prequential samples in the exact versioned segment. Schedule density,
reconciliation, result availability, and team participation mean the 56-day
acquisition bound is never a promise that those gates will clear.

The readiness object is monitoring only. Use the ordinary `walk_forward` raw
and prequential-calibrated Brier/log-loss diagnostics once observations exist;
do not turn a rendered unpriced watchlist card, a larger history fetch, or a
readiness count into an accuracy, value, ROI, or ticket claim.

## 6. Acca eligibility and ranking

A current forecast is **strictly eligible** to supply an acca leg only if:

- its exact visible pre-tip bookmaker market and selected decimal price exist;
- any provider prediction used by the forecast is visible and strictly pre-tip;
- its segment has at least the configured walk-forward sample minimum;
- every history-based forecast has at least as much effective prior evidence
  for each team as the configured league-prior strength (eight effective games
  by default), so a league-average fallback cannot masquerade as team evidence;
  a provider-only prediction does not depend on internal team-history data and
  is not subject to this guard; history-plus-provider hybrids are subject to it;
- calibrated probability is at least 0.50 by default;
- estimated push probability is at most 0.005 by default.

A separate **paper-only exploratory** report surface may bypass only the sample
minimum: a forecast must have at least one graded non-push sample, a provisional
calibration profile, and `insufficient_walk_forward_samples` as its sole
eligibility reason. Exact price, team-history, push-risk, and probability-floor
gates remain enforced. `Forecast.eligibility.acca_eligible` stays false for
these rows. `MarketForecastService` keeps `accas.results` (and its explicit
`accas.strict_results` alias) strict, and emits the expanded exploratory set as
`accas.paper_results` for the paper-ticket publisher only. The default
`build_accas()` behavior remains strict.

Before paper-ticket assembly, the current paper-eligible candidate pool is
coalesced to one forecast row per exact wager selection (league, game, market,
period, selection, and line), keeping the highest-calibrated-probability row for
duplicate model forecasts. Each pick is then checked against settled
individual-pick ROI for its league, market, period, model source, calibrated-
probability band, and individual-decimal-odds band. Probability bands are
`<0.50`, `0.50-<0.60`, `0.60-<0.70`, `0.70-<0.80`, `0.80-<0.90`, and
`0.90-1.00`; odds bands are `1.00-<1.20`, `1.20-<1.50`, `1.50-<2.00`, and
`2.00+`.

The historical source is the rolling audit's `settled_ledger` when it contains
at least one usable settled individual pick; otherwise the service falls back
to its past-only prequential settled individual forecasts. The fallback also
covers a valid-but-empty or unusable audit after a cold-cache start and is
explicitly identified in `paper_pick_filter.history_fallback`. It does not
relax current forecast eligibility or calibration requirements. Pending rows,
future results, missing calibrated probabilities, and rows without an exact
pre-tip price do not count. Flat one-unit profit is `price - 1` for a win, `-1`
for a loss, and `0` for a push; pushes remain in the one-unit ROI denominator.
History is weighted with a 14-day half-life and the band estimate is shrunk
toward model, market, then league-level ROI using three effective prior picks.
There is no long sample-size qualification delay: one settled pick can seed a
band, but the candidate's own band must have positive recency-weighted ROI and
positive adjusted ROI. A band with no settled history cannot inherit eligibility
from a profitable parent. This decision is recomputed on each scan as outcomes
settle; acca-ledger outcomes are never used as individual-pick evidence. A
positive band is an exploratory paper-only signal, not statistical validation
or proof of future profit.

Every passing individual pick is exposed in `accas.paper_single_picks` and
flagged as a `paper_roi_band_eligible` single in the operator pick JSON/text, so
a qualifying pick remains available even when there are not enough games for a
multi-leg ticket. This performance gate does not relax or add a calibration-
sample gate: the existing sample-only provisional path and all other strict
eligibility safeguards remain in force.

For combinations, the requested leg count is an upper bound. The effective
paper leg count is the smaller of that request and the number of distinct games
with ROI-qualified picks. A combination is emitted only when at least two such
games exist. For the default three-leg request, two qualifying games produce a
double. When exactly one ROI-qualified selection exists, the operator instead
freezes that pick as a one-unit paper single; it does not force an acca. This
single-ticket rule does not turn a pool of multiple selections into separate
singleton bets, even if they all come from one game. The paper combination
surface greedily accepts tickets in descending joint-probability order; it does
not reuse an exact wager selection across separate acca tickets. A different
selection from the same game may be used on another ticket, while same-game legs
remain prohibited
within any one acca. This is a no-repeated-leg rule, not mathematical outcome
exclusivity: separate tickets may still win simultaneously. The strict
`results`/`strict_results` analytical ranking is unchanged and can contain
overlapping combinations. Fewer paper combinations are returned when the
requested limit exceeds the available non-repeated leg sets.

Frozen paper receipts label every combination or single that uses the existing
provisional sample-size exception. Singles and combinations are graded as paper
positions in the separate paper-performance ledger; those outcomes do not
become calibration samples or feed the profile fit. Calibration continues to
use prequential, past-only forecast evidence.

The ranking stage selects the highest-calibrated-probability candidate per
game from the chosen strict or paper-only surface. On paper tickets, the
adaptive individual-pick ROI-band gate is applied before this selection;
bookmaker price never breaks a probability tie. Deterministic fixture, market,
source, and forecast identifiers are used instead. Same-game legs are
prohibited rather than silently multiplied as independent.
For the effective paper leg count (or the unchanged requested count on the strict
analytical surface), a best-first search ranks combinations by:

```text
estimated joint win probability = product(calibrated leg probabilities)
```

The search is exact for that objective under the stated cross-game conditional
independence assumption. Combined decimal odds and estimated EV may be shown
as secondary arithmetic, but neither determines ranking.

Latent cross-game dependence is not estimated. The output therefore means
“highest estimated probability among eligible combinations under these model
assumptions.” It does **not** mean guaranteed, certain, empirically certified,
or the global optimum of a validated dependence model.

### Magolide Auto Ticket (cross-league, paper)

`scripts/magolide_ticket.py` composes the day's paper tickets from the
**eligible** legs of every league: frozen full-game rows a lane marked
`ELIGIBLE_CLEAN`, with a two-sided named-book price at or above 1.30 and a
claimed value (`p × price − 1`) within the lane's own 15 % plausibility cap.
The per-league ROI-band gate is not applied.

The claimed edge over the market does **not** select legs: across the 321
graded eligible legs it has no relationship with outcomes (realised-on-claimed
slope 0.33 ± 0.62 pooled, negative inside every NCAA_M cell), so ranking by it
selects the model's most overconfident legs. What is estimable is each
(league × market) cell's **class edge** — the residual its legs realise over
the devigged market on average, in points of win probability — from graded
legs of earlier dates only. It is believed in proportion to its own binomial
error: `believed = edge × τ² / (τ² + se²)`, `se ≈ 50/√games` points, and not
at all under 10 legs. Legs of one game share a result (2.6 per game), so
games, not legs, are the error unit: counted by leg the error is ×1.36 too
narrow. A +6.2 ± 9.8 pt read on 32 legs in 26 games counts for about 0.9.
`τ = 4` points (`--edge-prior-sd`) is a stated prior, not a measurement; the
card's footer prints what the cells themselves say it is (between-cell SD net
of sampling noise), which at the current n is ≈0 — the cells are
indistinguishable from one another. Each leg is priced `p_adj = p_market +
believed`, `ev = p_adj × price − 1`, and qualifies when `ev ≥ a × 2 %`. `a`
is the self-adjusting part: 1.0 until 30 edge-bet legs have settled, then
`clip(1 − 2 × recent leg ROI, 0.75, 1.5)` over the last 200 of them (at 50
the window's own ROI noise moved the bar ±35 % on nothing). Qualifying legs
are ranked by value, one per game, added while combined odds stay ≤ 5.00, at
most 5 legs, and every leg's freeze precedes the earliest tip.

The script writes four cards a day to one file, each a different hypothesis
with its own record. The cards pick in a fixed order — **EDGE**, then
**CONSENSUS**, then **MODEL**, then **BANKER** — and **no game appears on two
tickets**: a card composes only from the games the cards before it left, so
each rule reads "among the games not yet taken". **EDGE** is the legs
qualifying above (no bet until a cell has proven an edge). **CONSENSUS** is
our moneyline or spread pick where ESPN's own moneyline view also has our
side as the value side — ESPN's full-game moneyline probability for that
side above the devigged price on its own quote, no fitted bar — ranked by
strength of agreement; totals have no ESPN view and never qualify. It is the
card form of the one exploratory cut that pointed the right way (92 legs at
>+3 points, +2.6 ± 6.6 over the market), testing the mechanism rather than
the threshold. **MODEL** is the model's most confident calls by claimed
edge, up to 5 legs. **BANKER** is favourites at 60 %+ market chance, 3 per
ticket — a market baseline, not a model: it pays the vig on favourites by
construction, so its expected return is negative and its record measures the
ledger's noise. **One card, one acca per freeze.** A day has four freezes,
by the slates they serve: a **midday** freeze at 10:00 UTC (the Asian slate,
tipping 11:00–13:00 UTC), an **afternoon** freeze at 17:00 UTC (the European
evening and the US daytime slate, tipping 17:00–21:00 UTC), an **evening**
freeze at 23:00 UTC (the first wave of the US night slate, tipping
00:00–01:00 UTC) and a **late** freeze at 00:00 UTC the next day (its second
wave, tipping 02:00–04:00 UTC). The hours are `Rule.midday_freeze_hour` /
`afternoon_freeze_hour` / `evening_freeze_hour` / `late_freeze_hour`, hours
after 00:00 UTC of the slate date (24 = midnight next day), and
`--midday-freeze-hour` / `--afternoon-freeze-hour` / `--evening-freeze-hour`
/ `--late-freeze-hour` on the CLI. They were chosen from the pool: the late
freeze adds about two accas a day on the six days checked (MODEL every day,
CONSENSUS on five, BANKER on three); the afternoon freeze adds five accas in
six days — the Saturday daytime slate, and a EuroLeague or ABA leg on two
weekdays — and nothing on most weekdays, because the afternoon slate is
spread across five hours and the European lanes have only a handful of
priced picks a week. It is kept for coverage: without it a third of the
pool can be on no acca at all. At each freeze
every card composes one acca from the legs that freeze had: frozen by that
hour and still to tip after it, and not on an earlier freeze's acca. The
acca is fixed from that hour — no leg that freezes later joins it — and the
cards pick in order at each freeze, so no game is on two tickets all day. A
game tipping between freezes, or frozen after the last one, belongs to no
acca: the cross-league acca is composed at its freeze, never chased into a
later slate. One leg is no ticket unless `--allow-singles`. MODEL and BANKER
place an acca at a freeze whenever two such legs exist; CONSENSUS when
ESPN's view agrees with two picks; EDGE never without evidence, and the
controller counts EDGE legs only, so the other cards cannot move the
evidence bar.

There is no lock. The day's file under `localdata/magolide/` is re-composed
at every tick from the legs frozen so far — before the midday freeze it holds
nothing placed, by the evening it holds the midday and afternoon accas and
the evening slate's frozen legs, and the late acca lands with the first tick after
midnight UTC, while the slate date is still the latest date with frozen legs
— and stops changing with the last tick that names the date. What keeps an
acca honest is the freeze, not the file's timestamp: every acca is drawn only
from legs frozen by its freeze hour and still to tip after it, from inputs
(probabilities, prices) frozen with them, so no result can steer a choice.
History and the controller are recomputed from committed evidence on every
run, so the file and `--backfill` show the same walk-forward of the same
rule.

A card's record is accountability, not evidence: detecting a 2 % edge on
tickets at combined odds 3 needs ≈40,000 tickets. The search for an edge
runs on picks — the cell reads, and the closing line below — not on
tickets. "Proven" means z ≥ 3 one-sided: twenty cells are read every day
and the best of twenty noise reads sits near z 1.9 on its own, so a 95 %
bar would prove an edge to order.
Sensitivity, for a 50 % pick at 1.91 (it needs a believed edge of 3.4
points to clear 2 %): a real 6-point class edge makes a cell's legs qualify
after ≈220 games (≈580 legs), an 8-point edge after ≈110 games, a 4-point
edge after ≈900 games; 2–3-point edges never qualify (≈1–2 % return at
1.91). EDGE's silence therefore rules out edges of 4 points and more in
every cell, and says nothing about smaller ones — nor can any ticket record
at this volume (±1 point needs ≈17,000 legs).

**Closing line.** Every settled leg with a close is read against it, over the
whole pool and by game: where the close sits on the pick's line, the devigged
frozen price minus the devigged close (positive = the market came to the
pick, the standard CLV sign), with a game-clustered error and the count that
beat it; where the line moved, the number of legs it moved toward and
against. It is the fastest honest read the ticket has — a quarter-point of
mean CLV is decidable in hundreds of picks, where a point of outcome edge
needs tens of thousands — and it is reported, never used to select a leg.
Nothing here places a real bet or feeds a gate.

## 7. Freezing, reports, and writes

Pregame acquisition stores observations without replacing an existing frozen
value. The freeze stage fixes the latest eligible pre-tip prediction per
provider and the latest exact pre-match book market slots. Attempts to change
a frozen value raise `FrozenWriteError`; idempotent replay of identical bytes
is allowed.

Every frozen pick row also carries shadow closing-line fields derived at
freeze from the two-sided `book.side_prices` quote (`forecasting/clv.py`):
`clv_p_market` (the selected side's devigged market probability), `clv_pp`
(model probability minus that, in points), `clv_overround_pp` (book hold),
and `clv_quote_age_h`. When the service also saw an earlier two-sided quote
for the same canonical book, market and line, the row carries that quote
(`book.early_observed_utc`, `early_line`, `early_side_prices`) and two more
fields: `price_move_pp` (devigged implied probability at the frozen quote
minus at the earliest quote; positive = the market moved toward the pick)
and `clv_early_pp` (model probability minus the earliest quote). All are
`None` without a two-sided quote, or for a moved line. They price, grade,
and rank nothing; the publisher keeps them in the compact Git snapshot.
`scripts/clv_gate_report.py` summarizes them per league × market × surface
with game-clustered standard errors, the raw (pre-calibration) CLV and the
calibration layer's shift, the realized outcome residual joined from the
settled pick cards, the legs still needed for a verdict, the price movement
table when earliest quotes exist, and the pre-registered gate
(`n >= 100`, `mean - 2 × SE >= +1pp`, realized not negative), which no
pipeline path consumes.

**The closing price.** ESPN's scoreboard keeps each book's closing price on a
game after tip, under the same `close` key that carries the live quote
before it. Every post-tip read of a slate therefore yields `pre_match=False`
snapshots of the same provider, book, market, period and line as the frozen
pre-match quote, and the store keeps the two in separate pre/post slots, so
the frozen quote is never displaced. Two reads produce them: the scan of a
slate on any tick after a game is final, and the pending-final recheck,
which re-reads a game's own slate date when it finished after that date's
last tick — the only read a late game ever gets. When a dated pick settles,
`publish_operator_reports` matches the latest post-match snapshot of the
row's own book market onto the row as `close` (`provider`, `book`,
`observed_utc`, `line`, `selected_decimal_price`, `opposite_decimal_price`,
`same_line`) and renders it on the card beside the grade: `close=1.750/2.150`
when the close sits on the pick's line, `close=line-moved:+2.5` (the closing
number, pick-referenced like the pick line) when it does not. It is a
measurement, not a price the lane took: it prices and ranks nothing, the
frozen `book` quote is untouched, and `card_closes()` reads it back from the
published card exactly as `card_grades()` reads the grade.

The daily current-market report is generated from visible pre-tip evidence
before the freeze stage. Tip-passed prediction/book rows are then frozen for
future historical replay. Current forecasts report their freeze state; being
not yet frozen does not block a current acca, but historical training always
requires the later immutable freeze. Unpriced forecasts remain visible for
research and cannot enter accas.

Canonical writes require `--write` and `ALLOW_MAGOLIDE_WRITES=true`. Fixture
persistence additionally requires `ALLOW_FIXTURE_WRITES=true` and isolated
paths. Notification delivery is independently guarded. No code path places a
bet, writes a bet slip, or certifies a winner.
