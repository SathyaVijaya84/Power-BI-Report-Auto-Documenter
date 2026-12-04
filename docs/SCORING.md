# How the scores are calculated

All ratings are transparent, rule-based heuristics. They exist to **prioritise review**, not to replace
profiling with Performance Analyzer or DAX Studio. Levels map to 1–5 stars:
Very Low · Low · Medium · High · Very High.

## DAX measure complexity

```
score = 1
      + 0.25 × distinct functions used
      + 1.0  × CALCULATE / CALCULATETABLE calls
      + 1.0  × iterator / table functions (SUMX, FILTER, ADDCOLUMNS, SUMMARIZECOLUMNS, TOPN, RANKX, WINDOW…)
      + 0.75 × time-intelligence functions
      + 0.75 × filter modifiers (ALL, ALLEXCEPT, ALLSELECTED, REMOVEFILTERS, KEEPFILTERS)
      + 1.5  × virtual relationships (USERELATIONSHIP, CROSSFILTER, TREATAS)
      + 0.3  × VAR count
      + 0.5  × (parenthesis nesting depth − 3, if positive)
      + 0.5  × other measures referenced
      + lines / 15
```
Thresholds: ≤2.5 Very Low · ≤5 Low · ≤9 Medium · ≤14 High · above Very High.

## Native SQL complexity

```
score = 1 + 1.0 × joins + 1.5 × subqueries + 1.0 × CTEs + 0.5 × CASE + 1.0 × window functions
          + 1.0 × set operations + 0.5 (if GROUP BY) + lines / 20 + 0.1 × distinct functions
          + 2.0 × stored procedure calls + 1.0 × temp tables
```
Thresholds: ≤3 · ≤6 · ≤10 · ≤16 · above.

## Visual complexity

Starts at 1, then adds:

| Signal | Points |
|---|---|
| Each field beyond 2 | +0.5 |
| Measures used (0.3 × (measure score − 2), capped) | up to +6 |
| Visual-level filter (column / measure / Top N) | +1 / +2 / +2 |
| Calculation-group item forced by a filter | +2 |
| Field parameter or filter on a disconnected table | +1 |
| Data-bound / conditional formatting rule (max 4) | +1.5 each |
| Dynamic title or format bound to a field | +1 |
| R / Python visual · custom visual | +3 · +2 |
| Hidden by default (bookmark toggle) | +1.5 |
| Overlaps another data visual by > 30 % | +1 |
| Field parameter / calculation group in the field wells | +2 each |
| Slicer on a disconnected or what-if table | +1.5 |
| Visual calculation | +2 each |
| Synced slicer · small multiples · report-page tooltip | +1 each |
| Drill-down hierarchy | +0.5 |

Thresholds: ≤2 · ≤4 · ≤7 · ≤11 · above.

## Performance scorecard

Every optimisation item has an **expected impact** and an **effort**:

| Impact × effort | Priority |
|---|---|
| High impact, low/medium effort | **P1 - do first** |
| High impact, high effort · or medium impact, low effort | **P2 - next** |
| Everything else | **P3 - when time allows** |

Each area (native SQL, Power Query, semantic model, DAX, visuals, filters, parameters, measured execution)
starts at **100** and loses **15 / 7 / 3** points per High / Medium / Low impact item.
**≥ 80 Good · 60–79 Needs attention · < 60 NEEDS IMPROVEMENT.**

Measured-execution rules (when a Performance Analyzer export is supplied):
DAX query ≥ 1000 ms (High) or ≥ 300 ms (Medium), visual display ≥ 500 ms, waiting time ≥ 1000 ms.
