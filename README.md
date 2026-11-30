# 2026 Fantasy Baseball Draft Model

> **Temporarily public:** this repository will be public for two weeks only, until **December 14, 2026**. After that I'll make it private again, because this is the model I use in an active league and I don't want my league mates to see it.

A draft-day decision tool for a 12-team ESPN **points** league. It turns public player projections into one number per player, **Points Above Replacement (PAR)**, that compares hitters and pitchers on the same scale. During a live draft, it updates the board after every pick.

Built in **Excel + Power Query**, with an **R** script for pulling ESPN data and two small **regression models** for stats that the projections don't include.

> **Snapshot:** this version was last updated with **72 games left in the season**. The projections, replacement levels and PAR values all cover those remaining games.

---

## The problem

Standard rankings fit standard scoring. This league has its own scoring (points for quality starts, holds, saves and innings; penalties for strikeouts, caught stealing and blown saves). It also has a roster with a lot of position flexibility (MI, CI and UTIL slots). Raw projected points also mislead in two ways:

- **Hitters and pitchers aren't comparable.** An ace scores far more points per game than an outfielder. The question that matters is how much better he is than the pitcher you could get late in the draft.
- **Position scarcity matters.** A 200-point catcher is worth more than a 200-point outfielder if the 12th-best catcher is much worse than the 60th-best outfielder.

The model handles both by valuing each player against a **replacement-level** player at his position.

---

## How it works

```
 ATC projections (FanGraphs)   SFBB Player ID Map   ESPN eligibility (R script)   ESPN default rankings
            │                          │                       │                          │
            └──────────────┬───────────┴───────────────┬───────┘                          │
                           ▼                           ▼                                  │
                 1. Score projections        2. Join IDs & assign positions               │
                    with league rules                                                     │
                           └──────────────┬────────────┘                                  │
                                          ▼                                               │
                           3. Replacement level by position                               │
                                          ▼                                               │
                           4. Points Above Replacement (PAR) ◄────────────────────────────┘
                                          ▼                         (ESPN rank shown alongside)
                           5. Live draft board & best-available views
```

### 1. Score projections with league rules
`Scoring Table` lists the league's point values (e.g. HR = 4, K = −0.5, IP = 3, QS = 5, SV = 3, HLD = 2). Power Query **unpivots** each player's projected stat line, joins it to the scoring table, multiplies, and sums back to total projected points. You can change the scoring by editing the table and refreshing.

### 2. Fill in stats the projections don't cover
ATC projections have no **complete games** and no **blown saves**, and both score points in this league. I fit two linear regressions on historical pitcher seasons (Excel Analysis ToolPak, in `Resources/CompleteGameModeling/`):

| Model | Predictors | Obs. | R² | Formula used |
|---|---|---|---|---|
| Complete games per start | IP/GS, ERA | 186 | 0.21 | `CG = GS × max(−0.2584 + 0.0435·(IP/GS) + 0.0054·ERA, 0)` |
| Blown saves per appearance | ERA, SV/G, HLD/G, K/G | 461 | 0.24 | `BS = G × (−0.0022 + 0.0068·ERA + 0.1199·SV/G + 0.1024·HLD/G − 0.0013·K/G)` |

The fits are modest, but these are low-count stats. A reasonable estimate beats treating them as zero, which is what the raw projections do.

### 3. Join player IDs and assign positions
- The **SFBB Player ID Map** (a public Google Sheet, loaded live) links FanGraphs IDs to ESPN IDs and names.
- `Resources/PositionMapping/PositionMappingScript.R` calls ESPN's fantasy API, reads each player's **eligible roster slots**, and writes a 0/1 eligibility matrix (`PositionMappings.csv`).
- Each hitter gets one primary position for valuation, in scarcity order: **C → 2B → 3B → OF → SS → 1B → UTIL**. A player eligible at both catcher and first base is valued as a catcher.
- Pitchers with more than 3 projected starts are SP; everyone else is RP.

### 4. Set replacement level by position
`HitterReplacementCalcs` and `PitcherReplacementCalcs` estimate how deep each position goes before the league runs out of starters:

- **Base demand** = dedicated slots × 12 teams (C = 12, OF = 60, SP = 72, RP = 36).
- **Flex demand**: the MI and CI slots are split between the positions that can fill them (SS/2B and 1B/3B). The split comes from which positions actually supply the top MI and CI candidates.
- **Market check**: among the top 156 hitters (12 teams × 13 hitter slots), count how many come from each position. Replacement depth is the **greater** of slot demand and that count.
- The replacement player's **points per game** at that depth becomes the position's baseline. UTIL uses the highest baseline of any position.

### 5. Calculate Points Above Replacement
The model is built to be **re-run partway through the season**, not just before Opening Day. Each player is valued over the **games remaining in the window being evaluated**. This snapshot was last updated with 72 games left in the season, so the window is 72 games for hitters, 14 starts for SP and 36 appearances for RP. For hitters:

```
PAR = Points + (N − G) × ReplacementPPG − N × ReplacementPPG      (N = games in the window)
```

When a player is projected for fewer games than the window, the missing games are filled at replacement level, because you'd stream a replacement into his slot. This handles injured or part-time players without throwing them out. Pitchers work the same way against their own windows, with the filled-in games discounted (85% for SP, 95% for RP). Pitcher PAR is then scaled by 0.9 overall, which reflects more pitching depth on the waiver wire.

All of this happens in Power Query (`MasterHitterTable`, `MasterPitcherTable`, which are appended into `StackedTable`). Each player's **ESPN default rank** is matched in with a fuzzy name join, so you can spot players the market under- or over-values.

### 6. Use it on draft day
| Sheet | Purpose |
|---|---|
| **Draft Tracker** | Enter each pick as it happens. The snake order is pre-filled from `Draft Names`. |
| **Draft UX** | The main board. Drafted players show who took them, and open slots fill with the best remaining player by PAR. My notes, targets and injury flags are pulled in next to each player. |
| **Best Available** | Two side-by-side views of the best remaining players at any position (picked from a dropdown). Each shows the **drop-off** in PAR and PPG to the next player, which shows when a position is about to run dry. |
| **Player Notes** | Scouting notes, plus Sleeper / Target / Injury tags. |
| **Positional Tables** | Pivot tables of each position, ranked and grouped into tiers. |

---

## Repository layout

```
2026_Main_Model.xlsx            Main workbook: Power Query pipeline, replacement calcs, draft tools
PowerQuery/
  MainModel_Queries.m           Read-only copy of the workbook's Power Query (M) code, readable on GitHub
ProjectionData/
  ATC_2025_*.csv, ATC_2026_*.csv  ATC hitter and pitcher projections (FanGraphs export)
Resources/
  PositionMapping/              R script that pulls ESPN position eligibility, plus its output
  CompleteGameModeling/         Historical data and regressions for complete games and blown saves
  ESPN_Draft_Rankings_Default.xlsx, ESPNDraftTable.html, ../TestCSVESPN.csv
                                ESPN default rankings, scraped for comparison
  SFBB-Player-ID-Map.xlsx       Local snapshot of the cross-site player ID map
```

## Running it

1. Open `2026_Main_Model.xlsx` in Excel (Microsoft 365. The workbook needs `XLOOKUP` and `FILTER`).
2. For a mid-season update, swap in rest-of-season projections and set the window lengths in the `MasterHitterTable` and `MasterPitcherTable` queries to the games remaining.
3. Power Query reads files from absolute paths. Update them under **Data → Queries & Connections**, or edit the `File.Contents(...)` paths.
4. To refresh position eligibility, run `PositionMappingScript.R` (needs `httr` and `data.table`). Change the season and league ID in the API URL, and the file paths, to match your setup.
5. Choose **Data → Refresh All**, then draft from **Draft UX** and **Best Available**.

## Tools and techniques
- **Power Query (M)**: unpivot/merge/group transformations, fuzzy joins, queries that use each other's output
- **Excel**: dynamic arrays (`FILTER`, `XLOOKUP`), pivot tables, `OFFSET`-driven lookups, data validation, conditional formatting
- **R**: REST API call and JSON parsing (`httr`), reshaping data (`data.table`)
- **Statistics**: multiple linear regression to estimate stats the projections don't include
- **Modeling**: replacement-level valuation, positional scarcity, sharing flex slots across positions

## Possible improvements
- Move the pipeline into Python or R so it's reproducible and doesn't depend on Excel file paths.
- Replace the fixed 0.9 pitcher adjustment and 85%/95% fill-in rates with values backed by data.
- Use projection volatility and skew (`Vol`, `Skew`, already pulled in) for risk-adjusted rankings.

## Data sources
Projections are **ATC** projections from [FanGraphs](https://www.fangraphs.com/projections). Player IDs come from the [Smart Fantasy Baseball Player ID Map](https://www.smartfantasybaseball.com/tools/). Eligibility and default rankings come from ESPN Fantasy. All of these belong to their respective owners and are included here only so the model can run.
