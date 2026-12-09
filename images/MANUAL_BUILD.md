# Rebuilding the Indian Cinema dashboard by hand

A complete, step-by-step guide to recreating this project from the 52 source CSVs
using only Power BI Desktop (plus optional Python for the data prep). Every step
lists what to click, the exact rules/formulas, and the numbers you should see when
you get it right.

> **Two ways to use this guide**
>
> * **Route A – fastest (recommended while learning the report layer).** Run the
>   provided `tools/build_dataset.py` once to produce the clean CSVs in `data/`,
>   then follow steps 7–15 to build the model and the eight pages by hand in Desktop.
> * **Route B – fully manual.** Do the data cleaning in Power Query yourself
>   (sections 6 and 7 give the M patterns and every rule), then carry on with the
>   same model/report steps. Expect 2–4 hours.

---

## Contents

1. [What you are building](#1-what-you-are-building)
2. [Prerequisites and setup](#2-prerequisites-and-setup)
3. [The source data](#3-the-source-data)
4. [Profile before you build](#4-profile-before-you-build)
5. [Design the star schema](#5-design-the-star-schema)
6. [Build the tables (cleaning + derived columns)](#6-build-the-tables-cleaning--derived-columns)
7. [Extract the data and load it into Power BI](#7-extract-the-data-and-load-it-into-power-bi)
8. [Relationships and model settings](#8-relationships-and-model-settings)
9. [The 72 DAX measures](#9-the-72-dax-measures)
10. [The CinemaGold theme](#10-the-cinemagold-theme)
11. [The page frame (header, KPI row, footer)](#11-the-page-frame-header-kpi-row-footer)
12. [Page-by-page build](#12-page-by-page-build)
13. [Formatting standards](#13-formatting-standards)
14. [Validation checklist](#14-validation-checklist)
15. [Troubleshooting](#15-troubleshooting)
16. [What the scripts do (and when to re-run them)](#16-what-the-scripts-do-and-when-to-re-run-them)
17. [Extending the project](#17-extending-the-project)

---

## 1. What you are building

A self-contained Power BI project (`.pbip`) with a star-schema semantic model and
eight report pages:

| # | Page | Answers the question |
|---|---|---|
| 1 | Executive Overview | Headline KPIs, gross trend, industry share, top 10 films, industry scorecard |
| 2 | Industry Deep Dive | Industry × year gross, film counts, YTD-aligned YoY, per-industry scorecard |
| 3 | Box Office & ROI | Budget vs gross scatter, profit and ROI rankings, budget-tier performance |
| 4 | Actors | Top 15 by gross and by film count, actor scorecard |
| 5 | Directors | Top 15 directors, director scorecard (source IDs only) |
| 6 | Release Timing & Runtime | Weekday/season effects, runtime bands, monthly release pattern |
| 7 | OTT & Genre | Platform and genre-code economics |
| 8 | Film Explorer | Every film with year, industry, cast, gross, budget, ROI, IMDb, verdict |

**Target numbers** (all-page totals, no slicer):

| KPI | Value |
|---|---|
| Films | **604** |
| Worldwide gross | **₹79,878.79 Cr** |
| India gross | **₹60,064.10 Cr** |
| Overseas (raw / cleaned) | ₹20,953.07 Cr / **₹19,821.32 Cr** |
| Domestic (derived) | **₹60,057.47 Cr** |
| Total budget | **₹34,653.00 Cr** |
| Total profit | **₹44,874.99 Cr** |
| Hit ratio (corrected) | **60.76 %** (367 / 604) |
| Average ROI | **216.07 %** |
| Weighted ROI | **129.50 %** |
| Average IMDb | **6.44** |
| Profitable films | **529** of 602 with a known budget |

If your model shows these numbers, your cleaning is right.

---

## 2. Prerequisites and setup

| Item | Detail |
|---|---|
| Power BI Desktop | 2024+ build; enable **File → Options → Preview features → Power BI Project (.pbip)** |
| Source data | `D:\Indian_Box_Office_Collection__2014_2024\Source_ Row_files` (52 CSVs) |
| Optional | Python 3.10+ (for the scripts in `tools/`), `jsonschema` only if you run the validator |
| Optional | Tabular Editor 2/3 for faster measure editing |
| Screen | 1280 × 720 canvas per page (Design → Canvas settings → Custom) |

Create this folder layout:

```
IndianCinema/
├─ data/                     clean CSVs (Route A) or your Power Query output
├─ tools/                    scripts + theme
├─ IndianCinema.pbip
├─ IndianCinema.SemanticModel/
└─ IndianCinema.Report/
```

**Desktop options to set now**

1. **File → Options → Data load**: uncheck *Auto date/time for new files*.
   (You will add one proper date table; auto date tables would create hidden
   calendars for every date column.)
2. **Options → Preview features**: PBIP enabled.
3. **Options → Current file → Data load**: leave *Parallel query loading* **off**
   if the option is exposed (see [Troubleshooting](#15-troubleshooting) for why).

---

## 3. The source data

One row per film, 21 columns, UTF-8, one CSV per industry per year
(`Bollywood_2014.csv`, `Tollywood_2019.csv`, … = 5 industries × 11 years, minus gaps
= **52 files**, **604 rows**).

| Column | Type | Notes |
|---|---|---|
| `FilmID` | int | unique per film |
| `Title` | text | some duplicates across years, one typo (`Bãhubali`) |
| `Release_Date` | text | `dd-mm-yyyy` |
| `DirectorID` | int | 101–484, **no names in the source** |
| `Lead_Actor_Actress` | text | one credited lead only |
| `LanguageID` | int | 501 Hindi, 503 Tamil, 505 Telugu, 507 Kannada, 509 Malayalam |
| `Industry` | text | Bollywood / Tollywood / Kollywood / Mollywood / Sandalwood |
| `GenreID` | int | 601–759, **no genre names in the source** |
| `Budget` | decimal | ₹ crore; `0` means unknown for two films |
| `First_Day_Collection_Worldwide` | decimal | ₹ crore |
| `Worldwide_Collection_in_Crores` | decimal | ₹ crore (also called "gross") |
| `Overseas_Collection` | decimal | ₹ crore, unreliable (see below) |
| `India_Gross_Collection` | decimal | ₹ crore |
| `Verdict` | text | 9 values, one misspelling (`Super Hitt`) |
| `IMDb_Rating` | decimal | 1.9–8.8 |
| `Runtime_mins` | int | 105–204 |
| `OTT_Platform` | text | 10 distinct values |
| `Year`, `Month`, `Month_Name`, `Week_Name` | int/text | derived; can be recomputed from the date |

Coverage caveats baked into the data: 2024 stops on **10 Oct**; Sandalwood has no
films in 2015, 2016 and 2020; this is a curated list of ~55 notable films per year,
not the whole market.

---

## 4. Profile before you build

Run these checks before modelling. Each one found a real problem that had to be
handled, and each is reproduced in the model as a flag or a footnote.

| # | Check | How | What we found |
|---|---|---|---|
| 1 | Row count | count rows across all files | 604 |
| 2 | Key uniqueness | distinct `FilmID` vs rows | 604 = 604, unique |
| 3 | Missing values | blank scan on all 21 columns | none |
| 4 | Date parsing | parse `dd-mm-yyyy` | all valid, 2014-01-09 … 2024-10-10 |
| 5 | Verdict spellings | distinct `Verdict` | 9 canonical values + `Super Hitt` (4 rows fixed) |
| 6 | **Overseas = India gross** | `Overseas_Collection = India_Gross_Collection` | 37 films; overseas is duplicated from India → **42 rows adjusted** |
| 7 | India > worldwide | `India_Gross > Worldwide` | 1 film (`Maharaja`) |
| 8 | First day > worldwide | `First_Day > Worldwide` | 1 film (`Maharaja`) → excluded from opening-share metrics |
| 9 | Zero budget | `Budget = 0` | 2 films (`Kesari`, `Manikarnika`) → unknown tier, blank ROI |
| 10 | Duplicate titles | `Title` count > 1 | 4 titles: Baby, Garudan, Jersey, Vikram Vedha → disambiguate with year |
| 11 | Actor typo | distinct names | `amantha Ruth Prabhu` → `Samantha Ruth Prabhu` |
| 12 | Title typo | scan | `Bãhubali` → `Bāhubali` (2 rows) |
| 13 | Weekday skew | `Release_Date` weekday | 423/604 are Fridays; Sat–Sun only 2.8 % |
| 14 | Verdict inflation | hit rate by industry | Mollywood 91.7 % — source inconsistency, footnoted |
| 15 | Partial year | max date | 2024 ends 10 Oct → YTD-aligned YoY needed |

**The overseas rule.** The source sometimes repeats India gross in the overseas
column. A film cannot earn more abroad than it earned outside India, so:

```
OverseasClean = MIN(OverseasRaw, MAX(0, Worldwide − IndiaGross))
DomesticClean = Worldwide − OverseasClean
Worldwide     = Worldwide            (never changed)
```

This moved ₹1,131.75 Cr out of "overseas" and into "domestic". Do not change
`Worldwide`; every total in the report depends on it.

---

## 5. Design the star schema

```
                    dim_date
                       │
dim_industry ────┐     │     ┌──── dim_ott
                 │     │     │
dim_actor ───────┼── fact_movies ──┼──── dim_director
                 │   (604 rows)    │
dim_genre ───────┘     │     └──── dim_verdict
                       │
                 dim_budget_tier

Metrics  (no data — holds the 72 measures + a dummy column)
```

* **Grain:** one row per film.
* **Keys:** natural `FilmID` on the fact; `DateKey` (`yyyymmdd`) for the calendar;
  small surrogate integer keys for the descriptive dimensions.
* **Direction:** all relationships single-direction, many-to-one, from fact to dim.
* **Why static Top-N flags:** "Top 15 actors by gross" must not change when a
  slicer changes the visible films. A dynamic `RANKX` would. The flags are computed
  once over the whole dataset (`Top15ByWW`, `Top15ByFilms`, `Top8ByFilms`,
  `Top10ByWW`, `Top10ByProfit`, `Top10ByROI`, `Bottom10ByROI`) and used as a
  visual-level filter: `[Top15ByWW] = 1`.
* **Keys stay numeric for director and genre.** The source has no names, so labels
  are `Director #<ID>` and `Genre <ID>`; inventing names would fabricate data.

---

## 6. Build the tables (cleaning + derived columns)

Nine tables. If you use Route B, do this in Power Query; if you use Route A, this is
the specification `build_dataset.py` implements (compare its output with your work).

### 6.1 `fact_movies` — 54 columns

**Base columns (from source, renamed):** `FilmID`, `Title`, `ReleaseDate`,
`Budget`, `FirstDayWW`, `Worldwide`, `OverseasRaw`, `IndiaGross`, `IMDb`, `Runtime`,
`Verdict`, `Year`, `Quarter`, `Month`, `MonthName`, `ReleaseWeekday`.

**Keys:** `DateKey`, `IndustryKey`, `OTTKey`, `ActorKey`, `DirectorKey`,
`GenreKey`, `VerdictKey`, `BudgetTierKey`.

**Derived columns — exact rules**

| Column | Rule |
|---|---|
| `FilmLabel` | `Title`, but if the title occurs more than once append ` (year)` |
| `OverseasClean` | `MIN(OverseasRaw, MAX(0, Worldwide − IndiaGross))` |
| `DomesticClean` | `Worldwide − OverseasClean` |
| `Profit` | `Worldwide − Budget` (blank when `Budget ≤ 0`) |
| `ROI` | `(Worldwide − Budget) / Budget` (blank when `Budget ≤ 0`) |
| `ProfitMargin` | `(Worldwide − Budget) / Worldwide` |
| `CollectionMultiple` | `Worldwide / Budget` |
| `BudgetKnown` | `1` if `Budget > 0` else `0` |
| `FirstDayValid` | `1` if `Worldwide > 0` and `FirstDayWW ≤ Worldwide` else `0` |
| `OpeningShare` | `FirstDayWW / Worldwide` when valid, else blank |
| `OverseasShare` | `OverseasClean / Worldwide` |
| `IsHit` | `1` for verdicts Hit, Super Hit, Blockbuster, All Time Blockbuster |
| `SuccessClass` | `Hit` (4 hit verdicts), `Neutral` (Above/Average), `Flop` (Below/Flop/Disaster) |
| `BudgetTier` | `Low (<10 Cr)` / `Mid (10-50 Cr)` / `High (50-150 Cr)` / `Mega (150 Cr+)` / `Unknown` when budget = 0 |
| `ROI_Band` | `Loss` / `0-50%` / `50-100%` / `100-200%` / `200-500%` / `500%+` / `Unknown` |
| `RuntimeBand` | `<120 min` / `120-149 min` / `150-179 min` / `180+ min` |
| `RuntimeBandOrder` | 1–4 (sort helper) |
| `Season` | Winter (Oct–Jan), Spring (Feb–Mar), Summer (Apr–Jun), Monsoon (Jul–Sep) |
| `SeasonOrder` | 1–4 (sort helper) |
| `FlagOverseasFixed` | `1` when `OverseasClean ≠ OverseasRaw` (42 rows) |
| `FlagOpeningAnomaly` | `1` when `FirstDayWW > Worldwide` (1 row) |
| `FlagZeroBudget` | `1` when `Budget ≤ 0` (2 rows) |
| `FlagIndiaGtWW` | `1` when `IndiaGross > Worldwide` (1 row) |
| `RankWW`, `RankIndustryWW`, `RankIMDb` | competition ranks over the whole dataset: ties share a rank and the next rank skips (1, 2, 2, 4) |
| `Top10ByWW`, `Top10ByProfit`, `Top10ByROI`, `Bottom10ByROI` | `1` for the top/bottom ten by that measure (ties broken by `FilmLabel`) |

### 6.2 `dim_date` — 23 columns, 4,018 rows

Generate one row per calendar day from **2014-01-01 to 2024-12-31**:

| Column | Rule |
|---|---|
| `DateKey` | `Year*10000 + Month*100 + Day` (integer, joins the fact) |
| `Date` | date type |
| `Year`, `Quarter`, `QuarterName`, `Month`, `MonthName`, `MonthShort` | calendar attributes |
| `YearMonth`, `YearMonthKey`, `MonthYear` | month labels; sort `MonthName` by `Month` |
| `Day`, `DayOfWeek` (1=Mon), `DayName`, `IsWeekend` | weekday attributes; sort `DayName` by `DayOfWeek` |
| `WeekOfYear` | ISO week |
| `Season` | same four seasons as the fact |
| `FiscalYear`, `FiscalQuarter` | Indian fiscal year (Apr–Mar) |
| `IsCovid` | `1` from 2020-03-01 to 2021-12-31 |
| `IsPartial2024` | `1` for dates after 2024-10-10 |
| `IsYtdWindow` | `1` for every day with (month, day) ≤ (10, 10) |
| `DateLabel` | `dd mmm yyyy` |

### 6.3 Small static dimensions

| Table | Rows | Columns |
|---|---|---|
| `dim_industry` | 5 | `IndustryKey`, `Industry`, `IndustryGroup` (Hindi/South), `Language`, `LanguageID`, `IndustryOrder` |
| `dim_ott` | 10 | `OTTKey`, `OTT_Platform`, `PlatformType` (Global/Regional), `PlatformGroup`, `OTTOrder`, `Top8ByFilms` |
| `dim_verdict` | 9 | `VerdictKey`, `Verdict`, `VerdictOrder` (1 = All Time Blockbuster … 9 = Disaster), `SuccessClass`, `IsHit` |
| `dim_budget_tier` | 5 | `BudgetTierKey`, `BudgetTier`, `TierOrder`, `MinBudget`, `MaxBudget` |

Industry mapping (source IDs are language IDs — keep them):

| Industry | Language | LanguageID | Group |
|---|---|---|---|
| Bollywood | Hindi | 501 | Hindi |
| Kollywood | Tamil | 503 | South |
| Tollywood | Telugu | 505 | South |
| Sandalwood | Kannada | 507 | South |
| Mollywood | Malayalam | 509 | South |

Verdict order and success classes:

| Verdict | Order | Class | Hit |
|---|---|---|---|
| All Time Blockbuster | 1 | Hit | 1 |
| Blockbuster | 2 | Hit | 1 |
| Super Hit | 3 | Hit | 1 |
| Hit | 4 | Hit | 1 |
| Above Average | 5 | Neutral | 0 |
| Average | 6 | Neutral | 0 |
| Below Average | 7 | Flop | 0 |
| Flop | 8 | Flop | 0 |
| Disaster | 9 | Flop | 0 |

> The corrected hit ratio counts all four hit verdicts (**60.76 %**). Counting only
> `Hit` + `Blockbuster` gives the source's misleading **43.38 %**.

### 6.4 `dim_actor` (182), `dim_director` (384), `dim_genre` (159)

Group the fact by the natural key and derive:

| Column | Rule |
|---|---|
| `ActorKey` / `DirectorKey` / `GenreKey` | surrogate, 1…n in alphabetical/numeric order |
| `ActorName`, `DirectorID` + `DirectorLabel`, `GenreID` + `GenreLabel` | descriptive; labels are `Director #ID`, `Genre <ID>` |
| `DebutYear` / `FirstYear` | min release year |
| `LastYear` | max release year |
| `FilmCount` | row count for that member |
| `PrimaryIndustry` | most frequent industry (ties broken alphabetically) |
| `CareerTier` | `Single film` if 1 film; else hit rate ≥ 60 % → `Tier 1`, ≥ 40 % → `Tier 2`, else `Tier 3` |
| `Top15ByWW` | 1 for the 15 members with the highest summed worldwide gross |
| `Top15ByFilms` | 1 for the 15 with the highest film count |

`dim_genre` uses the same pattern (`Top15ByWW`, `Top15ByFilms`);
`dim_ott` uses `Top8ByFilms` (8 platforms cover ~90 % of films).

> `CareerTier` is descriptive only. Because it is a column on the dimension it stays
> fixed when slicers change the visible films — which is what a scorecard wants.

### 6.5 `Metrics` — measures-only table

Create a table with a single hidden `Dummy` integer column and one row
(`= #table(type table [Dummy = Int64.Type], {{1}})`) and put every measure there.
It gives the model a tidy home for measures and keeps `fact_movies` purely data.

---

## 7. Extract the data and load it into Power BI

This is the part people skip, and it is the part that decides whether every number
later is right. There are two supported routes; both end with the same ten tables in
the model.

| | Route A — prepared CSVs | Route B — Power Query from source |
|---|---|---|
| Starting point | the nine typed CSVs in `data/` | the 52 raw annual CSVs |
| Work | import + verify types | folder combine + full ETL |
| Best for | getting to the report quickly, or checking your own ETL against a known-good one | learning the pipeline end to end |
| Time | ~10 minutes | ~1–2 hours |

Whichever route you use, do the housekeeping in **7.3.6** (hide keys, sort columns,
mark the date table, disable auto date/time) before you build a single visual.

### 7.1 What "extraction" means here

* **52 files, one per year/segment**, in
  `D:\Indian_Box_Office_Collection__2014_2024\Source_ Row_files`.
* **604 film rows** in total, **21 columns**, one header row per file.
* Encoding **UTF-8** (some files carry a BOM, so import as `65001`).
* `Release_Date` is **`dd-mm-yyyy` text**, not a date — it must be parsed, and a
  locale-aware parse is required or `03-04-2019` (3 April) is read as 4 March.
* Numeric columns are plain decimals; `Runtime_mins` and the three IDs are integers.
* `Verdict`, `Lead_Actor_Actress` and `Title` contain the known dirty values listed
  in section 6.

### 7.2 Route A — import the nine prepared CSVs

The `data/` folder holds nine files produced by `tools/build_dataset.py`. They are
already typed and cleaned, so this is a pure import.

| File | Rows | Grain |
|---|---|---|
| `fact_movies.csv` | 604 | one row per film |
| `dim_date.csv` | 4,018 | one row per calendar day, 2014-01-01 → 2024-12-31 |
| `dim_actor.csv` | 182 | one row per lead actor/actress |
| `dim_director.csv` | 384 | one row per source DirectorID |
| `dim_genre.csv` | 159 | one row per source GenreID |
| `dim_ott.csv` | 10 | one row per platform |
| `dim_verdict.csv` | 9 | one row per canonical verdict |
| `dim_industry.csv` | 5 | one row per industry |
| `dim_budget_tier.csv` | 5 | one row per budget band |

Repeat these clicks for each file:

1. **Home → Get data → Text/CSV**.
2. In the file dialog paste the full path, e.g.
   `D:\IndianCinema\data\fact_movies.csv`, and click **Open**.
3. In the preview dialog set:
   * **File origin** = `65001: Unicode (UTF-8)`
   * **Delimiter** = `Comma`
   * **Data Type Detection** = `Based on first 200 rows`
   Check the preview grid looks like a table, then click **Transform Data** (not
   *Load* — you want to see the steps once).
4. The Power Query Editor opens. In **Query Settings → Name** rename the query to
   the table name (`fact_movies`, `dim_date`, …).
5. Look at **Applied Steps**. You should see exactly:
   `Source` → `Promoted Headers` → `Changed Type`. Click the gear beside
   **Changed Type** and confirm each column's type matches **7.3.3** (keys and counts
   `Whole Number`, money/ratios `Decimal Number`, text `Text`, `Date` as `Date`).
6. **Home → Close & Apply**. Desktop loads the table.

Repeat for all nine. After the last one you should have ten tables (the nine plus
the measure-only `Metrics`, which Route A builds in section 9).

> If a numeric column arrives as text (a stray space or a `₹`), select the column →
> **Transform → Data Type → Decimal Number**, then **Transform → Format → Trim** and
> **Clean** before retyping it.

### 7.3 Route B — extract and transform the 52 source files

This builds the same model from raw files. Work through the sub-steps in order; each
one is a set of clicks plus the M that the clicks generate.

#### 7.3.1 Combine the folder (one query, 52 files)

1. **Home → Get data → More… → File → Folder → Connect**.
2. **Folder path** = `D:\Indian_Box_Office_Collection__2014_2024\Source_ Row_files`
   → **OK**.
3. The preview lists `Content`, `Name`, `Extension`, `Date accessed`, … → click
   **Transform Data**.
4. Rename the query to **`FactSource`** (Query Settings → Name).

The combine is three added steps. The M for the whole query:

```m
let
    Source        = Folder.Files("D:\Indian_Box_Office_Collection__2014_2024\Source_ Row_files"),
    CsvOnly       = Table.SelectRows(Source, each [Extension] = ".csv"),
    AddedData     = Table.AddColumn(CsvOnly, "Data", each
                        Csv.Document([Content], [Delimiter = ",", Encoding = 65001,
                                                  QuoteStyle = QuoteStyle.Csv])),
    AddedRows     = Table.AddColumn(AddedData, "Rows", each
                        Table.PromoteHeaders([Data], [PromoteAllScalars = true])),
    Combined      = Table.Combine(AddedRows[Rows])
in
    Combined
```

* `CsvOnly` drops any stray non-CSV file.
* `AddedData` parses each file's bytes with the right delimiter/encoding.
* `AddedRows` promotes the first row of each file to headers.
* `Combined` stacks all 52 two-dimensional tables into one 604-row table. Because
  every file has the same 21 header names, the columns line up.

Check the row count in the status bar: **604 rows**.

#### 7.3.2 The Applied Steps you should end with

Power Query records every action; the left **Applied Steps** list is your audit
trail. A faithful rebuild looks like this (names are the defaults Desktop gives,
renamed only where noted):

| # | Step | How it is produced | Effect |
|---|---|---|---|
| 1 | `Source` | folder connector | lists the 52 files |
| 2 | `CsvOnly` | **Filter rows** on `[Extension]` equals `.csv` | 52 files only |
| 3 | `AddedData` | **Add Column → Custom Column** (`Csv.Document`) | one nested table per file |
| 4 | `AddedRows` | **Add Column → Custom Column** (`Table.PromoteHeaders`) | headers promoted |
| 5 | `Combined` | **Home → Combine → Combine Files** equivalent (`Table.Combine`) | 604 × 21 |
| 6 | `ChangedType` | **Transform → Data Type** per column | dates are dates, numbers are numbers |
| 7 | `TrimmedText` | select text columns → **Transform → Format → Trim** | removes stray spaces |
| 8 | `ReplacedVerdict` | **Transform → Replace Values** (see 7.3.4) | `Super Hitt` → `Super Hit` |
| 9 | `FixedActor` | **Transform → Replace Values** | `amantha…` → `Samantha…` |
| 10 | `FixedTitle` | **Transform → Replace Values** (Replace Text) | `Bãhubali` → `Bāhubali` |
| 11 | `AddedOverseasClean` | **Add Column → Custom Column** | `MIN(Overseas_Collection, MAX(0, WW − India))` |
| 12 | `AddedDomesticClean` | Custom Column | `WW − OverseasClean` |
| 13 | `AddedProfit` | Custom Column | `WW − Budget`, blank if budget ≤ 0 |
| 14 | `AddedROI` | Custom Column | `(WW − Budget) / Budget`, blank if budget ≤ 0 |
| 15 | `AddedMargin` | Custom Column | `(WW − Budget) / WW` |
| 16 | `AddedMultiple` | Custom Column | `WW / Budget` |
| 17 | `AddedBudgetKnown` | Custom Column | `1` if budget > 0 else `0` |
| 18 | `AddedFirstDayValid` | Custom Column | `1` if `FirstDay ≤ WW`, else `0` |
| 19 | `AddedOpeningShare` | Custom Column | `FirstDay / WW` when valid |
| 20 | `AddedOverseasShare` | Custom Column | `OverseasClean / WW` |
| 21 | `AddedIsHit` | Custom Column | `1` for the four hit verdicts |
| 22 | `AddedSuccessClass` | Custom Column | `Hit` / `Neutral` / `Flop` |
| 23 | `AddedBudgetTier` | Custom Column (`if … then … else`) | five bands |
| 24 | `AddedROIBand` | Custom Column | seven bands |
| 25 | `AddedRuntimeBand` | Custom Column | four bands |
| 26 | `AddedRuntimeOrder` | Custom Column | 1–4 sort helper |
| 27 | `AddedSeason` | Custom Column on `Month` | Winter/Spring/Summer/Monsoon |
| 28 | `AddedSeasonOrder` | Custom Column | 1–4 sort helper |
| 29 | `AddedWeekday` | **Add Column → Date → Day → Name of Day** | `Friday`, … |
| 30 | `AddedFlags` | four Custom Columns | overseas/opening/zero-budget/India>WW |
| 31 | `AddedFilmLabel` | Custom Column + merge of title counts | disambiguates 4 duplicate titles |
| 32 | `AddedKeys` | Custom Columns + merges to dimensions | `DateKey`, `IndustryKey`, … |
| 33 | `RenamedColumns` | double-click each header | model names (`Worldwide`, `IndiaGross`, …) |
| 34 | `ReorderedColumns` | drag headers / **Transform → Move** | 54-column order |
| 35 | `RemovedColumns` | **Home → Choose Columns → Choose Columns** | drops `Content`, `Name`, `Extension`, … |

You do **not** have to reproduce rank columns (`RankWW`, `RankIndustryWW`,
`RankIMDb`) in Power Query. They are precomputed in the shipped CSVs and no visual
depends on them; if you want them by hand, the reliable way is a DAX calculated
column (section 9 shows the measure equivalents) or sort + **Add Index Column** in a
referenced query and adjust for ties.

#### 7.3.3 Column types to set

Select the column, then **Transform → Data Type** (or click the icon left of the
header). Getting this table right prevents a whole class of refresh and relationship
errors.

| Source column | Type in Power Query | Notes |
|---|---|---|
| `FilmID` | Whole Number | unique, 1…604 |
| `Title` | Text | dirty `Bãhubali` fixed in 7.3.4 |
| `Release_Date` | **Date** | parse `dd-MM-yyyy`, locale **English (United Kingdom)** |
| `DirectorID` | Whole Number | keep the source ID, never invent a name |
| `Lead_Actor_Actress` | Text | one dirty value fixed in 7.3.4 |
| `LanguageID` | Whole Number | 501/503/505/507/509 |
| `Industry` | Text | Bollywood / Tollywood / Kollywood / Mollywood / Sandalwood |
| `GenreID` | Whole Number | no source name mapping |
| `Budget` | Decimal Number | `0` means unknown |
| `First_Day_Collection_Worldwide` | Decimal Number | crore |
| `Worldwide_Collection_in_Crores` | Decimal Number | crore |
| `Overseas_Collection` | Decimal Number | raw, sometimes = India gross |
| `India_Gross_Collection` | Decimal Number | crore |
| `Verdict` | Text | canonicalised in 7.3.4 |
| `IMDb_Rating` | Decimal Number | 1.9–8.8 |
| `Runtime_mins` | Whole Number | 105–204 |
| `OTT_Platform` | Text | 10 values |
| `Year` | Whole Number | source copy; the model uses the date-derived year |
| `Month` | Whole Number | source copy; model derives from date |
| `Month_Name` | Text | source copy; model derives |
| `Week_Name` | Text | source copy; model derives |

> **Date parse that actually works.** Right-click the `Release_Date` column header →
> **Change Type → Using Locale…** → **Data type** `Date`, **Locale** `English (United
> Kingdom)` → OK. A plain type change on a US/`.NET` locale can silently swap day and
> month. After parsing, spot-check a few rows: `04-03-2019` must show as 4 March.

#### 7.3.4 The cleaning edits (click paths)

**Canonical verdicts.** Select `Verdict` → **Transform → Format → Trim** and
**Capitalize Each Word** → **Transform → Replace Values**:
`Super Hitt` → `Super Hit`. (The script also accepts `superhit`; add it as a second
replace if your data has it.) The nine legal values are All Time Blockbuster,
Blockbuster, Super Hit, Hit, Above Average, Average, Below Average, Flop, Disaster.

**Actor name.** Select `Lead_Actor_Actress` → **Transform → Replace Values** →
`amantha Ruth Prabhu` → `Samantha Ruth Prabhu` (match whole contents).

**Title.** Select `Title` → **Transform → Replace Values** → *Replace Text* (not
whole cell) → `Bãhubali` → `Bāhubali`. There are two Bāhubali films; the diacritic
fix keeps their labels stable.

**Derived columns.** **Add Column → Custom Column** for each rule. The M you type
inside the dialog:

```m
// OverseasClean
Number.Min([Overseas_Collection],
           Number.Max(0, [Worldwide_Collection_in_Crores] - [India_Gross_Collection]))

// DomesticClean
[Worldwide_Collection_in_Crores] - [OverseasClean]

// Profit
if [Budget] > 0 then [Worldwide_Collection_in_Crores] - [Budget] else null

// ROI
if [Budget] > 0 then
    ([Worldwide_Collection_in_Crores] - [Budget]) / [Budget]
else null

// ProfitMargin
if [Worldwide_Collection_in_Crores] > 0 then
    ([Worldwide_Collection_in_Crores] - [Budget]) / [Worldwide_Collection_in_Crores]
else null

// CollectionMultiple
if [Budget] > 0 then [Worldwide_Collection_in_Crores] / [Budget] else null

// BudgetKnown
if [Budget] > 0 then 1 else 0

// FirstDayValid
if [Worldwide_Collection_in_Crores] > 0
   and [First_Day_Collection_Worldwide] <= [Worldwide_Collection_in_Crores]
then 1 else 0

// OpeningShare
if [FirstDayValid] = 1
then [First_Day_Collection_Worldwide] / [Worldwide_Collection_in_Crores]
else null

// OverseasShare
if [Worldwide_Collection_in_Crores] > 0
then [OverseasClean] / [Worldwide_Collection_in_Crores] else null

// IsHit
if [Verdict] = "Hit" or [Verdict] = "Super Hit"
   or [Verdict] = "Blockbuster" or [Verdict] = "All Time Blockbuster"
then 1 else 0

// SuccessClass
if [IsHit] = 1 then "Hit"
else if [Verdict] = "Above Average" or [Verdict] = "Average" then "Neutral"
else "Flop"

// BudgetTier
if [Budget] <= 0 then "Unknown"
else if [Budget] < 10 then "Low (<10 Cr)"
else if [Budget] < 50 then "Mid (10-50 Cr)"
else if [Budget] < 150 then "High (50-150 Cr)"
else "Mega (150 Cr+)"

// ROI_Band
if [ROI] = null then "Unknown"
else if [ROI] < 0 then "Loss"
else if [ROI] < 0.5 then "0-50%"
else if [ROI] < 1.0 then "50-100%"
else if [ROI] < 2.0 then "100-200%"
else if [ROI] < 5.0 then "200-500%"
else "500%+"

// RuntimeBand
if [Runtime_mins] < 120 then "<120 min"
else if [Runtime_mins] < 150 then "120-149 min"
else if [Runtime_mins] < 180 then "150-179 min"
else "180+ min"

// RuntimeBandOrder  (same if-chain, returning 1/2/3/4)

// Season
if List.Contains({10,11,12,1}, [Month]) then "Winter"
else if List.Contains({2,3}, [Month]) then "Spring"
else if List.Contains({4,5,6}, [Month]) then "Summer"
else "Monsoon"

// SeasonOrder  (Winter 1, Spring 2, Summer 3, Monsoon 4)

// Weekday
Date.DayOfWeekName([Release_Date])

// FlagOverseasFixed
if Number.Abs([OverseasClean] - [Overseas_Collection]) > 0.01 then 1 else 0
```

The four other flags follow the same pattern: `FlagOpeningAnomaly` = 1 when
`FirstDay > Worldwide`, `FlagZeroBudget` = 1 when `Budget <= 0`, `FlagIndiaGtWW` = 1
when `IndiaGross > Worldwide`.

**Duplicate titles.** `FilmLabel` is the title, with ` (year)` appended when the
title occurs more than once. In Power Query: reference the combined query, **Group
By** `Title` with **Count Rows** → merge that count back on `Title` → add a custom
column:

```m
if [TitleCount] > 1
then [Title] & " (" & Text.From(Date.Year([Release_Date])) & ")"
else [Title]
```

**Keys.** `DateKey` is `Date.Year([Release_Date]) * 10000 + Date.Month(...) * 100 +
Date.Day(...)`. The dimension keys are the row numbers of each dimension (1…n) except
actor/director/genre, which use the natural key (`ActorKey` = index of the distinct
name, `DirectorKey` = `DirectorID`, `GenreKey` = `GenreID`). Create them in the
dimension queries first (7.3.5), then **Home → Merge Queries** the fact to each
dimension on its descriptive column and expand the key.

#### 7.3.5 Build the eight dimensions

Dimensions are made from the fact with **Reference** (right-click the fact query →
**Reference**) so they refresh with it. For a distinct list use **Home → Remove
Rows → Remove Duplicates**; for aggregates use **Home → Group By**.

**`dim_industry` (5 rows)** — reference the fact; **Choose Columns** → keep
`Industry`; **Remove Duplicates**; **Add Column → Index Column → From 1** named
`IndustryKey`; add `IndustryGroup` (`Bollywood` → `Hindi`, the other four → `South`),
`Language`, `LanguageID`, and `IndustryOrder`.

**`dim_ott` (10 rows)** — keep `OTT_Platform`, remove duplicates, add `OTTKey`
(index), `PlatformType` (Netflix/Prime Video/Disney+ Hotstar/Apple TV+ → `Global`,
the rest → `Regional`), `OTTOrder`, and `Top8ByFilms`.

**`dim_verdict` (9 rows)** — the cleanest way is **Home → Enter Data** and type the
nine rows by hand, because a distinct list from the fact is incomplete if a verdict
has no film that year. Columns: `VerdictKey`, `Verdict`, `VerdictOrder` (1–9),
`SuccessClass`, `IsHit`.

**`dim_budget_tier` (5 rows)** — **Enter Data**: `BudgetTierKey`, `BudgetTier`,
`TierOrder` (1–5, `Unknown` last).

**`dim_genre` (159 rows)** — keep `GenreID`, remove duplicates, add `GenreKey` =
`GenreID`, `GenreLabel` = `"Genre " & Text.From([GenreID])`, `GenreOrder` = `GenreID`.

**`dim_actor` (182 rows)** — keep `Lead_Actor_Actress`, `Industry`, `Year`,
`Worldwide_Collection_in_Crores`, `IsHit`. **Group By** (Home → Group By → Basic):

| Group by | New column | Operation | Column |
|---|---|---|---|
| `Lead_Actor_Actress` | `Films` | Count Rows | — |
| `Lead_Actor_Actress` | `DebutYear` | Minimum | `Year` |
| `Lead_Actor_Actress` | `LastYear` | Maximum | `Year` |
| `Lead_Actor_Actress` | `ActorWW` | Sum | `Worldwide_Collection_in_Crores` |
| `Lead_Actor_Actress` | `Hits` | Sum | `IsHit` |

Then rename `Lead_Actor_Actress` → `ActorName`, add `ActorKey` (index from 1),
`CareerTier`:

```m
if [Films] <= 1 then "Single film"
else if [Hits] / [Films] >= 0.60 then "Tier 1"
else if [Hits] / [Films] >= 0.40 then "Tier 2"
else "Tier 3"
```

`PrimaryIndustry` is the most frequent industry per actor — Group By
`Lead_Actor_Actress` + `Industry` with Count Rows, sort descending by count, then
**Group By** the actor again taking **All Rows → First** on the industry. Finally
`Top15ByWW` / `Top15ByFilms`: sort by `ActorWW` desc → **Add Index** → flag
`<= 15`; repeat sorted by `Films`. Delete the temporary `ActorWW`/`Hits` if you do
not want them in the model (the measures recompute them).

**`dim_director` (384 rows)** — identical Group By on `DirectorID`, plus a label
`"Director #" & Text.From([DirectorID])` as `DirectorLabel`. `DirectorID` is the
source identifier; do not attach invented names.

**`dim_date` (4,018 rows)** — two options.

*In Power Query* (**Home → Enter Data** or a blank query):

```m
let
    Start  = #date(2014, 1, 1),
    Days   = Number.From(#date(2024, 12, 31)) - Number.From(Start) + 1,
    Dates  = List.Dates(Start, Days, #duration(1, 0, 0, 0)),
    Table0 = Table.FromList(Dates, Splitter.SplitByNothing(), {"Date"}),
    Typed  = Table.TransformColumnTypes(Table0, {{"Date", type date}}),
    Added  = Table.AddColumn(Typed, "DateKey", each
                 Date.Year([Date]) * 10000 + Date.Month([Date]) * 100 + Date.Day([Date]),
                 Int64.Type)
in
    Added
```

Then add `Year`, `Quarter`, `QuarterName`, `Month`, `MonthName`, `MonthShort`,
`YearMonth`, `YearMonthKey`, `MonthYear`, `Day`, `DayOfWeek`, `DayName`,
`IsWeekend`, `WeekOfYear`, `Season`, `FiscalYear`, `FiscalQuarter`, `IsCovid`,
`IsPartial2024`, `IsYtdWindow`, `DateLabel` with **Add Column → Date** and **Custom
Column**. `IsYtdWindow` is `1` when the month/day is ≤ 10 October:

```m
if Date.Month([Date]) * 100 + Date.Day([Date]) <= 1010 then 1 else 0
```

*Or in DAX* (Modeling → New Table) — the same result, and what section 6.2 lists:

```dax
dim_date =
ADDCOLUMNS (
    CALENDAR ( DATE ( 2014, 1, 1 ), DATE ( 2024, 12, 31 ) ),
    "DateKey",      YEAR ( [Date] ) * 10000 + MONTH ( [Date] ) * 100 + DAY ( [Date] ),
    "Year",         YEAR ( [Date] ),
    "Quarter",      QUARTER ( [Date] ),
    "QuarterName",  "Q" & QUARTER ( [Date] ),
    "Month",        MONTH ( [Date] ),
    "MonthName",    FORMAT ( [Date], "MMMM" ),
    "MonthShort",   FORMAT ( [Date], "MMM" ),
    "YearMonthKey", YEAR ( [Date] ) * 100 + MONTH ( [Date] ),
    "DayName",      FORMAT ( [Date], "dddd" ),
    "DayOfWeek",    WEEKDAY ( [Date], 2 ),
    "IsWeekend",    IF ( WEEKDAY ( [Date], 2 ) >= 6, 1, 0 ),
    "IsCovid",      IF ( [Date] >= DATE ( 2020, 3, 1 ) && [Date] <= DATE ( 2021, 12, 31 ), 1, 0 ),
    "IsPartial2024", IF ( [Date] > DATE ( 2024, 10, 10 ), 1, 0 ),
    "IsYtdWindow",  IF ( FORMAT ( [Date], "MMDD" ) <= "1010", 1, 0 )
)
```

#### 7.3.6 Load settings and model hygiene

Do these once, before visuals:

1. **Home → Close & Apply**.
2. **Model view → hide every `*Key` column** (right-click → **Hide in report view**).
   Keys are joins, not fields.
3. **Sort by column** (select the column → **Column tools → Sort by column**):
   `MonthName`→`Month`, `DayName`→`DayOfWeek`, `Industry`→`IndustryOrder`,
   `BudgetTier`→`TierOrder`, `Verdict`→`VerdictOrder`, `Season`→`SeasonOrder`,
   `RuntimeBand`→`RuntimeBandOrder`, `OTT_Platform`→`OTTOrder`.
4. **Mark as date table**: Table view → `dim_date` → **Table tools → Mark as date
   table** → `Date`.
5. **File → Options and settings → Options → Current File → Data load** → untick
   **Auto date/time** (it creates hidden date tables you do not want).
6. **Formatting**: set `* Cr` measures to `#,##0.0" Cr"`, ratios that are stored as
   fractions to `0.0%`, counts to `#,##0`, IMDb to `0.00`, runtime to `0" min"`,
   multiples to `0.00"x"`. (The model stores ROI as a fraction; the measures format
   it, so do not double-format.)
7. **Refresh hygiene**: if a refresh fails with *"queries are blocked … cyclic
   reference"*, untick **Enable parallel loading of tables**
   (Options → Current File → Data Load). This project ships with
   `"parallelQueryLoading": false` for exactly that reason.
8. **Portability**: the partitions hard-code `D:\IndianCinema\data\…`. To move the
   project, either keep the folder in place or add a **parameter**
   (`Home → Manage Parameters → New Parameter`, name `DataFolder`, type Text) and
   replace the path prefix in each `Csv.Document` call with `DataFolder`.

#### 7.3.7 Verify the load before you format anything

| Check | Expected |
|---|---|
| `fact_movies` row count | 604 |
| `dim_date` row count | 4,018 |
| `dim_actor` / `dim_director` / `dim_genre` | 182 / 384 / 159 |
| `dim_industry` / `dim_ott` / `dim_verdict` / `dim_budget_tier` | 5 / 10 / 9 / 5 |
| Sum of `Worldwide` | ₹79,878.79 Cr |
| Sum of `IndiaGross` | ₹60,064.10 Cr |
| Distinct `ReleaseDate` years | 2014–2024 |
| Rows with `Budget ≤ 0` | 2 (Kesari, Manikarnika) |
| Rows with `FlagOverseasFixed = 1` | 42 |
| Rows with `FlagOpeningAnomaly = 1` | 1 (Maharaja) |

If any of these is off, fix the type/parse step before building measures. A wrong
date parse typically shows up as a 2013 or 2025 year and a slightly wrong film count
per year.

---

## 8. Relationships and model settings

Create eight **many-to-one, single-direction** relationships (fact → dimension):

| From `fact_movies` | To | Cardinality |
|---|---|---|
| `DateKey` | `dim_date[DateKey]` | *:1 |
| `IndustryKey` | `dim_industry[IndustryKey]` | *:1 |
| `OTTKey` | `dim_ott[OTTKey]` | *:1 |
| `ActorKey` | `dim_actor[ActorKey]` | *:1 |
| `DirectorKey` | `dim_director[DirectorKey]` | *:1 |
| `GenreKey` | `dim_genre[GenreKey]` | *:1 |
| `VerdictKey` | `dim_verdict[VerdictKey]` | *:1 |
| `BudgetTierKey` | `dim_budget_tier[BudgetTierKey]` | *:1 |

Rules that matter:

* Never make a relationship bi-directional "to make filters work". The model is
  clean precisely because filters flow fact → dim only.
* `Metrics` has **no** relationships (it has a single dummy row).
* In **Model view → Manage relationships**, confirm `Cross filter direction =
  Single` and `Assume referential integrity = Off`.

---

## 9. The 72 DAX measures

Put all of them on `Metrics`, organised into eight **display folders** (Measure
tools → Properties → Display folder). Format strings are shown in the last column;
use **Measure tools → Format** to set them.

Conventions: use `DIVIDE` (never `/`), never hard-code a year, and keep the
measures filter-aware so the two header slicers drive everything.

### 01 Core (14)

| Measure | Expression | Format |
|---|---|---|
| `Films` | `COUNTROWS ( fact_movies )` | `#,##0` |
| `Worldwide Cr` | `SUM ( fact_movies[Worldwide] )` | `"₹"\ #,0.00;#,0.00\ -"₹";"₹"\ #,0.00` |
| `India Gross Cr` | `SUM ( fact_movies[IndiaGross] )` | `#,##0.0" Cr"` |
| `Overseas Cr` | `SUM ( fact_movies[OverseasClean] )` | `#,##0.0" Cr"` |
| `Domestic Cr` | `SUM ( fact_movies[DomesticClean] )` | `#,##0.0" Cr"` |
| `Budget Cr` | `SUM ( fact_movies[Budget] )` | `#,##0.0" Cr"` |
| `Profit Cr` | `SUM ( fact_movies[Profit] )` | `#,##0.0" Cr"` |
| `Avg Worldwide` | `DIVIDE ( [Worldwide Cr], [Films] )` | `#,##0.0" Cr"` |
| `Budget Known Films` | `CALCULATE ( [Films], fact_movies[BudgetKnown] = 1 )` | `#,##0` |
| `Avg Budget` | `DIVIDE ( [Budget Cr], [Budget Known Films] )` | `#,##0.0" Cr"` |
| `Avg IMDb` | `AVERAGE ( fact_movies[IMDb] )` | `0.00` |
| `Avg Runtime` | `AVERAGE ( fact_movies[Runtime] )` | `0" min"` |
| `Max Runtime` | `MAX ( fact_movies[Runtime] )` | `0" min"` |
| `Films per Year` | `DIVIDE ( [Films], DISTINCTCOUNT ( fact_movies[Year] ) )` | `0.0` |

> `Worldwide Cr` is the only measure with a full currency pattern. In the format
> box that is one string: `"₹"\ #,0.00;#,0.00\ -"₹";"₹"\ #,0.00` — positive values
> print `₹79,878.79`, negative values print `1,234.00 -₹`, and zero prints `₹0.00`.
> The backslash before the space is what keeps the space visible to the formatter.
> Every other crore measure deliberately uses the shorter `#,##0.0" Cr"` so table
> columns stay narrow; the unit is stated in the visual title or column header.

### 02 Success (15)

| Measure | Expression | Format |
|---|---|---|
| `Hits` | `SUM ( fact_movies[IsHit] )` | `#,##0` |
| `Hit Ratio %` | `DIVIDE ( [Hits], [Films] )` | `0.0%` |
| `Legacy Hits` | `CALCULATE ( [Films], fact_movies[Verdict] IN { "Hit", "Blockbuster" } )` | `#,##0` |
| `Legacy Hit Ratio %` | `DIVIDE ( [Legacy Hits], [Films] )` | `0.0%` |
| `Blockbusters` | `CALCULATE ( [Films], fact_movies[Verdict] IN { "Blockbuster", "All Time Blockbuster" } )` | `#,##0` |
| `All Time Blockbusters` | `CALCULATE ( [Films], fact_movies[Verdict] = "All Time Blockbuster" )` | `#,##0` |
| `Flops` | `CALCULATE ( [Films], fact_movies[SuccessClass] = "Flop" )` | `#,##0` |
| `Flop Ratio %` | `DIVIDE ( [Flops], [Films] )` | `0.0%` |
| `Profitable Films` | `COUNTROWS ( FILTER ( fact_movies, NOT ISBLANK ( fact_movies[Profit] ) && fact_movies[Profit] >= 0 ) )` | `#,##0` |
| `Loss Films` | `COUNTROWS ( FILTER ( fact_movies, NOT ISBLANK ( fact_movies[Profit] ) && fact_movies[Profit] < 0 ) )` | `#,##0` |
| `Profitable Share %` | `DIVIDE ( [Profitable Films], [Profitable Films] + [Loss Films] )` | `0.0%` |
| `Avg ROI %` | `AVERAGE ( fact_movies[ROI] )` | `0.0%` |
| `Weighted ROI %` | `DIVIDE ( [Profit Cr], [Budget Cr] )` | `0.0%` |
| `Avg Multiple` | `AVERAGE ( fact_movies[CollectionMultiple] )` | `0.00"x"` |
| `Avg Profit` | `DIVIDE ( [Profit Cr], [Profitable Films] + [Loss Films] )` | `#,##0.0" Cr"` |

### 03 Box Office (9)

| Measure | Expression | Format |
|---|---|---|
| `Opening Day Cr` | `SUM ( fact_movies[FirstDayWW] )` | `#,##0.0" Cr"` |
| `Opening Share %` | `DIVIDE ( SUMX ( FILTER ( fact_movies, fact_movies[FirstDayValid] = 1 ), fact_movies[FirstDayWW] ), SUMX ( FILTER ( fact_movies, fact_movies[FirstDayValid] = 1 ), fact_movies[Worldwide] ) )` | `0.0%` |
| `Overseas Share %` | `DIVIDE ( [Overseas Cr], [Worldwide Cr] )` | `0.0%` |
| `Domestic Share %` | `DIVIDE ( [Domestic Cr], [Worldwide Cr] )` | `0.0%` |
| `India Share %` | `DIVIDE ( [India Gross Cr], [Worldwide Cr] )` | `0.0%` |
| `Overseas Films` | `CALCULATE ( [Films], fact_movies[OverseasClean] > 0 )` | `#,##0` |
| `Overseas Adjusted Films` | `CALCULATE ( [Films], fact_movies[FlagOverseasFixed] = 1 )` | `#,##0` |
| `Opening Anomalies` | `CALCULATE ( [Films], fact_movies[FlagOpeningAnomaly] = 1 )` | `#,##0` |
| `Zero Budget Films` | `CALCULATE ( [Films], fact_movies[FlagZeroBudget] = 1 )` | `#,##0` |

### 04 Trends (8)

| Measure | Expression | Format |
|---|---|---|
| `Latest Year` | `MAX ( dim_date[Year] )` | `0` |
| `Prior Year WW` | `VAR y = MAX ( dim_date[Year] ) RETURN CALCULATE ( [Worldwide Cr], ALL ( dim_date ), dim_date[Year] = y - 1 )` | `#,##0.0" Cr"` |
| `YoY Growth %` | `DIVIDE ( [Worldwide Cr] - [Prior Year WW], [Prior Year WW] )` | `0.0%` |
| `YTD Window WW` | `CALCULATE ( [Worldwide Cr], dim_date[IsYtdWindow] = 1 )` | `#,##0.0" Cr"` |
| `Prior YTD WW` | `VAR y = MAX ( dim_date[Year] ) RETURN CALCULATE ( [Worldwide Cr], ALL ( dim_date ), dim_date[Year] = y - 1, dim_date[IsYtdWindow] = 1 )` | `#,##0.0" Cr"` |
| `YTD YoY Growth %` | `DIVIDE ( [YTD Window WW] - [Prior YTD WW], [Prior YTD WW] )` | `0.0%` |
| `Covid Films` | `CALCULATE ( [Films], dim_date[IsCovid] = 1 )` | `#,##0` |
| `Covid Share %` | `DIVIDE ( [Covid Films], [Films] )` | `0.0%` |

### 05 Industry (4)

| Measure | Expression | Format |
|---|---|---|
| `South Share %` | `DIVIDE ( CALCULATE ( [Worldwide Cr], dim_industry[IndustryGroup] = "South" ), [Worldwide Cr] )` | `0.0%` |
| `Bollywood Share %` | `DIVIDE ( CALCULATE ( [Worldwide Cr], dim_industry[Industry] = "Bollywood" ), [Worldwide Cr] )` | `0.0%` |
| `Industry Rank` | `RANKX ( ALL ( dim_industry[Industry] ), [Worldwide Cr], , DESC, Dense )` | `0` |
| `Best Industry WW` | `MAXX ( ALL ( dim_industry[Industry] ), [Worldwide Cr] )` | `#,##0.0" Cr"` |

### 06 Talent (12)

| Measure | Expression | Format |
|---|---|---|
| `Actors` | `DISTINCTCOUNT ( fact_movies[ActorKey] )` | `#,##0` |
| `Directors` | `DISTINCTCOUNT ( fact_movies[DirectorKey] )` | `#,##0` |
| `Genres` | `DISTINCTCOUNT ( fact_movies[GenreKey] )` | `#,##0` |
| `Platforms` | `DISTINCTCOUNT ( fact_movies[OTTKey] )` | `#,##0` |
| `Top Actor WW` | `MAXX ( ALL ( dim_actor[ActorName] ), [Worldwide Cr] )` | `#,##0.0" Cr"` |
| `Top Director WW` | `MAXX ( ALL ( dim_director[DirectorLabel] ), [Worldwide Cr] )` | `#,##0.0" Cr"` |
| `Best Film WW` | `MAXX ( VALUES ( fact_movies[FilmLabel] ), [Worldwide Cr] )` | `#,##0.0" Cr"` |
| `Top Film` | `VAR t = TOPN ( 1, VALUES ( fact_movies[FilmLabel] ), [Worldwide Cr], DESC ) RETURN CONCATENATEX ( t, fact_movies[FilmLabel], ", " )` | Text |
| `Actor Rank` | `RANKX ( ALL ( dim_actor[ActorName] ), [Worldwide Cr], , DESC, Dense )` | `0` |
| `Director Rank` | `RANKX ( ALL ( dim_director[DirectorLabel] ), [Worldwide Cr], , DESC, Dense )` | `0` |
| `Actor Film Span` | `MAX ( dim_actor[LastYear] ) - MIN ( dim_actor[DebutYear] ) + 1` | `0" yrs"` |
| `Actor Films per Year` | `DIVIDE ( [Films], DISTINCTCOUNT ( fact_movies[Year] ) )` | `0.00` |

### 07 Timing (6)

| Measure | Expression | Format |
|---|---|---|
| `Weekend Films` | `CALCULATE ( [Films], fact_movies[ReleaseWeekday] IN { "Saturday", "Sunday" } )` | `#,##0` |
| `Weekend Share %` | `DIVIDE ( [Weekend Films], [Films] )` | `0.0%` |
| `Friday Films` | `CALCULATE ( [Films], fact_movies[ReleaseWeekday] = "Friday" )` | `#,##0` |
| `Friday Share %` | `DIVIDE ( [Friday Films], [Films] )` | `0.0%` |
| `Long Films` | `CALCULATE ( [Films], fact_movies[RuntimeBand] = "180+ min" )` | `#,##0` |
| `Long Film Share %` | `DIVIDE ( [Long Films], [Films] )` | `0.0%` |

### 08 Content (4)

| Measure | Expression | Format |
|---|---|---|
| `Platform Share %` | `DIVIDE ( [Worldwide Cr], CALCULATE ( [Worldwide Cr], ALLSELECTED ( dim_ott[OTT_Platform] ) ) )` | `0.0%` |
| `Genre Share %` | `DIVIDE ( [Worldwide Cr], CALCULATE ( [Worldwide Cr], ALLSELECTED ( dim_genre[GenreLabel] ) ) )` | `0.0%` |
| `Top Genre WW` | `MAXX ( ALL ( dim_genre[GenreLabel] ), [Worldwide Cr] )` | `#,##0.0" Cr"` |
| `Genre Rank` | `RANKX ( ALL ( dim_genre[GenreLabel] ), [Worldwide Cr], , DESC, Dense )` | `0` |

> Two measures worth understanding because they encode data decisions:
> `Opening Share %` filters to `FirstDayValid = 1` (drops the one film whose
> opening day exceeds its lifetime gross), and `Weighted ROI %` is portfolio
> profit ÷ portfolio budget — always lower than the average film ROI because it is
> not distorted by tiny-budget hits.

---

## 10. The CinemaGold theme

Create `theme.json`, paste the JSON below, then **View → Themes → Browse for
themes**. Name it `CinemaGold` (Desktop stores it as `CinemaGold-<hash>.json`).

> For a pixel-exact match, load the shipped `tools/theme_cinemagold.json` directly
> (it is the full 283-line file with every axis, legend, grid and table default).
> The block below is a condensed but valid version — the same palette and the same
> decisions, short enough to read and understand section by section.

```json
{
  "name": "CinemaGold",
  "dataColors": ["#E8C36A", "#5FD1C0", "#FF9B6A", "#6FA8FF", "#C08BFF",
                 "#7BE495", "#F26D6D", "#D9B382"],
  "background": "#0B0F16",
  "secondaryBackground": "#141A24",
  "foreground": "#F3F6FB",
  "foregroundNeutralSecondary": "#93A1B5",
  "foregroundNeutralTertiary": "#6B7A90",
  "tableAccent": "#E8C36A",
  "good": "#5FD1C0",
  "neutral": "#E8C36A",
  "bad": "#F26D6D",
  "textClasses": {
    "label":  { "fontFace": "Segoe UI", "fontSize": 10, "color": "#93A1B5" },
    "callout":{ "fontFace": "Segoe UI Semibold", "fontSize": 34, "color": "#F3F6FB" },
    "title":  { "fontFace": "Segoe UI Semibold", "fontSize": 12, "color": "#F3F6FB" },
    "header": { "fontFace": "Segoe UI Semibold", "fontSize": 11, "color": "#F3F6FB" }
  },
  "visualStyles": {
    "*": { "*": {
      "background":  [{ "show": true, "color": { "solid": { "color": "#141A24" } }, "transparency": 0 }],
      "border":      [{ "show": true, "color": { "solid": { "color": "#26303F" } }, "radius": 10 }],
      "visualHeader":[{ "show": false }],
      "title":       [{ "show": false }],
      "categoryAxis":[{ "show": true, "labelColor": { "solid": { "color": "#93A1B5" } }, "fontSize": 9,
                        "gridlineShow": false, "showAxisTitle": false }],
      "valueAxis":   [{ "show": true, "labelColor": { "solid": { "color": "#93A1B5" } }, "fontSize": 9,
                        "gridlineColor": { "solid": { "color": "#1E2736" } }, "gridlineShow": true,
                        "showAxisTitle": false }],
      "legend":      [{ "show": true, "position": "TopCenter", "labelColor": { "solid": { "color": "#93A1B5" } },
                        "fontSize": 9, "showTitle": false }],
      "labels":      [{ "show": false, "color": { "solid": { "color": "#F3F6FB" } }, "fontSize": 9 }]
    }},
    "cardVisual": { "*": {
      "value": [{ "fontFamily": "Segoe UI Semibold", "fontSize": 30, "bold": true }],
      "label": [{ "show": false }],
      "background": [{ "show": false }], "border": [{ "show": false }],
      "fillCustom": [{ "show": false }]
    }},
    "lineChart":  { "*": { "lineStyles": [{ "strokeWidth": 2, "lineStyle": "solid", "smoothLine": true }] }},
    "donutChart": { "*": {
      "legend": [{ "position": "Right", "labelColor": { "solid": { "color": "#93A1B5" } }, "fontSize": 9 }],
      "labels": [{ "show": false }]
    }},
    "clusteredBarChart":   { "*": { "labels": [{ "show": true, "fontSize": 8 }] }},
    "clusteredColumnChart":{ "*": { "labels": [{ "show": false }] }},
    "tableEx": { "*": {
      "columnHeaders": [{ "fontColor": { "solid": { "color": "#93A1B5" } },
                          "backColor":  { "solid": { "color": "#171E29" } },
                          "fontSize": 9, "bold": true, "wordWrap": false }],
      "values": [{ "fontColor": { "solid": { "color": "#E6ECF5" } },
                   "backColorPrimary":   { "solid": { "color": "#141A24" } },
                   "backColorSecondary": { "solid": { "color": "#161D28" } },
                   "fontSize": 9 }],
      "grid": [{ "gridVertical": false, "gridHorizontal": true,
                 "gridHorizontalColor": { "solid": { "color": "#1E2736" } }, "rowPadding": 2 }]
    }},
    "slicer": { "*": {
      "header": [{ "show": true, "fontColor": { "solid": { "color": "#93A1B5" } }, "textSize": 9, "bold": true }],
      "items":  [{ "fontColor": { "solid": { "color": "#E6ECF5" } }, "textSize": 10 }]
    }},
    "shape":   { "*": { "background": [{ "show": false }], "border": [{ "show": false }] }},
    "textbox": { "*": { "background": [{ "show": false }], "border": [{ "show": false }] }}
  }
}
```

**Palette used by the pages** (keep these names consistent):

| Token | Hex | Used for |
|---|---|---|
| Canvas | `#0B0F16` | page background |
| Panel | `#141A24` | visual backgrounds |
| Hairline | `#26303F` | borders, divider |
| Text | `#F3F6FB` | values, titles |
| Muted | `#93A1B5` | axis labels, subtitles, KPI labels |
| Dim | `#6B7A90` | footnotes, right-hand notes |
| Gold | `#E8C36A` | gross / primary series |
| Teal | `#5FD1C0` | India / profit / hit ratio |
| Coral | `#FF9B6A` | IMDb / long films |
| Periwinkle | `#6FA8FF` | budget |
| Violet | `#C08BFF` | extra series |
| Green | `#7BE495` | profitable share |

---

## 11. The page frame (header, KPI row, footer)

Every page is **1280 × 720**, *Fit to page*, background `#0B0F16`. Reuse this exact
frame (coordinates in px, y grows downward):

```
  24 ┌──────────────────────────────────────────────────────────┐ 980 ┌──────────┐1180┌────┐
     │ PAGE TITLE  20pt semibold, 24,8, 700x30                   │     │INDUSTRY  │    │YEAR│
     │ subtitle 9pt muted, 24,39, 480x18     note 9pt dim right, 520,39, 440x18 │    │    │
  74 ├──────────────────────────────────────────────────────────────────────────┴────┴────┤
     │ KPI 24,88  296x84 │ 336,88 │ 648,88 │ 960,88 │
 188 ├───────────────────┴────────┴────────┴────────┤
     │ row 1: two visuals, height 236–300            │
 440/├───────────────────────────────────────────────┤
 500 │ row 2: two visuals, height 196–256            │
 702 └─ footer 8pt dim, 24,702, 1232x14 ─────────────┘
```

| Element | Position | Formatting |
|---|---|---|
| Title textbox | 24, 8, 700×30 | 20 px Segoe UI Semibold, `#F3F6FB`, ALL CAPS |
| Subtitle textbox | 24, 39, 480×18 | 9 pt, `#93A1B5` |
| Note textbox | 520, 39, 440×18 | 9 pt, `#6B7A90`, right-aligned |
| Divider shape | 24, 74, 1232×1 | fill `#1E2736`, no border |
| Industry slicer | 980, 10, 190×56 | dropdown, header `INDUSTRY`, sync group `IndustrySync` |
| Year slicer | 1180, 10, 76×56 | dropdown, header `YEAR`, sync group `YearSync` |
| KPI tile | x = 24 / 336 / 648 / 960, y 88 | `cardVisual`, 296×84, panel `#141A24`, border `#26303F` radius 10, value 30 pt semibold, label 8 pt muted uppercase |
| Footer | 24, 702, 1232×14 | 8 pt, `#6B7A90` |

**Sync the slicers across all pages:** select the slicer → **View → Sync slicers →
Sync** every page, and **Advanced → Group name** `IndustrySync` / `YearSync`.
Also tick **Visible** so the slicers appear everywhere.

KPI tile details: `cardVisual` (new card), field = the measure, **Callout value**
30 pt Segoe UI Semibold, **Label** on, 8 pt bold `#93A1B5`, **Background**
`#141A24` 0 % transparency, **Border** `#26303F` radius 10, padding top 10 / bottom 8 / left 14 / right 12.
Colour the callout value per page (table in section 12).

---

## 12. Page-by-page build

Common to all pages: the frame from section 11, the footer text given per page.
"Row 1" = y 188; "Row 2" = y 440 (or 500 where the row-1 visuals are 300 tall).
Every position below is in the 1280 × 720 canvas and can be typed exactly in
**Format visual → General → Properties → Position**.

### Choosing the visual type

| Visual | Used for | Pages | Why this type |
|---|---|---|---|
| `cardVisual` (new card) | one headline KPI | all | big number, tiny label, no chart junk |
| `lineChart` | a measure over time | 1 | shows direction; a bar per year would imply discrete buckets |
| `donutChart` | part-to-whole with 5 slices | 1, 2 | five industries fit; more slices would need a bar |
| `columnChart` (stacked) | year × industry composition | 2 | stacking shows both the yearly total and the mix |
| `clusteredColumnChart` | ordered categorical comparison | 2, 6 | a few short categories (years, months, runtime bands) |
| `clusteredBarChart` | ranking with long labels | 1, 3, 4, 5, 6, 7 | horizontal bars keep film/actor names readable |
| `scatterChart` | correlation of two measures | 3 | budget vs gross is a relationship, not a ranking |
| `tableEx` | precise multi-column read | all | scorecards and detail lists need exact values |
| `slicer` (dropdown) | cross-page filter | all | one control, synced everywhere |
| `textbox` / `shape` | page frame and section rules | all | no data, pure layout |

Two rules of thumb that shaped these choices: **rank with bars, compare with
columns, relate with scatter, and read with a table.** If a visual needs more than
about 12 categories, it is a table or a ranking bar, never a pie.

### The generic "add a visual" recipe

Every visual on every page is built with the same nine clicks; only the type,
fields and numbers change.

1. **Click an empty part of the canvas.** The Visualizations pane shows the types.
2. **Pick the type** in the Visualizations pane (or type its name in *Build visual*).
   A blank placeholder appears on the canvas.
3. **Drag the fields into the wells** shown under *Build visual*:
   * category / axis → **X axis** or **Category**
   * the measure → **Y axis** or **Values**
   * the split → **Legend** or **Series**
   * the row identity → **Details** (scatter only)
   Drag from the Data pane, not from another visual.
4. **Check the aggregation.** The well must contain a *measure* (a calculator icon,
   e.g. `Worldwide Cr`), not a raw column with *Sum of*. If you dragged a column,
   remove it and drag the measure from the `Metrics` table instead.
5. **Add the visual-level filter** (only for the Top-N and ranking visuals): drag the
   flag column (`Top10ByWW`, `Top15ByFilms`, `Bottom10ByROI`, …) into the **Filters**
   pane → Filter type **Basic filtering** → tick `1`. Never type a Top-N filter by
   measure; the flag columns are stable under slicers.
6. **Set the sort**: with the visual selected, **More options (…) → Sort axis →
   Sort descending** (or *Sort by → the measure*), then choose the sort field.
7. **Format it**: click the **paintbrush (Format visual)** icon, then work down the
   sections in section 13 (Visual → General → Title → Background → Border → …).
8. **Type the title** in **Format → General → Title → Text** and turn the automatic
   subtitle on or off as required.
9. **Place it exactly**: **Format → General → Properties** → set X, Y, Width,
   Height from the page table, and set **Tab order** in the Selection pane.

> Rename visuals as you go (Selection pane → double-click) so the later copy/format
> pass is readable: `p1 line gross`, `p1 donut industry`, etc. The generated project
> uses deterministic names, but you do not have to.

### Page 1 — Executive Overview

KPIs: `Worldwide Cr` (gold) · `India Gross Cr` (teal) · `Films` (white) ·
`Hit Ratio %` (coral). Labels: WORLDWIDE GROSS / INDIA GROSS / FILMS TRACKED /
HIT RATIO (CORRECTED).

**Build order:** frame (§11) → 4 KPI cards → line chart → donut → top-10 bar with
`Top10ByWW = 1` → industry scorecard table → footer.

| Visual | Position | Fields | Format / notes |
|---|---|---|---|
| Line chart "Worldwide Gross by Year · ₹ Cr" | 24,188, 616×236 | Axis `dim_date[Year]`, Values `Worldwide Cr` | smooth line, 2 px, no markers |
| Donut "Industry Share of Worldwide Gross" | 656,188, 600×236 | Legend `dim_industry[Industry]`, Values `Worldwide Cr` | legend right; **turn off the centre value** |
| Bar "Top 10 Films by Worldwide Gross · ₹ Cr" | 24,440, 616×256 | Axis `fact_movies[FilmLabel]`, Values `Worldwide Cr`, visual filter `Top10ByWW = 1` | sort by `Worldwide Cr` desc, data labels on |
| Table "Industry Scorecard" | 656,440, 600×256 | `Industry`, `Films`, `Worldwide Cr`, `India Gross Cr`, `Hit Ratio %`, `Avg ROI %` | sort by `Worldwide Cr` desc |

Footer: *Source: 52 curated annual CSV files · hit ratio counts Hit, Super Hit,
Blockbuster and All Time Blockbuster (legacy 43.4 % vs corrected 60.8 %) · gross
values nominal*

### Page 2 — Industry Deep Dive

KPIs: `Worldwide Cr` (gold, TOTAL GROSS) · `South Share %` (teal) ·
`Avg Worldwide` (periwinkle) · `Avg IMDb` (coral).

**Build order:** frame → 4 KPI cards → stacked column → film-count donut → industry
scorecard → YTD YoY column → footer.

| Visual | Position | Fields | Format / notes |
|---|---|---|---|
| Stacked column "Worldwide Gross by Year and Industry · ₹ Cr" | 24,188, 816×236 | Axis `dim_date[Year]`, Legend `dim_industry[Industry]`, Values `Worldwide Cr` | stacked column, legend top |
| Donut "Film Count by Industry" | 856,188, 400×236 | Legend `dim_industry[Industry]`, Values `Films` | centre value off |
| Table "Industry Scorecard" | 24,440, 616×256 | `Industry`, `Films`, `Worldwide Cr`, `Avg Worldwide`, `Hit Ratio %`, `Weighted ROI %` | sort `Worldwide Cr` desc |
| Column "YTD-Aligned YoY Growth · Jan–Oct · %" | 656,440, 600×256 | Axis `dim_date[Year]`, Values `YTD YoY Growth %` | data labels on |

The YoY visual must use `YTD YoY Growth %`, never `YoY Growth %` — 2024 is a
partial year and would otherwise show a fake collapse.

Footer: *South = Tamil + Telugu + Malayalam + Kannada · Mollywood verdict mix is
inflated in the source (91.7 % hit rate)*

### Page 3 — Box Office & ROI

KPIs: `Budget Cr` (periwinkle) · `Profit Cr` (teal) · `Weighted ROI %` (gold) ·
`Profitable Share %` (green).

**Build order:** frame → 4 KPI cards → scatter (`BudgetKnown = 1`) → top-profit bar
(`Top10ByProfit = 1`) → compact bottom-10 ROI table (`Bottom10ByROI = 1`, sort
ascending) → budget-tier table → footer.

| Visual | Position | Fields | Format / notes |
|---|---|---|---|
| Scatter "Budget vs Worldwide Gross · ₹ Cr" | 24,188, 616×300 | Details `fact_movies[FilmLabel]`, X `Budget Cr`, Y `Worldwide Cr`, visual filter `BudgetKnown = 1` | axis titles on, small markers |
| Bar "Top 10 Films by Profit · ₹ Cr" | 656,188, 600×300 | Axis `FilmLabel`, Values `Profit Cr`, filter `Top10ByProfit = 1` | sort desc, labels on |
| Table "Bottom 10 Films by ROI · %" | 24,500, 616×196 | `FilmLabel`, `Budget Cr`, `Worldwide Cr`, `Avg ROI %`, `Verdict`; filter `Bottom10ByROI = 1` | sort `Avg ROI %` ascending; compact: 8 pt, row padding 0 |
| Table "ROI by Budget Tier" | 656,500, 600×196 | `BudgetTier`, `Films`, `Budget Cr`, `Profit Cr`, `Weighted ROI %`, `Avg Multiple` | sort by `BudgetTier` (uses `TierOrder`) |

Footer: *Profit = worldwide gross − budget · weighted ROI = portfolio profit ÷
portfolio budget*

### Page 4 — Actors

KPIs: `Actors` (white) · `Top Actor WW` (gold) · `Avg Worldwide` (periwinkle) ·
`Hit Ratio %` (teal).

**Build order:** frame → 4 KPI cards → top-15 by gross (`Top15ByWW = 1`) → top-15
by film count (`Top15ByFilms = 1`) → actor scorecard across the full width → footer.

| Visual | Position | Fields | Format / notes |
|---|---|---|---|
| Bar "Top 15 Actors by Worldwide Gross · ₹ Cr" | 24,188, 616×300 | Axis `dim_actor[ActorName]`, Values `Worldwide Cr`, filter `Top15ByWW = 1` | sort desc, labels on |
| Bar "Top 15 Actors by Film Count" | 656,188, 600×300 | Axis `ActorName`, Values `Films`, filter `Top15ByFilms = 1` | sort desc, labels on |
| Table "Actor Scorecard" | 24,500, 1232×196 | `ActorName`, `Films`, `Worldwide Cr`, `Hit Ratio %`, `Avg Worldwide`, `Avg ROI %`, `CareerTier`, `PrimaryIndustry`, `Top Film` | sort `Worldwide Cr` desc |

Footer: *Career tier is descriptive only (hit rate bands) · rankings respond to the
header slicers*

### Page 5 — Directors

KPIs: `Directors` (white) · `Top Director WW` (gold) · `Avg Worldwide`
(periwinkle) · `Hit Ratio %` (teal).

**Build order:** frame → 4 KPI cards → top-15 by gross (`dim_director[Top15ByWW] = 1`)
→ top-15 by film count (`dim_director[Top15ByFilms] = 1`) → director scorecard →
footer.

Same two top-15 bars as Actors, but the axis is `dim_director[DirectorLabel]` and
the filters are `dim_director[Top15ByWW]` / `[Top15ByFilms]`. Scorecard columns:
`DirectorLabel`, `DirectorID`, `Films`, `Worldwide Cr`, `Hit Ratio %`,
`Avg Worldwide`, `Avg ROI %`, `CareerTier`, `Top Film`.

Footer: *DirectorID is the original source identifier · no fabricated names were
introduced*

### Page 6 — Release Timing & Runtime

KPIs: `Opening Share %` (gold) · `Weekend Share %` (teal, label **SAT-SUN
RELEASES**) · `Avg Runtime` (periwinkle) · `Long Film Share %` (coral).

**Build order:** frame → 4 KPI cards → films-by-month column → weekday bar → runtime
band column → season scorecard → footer.

| Visual | Position | Fields | Format / notes |
|---|---|---|---|
| Column "Films Released by Month" | 24,188, 616×236 | Axis `dim_date[MonthName]`, Values `Films` | labels on; `MonthName` sorted by `Month` |
| Bar "Average Worldwide Gross by Release Weekday · ₹ Cr" | 656,188, 600×236 | Axis `fact_movies[ReleaseWeekday]`, Values `Avg Worldwide` | sort desc |
| Column "Average Worldwide Gross by Runtime Band · ₹ Cr" | 24,440, 616×256 | Axis `fact_movies[RuntimeBand]`, Values `Avg Worldwide` | labels on; band order 1–4 |
| Table "Season Scorecard" | 656,440, 600×256 | `Season`, `Films`, `Worldwide Cr`, `Avg Worldwide`, `Hit Ratio %`, `Avg IMDb` | `Season` sorted by `SeasonOrder` |

Footer: *Opening share uses only films where first-day gross ≤ worldwide gross
(1 anomaly excluded) · 70 % of releases are Fridays, so Sat-Sun share is low by
construction*

### Page 7 — OTT & Genre

KPIs: `Platforms` (white) · `Genres` (periwinkle) · `Avg Worldwide` (gold) ·
`Avg IMDb` (teal).

**Build order:** frame → 4 KPI cards → platform bar (`Top8ByFilms = 1`) → top-15
genre bar (`Top15ByWW = 1`) → platform scorecard → genre scorecard → footer.

| Visual | Position | Fields | Format / notes |
|---|---|---|---|
| Bar "Films by Streaming Platform" | 24,188, 616×236 | Axis `dim_ott[OTT_Platform]`, Values `Films`, filter `Top8ByFilms = 1` | sort desc, labels on |
| Bar "Top 15 Genres by Worldwide Gross · ₹ Cr" | 656,188, 600×236 | Axis `dim_genre[GenreLabel]`, Values `Worldwide Cr`, filter `Top15ByWW = 1` | sort desc, labels on |
| Table "Platform Scorecard" | 24,440, 616×256 | `OTT_Platform`, `PlatformType`, `Films`, `Worldwide Cr`, `Avg Worldwide`, `Avg IMDb` | sort `Films` desc |
| Table "Genre Scorecard" | 656,440, 600×256 | `GenreLabel`, `Films`, `Worldwide Cr`, `Avg Worldwide`, `Hit Ratio %`, `Avg IMDb` | sort `Worldwide Cr` desc |

Footer: *GenreID has no source name mapping · labels are Genre <ID> to avoid
invented categories*

### Page 8 — Film Explorer

KPIs: `Films` (white, FILMS IN VIEW) · `Worldwide Cr` (gold) · `Avg IMDb` (teal) ·
`Hit Ratio %` (coral).

**Build order:** frame → 4 KPI cards → one wide detail table → footer. This page is
deliberately a single visual: it is the "look up any film" page, and every other
visual would compete with the table.

| Visual | Position | Fields |
|---|---|---|
| Table "Film Detail" | 24,188, 1232×508 | `FilmLabel`, `dim_date[Year]`, `Industry`, `ActorName`, `DirectorLabel`, `GenreLabel`, `Verdict`, `Budget Cr`, `Worldwide Cr`, `India Gross Cr`, `Overseas Cr`, `Avg IMDb`, `Avg Runtime`, `Avg ROI %` — sort `Worldwide Cr` desc |

Footer: *Budget of 0 means unknown in the source (Kesari, Manikarnika) · ROI blank
for those films*

---

## 13. Formatting standards

Apply these consistently; they are what make eight pages feel like one product.
Everything below is reached through the **paintbrush (Format visual)** icon, then the
named section in the Format pane. Values are the ones the generated project uses, so
if your numbers match the tables in section 12, your look will match too.

> The whole look is also in the theme (section 10). Apply the theme first
> (**View → Themes → Browse for themes** → `CinemaGold-*.json`); the per-visual
> settings below are the overrides the theme cannot express (positions, titles,
> filters, the donut centre switch).

### 13.1 Canvas and page

| Setting | Where | Value |
|---|---|---|
| Page size | **Format page → Canvas settings → Type** | Custom, **1280 × 720** |
| Page background | **Format page → Canvas background** | colour `#0B0F16`, transparency 0 % |
| Page scaling | **View → Page view → Fit to page** | on |
| Wallpaper | off | the dark canvas is the background |

Every page uses the same frame (section 11): title 24,8,700×30; subtitle 24,39,480×18;
note 520,39,440×18 right-aligned; divider 24,74,1232×1; two slicers top-right.

### 13.2 KPI card (`cardVisual`)

Select the card → **Format visual → Visual**:

| Section | Property | Value |
|---|---|---|
| Callout value | Font family | Segoe UI Semibold |
| Callout value | Font size | **30** |
| Callout value | Bold | on |
| Callout value | Colour | per page: gold `#E8C36A`, teal `#5FD1C0`, white `#F3F6FB`, coral `#FF9B6A`, periwinkle `#6FA8FF`, green `#7BE495` |
| Callout value | Horizontal alignment | Left |
| Label | Show | on |
| Label | Text | the uppercase label (WORLDWIDE GROSS, …) |
| Label | Font size | **8**, bold, colour `#93A1B5` |
| Background | Show | on, colour `#141A24`, transparency 0 % |
| Border | Show | on, colour `#26303F`, width 1, radius **10** |
| Padding | Custom | top **10**, bottom **8**, left **14**, right **12** |
| Title | Show | off |

Position the four tiles at y 88, x = **24 / 336 / 648 / 960**, each **296 × 84**
(312 px pitch). Keep the labels in caps; sentence case breaks the row rhythm.

### 13.3 Headers, subtitle, footer, divider

These are **textboxes** and one **shape**, not data visuals.

| Element | Type | Format path | Value |
|---|---|---|---|
| Page title | Textbox | text run | 20 px, Segoe UI Semibold, `#F3F6FB`, ALL CAPS |
| Subtitle | Textbox | text run | 9 px, Segoe UI, `#93A1B5` |
| Page note | Textbox | text run, right align | 9 px, `#6B7A90` |
| Footer | Textbox | text run | 8 px, `#6B7A90` |
| Divider | Shape → rectangle | Fill / Outline | fill `#1E2736`, outline off, radius 0, height 1 |

Turn the textbox container chrome off on all four (**Format → General → Effects →
Background/Border = off**) so only the text shows.

### 13.4 Title and legend (shared by every chart)

| Section | Property | Value |
|---|---|---|
| General → Title | Show | on |
| General → Title | Text | the exact string from section 12 (include the unit: `· ₹ Cr`, `· %`) |
| General → Title | Font | Segoe UI Semibold, **11 pt**, bold, `#F3F6FB` |
| General → Title | Alignment | Left |
| General → Title | Subtitle | leave on for fields the title does not name; off where the title already says it |
| Legend | Show | on **only** when more than one series is encoded |
| Legend | Position | `Top center` (default); `Right` for the two donuts |
| Legend | Font | 9 pt, `#93A1B5` |
| Background / Border | Show | off (the dark canvas shows through) |

Never leave a legend for a single-measure bar: it repeats the title. Put the measure
in the title instead.

### 13.5 Line chart

Used on page 1 only (`Worldwide Gross by Year`).

* **Format → Visual → Lines**: stroke width **2 px**; smooth **on**; markers **off**
  (a 604-film annual total does not need 11 dots).
* **X axis**: show, font 8 pt `#93A1B5`, no title.
* **Y axis**: show, font 8 pt `#93A1B5`, no title, start at 0.
* **Data labels**: off (11 points would crowd the line).
* Sort the axis by `Year` ascending (it is numeric, so this is automatic).

### 13.6 Bar, column and stacked column

Used for rankings (horizontal bars) and ordered comparisons (vertical columns).

* **Bars / columns**: colour from the theme; for a single measure the default series
  colour is fine. Add a second colour only to separate series.
* **Data labels**: on, **8 pt**, `#F3F6FB`, displayed outside the end for bars.
* **X axis** (for bars) and **Y axis** (for columns): 8 pt `#93A1B5`, gridlines off
  or very faint, no axis title (the visual title carries the unit).
* **Legend**: only on the stacked column (industry series), position top.
* **Sort**: rankings descending by the plotted measure; month/runtime bands by their
  order column (`Month`, `RuntimeBandOrder`), never alphabetically.
* **Stacked column**: **Format → Visual → Columns → Spacing** ~20 %; keep the same
  industry colour across pages (the theme fixes the order).

Long labels: horizontal bars are the only chart type that survives 10–15 film or
actor names in a 236–300 px tile. Do not switch a ranking to a vertical column.

### 13.7 Donut

Used twice: industry share (page 1) and film count by industry (page 2).

* **Legend**: on, position **Right**, 9 pt `#93A1B5`.
* **Detail labels**: off — the legend plus ring is enough.
* **Centre value**: **off**. Format → Visual → **Center value → Show = Off**.
  The Aug-2026 card renders a total in the ring hole by default; at 236 px the value
  clips to `7…`, so it must be switched off explicitly.
* **Rotation**: start angle 0; keep slice order by `Worldwide Cr`/`Films` descending.
* Slice colours come from the theme; do not recolour per page.

### 13.8 Scatter

Used once: budget vs worldwide gross (page 3).

* **Category (Details)**: `fact_movies[FilmLabel]`; **X** `Budget Cr`, **Y**
  `Worldwide Cr`.
* **Markers**: small (default), theme colour, transparency ~20 % so overlaps read.
* **Category axis**: show, title **`Budget (Cr)`** (exact text).
* **Value axis**: show, title **`Worldwide (Cr)`** (exact text).
* **Legend**: off (one series).
* **Data labels**: off.
* Filter to `BudgetKnown = 1` so the two zero-budget films do not sit on the Y axis.

The scatter is the only visual allowed to show axis titles. Elsewhere they waste the
236 px of height.

### 13.9 Table (`tableEx`)

Used for every scorecard and the film detail page. The exact object values:

| Section | Property | Value |
|---|---|---|
| Column headers | Background | `#171E29` |
| Column headers | Font colour | `#93A1B5`, **bold** |
| Column headers | Auto-size / grow to fit | on / on |
| Column headers | Word wrap | off |
| Values | Font colour | `#E6ECF5` |
| Values | Primary rows background | `#141A24` |
| Values | Secondary rows background | `#161D28` |
| Grid | Vertical gridlines | off |
| Grid | Horizontal gridlines | on, `#1E2736` |
| Totals | Show | **off** |
| General → Style presets | — | **None** (so the values above win) |
| General → Title | — | section 13.4 |

Default sort is the main measure descending. Exceptions: Bottom-10 ROI sorts
**ascending** (worst first) and the budget-tier table sorts by `TierOrder`.

**Compact table** (the 196 px Bottom-10): the same as above plus
**Column headers → Text size 8**, **Values → Text size 8**, **Grid → Row padding 0**.
That fits ten rows in the tile; at the default 9 pt with padding only about seven
show.

Set number formats on the *measure*, not the visual: `#,##0.0" Cr"`, `0.0%`, `#,##0`,
`0.00`, `0" min"`, `0.00"x"`.

### 13.10 Slicers

Two per page, synced (`IndustrySync`, `YearSync`).

* **Format → Visual → Slicer settings → Options → Style**: **Dropdown**.
* **Header**: show, text `INDUSTRY` / `YEAR`, 9 pt bold `#93A1B5`, background
  `#141A24`.
* **Values**: 10 pt `#E6ECF5`, background `#141A24`.
* **Format → General → Title**: off (the header is the label).
* **View → Sync slicers**: tick **Sync** and **Visible** on all eight pages;
  **Advanced → Group name** `IndustrySync` / `YearSync`.

### 13.11 Shapes and textboxes

* Section panels (if you add any): rectangle, fill `#141A24`, outline `#26303F`,
  radius 12.
* Dividers: rectangle, fill `#1E2736`, outline off, radius 0, height 1.
* Textboxes: container background/border/effects all off; only the text run is
  visible. Keep title/subtitle/note/footer on the exact x/y from section 11 so the
  frame is identical on every page.

### 13.12 Apply the theme and copy a visual

**Theme.** **View → Themes → Browse for themes** → `CinemaGold-*.json`. This sets
the palette (gold `#E8C36A`, teal `#5FD1C0`, coral `#FF9B6A`, periwinkle `#6FA8FF`,
violet `#C08BFF`, green `#7BE495`, red `#F26D6D`), the dark page, fonts and the
default visual styling. Re-apply it after any Desktop update that resets the theme.

**Copy a visual** instead of rebuilding it:

1. Click the finished visual.
2. **Ctrl+C**, click the target page, **Ctrl+V**.
3. With the copy selected, change only the section-12 differences: title, axis
   field, measure, filter flag, position.
4. Use **Format painter** for style-only copies, and **Selection pane → Align /
   Distribute** to line up a row.

This is how the eight pages were actually assembled: one card style, one bar style,
one table style, then fields swapped.

### 13.13 Consistency rules (the short version)

* Visual header off everywhere; the theme does it, confirm per visual.
* Titles 11 pt semibold white and always include the unit.
* Legend only for multi-series; data labels 8 pt white on bars/columns, off on
  lines/scatters.
* Axis titles only on the scatter.
* Tables: header `#171E29`, alternating `#141A24`/`#161D28`, horizontal grid only
  `#1E2736`, totals off.
* Donuts: legend right, no data labels, centre value off.
* Ranking charts: accept the scrollbar for 15 items; for a 10-item list in 196 px use
  the compact table, not a bar chart of long film titles.
* Number formats live on measures: ₹ crore 1 dp, counts whole, percentages 1 dp,
  IMDb 2 dp, runtime `0" min"`, multiples `0.00"x"`.
* Every page ends with one 8 pt footnote naming the source and that page's caveat.

---

## 14. Validation checklist

Build these checks before you call it done. Expected values assume no slicer
selection.

### Model checks

| Check | Expected |
|---|---|
| `dim_date` rows | 4,018 (2014-01-01 → 2024-12-31) |
| `fact_movies` rows / distinct `FilmID` | 604 / 604 |
| `dim_actor` / `dim_director` / `dim_genre` rows | 182 / 384 / 159 |
| `dim_ott` / `dim_verdict` / `dim_industry` / `dim_budget_tier` rows | 10 / 9 / 5 / 5 |
| Relationships | 8, all single-direction |
| Date table marked | yes (`dim_date[Date]`) |
| Hidden key columns | all `*Key` columns |

### KPI checks

| Measure | Expected |
|---|---|
| `Films` | 604 |
| `Worldwide Cr` | 79,878.79 |
| `India Gross Cr` | 60,064.10 |
| `Overseas Cr` (cleaned) | 19,821.32 |
| `Domestic Cr` | 60,057.47 |
| `Budget Cr` | 34,653.00 |
| `Profit Cr` | 44,874.99 |
| `Hit Ratio %` | 60.8 % (367 hits) |
| `Avg ROI %` | 216.1 % |
| `Weighted ROI %` | 129.5 % |
| `Avg IMDb` | 6.44 |
| `Profitable Share %` | 87.9 % (529 / 602) |
| `South Share %` | 51.7 % |
| Check `India + OverseasClean = Worldwide + 0.02` | passes per row |

### Data-quality checks (count these flags)

| Flag | Expected count |
|---|---|
| `FlagOverseasFixed = 1` | 42 |
| `FlagZeroBudget = 1` | 2 |
| `FlagOpeningAnomaly = 1` | 1 |
| `FlagIndiaGtWW = 1` | 1 |
| `Top10ByWW` / `Top10ByProfit` / `Top10ByROI` / `Bottom10ByROI` = 1 | 10 each |
| `Top15ByWW` (actors / directors / genres) | 15 each |
| `Top8ByFilms` (OTT) | 8 |

### Report checks

* Both slicers exist on all eight pages and share their sync groups; changing Year
  on page 1 changes page 8 too.
* Every visual renders data (no "blank" cards).
* 2024 never shows a −80 % YoY collapse (the YoY visual uses the YTD measure).
* Donuts show no clipped centre number.
* Tables show their intended default sort.
* Footer visible on every page and not overlapped by the subtitle/notes.

> **Verified build.** The project in this folder was last regenerated and refreshed
> in Power BI Desktop 2.160.1233.0 (Microsoft Store build). Page 1 rendered
> `₹79.9K Cr`, `₹60.1K Cr`, `604`, `60.8 %`, with the donut centre value hidden and
> no blank visuals. If you reproduce the build and see the same four numbers, your
> model matches the shipped one.

---

## 15. Troubleshooting

| Symptom | Cause | Fix |
|---|---|---|
| Refresh hangs, then fails with *"9 queries are blocked by the following error: … A cyclic reference was encountered during evaluation"* | Parallel query loading spawns several `Microsoft.Mashup.Container` processes and deadlocks on these file partitions | Set `"parallelQueryLoading": false` in `IndianCinema.SemanticModel/.pbi/editorSettings.json`, close Desktop, reopen. Serial loading loads all tables. The Store app can rewrite this file on open — re-check after upgrades |
| "This visual type is not supported / unknown custom visual" when adding a stacked column | the newer type name `stackedColumnChart` is not accepted by this Desktop build | use the classic **Stacked column chart** (`columnChart` in PBIR terms) |
| Donut centre total shows "7…" or is clipped | default Aug-2026 *Center value* is too large for the ring | Format → Center value → Show = Off |
| Visuals empty after opening the `.pbip` | data not loaded yet | **Home → Refresh** (ribbon). The banner's "Refresh now" only dismisses the banner |
| Banner *"One or more relationships have been modified and need to be refreshed manually"* | model files changed under an open report | same ribbon **Refresh** clears it |
| Power BI opens with *"Something went wrong — Illegal characters in path"* | the `.pbip` path was passed with literal `\"` quotes | launch with `Start-Process ... -ArgumentList '"D:\...\IndianCinema.pbip"'` or double-click the file |
| "Untitled" window / file locked after rebuilds | a previous `PBIDesktop` / `msmdsrv` process still holds the folder | kill `PBIDesktop`, `msmdsrv` and any `*Mashup*` process, wait ~5 s, reopen |
| Subtitle overlaps the right-hand note | subtitle box too wide | keep subtitle width 480 and note at x 520 (both 18 px tall) |
| 2024 looks like a crash year | 2024 ends 10 Oct | show `YTD YoY Growth %`, not `YoY Growth %`; keep the "2024 ends 10 Oct" note in the header |
| Overall hit rate looks wrong (43 %) | source convention counts only Hit + Blockbuster | use `Hit Ratio %` (4 hit verdicts) and mention the legacy figure in the footer |
| Overseas total looks too high | source duplicates India gross into overseas | apply `OverseasClean`; never sum `OverseasRaw` |
| A film shows ROI = blank | zero budget in source | expected for `Kesari` and `Manikarnika`; `BudgetKnown = 0` |
| Top-N chart scrolls / only some bars visible | tile height vs label height | accept scrolling for 15-item rankings, or use the compact table for 10 items |

---

## 16. What the scripts do (and when to re-run them)

The project ships with a small pipeline; use it when you want to regenerate
everything, or read it as the reference implementation of sections 6–14.

| Script | Role |
|---|---|
| `tools/build_dataset.py` | reads the 52 source CSVs, applies every cleaning rule in section 6, writes `data/*.csv` (9 files) + `data/_quality_report.json` |
| `tools/build_pbip.py` | writes the TMDL semantic model (10 tables, 8 relationships, 72 measures) and the PBIR report (8 pages, 115 visuals), plus the theme and PBIP shell |
| `tools/validate_project.py` | validates JSON schemas, visual field references, roles, CSV↔model columns, slicer sync, theme name, and reconciles the KPIs against `_quality_report.json` |
| `tools/theme_cinemagold.json` | source of the report theme |

Order: `build_dataset.py` → `build_pbip.py` → `validate_project.py`. The validator
must end with `OK: project is valid`.

**Rebuild loop**

1. Close Power BI Desktop (kill `PBIDesktop` + `msmdsrv`).
2. Run the three scripts.
3. Reopen `IndianCinema.pbip`, press **Home → Refresh**.

> If you edit the report by hand in Desktop, remember that running
> `build_pbip.py` again **overwrites** `IndianCinema.Report/` — copy your edits or
> re-apply them.

---

## 17. Extending the project

**Add a new year of data**

1. Drop `Bollywood_2025.csv`, … into the source folder (same 21 columns).
2. Run `build_dataset.py` then `build_pbip.py` (or refresh your Power Query model).
3. Extend `dim_date` to the new year and re-check `IsYtdWindow` / `IsPartial2024`
   for the new partial year.
4. Refresh and re-run the validation checklist.

**Add a measure**

Create it on `Metrics`, give it a display folder and a format string, then use it.
Keep the `DIVIDE` convention and avoid hard-coded years so slicers keep working.

**Add a page**

Duplicate the frame (title/subtitle/note/divider/slicers/footer), add four KPI
tiles, then two visuals per row. Add the new page to the sync-slicer groups.
Update the page list in this README.

**Things to be careful about**

* Don't add bi-directional relationships to "fix" a filter — use `CROSSFILTER` in a
  measure instead.
* Don't compute Top-N dynamically for the ranking visuals; use the static flags.
* Don't sum `OverseasRaw`; use `OverseasClean`.
* Don't compare 2024 to a full year; use the YTD measures.
* Keep director and genre labels as IDs — the source has no names.

---

*Built from 52 curated annual CSVs · 604 films · 2014–2024 · ₹ crore, nominal.*
