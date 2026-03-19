# fnSquashSchedule: Technical Reference

A Power Query (M language) function that resolves overlapping schedule segments into a clean, non-overlapping timeline using priority-based ranking.

---

## Table of Contents

1. [The Problem: Why Overlapping Schedules Break Reports](#1-the-problem-why-overlapping-schedules-break-reports)
2. [Power Query Primer for GUI Users](#2-power-query-primer-for-gui-users)
3. [The Core Concept: Tape on a Ruler](#3-the-core-concept-tape-on-a-ruler)
4. [Parameters](#4-parameters)
5. [Installation](#5-installation)
6. [Calling the Function](#6-calling-the-function)
7. [Inside the Function: The Three-Layer Pipeline](#7-inside-the-function-the-three-layer-pipeline)
8. [Reading the Output](#8-reading-the-output)
9. [Worked Example: A Full Workday](#9-worked-example-a-full-workday)
10. [Running the Test Harness](#10-running-the-test-harness)
11. [Performance Tips](#11-performance-tips)
12. [DST and Stop-Time Derivation](#12-dst-and-stop-time-derivation)
13. [Troubleshooting](#13-troubleshooting)
14. [Glossary](#14-glossary)

---

## 1. The Problem: Why Overlapping Schedules Break Reports

Imagine you track employee schedules, and one employee has these entries for a single day:

| Segment | Start | Stop  | Duration |
|---------|-------|-------|----------|
| Work    | 8:00  | 17:00 | 540 min  |
| PTO     | 8:00  | 9:00  | 60 min   |
| Lunch   | 12:00 | 13:00 | 60 min   |

If you sum the durations, you get 660 minutes (11 hours) for a 9-hour day. "PTO" and "Work" both claim the 8:00-9:00 window. Reports built on this data will overcount time, double-charge cost codes, or misrepresent what someone actually did.

**fnSquashSchedule** resolves these overlaps. You assign each segment type a priority rank (lower number = higher priority), and the function determines which segment "wins" at every point in time. The result is a timeline where every minute is accounted for exactly once.

---

## 2. Power Query Primer for GUI Users

If you have only used the Power Query GUI (clicking ribbon buttons to add columns, filter rows, merge queries, etc.), here are the three concepts you need.

**M Code.** Every "Applied Step" in the right-hand panel is actually a line of code in a language called M (formally "Power Query Formula Language"). You can see it by clicking Advanced Editor in the ribbon. The function in this project is written directly in M.

**Custom Functions.** A reusable block of M code you can call from other queries, much like a formula in Excel. Instead of repeating the same transformation steps in ten places, you write them once as a function and call it wherever you need it. When Power Query recognises a query as a function, its icon changes to **fx** in the query list.

**The Advanced Editor.** A text window where you can view or paste M code directly. You will use it to add this function to your workbook. To open it: open Power Query Editor, then click **Home > Advanced Editor** in the ribbon.

---

## 3. The Core Concept: Tape on a Ruler

Think of a day as a ruler stretching from 7:00 AM to 5:00 PM. Each schedule segment is a strip of coloured tape with a start point, an end point, and a priority number printed on it.

```text
The Ruler (timeline)
  7:00          8:30    9:00         10:00                    17:00
  |──────────────|───────|────────────|─────── ··· ────────────|

Tape strips (segments, laid top to bottom by priority):
  Rank 1: ██████████████████             Late Arrival [7:00 - 8:30]
  Rank 3: ████████████████████████████   PTO          [7:00 - 9:00]
  Rank 10:█████████████████████████████████████████████ Work  [7:00 - 17:00]
```

The function reads across the ruler and records which tape is visible (on top) at each point:

```text
Result (what you see looking down at the ruler):
  |── Rank 1 ────|─ R3 ──|── Rank 10 ──|─────── ··· ────────── |
  7:00          8:30    9:00          10:00                    17:00
  Late Arrival    PTO     Work ...
```

Each visible strip becomes one row in the output. If a section of the ruler has no tape at all, the function fills it with a gap marker so the timeline stays continuous.

---

## 4. Parameters

```text
fnSquashSchedule(SourceTable, EmpIDCol, TrackingDateCol, StartCol, StopCol, RankCol, DurationCol, optional Options)
```

Every parameter after `SourceTable` is a **text string** containing the **name of a column** in your table. This lets the function work with whatever column names you have, so no renaming is required.

| Parameter         | Type              | What It Means                                                                                                                               |
|-------------------|-------------------|---------------------------------------------------------------------------------------------------------------------------------------------|
| `SourceTable`     | table             | The table containing your schedule data.                                                                                                    |
| `EmpIDCol`        | text              | Column that identifies the person or entity (e.g., `"EmployeeID"`).                                                                         |
| `TrackingDateCol` | text              | Column that anchors rows to a calendar date (e.g., `"ShiftDate"`).                                                                          |
| `StartCol`        | text              | Column holding each segment's start time (datetime values).                                                                                 |
| `StopCol`         | text              | Column holding each segment's end time (datetime values). **Ignored during processing** — Stop is always derived from Start + Duration.     |
| `RankCol`         | text              | Column containing priority numbers. Default: lower = higher priority (1 beats 5). Reversed with `RankMode = "max"`.                         |
| `DurationCol`     | text              | Column holding duration in minutes. **Authoritative value** — used to derive Stop for every row, and recalculated for every output segment. |
| `Options`         | record (optional) | Feature toggles. Omit entirely for defaults. See table below.                                                                               |

### Options Record

| Field      | Values                | Default  | Effect                                                                                         |
|------------|-----------------------|----------|------------------------------------------------------------------------------------------------|
| `RankMode` | `"min"` or `"max"`    | `"min"`  | `"min"`: lowest rank number wins. `"max"`: highest rank number wins.                           |
| `ShowGaps` | `true` or `false`     | `true`   | `true`: gap rows (Rank=9999) appear in output. `false`: gap rows are filtered out.             |

**Column names as text:** In the GUI, you reference a column by clicking it, which generates `[Start]`. When passing a column name as a function parameter in M, you write it as a quoted string: `"Start"`.

---

## 5. Installation

1. Open **Power Query Editor** (Data tab > Transform Data).
2. Click **Home > New Source > Blank Query**.
3. With the new query selected, click **Home > Advanced Editor**.
4. Delete everything in the editor, then paste the entire contents of `fnSquashSchedule.pq`.
5. Click **Done**.
6. Right-click the query in the left panel and rename it to `fnSquashSchedule`.

The query icon changes to **fx**, confirming Power Query recognises it as a callable function.

---

## 6. Calling the Function

**From another query (recommended):** Open the Advanced Editor in any query that has your schedule data and add a call:

```powerquery
let
    Source = YourScheduleTable,

    // Default behaviour: lowest rank wins, gap rows included
    Squashed = fnSquashSchedule(
        Source,
        "EmployeeID",
        "ShiftDate",
        "Start",
        "Stop",
        "Priority",
        "Duration_Minutes"
    )
in
    Squashed
```

**With options:**

```powerquery
let
    Source = YourScheduleTable,

    // Highest rank wins, gap rows suppressed
    Squashed = fnSquashSchedule(
        Source,
        "EmployeeID",
        "ShiftDate",
        "Start",
        "Stop",
        "Priority",
        "Duration_Minutes",
        [RankMode = "max", ShowGaps = false]
    )
in
    Squashed
```

Replace the quoted strings with your actual column names. The Options record is optional — omit it entirely to use the defaults.

**From the invocation UI:** After adding the function, Power Query shows a panel where you can type parameter values and click Invoke. Useful for quick tests, but each invocation creates a new query, so it is not practical for production use.

---

## 7. Inside the Function: The Three-Layer Pipeline

The function processes your data through three distinct layers. Each layer has one job, and data flows strictly forward. No layer reaches back into a previous one.

### Pipeline Overview

```text
┌─────────────────────────────────────────────────────────────────────┐
│                        YOUR SOURCE TABLE                            │
│  EmpID | Date | Start | Stop | Rank | Duration | SegName | CostCode│
└────────────────────────────┬────────────────────────────────────────┘
                             │
                             ▼
┌─────────────────────────────────────────────────────────────────────┐
│  LAYER 1: PREPARATION                                               │
│                                                                     │
│  1a. Guard:  Are all required columns present?                      │
│              Missing any? ──→ ERROR with names listed               │
│                                                                     │
│  1b. Capture column types from source table ─────────────────┐      │
│      (stored for reapplication in Layer 3)                   │      │
│                                                              │      │
│  1c. Buffer & Split:                                         │      │
│       ┌──────────────────┐    ┌──────────────────────┐       │      │
│       │ Core Table       │    │ Sidecar Table         │      │      │
│       │ EmpID, Date,     │    │ _UID, SegName,        │      │      │
│       │ Start, Stop,     │    │ CostCode, ...         │      │      │
│       │ Rank, Duration,  │    │ (all extra columns)   │      │      │
│       │ _UID             │    │                        │      │      │
│       └────────┬─────────┘    └───────────┬──────────┘       │      │
│                │                          │ (held for L3)    │      │
│                ▼                          │                  │      │
│  1d. Duration Guard + Derive Stop:       │                  │      │
│       Duration null/0? ─→ ERROR          │                  │      │
│       Otherwise: Stop = Start + Duration │                  │      │
│                │                          │                  │      │
└────────────────┼──────────────────────────┼──────────────────┼──────┘
                 │                          │            Types │
                 ▼                          │                  │
┌────────────────────────────────────────── │ ─────────────── │ ──────┐
│  LAYER 2: EVENT SCAN                     │                  │       │
│                                           │                  │       │
│  2a. Sort by EmpID + Date                │                  │       │
│  2b. Group by EmpID + Date (streaming)   │                  │       │
│  2c. Per group: sweep-line event scan    │                  │       │
│       (see detailed diagram below)        │                  │       │
│                │                          │                  │       │
│  2d. Merge consecutive segments with     │                  │       │
│       the same winning source row.        │                  │       │
│       Lower-priority events starting/     │                  │       │
│       stopping underneath can split the   │                  │       │
│       winner into pieces — this step      │                  │       │
│       recombines them into one row.       │                  │       │
│                │                          │                  │       │
│           Merged segments                 │                  │       │
│           (Start, Stop, Rank,             │                  │       │
│            _SourceUID, Duration)           │                  │       │
└────────────────┼──────────────────────────┼──────────────────┼──────┘
                 │                          │                  │
                 ▼                          │                  │
┌────────────────────────────────────────── │ ─────────────── │ ──────┐
│  LAYER 3: REASSEMBLY                     │                  │       │
│                                           │                  │       │
│  3a. Expand grouped results into         │                  │       │
│      a flat table                         │                  │       │
│                                           │                  │       │
│  3b. Left-join sidecar ◄─────────────────┘                  │       │
│      (match _SourceUID to _UID)                              │       │
│      Gap rows get null for all extras                        │       │
│                                                              │       │
│  3c. Rename internal columns back to                         │       │
│      caller's original column names                          │       │
│                                                              │       │
│  3d. Drop internal columns (_UID, _SourceUID)                │       │
│                                                              │       │
│  3e. Restore original column order                           │       │
│                                                              │       │
│  3f. Filter out gap rows (Rank=9999)                         │       │
│      if Options[ShowGaps] = false                            │       │
│      (default: gaps kept)                                    │       │
│                                                              │       │
│  3g. Reapply source column types ◄───────────────────────────┘       │
│      (Int64, DateTime, etc. preserved from input)                    │
│                                                                      │
└────────────────────────────┬─────────────────────────────────────────┘
                             │
                             ▼
┌─────────────────────────────────────────────────────────────────────┐
│                       SQUASHED OUTPUT TABLE                         │
│  Same columns as input, same order, same types.                    │
│  Every minute accounted once.                                      │
└─────────────────────────────────────────────────────────────────────┘
```

### Layer 1: Preparation

**What it does:** Validates, captures types, buffers, splits, and derives Stop times from Duration.

```text
Input Table
    │
    ▼
┌──────────────────────────────┐
│ Column Guard                 │    Missing "Start"?
│ Check all 6 required columns ├──→ ERROR: "Missing required
│ exist in the table           │    columns: Start"
└──────────────┬───────────────┘
               │ All present
               ▼
┌──────────────────────────────┐
│ Capture Column Types         │    Reads each column's declared
│ Record the type of every     │    type (Int64, DateTime, etc.)
│ column in the source table   │    from the source table's schema.
│                              │    Stored for reapplication in
└──────────────┬───────────────┘    Layer 3 step 3g.
               │                        │
               ▼                        │ (parked)
┌──────────────────────────────┐        :
│ Buffer + Add _UID            │    _UID is an auto-incrementing
│ Read table once into memory  │    row number (0, 1, 2, ...) used
│                              │    internally to track which source
└──────────────┬───────────────┘    row each output slice came from.
               │
        ┌──────┴──────┐
        ▼             ▼
  ┌───────────┐ ┌───────────────┐
  │ Core      │ │ Sidecar       │   The split keeps the algorithm's
  │ 6 required│ │ All other     │   working set small. Only Core
  │ cols +    │ │ cols + _UID   │   flows into Layer 2. Sidecar
  │ _UID      │ │               │   waits until Layer 3.
  └─────┬─────┘ └──────┬────────┘
        │               │ (parked)
        ▼               :
  ┌──────────────────────────────┐
  │ Duration Guard               │
  │ Any row with Duration        │
  │ null or <= 0?                │
  │   YES -> ERROR identifying   │
  │          the bad row by      │
  │          EmpID, Date, Start, │
  │          Duration            │
  │   NO  -> continue            │
  └──────────┬───────────────────┘
             │
             ▼
  ┌──────────────────────────────┐
  │ Derive Stop                  │
  │ For EVERY row:               │
  │   Stop = Start + Duration    │    Example: Start=09:00,
  │                              │    Duration=60
  │ The stored Stop column is    │    -> Stop becomes 10:00
  │ ignored. Duration is the     │
  │ authoritative value.         │    See § 12 for why.
  └──────────┬───────────────────┘
             │
             ▼
        To Layer 2
```

**Why buffer?** Power Query is lazy. It re-reads the source every time a column is referenced. Buffering loads the table into memory once, preventing duplicate reads. This is a common performance pitfall that the function avoids for you.

**Why split?** If your table has 20 columns but the algorithm only needs 6, there is no reason to carry those extra 14 through every sort, group, and comparison. They are held aside and stitched back at the end.

### Layer 2: The Event Scan

**What it does:** Groups by Employee + Date, then runs a sweep-line algorithm on each group to resolve overlaps.

#### Step 2a-2b: Sort and Group

```text
Core Table (from Layer 1)
    │
    ▼
┌────────────────────────────────────┐
│ Sort by EmpID, then Date           │   Pre-sorting guarantees that
│                                    │   all rows for the same
│ E001 Jan-15  ...                   │   Employee+Date are adjacent.
│ E001 Jan-15  ...                   │
│ E001 Jan-16  ...                   │
│ E002 Jan-15  ...                   │
└──────────────┬─────────────────────┘
               │
               ▼
┌────────────────────────────────────┐
│ Group by EmpID + Date              │   Because rows are pre-sorted,
│ (streaming / local mode)           │   grouping is a single O(n)
│                                    │   pass, no hash table needed.
│  Group 1: E001, Jan-15 -> [rows]  │
│  Group 2: E001, Jan-16 -> [rows]  │
│  Group 3: E002, Jan-15 -> [rows]  │
└──────────────┬─────────────────────┘
               │
               ▼
         Per-group scan
         (Step 2c below)
```

#### Step 2c: The Sweep-Line Scan (per group)

This is the heart of the algorithm. Each segment is split into two events (a Start and a Stop), all events are sorted by time, and the algorithm "sweeps" left to right, tracking which segments are active.

```text
Example group: 3 overlapping segments for one employee on one day

  Segment A: [08:00 ---------- 10:00) Rank=3
  Segment B: [08:00 ------ 09:00)     Rank=2
  Segment C: [08:00 -- 08:30)         Rank=1


STEP 1: Convert segments to events.

  Each segment becomes two events: a Start (+) and a Stop (-).

  From A:  +A at 08:00 (rank 3)     -A at 10:00 (rank 3)
  From B:  +B at 08:00 (rank 2)     -B at 09:00 (rank 2)
  From C:  +C at 08:00 (rank 1)     -C at 08:30 (rank 1)


STEP 2: Sort events by time (stops before starts at equal times).

  Time   Event   Type
  -----  ------  -----
  08:00  +A      Start     <- A, B, C all start at 08:00
  08:00  +B      Start
  08:00  +C      Start
  08:30  -C      Stop      <- Stop sorted before Start at same time
  09:00  -B      Stop
  10:00  -A      Stop


STEP 3: Walk through events, maintaining an "Active" list.

  ┌─────────────────────────────────────────────────────────────────┐
  │ Event     │ Active List        │ Best Rank │ Emit Segment       │
  │           │ (after processing) │ (lowest)  │                    │
  ├───────────┼────────────────────┼───────────┼────────────────────┤
  │ +A  08:00 │ {A:3}              │  n/a      │ (no time elapsed)  │
  │ +B  08:00 │ {A:3, B:2}         │  n/a      │ (no time elapsed)  │
  │ +C  08:00 │ {A:3, B:2, C:1}    │  n/a      │ (no time elapsed)  │
  │ -C  08:30 │ {A:3, B:2}         │  1        │ [08:00-08:30] R=1  │
  │ -B  09:00 │ {A:3}              │  2        │ [08:30-09:00] R=2  │
  │ -A  10:00 │ {}                 │  3        │ [09:00-10:00] R=3  │
  └─────────────────────────────────────────────────────────────────┘

  "Emit Segment" fires whenever time advances. It looks at who was
  active BEFORE this event and picks the lowest rank as the winner.

  If the Active list were empty when time advances, a gap row
  (Rank=9999, null extras) would be emitted instead.


OUTPUT from this group:

  Start  Stop   Rank  Duration  Source
  08:00  08:30  1     30 min    Segment C
  08:30  09:00  2     30 min    Segment B
  09:00  10:00  3     60 min    Segment A
```

**Why stops sort before starts at equal times:** If segment A ends at 09:00 and segment B begins at 09:00, processing the stop first removes A from the active list before B is added. This produces a clean handoff with no zero-length ghost segment at the boundary.

#### Step 2d: Merge Consecutive Same-Winner Segments

The sweep emits a new segment every time *any* event fires and time advances — even if the winning source row hasn't changed. This happens when a lower-priority segment starts or stops underneath the current winner.

```text
Example: B (rank 2) starts and stops while A (rank 3) is the only high-priority segment.

  Segment A: [08:00 ────────────────── 10:00)  Rank 1
  Segment B: [09:00 ──── 09:30)                Rank 3

Sweep output (before merge):

  [08:00-09:00]  R=1  ← A wins
  [09:00-09:30]  R=1  ← A still wins (B started but lost)
  [09:30-10:00]  R=1  ← A still wins (B stopped, nothing changed)

After merge:

  [08:00-10:00]  R=1  ← one row, same winner throughout
```

The merge pass walks the sweep output and combines adjacent segments that have the same winning source row (matched by internal UID, not just rank) into a single row. Duration is recalculated from the merged span. This keeps the output compact and free of noise caused by invisible lower-priority activity.

### Layer 3: Reassembly

**What it does:** Expands the grouped results, rejoins your extra columns, restores the original table shape and types, and optionally filters gaps.

```text
Squashed segments                    Sidecar (from Layer 1)
(from Layer 2)                       ┌──────────────────────┐
┌──────────────────────────┐         │ _UID │ SegName │ ... │
│ EmpID│Date│Start│Stop│   │         │  0   │ "Work"  │     │
│      │    │     │    │   │         │  1   │ "PTO"   │     │
│ Rank │ _SourceUID │ Dur  │         │  2   │ "Break" │     │
└───────────┬──────────────┘         └──────┬───────────────┘
            │                               │
            └──────────┬────────────────────┘
                       │
                       ▼
              ┌─────────────────────────────────┐
              │ 3a. Expand grouped results       │
              │ into a flat table                 │
              └────────────┬────────────────────┘
                           │
                           ▼
              ┌─────────────────────────────────┐
              │ 3b. Left-Outer Join              │
              │ _SourceUID = _UID                │
              │                                  │
              │ Winning rows: extras filled in   │
              │ Gap rows (_SourceUID=null):       │
              │   all extras become null          │
              └────────────┬────────────────────┘
                           │
                           ▼
              ┌─────────────────────────────────┐
              │ 3c. Rename Internals             │
              │ _s_start → caller's StartCol     │
              │ _s_stop  → caller's StopCol      │
              │ _s_rank  → caller's RankCol      │
              │ _s_dur   → caller's DurationCol  │
              └────────────┬────────────────────┘
                           │
                           ▼
              ┌─────────────────────────────────┐
              │ 3d. Drop Internal Columns        │
              │ Remove _UID and _SourceUID       │
              └────────────┬────────────────────┘
                           │
                           ▼
              ┌─────────────────────────────────┐
              │ 3e. Restore Column Order         │
              │ Reorder to match original        │
              │ input table schema               │
              └────────────┬────────────────────┘
                           │
                           ▼
              ┌─────────────────────────────────┐
              │ 3f. Filter Gaps (conditional)    │
              │ If ShowGaps = false:             │
              │   remove rows where Rank = 9999  │     Column types
              │ If ShowGaps = true (default):    │     (from Layer 1)
              │   keep all rows                  │         │
              └────────────┬────────────────────┘         │
                           │                              │
                           ▼                              │
              ┌─────────────────────────────────┐         │
              │ 3g. Reapply Column Types ◄───────────────┘
              │ Restore original types from      │
              │ source table (Int64, DateTime,   │
              │ Duration, etc.) so downstream    │
              │ tools see correct types.         │
              └────────────┬────────────────────┘
                           │
                           ▼
                    Output Table
              (same columns, same order,
               same types)
```

---

## 8. Reading the Output

The output table has the exact same columns as your input, in the same order. Here is what each column contains after squashing:

| Column     | After Squashing                                                                                                                                                                                |
|------------|------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| Start      | Beginning of this non-overlapping time slice.                                                                                                                                                  |
| Stop       | End of this time slice. Uses closed-open intervals: start is included, stop is not. This prevents double-counting at boundaries where one slice ends and the next begins.                      |
| Rank       | Priority of the winning segment, or **9999** for gap rows (time with no source coverage).                                                                                                      |
| Duration   | **Recalculated** from the actual slice length in minutes. Not copied from the source. Original durations would be wrong after segments are trimmed or split.                                   |
| All others | Carried forward from whichever source row won this slice. For gap rows, these are all **null**.                                                                                                |

**Gap rows** appear when a stretch of time has no source segment covering it. They exist only *between* segments. The function does not extend the timeline before the earliest start or after the latest stop. To eliminate gaps, add a low-priority umbrella segment spanning the full window (like "Work" with rank 10 in the worked example below), pass `[ShowGaps = false]` in Options, or filter them out manually:

```powerquery
Table.SelectRows(SquashedOutput, each [Rank] <> 9999)
```

**Consecutive merging.** When multiple events start or stop without changing which source row is winning, the function merges those adjacent slices into a single output row. This keeps the output compact — you only see a new row when the winner actually changes.

---

## 9. Worked Example: A Full Workday

This walkthrough uses the real-world scenario from Test Case 8: a full day with eight overlapping segments for employee C8 on January 15, 2024.

### Input Data

| Segment      | Start | Stop  | Rank | Duration |
|--------------|-------|-------|------|----------|
| Work         | 07:00 | 17:00 | 10   | 600      |
| PTO          | 07:00 | 09:00 | 3    | 120      |
| Late Arrival | 07:00 | 08:30 | 1    | 90       |
| Break AM     | 10:00 | 10:15 | 7    | 15       |
| Lunch        | 12:00 | 13:00 | 8    | 60       |
| Meeting      | 14:00 | 15:00 | 4    | 60       |
| Break PM     | 15:30 | 15:45 | 9    | 15       |
| Early Depart | 16:30 | 17:00 | 2    | 30       |

"Work" spans the entire day at the lowest priority (rank 10). Other segments overlap it, and some overlap each other (Late Arrival and PTO both cover 07:00-08:30).

### Visual: How the Segments Stack

```text
07:00    08:30  09:00  10:00 10:15   12:00  13:00  14:00  15:00 15:30 15:45  16:30  17:00
  │        │      │      │    │       │      │      │      │     │     │      │      │
  ├────────────────────────────────────────────────────────────────────────────────────┤ Work (R10)
  ├────────────────────────┤                                                           PTO  (R3)
  ├──────────────────┤                                                                 Late (R1)
                            ├────┤                                                     BrkAM(R7)
                                      ├────────────┤                                   Lunch(R8)
                                                    ├────────────┤                     Mtg  (R4)
                                                                  ├────┤               BrkPM(R9)
                                                                              ├────────┤ Early(R2)
```

### What the Sweep Produces

The function walks left to right. At each boundary, it checks which segments are active and picks the lowest rank:

```text
07:00    08:30  09:00  10:00 10:15   12:00  13:00  14:00  15:00 15:30 15:45  16:30  17:00
  │        │      │      │    │       │      │      │      │     │     │      │      │
  ├─ R1 ──►├ R3 ─►├ R10 ►├R7►├─ R10 ►├─ R8 ►├ R10 ►├ R4 ─►├R10►├R9─►├ R10 ►├─ R2 ►┤
  Late Arr  PTO    Work   Brk  Work    Lunch  Work   Mtg    Work BrkPM Work   Early
```

### Output Table (12 Rows)

| Start | Stop  | Rank | Duration | Winner       | Why It Won                                |
|-------|-------|------|----------|--------------|-------------------------------------------|
| 07:00 | 08:30 | 1    | 90       | Late Arrival | Rank 1 beats PTO (3) and Work (10)        |
| 08:30 | 09:00 | 3    | 30       | PTO          | PTO continues after Late Arrival ends     |
| 09:00 | 10:00 | 10   | 60       | Work         | Only Work covers this window              |
| 10:00 | 10:15 | 7    | 15       | Break AM     | Break AM (7) beats Work (10)              |
| 10:15 | 12:00 | 10   | 105      | Work         | Back to Work after break ends             |
| 12:00 | 13:00 | 8    | 60       | Lunch        | Lunch (8) beats Work (10)                 |
| 13:00 | 14:00 | 10   | 60       | Work         | Work resumes                              |
| 14:00 | 15:00 | 4    | 60       | Meeting      | Meeting (4) beats Work (10)               |
| 15:00 | 15:30 | 10   | 30       | Work         | Work fills the gap                        |
| 15:30 | 15:45 | 9    | 15       | Break PM     | Break PM (9) beats Work (10)              |
| 15:45 | 16:30 | 10   | 45       | Work         | Work continues                            |
| 16:30 | 17:00 | 2    | 30       | Early Depart | Early Depart (2) beats Work (10)          |

**Total duration: 600 minutes (10 hours).** That is exactly the span of the day. Zero overlap, zero gaps. The "Work" umbrella catches every window that no higher-priority segment claims.

---

## 10. Running the Test Harness

The file `TestHarness.pq` contains eight test cases. To use it:

1. Make sure `fnSquashSchedule` is already added to your workbook (see Section 5).
2. Create another blank query and paste the contents of `TestHarness.pq` into the Advanced Editor.
3. Click Done.

The result is a **record** (a set of named fields). In the preview pane, each field name appears on the left with a "Table" or value link on the right. Click any of them to inspect the output.

| Case | Scenario                                          | Expected Result                                           |
|------|---------------------------------------------------|-----------------------------------------------------------|
| 1    | Basic two-segment overlap                         | 2 rows: lower-rank segment trimmed                        |
| 2    | Perfectly consecutive segments (no overlap)       | 2 rows: unchanged, no gaps                                |
| 3    | Gap between two non-adjacent segments             | 3 rows: includes a gap row (Rank=9999)                    |
| 4    | Stop equals Start with valid Duration             | 2 rows: Stop derived from Start + Duration                |
| 5    | Three segments overlapping at the same start time | 3 rows: each rank wins its slice                          |
| 6    | Extra columns survive the round trip              | 3 rows: SegmentName/CostCode intact, null on gap          |
| 7    | Zero Duration                                     | Error cell (intentional, Duration must be > 0)            |
| 8    | Complex real-world day with 8 segments            | 12 rows, total duration = 600 minutes                     |

Case 7 appears as an error in the result record. That is correct. The function found data it cannot repair and tells you exactly which row is the problem.

---

## 11. Performance Tips

- **Buffer your source** before passing it in if you call the function multiple times on the same data. The function buffers internally, but repeated calls each trigger their own buffer.
- **Partition large datasets** by Employee or Date into separate queries, call `fnSquashSchedule` on each, then merge with `Table.Combine`. This is as close to parallel processing as Power Query allows.
- **Use integers for rank.** Sort and comparison operations are faster on integers than text.

---

## 12. DST and Stop-Time Derivation

### Why Stop times are derived, not trusted

The function **ignores the stored Stop column** and always computes Stop as `Start + Duration` (in minutes). The stored Stop value is kept in the table for reference but plays no role in the squash logic.

This is not a workaround — it is by design. Duration is a plain number of scheduled minutes, which makes it immune to clock manipulation. Stop times are clock readings, and clocks lie twice a year.

### How DST breaks stored Stop times

Daylight Saving Time has two transitions. Both can corrupt stored Stop times while leaving Duration untouched.

**Spring Forward** — the clock skips an hour (e.g., 2:00 AM jumps to 3:00 AM). A 30-minute shift starting at 1:45 AM should end at 2:15 AM on the wall clock, but 2:15 AM never existed that day. Some systems store 3:15 AM, others store 2:15 AM anyway. Either way the stored Stop may not match what you expect, but `1:45 + 30 min = 2:15` in naive datetime arithmetic is consistent and keeps overlap detection correct.

**Fall Back** — the clock repeats an hour (e.g., 2:00 AM rewinds to 1:00 AM). A 30-minute shift starting at 1:45 AM (the second occurrence) that should end at 2:15 AM can be stored as 1:15 AM — because the clock went 1:45 → 2:00 → 1:00 → 1:15. This produces the classic `Stop < Start` inversion. Using `1:45 + 30 min = 2:15` eliminates the inversion entirely.

### Why naive datetime arithmetic is correct here

Power Query's `datetime` type has no timezone awareness. Adding 30 minutes to 1:45 AM always gives 2:15 AM — it does not consult any timezone database or DST schedule. For scheduling data where Duration means "scheduled minutes of work," this is the right behavior. The function only needs to answer "does interval A overlap interval B?" and since all rows in a group use the same naive clock, their relative positions are preserved.

### Known limitation: ambiguous times during Fall Back

During the repeated hour, two genuinely different events can produce identical `datetime` values. For example, a break at the first 1:15 AM and a meeting at the second 1:15 AM would both be stored as `Start = 1:15 AM, Duration = 30`. These are byte-for-byte identical rows.

No downstream algorithm can distinguish them because the source system discarded the "which occurrence" information when it stored a bare `datetime` instead of a `datetimezone` (datetime with UTC offset).

**Practical impact:** This requires a single employee to have two separate events that both fall within the 1:00–2:00 AM repeated window on the same tracking date. In most scheduling environments this is extremely unlikely. Over any meaningful volume of data, the occasional ambiguity in a single DST hour per year is negligible.

**Mitigation options:**

1. **Accept the limitation.** For bulk analysis over weeks, months, or years, one ambiguous hour per year is statistical noise.
2. **Fix at the source.** If the scheduling system can store `datetimezone` values (datetime with UTC offset) instead of bare `datetime`, the ambiguity disappears entirely.

### Cross-timezone data

If the source system normalizes all times to a single timezone (e.g., EST) before the data reaches you, the normalization already resolved any cross-timezone ambiguity upstream. The function receives a consistent clock and `Start + Duration` works correctly. The DST concern only applies to the timezone the data is expressed in — if that timezone observes DST, the scenarios above apply to those transition hours.

---

## 13. Troubleshooting

**"Missing required columns" error.** A column name string you passed does not match any column in your table. M is case-sensitive: `"Start"` and `"start"` are different names.

**"Row has null or non-positive Duration" error.** Every row must have a Duration greater than zero. The function derives all Stop times from Start + Duration, so a missing or invalid Duration is unrecoverable. The error message identifies the row by EmpID, Date, Start, and Duration. Fix the data at the source.

**Unexpected gap rows in output.** Your source data does not fully cover the timeline. Add a low-priority umbrella segment spanning the full window, pass `[ShowGaps = false]` to suppress them, or filter gap rows out manually (see the code snippet in Section 8).

**Duration totals seem wrong.** Output durations are recalculated from actual slice lengths. If your total does not match the expected span, check whether gap rows are adding uncovered time to the sum.

---

## 14. Glossary

| Term                      | Meaning                                                                                                            |
|---------------------------|--------------------------------------------------------------------------------------------------------------------|
| **M**                     | The programming language behind Power Query. Every GUI step generates M code.                                      |
| **Segment**               | A single row of schedule data, representing one block of time with a start, stop, and category.                    |
| **Rank**                  | A priority number. By default lower rank = higher priority (1 wins over 2). Reversed with `RankMode = "max"`.      |
| **Squash**                | Resolving overlapping segments into a flat, non-overlapping timeline.                                              |
| **Gap row**               | An output row representing uncovered time. Rank = 9999, extra columns are null.                                    |
| **Sidecar**               | The extra columns in your table beyond the six required ones. Split off during processing and rejoined at the end. |
| **Sweep line**            | An algorithm that processes events in time order by "sweeping" across a timeline.                                  |
| **Buffer**                | Loading data into memory so it can be accessed multiple times without re-reading the source.                       |
| **Closed-open interval**  | A time range written as [Start, Stop) where the start moment is included and the stop moment is not.               |
| **Advanced Editor**       | The text window in Power Query where you can view and edit M code directly.                                        |
