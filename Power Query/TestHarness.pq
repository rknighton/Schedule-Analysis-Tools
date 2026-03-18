// TestHarness -- fnSquashSchedule
// ─────────────────────────────────────────────────────────────────────────────
// Paste into Power Query Advanced Editor as a blank query.
// Returns a record -- expand each field in the editor to inspect it.
//
// To test the hard-fail case (Case 7), evaluate it as a standalone query;
// it will surface as an error cell in the Result record without breaking others.
// ─────────────────────────────────────────────────────────────────────────────

let
    fn = fnSquashSchedule,

    D  = #date(2024, 1, 15),
    DT = (h as number, m as number) =>
           #datetime(Date.Year(D), Date.Month(D), Date.Day(D), h, m, 0),

    // Row builder -- DurationMin is the source Duration value (numeric minutes)
    Row = (emp as text, rank as number,
           startH as number, startM as number,
           stopH  as number, stopM  as number,
           durMin as number,
           segName as text, cost as text) =>
        [
            EmpID        = emp,
            TrackingDate = D,
            Start        = DT(startH, startM),
            Stop         = DT(stopH,  stopM),
            Rank         = rank,
            Duration_Min = durMin,
            SegmentName  = segName,
            CostCode     = cost
        ],

    // Shared call wrapper -- mirrors column names used in all cases
    Call = (tbl as table) =>
               fn(tbl, "EmpID", "TrackingDate", "Start", "Stop", "Rank", "Duration_Min"),

    // ── Case 1: Basic overlap -- B (Rank=1) beats A (Rank=2) ──────────────────
    // Expected: [08:00,09:00,Rank=2] → [09:00,11:00,Rank=1]
    // Durations on output rows: 60 min, 120 min
    Case1 = Call(Table.FromRecords({
        Row("C1", 2, 8,0, 10,0, 120, "Work",    "REG"),
        Row("C1", 1, 9,0, 11,0, 120, "Meeting", "MTG")
    })),

    // ── Case 2: Perfectly consecutive -- no gap, no zero-duration splice ───────
    // Expected: [08:00,09:00,Rank=1] → [09:00,10:00,Rank=2]
    Case2 = Call(Table.FromRecords({
        Row("C2", 1, 8,0,  9,0, 60, "Break", "BRK"),
        Row("C2", 2, 9,0, 10,0, 60, "Work",  "REG")
    })),

    // ── Case 3: Gap injection -- filler between two segments ──────────────────
    // Expected: [08:00,09:00,Rank=1] → [09:00,10:00,Rank=9999,null] → [10:00,11:00,Rank=2]
    Case3 = Call(Table.FromRecords({
        Row("C3", 1,  8,0,  9,0, 60, "AM Block", "REG"),
        Row("C3", 2, 10,0, 11,0, 60, "PM Block", "REG")
    })),

    // ── Case 4: Auto-fix -- Start = Stop, valid Duration → Stop recalculated ──
    // Row 1: Start=09:00, Stop=09:00 (zero-length), Duration=60 → Stop fixed to 10:00
    // Row 2: valid umbrella
    // Expected: [08:00,09:00,Rank=2] → [09:00,10:00,Rank=1] (fixed row wins)
    Case4 = Call(Table.FromRecords({
        Row("C4", 1, 9,0, 9,0,  60, "Fixed Segment", "FIX"),  // Stop = Start → auto-fix
        Row("C4", 2, 8,0, 11,0, 180, "Umbrella",     "REG")
    })),

    // ── Case 5: Three-way overlap at same start ───────────────────────────────
    // A:[08:00,10:00)R=3, B:[08:00,09:00)R=2, C:[08:00,08:30)R=1
    // Expected: [08:00,08:30,1] → [08:30,09:00,2] → [09:00,10:00,3]
    Case5 = Call(Table.FromRecords({
        Row("C5", 3, 8,0, 10,0,  120, "Work",         "REG"),
        Row("C5", 2, 8,0,  9,0,   60, "PTO",          "PTO"),
        Row("C5", 1, 8,0,  8,30,  90, "Late Arrival", "ATT")
    })),

    // ── Case 6: Sidecar round-trip -- extra columns restored on winning rows ───
    // Gap row at [09:00,10:00): SegmentName=null, CostCode=null in output.
    // Winning rows: SegmentName and CostCode from source.
    Case6 = Call(Table.FromRecords({
        Row("C6", 1,  8,0,  9,0, 60, "Block A", "AA1"),
        Row("C6", 2, 10,0, 11,0, 60, "Block B", "BB2")
    })),

    // ── Case 7: Hard fail -- Stop < Start AND Duration is null/zero ───────────
    // This case MUST throw an error. It appears as an error cell in Result.
    // The error message identifies: EmpID, TrackingDate, Start, Stop, Duration.
    // To test interactively, evaluate this binding standalone in the editor.
    Case7 = Call(Table.FromRecords({
        [
            EmpID        = "C7",
            TrackingDate = D,
            Start        = DT(10, 0),
            Stop         = DT(9,  0),  // Stop before Start
            Rank         = 1,
            Duration_Min = 0,          // zero duration -- cannot auto-correct
            SegmentName  = "BadRow",
            CostCode     = "ERR"
        ]
    })),

    // ── Case 8: Extreme real-world complexity ─────────────────────────────────
    // 8 overlapping segments. Work [07:00,17:00) is the low-priority umbrella.
    // Expected: 12 output segments, SUM(Duration_Min) = 600, no gaps.
    Case8 = Call(Table.FromRecords({
        Row("C8", 10,  7, 0, 17, 0,  600, "Work",         "REG"),
        Row("C8",  3,  7, 0,  9, 0,  120, "PTO",          "PTO"),
        Row("C8",  1,  7, 0,  8,30,   90, "Late Arrival", "ATT"),
        Row("C8",  7, 10, 0, 10,15,   15, "Break AM",     "BRK"),
        Row("C8",  8, 12, 0, 13, 0,   60, "Lunch",        "LUN"),
        Row("C8",  4, 14, 0, 15, 0,   60, "Meeting",      "MTG"),
        Row("C8",  9, 15,30, 15,45,   15, "Break PM",     "BRK"),
        Row("C8",  2, 16,30, 17, 0,   30, "Early Depart", "ATT")
    })),

    // Case 8 validation: SUM of Duration_Min in output should equal 600
    Case8_DurSum = List.Sum(Table.Column(Case8, "Duration_Min")),

    // ── Result record ────────────────────────────────────────────────────────
    // Click the table icon next to each field to inspect it.
    // Case 7 will show as an error cell -- that is the expected behaviour.
    Result = [
        Case1_Squashed  = Case1,
        Case2_Squashed  = Case2,
        Case3_Squashed  = Case3,    // contains gap row (Rank=9999, SegmentName=null)
        Case4_AutoFixed = Case4,    // Stop was silently corrected from Duration
        Case5_Squashed  = Case5,    // 3 output rows from 3-way overlap
        Case6_Extras    = Case6,    // SegmentName / CostCode restored for winners
        Case7_HardFail  = Case7,    // ← expected error cell
        Case8_Squashed  = Case8,    // 12 rows
        Case8_DurCheck  = Case8_DurSum  // should be 600
    ]
in
    Result
