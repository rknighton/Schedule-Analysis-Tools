// fnSquashSchedule
// ─────────────────────────────────────────────────────────────────────────────
// Collapses overlapping time intervals into a non-overlapping, contiguous
// timeline using priority ranking.
//
// PARAMETERS (column-name strings -- the actual column names in SourceTable)
//   SourceTable     : the input table
//   EmpIDCol        : employee / entity identifier column
//   TrackingDateCol : logical date anchor for the shift
//   StartCol        : interval start datetime column
//   StopCol         : interval stop  datetime column  [Start, Stop) closed-open
//   RankCol         : integer priority column
//   DurationCol     : system-calculated duration in minutes (used for auto-fix
//                     and recalculated for every squashed output segment)
//   Options         : (optional) record with feature toggles:
//                       RankMode : "min" (default) = lowest rank wins
//                                  "max" = highest rank wins
//                       ShowGaps : true (default) = emit Rank=9999 gap rows
//                                  false = suppress gap rows from output
//
// RETURNS: table with the same column schema and types as SourceTable.
//   • Start / Stop / Rank / Duration are the squashed values for that output segment.
//   • All other columns carry the values from whichever source row won that interval.
//   • Gap rows (no source coverage) have Rank=9999 and null for all extra columns
//     (suppressed entirely when ShowGaps = false).
//   • Consecutive segments won by the same source row are merged into one row.
//   • _UID / _SourceUID are internal and never appear in the output.
//
// EXAMPLE CALLS
//   fnSquashSchedule(Source, "EmpID", "Date", "Start", "Stop", "Rank", "Dur")
//   fnSquashSchedule(Source, "EmpID", "Date", "Start", "Stop", "Rank", "Dur",
//       [RankMode = "max", ShowGaps = false])
//
// STOP DERIVATION
//   Stop is ALWAYS recalculated as Start + Duration (minutes) for every row.
//   Duration is the authoritative value; stored Stop times are ignored.
//   This eliminates DST-induced inversions (Stop < Start) and subtle clock
//   drift without needing conditional detection.
//   Rows with null or non-positive Duration → hard error identifying the row.
//
// PARALLELISM NOTE
//   True intra-query parallelism is not available in M. To parallelise across
//   partitions, split SourceTable into N partition queries (respecting group-key
//   boundaries), call this function on each independently, then Table.Combine.
//   No UID coordination is needed -- UIDs are internal and dropped before return.
// ─────────────────────────────────────────────────────────────────────────────

let
    fnSquashSchedule = (
        SourceTable     as table,
        EmpIDCol        as text,
        TrackingDateCol as text,
        StartCol        as text,
        StopCol         as text,
        RankCol         as text,
        DurationCol     as text,
        optional Options as nullable record
    ) as table =>

    let
        // ── OPTIONS ────────────────────────────────────────────────────────────
        Opts       = if Options = null then [] else Options,
        // "min" (default): lowest rank wins.  "max": highest rank wins.
        RankMode   = Record.FieldOrDefault(Opts, "RankMode", "min"),
        // true (default): emit Rank=9999 gap rows.  false: suppress them.
        ShowGaps   = Record.FieldOrDefault(Opts, "ShowGaps", true),
        // Rank selection function derived from RankMode.
        fnBestRank = if RankMode = "max" then List.Max else List.Min,

        // ── CAPTURE SOURCE COLUMN TYPES ────────────────────────────────────────
        // Stored now and reapplied in Layer 3 so the output preserves the exact
        // types declared on the input table (e.g. Int64, Duration, DateTime).
        TypeNameToType = [
            #"Int64.Type"        = Int64.Type,
            #"Double.Type"       = type number,
            #"Decimal.Type"      = type number,
            #"Currency.Type"     = Currency.Type,
            #"Percentage.Type"   = Percentage.Type,
            #"Number.Type"       = type number,
            #"DateTime.Type"     = type datetime,
            #"DateTimeZone.Type" = type datetimezone,
            #"Date.Type"         = type date,
            #"Time.Type"         = type time,
            #"Duration.Type"     = type duration,
            #"Text.Type"         = type text,
            #"Logical.Type"      = type logical,
            #"Binary.Type"       = type binary,
            #"Any.Type"          = type any
        ],
        SourceSchema   = Table.Schema(SourceTable),
        SourceColTypes = List.Transform(
            Table.ToRecords(
                Table.SelectColumns(SourceSchema, {"Name", "TypeName"})),
            each {[Name], Record.FieldOrDefault(TypeNameToType, [TypeName], type any)}
        ),

        // ── GUARD: required column presence ──────────────────────────────────
        RequiredCols  = {EmpIDCol, TrackingDateCol, StartCol, StopCol, RankCol, DurationCol},
        MissingCols   = List.Difference(RequiredCols, Table.ColumnNames(SourceTable)),
        SourceChecked = if List.Count(MissingCols) > 0
                        then error Error.Record(
                               "Expression.Error",
                               "Missing required columns: " & Text.Combine(MissingCols, ", "),
                               MissingCols)
                        else SourceTable,

        // ── LAYER 1A: buffer source, assign internal _UID, split ─────────────
        // Buffer before the split prevents the source from being scanned twice.
        // _UID is internal -- it is dropped from the output in Layer 3.
        Buffered     = Table.Buffer(
                         Table.AddIndexColumn(SourceChecked, "_UID", 0, 1, Int64.Type)),
        CoreColNames = List.Combine({RequiredCols, {"_UID"}}),
        SidecarCols  = List.Difference(Table.ColumnNames(Buffered), CoreColNames),

        // SidecarInternal: extra columns keyed by _UID.
        // Used in Layer 3 to restore extra fields to each output segment.
        // Never returned to the caller.
        SidecarInternal = Table.Buffer(
                            Table.SelectColumns(
                              Buffered,
                              List.Combine({{"_UID"}, SidecarCols}))),
        CoreTable       = Table.SelectColumns(Buffered, CoreColNames),

        // ── LAYER 1B: derive Stop from Start + Duration ──────────────────────
        // Duration is the authoritative value. Stored Stop times are ignored.
        // This eliminates DST-induced inversions and subtle clock drift.
        // See fnSquashSchedule.md § "DST and Stop-Time Derivation" for details.
        BadDurRows = Table.SelectRows(CoreTable, each
                       Record.Field(_, DurationCol) = null
                       or Number.From(Record.Field(_, DurationCol)) <= 0),
        CoreChecked = if Table.RowCount(BadDurRows) > 0 then
                        let R = BadDurRows{0}
                        in error Error.Record(
                             "Expression.Error",
                             "Row has null or non-positive Duration. "
                             & "Identify the row: "
                             & EmpIDCol        & "=" & Text.From(Record.Field(R, EmpIDCol))        & ", "
                             & TrackingDateCol & "=" & Text.From(Record.Field(R, TrackingDateCol)) & ", "
                             & StartCol        & "=" & DateTime.ToText(Record.Field(R, StartCol), "yyyy-MM-dd HH:mm") & ", "
                             & DurationCol     & "=" & Text.From(Record.Field(R, DurationCol)),
                             Record.SelectFields(R, {EmpIDCol, TrackingDateCol,
                                                     StartCol, DurationCol}))
                      else CoreTable,

        // _EffectiveStop = Start + Duration (minutes) for every row, unconditionally.
        WithEffectiveStop = Table.AddColumn(CoreChecked, "_EffectiveStop",
                              each Record.Field(_, StartCol) +
                                   #duration(0, 0,
                                     Number.From(Record.Field(_, DurationCol)), 0)),

        // ── LAYER 2: pre-sort → group (local) → event scan per group ─────────
        // Pre-sort on group keys enables GroupKind.Local, converting Table.Group
        // from a global hash/sort pass into a streaming O(n) single pass.
        SortedClean = Table.Sort(WithEffectiveStop, {
                        {EmpIDCol,        Order.Ascending},
                        {TrackingDateCol, Order.Ascending}
                      }),

        // fnProcessGroup: called once per group; returns a flat list of 5-tuples
        //   {SquashedStart, SquashedStop, Rank, _SourceUID, Duration_minutes}
        // Consecutive segments won by the same _SourceUID are merged so that
        // events which don't change the winner produce no extra rows.
        fnProcessGroup = (grp as table) as list =>
        let
            // List.Buffer: stabilises lazy column lists for O(1) index access.
            // _EffectiveStop is used as the operative stop time.
            Starts  = List.Buffer(Table.Column(grp, StartCol)),
            Stops   = List.Buffer(Table.Column(grp, "_EffectiveStop")),
            Ranks   = List.Buffer(Table.Column(grp, RankCol)),
            UIDs    = List.Buffer(Table.Column(grp, "_UID")),
            N       = List.Count(Starts),
            Indices = List.Numbers(0, N),

            // Each segment produces two events: {ts, etype, rank, uid}
            // etype 0 (Stop) sorts before 1 (Start) at equal timestamps,
            // so consecutive non-overlapping segments share a boundary cleanly.
            AllEvts = List.Buffer(
                        List.Sort(
                          List.Combine({
                            List.Transform(Indices,
                              each {Starts{_}, 1, Ranks{_}, UIDs{_}}),
                            List.Transform(Indices,
                              each {Stops{_},  0, Ranks{_}, UIDs{_}})
                          }),
                          {
                            {each _{0}, Order.Ascending},  // timestamp
                            {each _{1}, Order.Ascending}   // Stop(0) before Start(1)
                          }
                        )),

            // State scan -- O(2 × segments).
            // Segs accumulates single-element wrapper lists to avoid O(k²)
            // list-copy cascade; List.Combine flattens them in one pass at the end.
            InitState  = [Active = {}, LastTime = null, Segs = {}],
            FinalState = List.Accumulate(
                AllEvts,
                InitState,
                (st, ev) =>
                let
                    ts    = ev{0},
                    etype = ev{1},  // 0 = Stop, 1 = Start
                    erank = ev{2},
                    euid  = ev{3},

                    // STEP A -- emit segment for [LastTime, ts) if time advanced
                    TimeAdv = st[LastTime] <> null and ts > st[LastTime],
                    NewSegs =
                        if not TimeAdv then
                            st[Segs]
                        else if List.Count(st[Active]) > 0 then
                            // Winning segment: best rank in Active list
                            let
                                BestR  = fnBestRank(List.Transform(st[Active], each _{0})),
                                Winner = List.First(List.Select(st[Active], each _{0} = BestR))
                                // Winner = {rank, uid}
                            in st[Segs] & {{{
                                st[LastTime],
                                ts,
                                Winner{0},                                  // rank
                                Winner{1},                                  // uid
                                Duration.TotalMinutes(ts - st[LastTime])   // recalculated
                            }}}
                        else
                            // Gap filler: no active segments
                            // Rank=9999, _SourceUID=null, Duration recalculated
                            st[Segs] & {{{
                                st[LastTime],
                                ts,
                                9999,
                                null,
                                Duration.TotalMinutes(ts - st[LastTime])
                            }}},

                    // STEP B -- advance LastTime
                    NewLastTime =
                        if st[LastTime] = null or ts > st[LastTime]
                        then ts
                        else st[LastTime],

                    // STEP C -- update Active list
                    // Removal matches on _UID (_{1}), not rank, so overlapping
                    // rows with identical ranks are tracked independently.
                    NewActive =
                        if etype = 1
                        then st[Active] & {{erank, euid}}          // Start: add
                        else List.Select(st[Active], each _{1} <> euid)  // Stop: remove by UID
                in
                    [Active = NewActive, LastTime = NewLastTime, Segs = NewSegs]
            ),

            // Flatten wrappers → flat 5-tuples
            RawSegs = List.Combine(FinalState[Segs]),

            // ── Merge consecutive segments with the same winner ────────────
            // Prevents redundant rows when a lower-priority event starts/stops
            // without changing who actually owns the time slice.
            // Uses ?? -1 sentinel so null UIDs (gap rows) compare correctly.
            MergedSegs =
                if List.Count(RawSegs) = 0 then {}
                else
                    let
                        MergeState = List.Accumulate(
                            List.Skip(RawSegs, 1),
                            [Done = {}, Last = RawSegs{0}],
                            (ms, seg) =>
                                if ((ms[Last]{3} ?? -1) = (seg{3} ?? -1)) then
                                    [Done = ms[Done],
                                     Last  = {ms[Last]{0}, seg{1}, seg{2}, seg{3},
                                              Duration.TotalMinutes(seg{1} - ms[Last]{0})}]
                                else
                                    [Done = ms[Done] & {{ms[Last]}}, Last = seg]
                        )
                    in
                        List.Combine(MergeState[Done]) & {MergeState[Last]}
        in
            MergedSegs,

        // GroupKind.Local: streaming single-pass grouping.
        // Valid ONLY because SortedClean guarantees contiguous group rows.
        Grouped = Table.Group(
            SortedClean,
            {EmpIDCol, TrackingDateCol},
            {{"_SegList", each fnProcessGroup(_), type list}},
            GroupKind.Local
        ),

        // ── LAYER 3: expand + join back extra columns + restore schema ────────
        // Neutral internal names in Table.FromRows allow explicit type annotation,
        // eliminating per-group type inference.
        WithSegTable = Table.AddColumn(
            Grouped, "_SegTable",
            each Table.FromRows(
                [_SegList],
                type table [
                    _s_start   = any,        // datetime/datetimezone -- from source
                    _s_stop    = any,        // datetime/datetimezone -- from source
                    _s_rank    = Int64.Type,
                    _SourceUID = Int64.Type,
                    _s_dur     = number
                ]),
            type table),
        WithoutList  = Table.RemoveColumns(WithSegTable, {"_SegList"}),
        SquashedFlat = Table.ExpandTableColumn(
                         WithoutList, "_SegTable",
                         {"_s_start","_s_stop","_s_rank","_SourceUID","_s_dur"}),

        // Left-outer join restores all extra columns for winning rows.
        // Gap rows (_SourceUID = null) produce null for all extra columns.
        WithExtras = Table.Join(
                       SquashedFlat, {"_SourceUID"},
                       SidecarInternal, {"_UID"},
                       JoinKind.LeftOuter),

        // Rename squashed internals to the caller's column name parameters.
        // DurationCol is renamed here; its value is the RECALCULATED squashed duration,
        // not the original source row's duration.
        Renamed = Table.RenameColumns(WithExtras, {
                    {"_s_start", StartCol},
                    {"_s_stop",  StopCol},
                    {"_s_rank",  RankCol},
                    {"_s_dur",   DurationCol}
                  }),

        // Drop internal tracking columns (_SourceUID from squash, _UID from sidecar join).
        Cleaned = Table.RemoveColumns(Renamed, {"_SourceUID", "_UID"}),

        // Restore original column order -- output has the same schema as SourceTable.
        // Gap rows have null for any columns that came from SidecarInternal.
        Reordered = Table.SelectColumns(Cleaned, Table.ColumnNames(SourceTable)),

        // ── Filter gap rows if ShowGaps = false ───────────────────────────────
        GapFiltered = if ShowGaps = false
                      then Table.SelectRows(Reordered, each Record.Field(_, RankCol) <> 9999)
                      else Reordered,

        // ── Restore source column types ───────────────────────────────────────
        // Applies the exact types captured from the input table so downstream
        // consumers (Power BI, Excel) see the correct types without manual retyping.
        SquashedTable = Table.TransformColumnTypes(GapFiltered, SourceColTypes)
    in
        SquashedTable

in
    fnSquashSchedule
