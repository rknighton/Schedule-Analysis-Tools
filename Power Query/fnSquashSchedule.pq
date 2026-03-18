// fnSquashSchedule
// ─────────────────────────────────────────────────────────────────────────────
// Collapses overlapping time intervals into a non-overlapping, contiguous
// timeline using top-down priority (lowest Rank wins).
//
// PARAMETERS (column-name strings -- the actual column names in SourceTable)
//   SourceTable     : the input table
//   EmpIDCol        : employee / entity identifier column
//   TrackingDateCol : logical date anchor for the shift
//   StartCol        : interval start datetime column
//   StopCol         : interval stop  datetime column  [Start, Stop) closed-open
//   RankCol         : integer priority -- lower number = higher priority
//   DurationCol     : system-calculated duration in minutes (used for auto-fix
//                     and recalculated for every squashed output segment)
//
// RETURNS: table with the same column schema as SourceTable.
//   • Start / Stop / Rank / Duration are the squashed values for that output segment.
//   • All other columns carry the values from whichever source row won that interval.
//   • Gap rows (no source coverage) have Rank=9999 and null for all extra columns.
//   • _UID / _SourceUID are internal and never appear in the output.
//
// AUTO-FIX
//   Stop <= Start with valid Duration  → Stop is silently recalculated as
//                                        Start + Duration (minutes). No flag added.
//   Stop <= Start with null/zero Dur  → hard error with the offending row identified.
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
        DurationCol     as text
    ) as table =>

    let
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

        // ── LAYER 1B: auto-fix Stop <= Start using DurationCol ────────────────
        // Identify rows that cannot be auto-corrected (Duration null or <= 0).
        // Hard-fail on the first such row with a clear identifying message.
        UnfixableRows = Table.SelectRows(CoreTable, each
                          Record.Field(_, StopCol) <= Record.Field(_, StartCol)
                          and (Record.Field(_, DurationCol) = null
                               or Number.From(Record.Field(_, DurationCol)) <= 0)),
        CoreChecked   = if Table.RowCount(UnfixableRows) > 0 then
                          let R = UnfixableRows{0}
                          in error Error.Record(
                               "Expression.Error",
                               "Cannot auto-correct row: Stop <= Start and Duration is null "
                               & "or <= 0. Identify the row: "
                               & EmpIDCol        & "=" & Text.From(Record.Field(R, EmpIDCol))        & ", "
                               & TrackingDateCol & "=" & Text.From(Record.Field(R, TrackingDateCol)) & ", "
                               & StartCol        & "=" & DateTime.ToText(Record.Field(R, StartCol), "yyyy-MM-dd HH:mm") & ", "
                               & StopCol         & "=" & DateTime.ToText(Record.Field(R, StopCol),  "yyyy-MM-dd HH:mm") & ", "
                               & DurationCol     & "=" & Text.From(Record.Field(R, DurationCol)),
                               Record.SelectFields(R, {EmpIDCol, TrackingDateCol,
                                                       StartCol, StopCol, DurationCol}))
                        else CoreTable,

        // Add _EffectiveStop -- the stop value used by the event scan.
        //   Valid rows:  _EffectiveStop = StopCol (unchanged)
        //   Auto-fixed:  _EffectiveStop = StartCol + DurationCol minutes
        // DurationCol is assumed to be numeric minutes (matching the output convention).
        WithEffectiveStop = Table.AddColumn(CoreChecked, "_EffectiveStop",
                              each if Record.Field(_, StopCol) <= Record.Field(_, StartCol)
                                   then Record.Field(_, StartCol) +
                                        #duration(0, 0,
                                          Number.From(Record.Field(_, DurationCol)), 0)
                                   else Record.Field(_, StopCol)),

        // ── LAYER 2: pre-sort → group (local) → event scan per group ─────────
        // Pre-sort on group keys enables GroupKind.Local, converting Table.Group
        // from a global hash/sort pass into a streaming O(n) single pass.
        SortedClean = Table.Sort(WithEffectiveStop, {
                        {EmpIDCol,        Order.Ascending},
                        {TrackingDateCol, Order.Ascending}
                      }),

        // fnProcessGroup: called once per group; returns a flat list of 5-tuples
        //   {SquashedStart, SquashedStop, Rank, _SourceUID, Duration_minutes}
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
                            // Winning segment: lowest rank in Active list
                            let
                                MinR   = List.Min(List.Transform(st[Active], each _{0})),
                                Winner = List.First(List.Select(st[Active], each _{0} = MinR))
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
                    NewActive =
                        if etype = 1
                        then st[Active] & {{erank, euid}}          // Start: add
                        else List.Select(st[Active], each _{0} <> erank)  // Stop: remove
                in
                    [Active = NewActive, LastTime = NewLastTime, Segs = NewSegs]
            )
        in
            List.Combine(FinalState[Segs]),  // flatten wrappers → flat 5-tuples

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
        SquashedTable = Table.SelectColumns(Cleaned, Table.ColumnNames(SourceTable))
    in
        SquashedTable

in
    fnSquashSchedule
