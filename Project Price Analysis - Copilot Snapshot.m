let
    Source = Table.Buffer(PriceAnalysis),
    Rows = (kind as text) as table => Table.SelectRows(Source, each [RecordType] = kind),
    TextValue = (value as any) as text => if value = null or value = "" then "unavailable"
        else Text.Replace(Text.Replace(Text.From(value, "en-US"), "#(cr)", " "), "#(lf)", " "),
    NumberValue = (value as nullable number, format as text) as text =>
        if value = null then "unavailable" else Number.ToText(value, format, "en-US"),
    Money = (value as nullable number) as text => NumberValue(value, "0.00;-0.00;0.00"),
    Rate = (value as nullable number) as text => NumberValue(value, "0.0000;-0.0000;0.0000"),
    Pct = (value as nullable number) as text => NumberValue(value, "0.00%;-0.00%;0.00%"),
    Description = (value as any) as text => let label = TextValue(value)
        in if Text.Length(label) <= 140 then label else Text.Start(label, 137) & "...",
    Row = (kind as text, evidence as text) as record => [RecordType = kind, Evidence = evidence],
    At = (file as nullable text, sheet as nullable text, rowNumber as nullable number) as text =>
        Text.Combine(List.RemoveNulls({file, sheet,
            if rowNumber = null then null else "row " & TextValue(rowNumber)}), " / "),
    ProjectAt = (line as record) as text => At(line[ProjectWorkbook], line[ProjectSheet], line[ProjectRow]),
    HistoryAt = (line as record) as text => At(line[HistoricalWorkbook], line[HistoricalSheet], line[HistoricalRow]),
    Item = (line as record) as text => line[Package] & " / item " & TextValue(line[Item]) & " / " & Description(line[Description]),
    MatchLine = (kind as text, line as record, rank as nullable number) as record => Row(kind,
        (if rank = null then "" else "Rank " & TextValue(rank) & " | ") & Item(line) &
        " | service " & TextValue(line[HistoricalService]) & " | UoM " & TextValue(line[ProjectUnit]) &
        " | Price Level " & TextValue(line[PriceLevel]) & " | currency " & TextValue(line[Currency]) &
        " | current rate " & Rate(line[ProjectRate]) & " | historical 2026 rate " & Rate(line[Historical2026Rate]) &
        " | rate delta " & Rate(line[VariancePerUnit]) & " (" & Pct(line[VariancePct]) & ")" &
        " | qty " & TextValue(line[Quantity]) & " | impact " & Money(line[Impact]) &
        " | flag " & (if line[RateFlag] = null then "none" else line[RateFlag]) &
        " | project " & ProjectAt(line) & " | history " & HistoryAt(line)),
    SummaryTable = Rows("Summary"),
    CoverageTable = Rows("Coverage"),
    MatchedTable = Rows("Matched"),
    UnmatchedTable = Rows("Unmatched"),
    ExceptionsTable = Rows("Exception"),
    AuditTable = Rows("Audit"),
    Portfolio = SummaryTable{[Package = "PORTFOLIO"]},
    Readable = Table.SelectRows(CoverageTable, each [ProjectWorkbook] <> null),
    Incomplete = Table.SelectRows(CoverageTable, each [Status] <> "PACKAGE_READ"),
    HistoryInfo = Table.SelectRows(AuditTable, each Text.StartsWith([Status], "HISTORY_") and
        (List.Contains({"HISTORY_METHOD", "HISTORY_READ_ERROR", "HISTORY_ASSUMPTIONS_INVALID", "HISTORY_HEADER_ERROR", "HISTORY_EMPTY"}, [Status]))),
    HistoryFirst = if Table.IsEmpty(HistoryInfo) then null else Table.First(HistoryInfo),
    HistoryFile = if HistoryFirst = null then "unavailable" else TextValue(HistoryFirst[ProjectWorkbook]),
    HistoryTab = if HistoryFirst = null then "unavailable" else "RawData_Inflated",
    Title = {Row("Run", "PROJECT PRICE ANALYSIS SNAPSHOT | Excel Power Query | currency " & TextValue(Portfolio[Currency]) &
        " | historical source " & HistoryFile & " / " & HistoryTab &
        " | reporting price level 2026 | " & (if Table.IsEmpty(Incomplete) then "all expected packages read" else "partial coverage") &
        " | missing or blocked: " & (if Table.IsEmpty(Incomplete) then "none" else Text.Combine(Incomplete[Package], ", ")) &
        " | named workbooks read or attempted: " & (if Table.IsEmpty(Readable) then "none" else Text.Combine(Readable[Package], ", ")) &
        " | complete results and row-level sources are in the local PriceAnalysis worksheet.")},
    Summary = List.Transform(Table.ToRecords(SummaryTable), each Row("Summary",
        [Package] & " | status " & [Status] & " | Sch5 lines " & TextValue([DetailRowCount]) &
        " | rate matches " & TextValue([MatchedCount]) & " | costed matches " & TextValue([QuantifiedCount]) &
        " | unmatched " & TextValue([UnmatchedCount]) & " | exceptions " & TextValue([ExceptionCount]) &
        " | outliers " & TextValue([OutlierCount]) & " | current comparable cost " & Money([ProjectExtended]) &
        " | comparable historical cost " & Money([BaselineExtended]) & " | financial impact " & Money([Impact]) &
        " (" & Pct([VariancePct]) & ")" & " | known priced scope " & Money([KnownProjectTotal]) &
        " | known unmatched scope " & Money([KnownUnmatchedTotal]))),
    Coverage = List.Transform(Table.ToRecords(CoverageTable), each Row("Coverage",
        [Package] & " | " & [Status] & " | Sch5 read " & TextValue([Sch5SheetsRead]) & " of " & TextValue([Sch5Sheets]) &
        " | currency " & TextValue([Currency]) & " | workbook " & TextValue([ProjectWorkbook]))),
    AuditCounts = (table as table, kind as text) as list => let
        Counts = Table.Sort(Table.Group(table, {"Status"}, {{"Count", each Table.RowCount(_), Int64.Type}}),
            {{"Count", Order.Descending}, {"Status", Order.Ascending}})
    in
        if Table.IsEmpty(Counts) then {} else {Row(kind, Text.Combine(List.Transform(Table.ToRecords(Counts),
            each [Status] & "=" & TextValue([Count])), " | "))},
    Ranked = (column as text, maximum as number, kind as text) as list => let
        matching = Table.SelectRows(MatchedTable, each let rank = Record.Field(_, column)
            in rank <> null and rank <= maximum)
    in
        List.Transform(Table.ToRecords(Table.Sort(matching, {{column, Order.Ascending}})),
            each MatchLine(kind, _, Record.Field(_, column))),
    Drivers = Ranked("PortfolioImpactRank", 3, "Driver"),
    Outliers = Ranked("PortfolioOutlierRank", 10, "Outlier"),
    MatchedPreview = List.Transform(Table.ToRecords(Table.FirstN(MatchedTable, 10)), each MatchLine("Matched", _, null)),
    GapPreview = (table as table, kind as text, max as number) as list =>
        List.Transform(Table.ToRecords(Table.FirstN(table, max)), each Row(kind,
            Item(_) & " | " & [Status] & " | UoM " & TextValue([ProjectUnit]) & " | qty " & TextValue([Quantity]) &
            " | rate " & Rate([ProjectRate]) & " | current value " & Money([ProjectExtended]) &
            " | project " & ProjectAt(_) & (if [HistoricalWorkbook] = null then "" else " | history " & HistoryAt(_)))),
    PriorityCodes = {"SOURCE_PRICE_BASIS_NOTE", "PROJECT_SHEET_READ_ERROR", "PROJECT_HEADER_ERROR", "PACKAGE_CURRENCY_UNCONFIRMED", "PACKAGE_CURRENCY_MISMATCH"},
    PriorityAudits = Table.SelectRows(AuditTable, each List.Contains(PriorityCodes, [Status])),
    OtherAudits = Table.SelectRows(AuditTable, each not List.Contains(
        {"SCH5_SHEET_READ", "NON_SCH5_EXCLUDED"} & HistoryInfo[Status] & PriorityCodes, [Status])),
    AuditDetail = List.Transform(Table.ToRecords(Table.FirstN(Table.Combine({HistoryInfo, PriorityAudits, OtherAudits}), 12)),
        each Row("Audit", [Status] & " | " & (if [HistoricalWorkbook] <> null then HistoryAt(_) else ProjectAt(_)) &
            " | " & Text.Start(TextValue([Note]), 300))),
    EndMessage = Row("Scope", "Only the local PriceAnalysis worksheet contains every record. Summary counts represent the entire run. " &
        "Driver and Outlier are portfolio rankings. Matched, Unmatched, Exception and Audit rows here are a selection. " &
        "Blank and unconfirmed text quantities are unavailable, including literal '- 0'. Use the same known positive project quantities on both sides."),
    CandidateRows = Title & Summary & Coverage & AuditCounts(AuditTable, "Audit counts") &
        AuditCounts(ExceptionsTable, "Exception counts") & {EndMessage} & Drivers & Outliers &
        MatchedPreview & GapPreview(UnmatchedTable, "Unmatched", 6) & GapPreview(ExceptionsTable, "Exception", 4) & AuditDetail,
    // Allow for CSV quoting, separators, line endings and the final budget note.
    Budget = 24000,
    Quote = Character.FromNumber(34),
    RowSize = (entry as record) as number => 8 + Text.Length(entry[RecordType]) +
        Text.Length(Text.Replace(entry[Evidence], Quote, Quote & Quote)),
    Chosen = List.Accumulate(CandidateRows, [Rows = {}, Size = 0, Omitted = 0], (state, entry) =>
        if state[Size] + RowSize(entry) > Budget then [Rows = state[Rows], Size = state[Size], Omitted = state[Omitted] + 1]
        else [Rows = state[Rows] & {entry}, Size = state[Size] + RowSize(entry), Omitted = state[Omitted]]),
    Final = Chosen[Rows] & {Row("Snapshot limit", if Chosen[Omitted] = 0 then "No selected rows were removed by the size limit."
        else TextValue(Chosen[Omitted]) & " selected rows were removed to meet the attachment size limit. Verify complete ranks and details in PriceAnalysis.")}
in
    Table.FromRecords(Final, type table [RecordType = text, Evidence = text])
