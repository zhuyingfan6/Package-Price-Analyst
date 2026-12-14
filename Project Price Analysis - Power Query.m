let
    // Edit these two paths. Put only source workbooks in InputFolder.
    InputFolder = "C:\Project Price Analysis\Packages",
    HistoryFile = "C:\Project Price Analysis\2019-2024_OA_latest_Price_Level_per_Service.xlsx.xlsx",
    // Confirm each package currency before replacing null with its three-letter code.
    PackageCurrencies = [PA1 = null, PA2 = null, PA3 = "HKD", PA4 = null,
        PB1 = null, PB2 = null, PB3 = null, PB4 = null, PB5 = null, PB6 = null],
    PortfolioCurrency = "HKD",
    HistorySheet = "RawData_Inflated",
    AssumptionsSheet = "Assumptions",
    HeaderScanRows = 80,
    SubtotalTolerance = 0.01,
    ExpectedPackages = Record.FieldNames(PackageCurrencies),
    ProjectHeaders = {"ITEM", "DETAIL DESCRIPTION", "UNIT", "EST. QTY", "UNIT PRICE", "SUB-TOTAL PRICE"},
    HistoryHeaders = {"SHORT TEXT - SERVICE DESCRIPTION", "SERVICE", "BUN", "UNIT PRICE", "PRICE LEVEL",
        "INFLATED UNIT PRICE @ 2026 (3% P.A.)", "CURRENCY PO"},
    HistoryName = List.Last(Text.SplitAny(HistoryFile, "\/")),
    WorkbookOptions = [UseHeaders = false, DelayTypes = true, InferSheetDimensions = true],
    Digits = {"0".."9"},

    CleanText = (value as any) as nullable text => let
        source = try Text.From(value, "en-US") otherwise null,
        whitespace = " " & Character.FromNumber(160) & Character.FromNumber(8239) & "#(tab)#(cr)#(lf)",
        words = if source = null then {} else List.Select(Text.SplitAny(source, whitespace), each _ <> "")
    in
        if List.IsEmpty(words) then null else Text.Combine(words, " "),
    Key = (value as any) as nullable text => let cleaned = CleanText(value)
        in if cleaned = null then null else Text.Upper(cleaned, "en-US"),
    NumberValue = (value as any) as nullable number => let
        cleaned = CleanText(value),
        parsed = if Value.Is(value, type number) then value
            else if not Value.Is(value, type text) or cleaned = null then null
            else if List.Contains({"- 0", "-", "—", "–"}, cleaned) then null
            else try Number.FromText(cleaned, "en-US") otherwise null
    in
        if parsed = null or Number.IsNaN(parsed) or Number.Abs(parsed) = #infinity then null else parsed,
    Read = (cells as list, position as number) as any => try cells{position} otherwise null,
    ErrorAt = (cells as list, position as number) as logical => (try cells{position})[HasError],
    Field = (cells as list, header as record, title as text) as any => Read(cells, Record.Field(header, title)),
    HasValue = (value as any) as logical => let cleaned = CleanText(value)
        in cleaned <> null and not List.Contains({"- 0", "-", "—", "–"}, cleaned),
    AsRows = (data as table) as list => List.Buffer(Table.ToRows(data)),
    FindHeaders = (rows as list, labels as list, maxDepth as number) as list => let
        normalized = List.Transform(List.FirstN(rows, HeaderScanRows),
            (row) => List.Transform(List.Positions(row), (i) => Key(Read(row, i)))),
        starts = List.Select(List.Positions(normalized), (i) => List.Contains(normalized{i}, labels{0})),
        candidates = List.Combine(List.Transform(starts, (start) => List.Transform({1..maxDepth}, (depth) => let
            block = List.Range(normalized, start, depth),
            columns = List.Transform(labels, (label) => List.Distinct(List.Combine(List.Transform(block,
                (line) => List.PositionOf(line, label, Occurrence.All))))),
            unique = List.MatchesAll(columns, each List.Count(_) = 1),
            positions = if unique then List.Transform(columns, each _{0}) else {}
        in
            if unique and List.Count(List.Distinct(positions)) = List.Count(labels) then
                [Start = start, End = start + List.Count(block), Map = Record.FromList(positions, labels)]
            else null
        ))),
        complete = List.RemoveNulls(candidates),
        firstAtEachPosition = List.Transform(List.Distinct(List.Transform(complete, each [Start])),
            (position) => List.First(List.Select(complete, each [Start] = position)))
    in
        firstAtEachPosition,
    Audit = (status as text, pkg as nullable text, workbook as nullable text, sheet as nullable text,
        row as nullable number, note as text) as record =>
        [RecordType = "Audit", Package = pkg, Status = status, ProjectWorkbook = workbook,
            ProjectSheet = sheet, ProjectRow = row, Note = note],
    TryMessage = (attempt as record) as text => try Text.From(attempt[Error][Message]) otherwise "Read failed.",
    OpenHistory = try Excel.Workbook(File.Contents(HistoryFile), WorkbookOptions),
    GetHistoryRows = if OpenHistory[HasError] then OpenHistory
        else try AsRows(OpenHistory[Value]{[Item = HistorySheet, Kind = "Sheet"]}[Data]),
    GetAssumptionRows = if OpenHistory[HasError] then OpenHistory
        else try AsRows(OpenHistory[Value]{[Item = AssumptionsSheet, Kind = "Sheet"]}[Data]),
    AssumptionValues = (label as text) as list => if GetAssumptionRows[HasError] then {}
        else List.Transform(List.Select(GetAssumptionRows[Value], each Key(Read(_, 0)) = label), each NumberValue(Read(_, 1))),
    InflationValues = AssumptionValues("ANNUAL INFLATION RATE"),
    TargetYearValues = AssumptionValues("TARGET PRICE YEAR"),
    Inflation = if List.Count(InflationValues) = 1 then InflationValues{0} else null,
    TargetYear = if List.Count(TargetYearValues) = 1 then TargetYearValues{0} else null,
    ValidAssumptions = Inflation <> null and Number.Abs(Inflation - 0.03) < 0.000000001 and TargetYear = 2026,
    HistoryRows = if GetHistoryRows[HasError] then {} else GetHistoryRows[Value],
    HistoryHeader = List.First(FindHeaders(HistoryRows, HistoryHeaders, 1), null),
    HistoryItems = if HistoryHeader = null or not ValidAssumptions then {} else let
        columns = HistoryHeader[Map],
        from = HistoryHeader[End],
        locations = List.Skip(List.Positions(HistoryRows), from),
        parsed = List.Transform(locations, (i) => let
            cells = HistoryRows{i},
            readField = (label as text) as any => Field(cells, columns, label),
            service = CleanText(readField("SERVICE")),
            description = CleanText(readField("SHORT TEXT - SERVICE DESCRIPTION")),
            base = NumberValue(readField("UNIT PRICE")),
            cached = NumberValue(readField("INFLATED UNIT PRICE @ 2026 (3% P.A.)")),
            year = NumberValue(readField("PRICE LEVEL")),
            validYear = year <> null and year >= 2019 and year <= 2024 and Number.RoundDown(year) = year,
            recomputed = if not validYear or base = null then null
                else base * Number.Power(1 + Inflation, TargetYear - year),
            cacheError = ErrorAt(cells, Record.Field(columns, "INFLATED UNIT PRICE @ 2026 (3% P.A.)")),
            cacheMismatch = if cached = null or recomputed = null then false
                else Number.Abs(cached - recomputed) > SubtotalTolerance
        in
            [DescriptionKey = Key(description), HistoricalDescription = description, HistoricalService = service,
                HistoricalUnit = CleanText(readField("BUN")), HistoricalCurrency = Key(readField("CURRENCY PO")),
                HistoricalRow = i + 1, PriceLevel = if validYear then year else null,
                HistoricalOriginalRate = base, Historical2026Rate = recomputed,
                HistoricalRateSource = if cached = null then "Recomputed from Unit Price, Price Level and Assumptions"
                    else "Verified against inflated column and recomputed from Unit Price, Price Level and Assumptions",
                HistoryInputIssue = if cacheError then "Historical inflated-price cell contains an Excel error."
                    else if cached = null and HasValue(readField("INFLATED UNIT PRICE @ 2026 (3% P.A.)")) then
                        "Historical inflated-price cell is nonnumeric."
                    else if cacheMismatch then "Historical inflated price differs from the documented calculation."
                    else if base = null then "Historical Unit Price is blank, nonnumeric or an Excel error."
                    else null]
        )
    in
        List.Select(parsed, each [DescriptionKey] <> null or [HistoricalService] <> null),
    HistoryByKey = Table.Group(Table.FromRecords(List.Select(HistoryItems, each [DescriptionKey] <> null),
        {"DescriptionKey", "HistoricalDescription", "HistoricalService", "HistoricalUnit", "HistoricalCurrency",
            "HistoricalRow", "PriceLevel", "HistoricalOriginalRate", "Historical2026Rate", "HistoricalRateSource", "HistoryInputIssue"}),
        {"DescriptionKey"}, {{"History", (items as table) as record => let
            all = Table.ToRecords(items),
            years = List.RemoveNulls(List.Transform(all, each [PriceLevel])),
            latest = if List.IsEmpty(years) then null else List.Max(years),
            leaders = List.Select(all, each [PriceLevel] = latest),
            signatures = List.Distinct(List.Transform(leaders, each
                {Key([HistoricalUnit]), [HistoricalCurrency], [HistoricalOriginalRate], [HistoryInputIssue]})),
            chosen = Table.ToRecords(Table.Sort(Table.FromRecords(leaders), {{"HistoricalRow", Order.Ascending}})){0},
            invalidYears = List.Count(all) - List.Count(years),
            issue = if List.IsEmpty(years) then "No historical Price Level is a valid year in 2019–2024."
                else if List.Count(signatures) > 1 then "Conflicting rows share the latest historical Price Level."
                else chosen[HistoryInputIssue],
            chosenFields = if issue = null then chosen else Record.TransformFields(chosen,
                {{"HistoricalOriginalRate", each null}, {"Historical2026Rate", each null},
                 {"HistoricalRow", each null}, {"HistoricalService", each null}, {"HistoricalRateSource", each null},
                 {"HistoricalUnit", each null}, {"HistoricalCurrency", each null}})
        in
            Record.Combine({chosenFields, [HistoryIssue = issue, HistoricalCandidateRows =
                Text.Combine(List.Transform(List.Sort(List.Transform(all, each [HistoricalRow])), each Text.From(_)), ", "),
                LatestYearRowCount = List.Count(leaders), HistoricalCandidateCount = List.Count(all),
                InvalidYearCount = invalidYears]}), type record}}),
    HistoryReady = ValidAssumptions and HistoryHeader <> null and not Table.IsEmpty(HistoryByKey),
    HistoryAudit = if GetHistoryRows[HasError] then
        {Audit("HISTORY_READ_ERROR", null, HistoryName, HistorySheet, null, TryMessage(GetHistoryRows))}
        else if not ValidAssumptions then
            {Audit("HISTORY_ASSUMPTIONS_INVALID", null, HistoryName, AssumptionsSheet, null,
                "Expected one Annual inflation rate of 3% and one Target price year of 2026 in columns A:B.")}
        else if HistoryHeader = null then
            {Audit("HISTORY_HEADER_ERROR", null, HistoryName, HistorySheet, null, "Required historical headers were not found.")}
        else if not HistoryReady then
            {Audit("HISTORY_EMPTY", null, HistoryName, HistorySheet, null, "No historical descriptions were imported.")}
        else {Audit("HISTORY_METHOD", null, HistoryName, AssumptionsSheet, null,
            "Latest Price Level by description. Baseline = historical Unit Price × (1 + 3%)^(2026 − Price Level). Assumptions!B2:B3 in supplied workbook. Currency comes from Currency PO. No currency conversion.")},
    HistoryRowAudits = List.Transform(List.Select(HistoryItems, each [DescriptionKey] = null), each
        Audit("HISTORY_MISSING_DESCRIPTION", null, HistoryName, HistorySheet, [HistoricalRow],
            "Historical service line was excluded because its description was blank.")),
    HistoryKeyAudits = List.RemoveNulls(List.Transform(Table.ToRecords(HistoryByKey), each let
        selected = [History]
    in
        if selected[HistoryIssue] = null and selected[HistoricalCandidateCount] = 1 then null
        else Record.Combine({
            [RecordType = "Audit", Status = if selected[HistoryIssue] <> null then "HISTORY_KEY_BLOCKED"
                    else if selected[InvalidYearCount] > 0 then "HISTORY_INVALID_YEAR_EXCLUDED"
                    else if selected[LatestYearRowCount] > 1 then "HISTORY_IDENTICAL_TIE" else "HISTORY_LATEST_SELECTED",
                HistoricalWorkbook = HistoryName, HistoricalSheet = HistorySheet, Description = selected[HistoricalDescription],
                Note = if selected[HistoryIssue] <> null then selected[HistoryIssue]
                    else if selected[InvalidYearCount] > 0 then "Excluded " & Text.From(selected[InvalidYearCount]) &
                        " rows with invalid Price Levels and used the latest valid year."
                    else if selected[LatestYearRowCount] > 1 then "Latest-year rows agree on unit, currency and original rate. Kept the first source row."
                    else "Kept the newest Price Level for this description."],
            Record.SelectFields(selected, {"PriceLevel", "HistoricalRow", "HistoricalCandidateRows"})
        }))),

    PackageId = (name as text) as list => let
        text = Text.Upper(name, "en-US"),
        alphanumeric = {"A".."Z"} & Digits,
        marked = Text.Combine(List.Transform(Text.ToList(text), each if List.Contains(alphanumeric, _) then _ else " ")),
        tokens = List.Distinct(Text.Split(marked, " "))
    in
        List.Intersect({ExpectedPackages, tokens}),
    IsFooter = (value as any) as logical => let
        token = Key(value),
        first = if token = null then null else Text.BeforeDelimiter(token & ":", ":")
    in
        List.Contains({"TOTAL", "SUBTOTAL", "SUB-TOTAL", "GRAND TOTAL", "SECTION TOTAL", "NOTES", "NOTE", "REMARKS"}, first),
    IsDottedItem = (value as nullable text) as logical => let
        parts = if value = null then {} else Text.Split(value, ".")
    in
        List.Count(parts) > 1 and List.MatchesAll(parts, each _ <> "" and Text.Select(_, Digits) = _),
    ProjectSheetItems = (sheet as record, package as text, workbook as text, currency as nullable text) as record => let
        name = sheet[Item],
        rows = AsRows(sheet[Data]),
        headers = FindHeaders(rows, ProjectHeaders, 3),
        header = List.First(headers, null),
        locations = if header = null then {} else List.Select(List.Skip(List.Positions(rows), header[End]),
            (i) => not List.AnyTrue(List.Transform(headers, each i >= [Start] and i < [End]))),
        parsed = List.Transform(locations, (i) => let
            cells = rows{i},
            columns = List.Last(List.Select(headers, each [End] <= i))[Map],
            readField = (label as text) as any => Field(cells, columns, label),
            item = CleanText(readField("ITEM")),
            description = CleanText(readField("DETAIL DESCRIPTION")),
            unit = CleanText(readField("UNIT")),
            rawQty = readField("EST. QTY"),
            rawRate = readField("UNIT PRICE"),
            rawSubtotal = readField("SUB-TOTAL PRICE"),
            qtyError = ErrorAt(cells, Record.Field(columns, "EST. QTY")),
            rateError = ErrorAt(cells, Record.Field(columns, "UNIT PRICE")),
            subtotalError = ErrorAt(cells, Record.Field(columns, "SUB-TOTAL PRICE")),
            qty = NumberValue(rawQty),
            rate = NumberValue(rawRate),
            subtotal = NumberValue(rawSubtotal),
            activeValues = HasValue(rawQty) or HasValue(rawRate) or (subtotal <> null and subtotal <> 0) or
                qtyError or rateError,
            // Detect header repeats and structural rows without consuming adjacent line items.
            structure = List.Contains({"DETAIL DESCRIPTION"}, Key(description)) or IsFooter(description) or IsFooter(item) or
                IsFooter(rawRate) or (unit = null and qty = null and rate = null and description = null and item = null),
            candidate = not structure and description <> null and (unit <> null or activeValues),
            badDescription = not structure and description = null and (unit <> null or qtyError or rateError or
                (item <> null and (qty <> null or rate <> null))),
            basisRemark = IsFooter(item) and description <> null and
                List.AnyTrue(List.Transform({"QUOTE", "RATE", "PRICE"}, each Text.Contains(Key(description), _))),
            prefix = if description = null then null else Text.BeforeDelimiter(description & " ", " "),
            embedded = item = null and IsDottedItem(prefix),
            shortDescription = if embedded then Text.Trim(Text.Range(description, Text.Length(prefix))) else description,
            current = if qty = null or qty < 0 or rate = null or rate < 0 then null else qty * rate,
            auditNote = Text.Combine(List.RemoveNulls({
                if not embedded and item = null then "Item identifier is blank." else null,
                if embedded then "Item identifier taken from an explicit dotted prefix in Detail Description." else null,
                if qtyError then "Project quantity cell contains an Excel error. Open, recalculate and save the source."
                    else if Key(rawQty) = "- 0" then "Quantity uses the '- 0' placeholder. No financial impact calculated."
                    else if qty = null then "Quantity is blank or nonnumeric. No financial impact calculated."
                    else if qty < 0 then "Negative quantity. No financial impact calculated." else null,
                if rateError then "Project Unit Price cell contains an Excel error. Open, recalculate and save the source."
                    else if rate = null then "Project Unit Price is blank, a placeholder, or nonnumeric. Check formula caches."
                    else if rate < 0 then "Project Unit Price is negative." else null,
                if subtotalError then "Project subtotal cell contains an Excel error." else
                    if subtotal <> null and current <> null and Number.Abs(subtotal - current) > SubtotalTolerance then
                        "Stated subtotal differs from quantity × rate. Review source."
                    else if current <> null and subtotal = null then "Stated subtotal is unavailable. Project extension uses quantity × rate."
                    else null
            }), " ")
        in
            if candidate then [Package = package, ProjectWorkbook = workbook, ProjectSheet = name, ProjectRow = i + 1,
                Item = if embedded then prefix else item, Description = shortDescription, SourceDescription = description,
                DescriptionKey = Key(shortDescription), ProjectUnit = unit, Quantity = qty, ProjectRate = rate,
                StatedSubtotal = subtotal, ProjectExtended = current, Currency = currency, InputNote = auditNote]
            else if basisRemark then Audit("SOURCE_PRICE_BASIS_NOTE", package, workbook, name, i + 1, description)
            else if badDescription then Audit("PROJECT_MISSING_DESCRIPTION", package, workbook, name, i + 1,
                "A priced or measured row was excluded because its Detail Description was blank or an Excel error.")
            else null),
        detail = List.Select(List.RemoveNulls(parsed), each not Record.HasFields(_, "RecordType")),
        lineAudits = List.Select(List.RemoveNulls(parsed), each Record.HasFields(_, "RecordType")),
        sheetAudit = if header = null then
            Audit("PROJECT_HEADER_ERROR", package, workbook, name, null,
                "The six required columns were not uniquely identified within an adjacent one-to-three-row header. Review the sheet layout.")
            else Audit(if List.IsEmpty(detail) then "EMPTY_SCH5_SHEET" else "SCH5_SHEET_READ", package, workbook, name,
                header[Start] + 1, Text.From(List.Count(detail)) & " detail rows imported. Header end row(s): " &
                    Text.Combine(List.Transform(headers, each Text.From([End])), ", ") & ".")
    in
        [Details = detail, Audits = {sheetAudit} & lineAudits, Readable = header <> null],

    FolderAttempt = try Folder.Contents(InputFolder),
    WorkbookFiles = if FolderAttempt[HasError] then {} else Table.ToRecords(Table.SelectRows(FolderAttempt[Value], each
        not Text.StartsWith([Name], "~$") and List.Contains({".xlsx", ".xlsm"}, Text.Lower([Extension] ?? "")) and
        Text.Upper([Name]) <> Text.Upper(HistoryName))),
    FilesWithIds = List.Transform(WorkbookFiles, each Record.AddField(_, "PackageIds", PackageId([Name]))),
    FileAudits = if FolderAttempt[HasError] then {Audit("PACKAGE_FOLDER_ERROR", null, null, null, null, TryMessage(FolderAttempt))}
        else List.Transform(List.Select(FilesWithIds, each List.Count([PackageIds]) <> 1), each
            Audit("UNASSIGNED_WORKBOOK", null, [Name], null, null,
                "The file name must contain one standalone package token such as PA3. This workbook was skipped.")),
    ReadPackage = (package as text) as record => let
        files = List.Select(FilesWithIds, each [PackageIds] = {package}),
        count = List.Count(files),
        file = if count = 1 then files{0} else null,
        currency = Key(Record.Field(PackageCurrencies, package)),
        attempt = if file = null then null else try Excel.Workbook(file[Content], WorkbookOptions),
        sheets = if attempt = null or attempt[HasError] then {} else Table.ToRecords(Table.SelectRows(attempt[Value],
            each [Kind] = "Sheet" and Text.StartsWith([Item], "Sch5", Comparer.OrdinalIgnoreCase))),
        externalTabs = if attempt = null or attempt[HasError] then {} else Table.SelectRows(attempt[Value],
            each [Kind] = "Sheet" and not Text.StartsWith([Item], "Sch5", Comparer.OrdinalIgnoreCase))[Item],
        parsed = if file = null then {} else List.Transform(sheets, (sheet) => let
            result = try ProjectSheetItems(sheet, package, file[Name], currency)
        in
            if result[HasError] then [Details = {}, Readable = false,
                Audits = {Audit("PROJECT_SHEET_READ_ERROR", package, file[Name], sheet[Item], null, TryMessage(result))}]
            else result[Value]),
        readCount = List.Count(List.Select(parsed, each [Readable])),
        details = List.Combine(List.Transform(parsed, each [Details])),
        status = if FolderAttempt[HasError] then "FOLDER_UNAVAILABLE" else if count = 0 then "MISSING_PACKAGE"
            else if count > 1 then "DUPLICATE_PACKAGE" else if attempt[HasError] then "WORKBOOK_READ_ERROR"
            else if List.IsEmpty(sheets) then "NO_SCH5_SHEETS" else if readCount < List.Count(sheets) then "PARTIAL_SCH5_READ"
            else if List.IsEmpty(details) then "NO_DETAIL_ROWS" else "PACKAGE_READ",
        note = if status = "FOLDER_UNAVAILABLE" then "Package folder could not be opened."
            else if status = "MISSING_PACKAGE" then "Expected package file is absent."
            else if status = "DUPLICATE_PACKAGE" then "Keep one workbook for this package. Skipped files: " &
                Text.Combine(List.Transform(files, each [Name]), "; ")
            else if status = "WORKBOOK_READ_ERROR" then TryMessage(attempt)
            else if status = "NO_SCH5_SHEETS" then "The workbook contains no worksheet beginning with Sch5."
            else if status = "PARTIAL_SCH5_READ" then "One or more Sch5 sheets could not be read. See audit rows."
            else if status = "NO_DETAIL_ROWS" then "Sch5 headers were found but no detail rows were imported."
            else "All Sch5 worksheets were read. Review detail exceptions before using results.",
        currencyAudit = if file = null then {} else if currency = null then
            {Audit("PACKAGE_CURRENCY_UNCONFIRMED", package, file[Name], null, null,
                "Confirm the source currency and enter its code in PackageCurrencies before accepting any rate comparison.")}
            else if currency <> PortfolioCurrency then {Audit("PACKAGE_CURRENCY_MISMATCH", package, file[Name], null, null,
                "The declared package currency differs from the portfolio reporting currency. Comparison has been blocked.")}
            else {},
        excludedAudit = if List.IsEmpty(externalTabs) then {} else {Audit("NON_SCH5_EXCLUDED", package, file[Name], null, null,
            "Worksheets outside the stated scope: " & Text.Combine(externalTabs, "; "))}
    in
        [Coverage = [RecordType = "Coverage", Package = package, Status = status, Currency = currency,
            ProjectWorkbook = if file = null then null else file[Name], Sch5Sheets = List.Count(sheets),
            Sch5SheetsRead = readCount, DetailRowCount = List.Count(details), Note = note],
            Details = details, Audits = List.Combine(List.Transform(parsed, each [Audits])) & currencyAudit & excludedAudit],
    Packages = List.Transform(ExpectedPackages, each ReadPackage(_)),
    CoverageRows = List.Transform(Packages, each [Coverage]),
    AllProjectItems = List.Combine(List.Transform(Packages, each [Details])),
    ProjectItems = Table.FromRecords(AllProjectItems, {"Package", "ProjectWorkbook", "ProjectSheet", "ProjectRow",
        "Item", "Description", "SourceDescription", "DescriptionKey", "ProjectUnit", "Quantity", "ProjectRate",
        "StatedSubtotal", "ProjectExtended", "Currency", "InputNote"}),
    Joined = Table.NestedJoin(ProjectItems, {"DescriptionKey"}, HistoryByKey, {"DescriptionKey"}, "Historical", JoinKind.LeftOuter),
    Compared = List.Transform(Table.ToRecords(Joined), (line) => let
        source = line[Historical],
        hist = if Table.IsEmpty(source) then null else source{0}[History],
        status = if not HistoryReady then "HISTORY_UNAVAILABLE" else if line[DescriptionKey] = null then "PROJECT_DESCRIPTION_MISSING"
            else if hist = null then "NO_HISTORY_DESCRIPTION" else if hist[HistoryIssue] <> null then "AMBIGUOUS_OR_INVALID_HISTORY"
            else if line[ProjectUnit] = null or hist[HistoricalUnit] = null then "UNIT_UNAVAILABLE"
            else if Key(line[ProjectUnit]) <> Key(hist[HistoricalUnit]) then "UNIT_MISMATCH"
            else if line[Currency] = null or hist[HistoricalCurrency] = null then "CURRENCY_UNCONFIRMED"
            else if line[Currency] <> hist[HistoricalCurrency] or line[Currency] <> PortfolioCurrency then "CURRENCY_MISMATCH"
            else if hist[Historical2026Rate] = null or hist[Historical2026Rate] <= 0 then "INVALID_HISTORICAL_RATE"
            else if line[ProjectRate] = null or line[ProjectRate] < 0 then "INVALID_PROJECT_RATE"
            else if line[Quantity] = null or line[Quantity] < 0 then "RATE_ONLY_NO_USABLE_QUANTITY"
            else if line[Quantity] = 0 then "MATCHED_ZERO_QUANTITY" else "MATCHED",
        comparable = List.Contains({"MATCHED", "MATCHED_ZERO_QUANTITY", "RATE_ONLY_NO_USABLE_QUANTITY"}, status),
        quantityEligible = comparable and line[Quantity] <> null and line[Quantity] >= 0,
        perUnit = if comparable then line[ProjectRate] - hist[Historical2026Rate] else null,
        pct = if comparable then perUnit / hist[Historical2026Rate] else null,
        flag = if not comparable then null else if Number.Round(pct, 12) > 0.30 then "CRITICAL OUTLIER"
            else if Number.Round(pct, 12) > 0.15 then "HIGH VARIANCE" else null,
        impact = if quantityEligible then perUnit * line[Quantity] else null,
        note = Text.Combine(List.Select({
            if hist = null then null else hist[HistoryIssue],
            line[InputNote]
        }, each _ <> null and _ <> ""), " "),
        evidence = if hist = null then [] else Record.Combine({[HistoricalWorkbook = HistoryName, HistoricalSheet = HistorySheet],
            Record.SelectFields(hist, {"HistoricalService", "HistoricalDescription", "HistoricalUnit", "HistoricalCurrency",
                "HistoricalRow", "HistoricalCandidateRows", "PriceLevel", "HistoricalOriginalRate", "Historical2026Rate", "HistoricalRateSource"})})
    in
        Record.Combine({Record.RemoveFields(line, {"Historical", "InputNote"}), evidence,
            [RecordType = if comparable then "Matched" else if status = "NO_HISTORY_DESCRIPTION" then "Unmatched" else "Exception",
                Status = status, RateFlag = flag, VariancePerUnit = perUnit, VariancePct = pct,
                BaselineExtended = if quantityEligible then line[Quantity] * hist[Historical2026Rate] else null,
                Impact = impact, AbsoluteImpact = if impact = null then null else Number.Abs(impact), Note = note]})),
    DetailColumns = {"RecordType", "Package", "Status", "Item", "Description", "ProjectUnit", "Quantity", "ProjectRate",
        "StatedSubtotal", "ProjectExtended", "HistoricalOriginalRate", "Historical2026Rate", "PriceLevel", "VariancePerUnit",
        "VariancePct", "RateFlag", "BaselineExtended", "Impact", "AbsoluteImpact", "Currency", "ProjectWorkbook", "ProjectSheet",
        "ProjectRow", "HistoricalWorkbook", "HistoricalSheet", "HistoricalRow", "HistoricalCandidateRows", "HistoricalService",
        "HistoricalDescription", "HistoricalUnit", "HistoricalCurrency", "HistoricalRateSource", "SourceDescription", "Note"},
    Detail = Table.Buffer(Table.FromRecords(Compared, DetailColumns, MissingField.UseNull)),
    Matched = Table.SelectRows(Detail, each [RecordType] = "Matched"),
    ImpactOrder = {{"AbsoluteImpact", Order.Descending}, {"Package", Order.Ascending},
        {"ProjectSheet", Order.Ascending}, {"ProjectRow", Order.Ascending}},
    OutlierOrder = List.Combine({{{"VariancePct", Order.Descending}}, List.Skip(ImpactOrder, 1)}),
    MatchKey = (row as record) as text => row[Package] & "|" & row[ProjectSheet] & "|" & Text.From(row[ProjectRow]),
    RankRows = (rows as table, sort as list) as record => let
        ordered = Table.ToRecords(Table.Sort(rows, sort))
    in
        Record.FromList(List.Transform(List.Positions(ordered), each _ + 1), List.Transform(ordered, each MatchKey(_))),
    ImpactRows = Table.SelectRows(Matched, each [Impact] <> null and [Impact] <> 0),
    OutlierRows = Table.SelectRows(Matched, each [RateFlag] <> null),
    PortfolioImpact = RankRows(ImpactRows, ImpactOrder),
    PortfolioOutliers = RankRows(OutlierRows, OutlierOrder),
    PackageImpact = Record.FromList(List.Transform(ExpectedPackages, (package) => RankRows(Table.SelectRows(ImpactRows,
        each [Package] = package), ImpactOrder)), ExpectedPackages),
    PackageOutliers = Record.FromList(List.Transform(ExpectedPackages, (package) => RankRows(Table.SelectRows(OutlierRows,
        each [Package] = package), OutlierOrder)), ExpectedPackages),
    RankedDetails = List.Transform(Table.ToRecords(Table.Sort(Detail,
        {{"RecordType", Order.Ascending}} & ImpactOrder)), (line) => let
        id = MatchKey(line),
        package = line[Package]
    in
        Record.Combine({line, [PortfolioImpactRank = Record.FieldOrDefault(PortfolioImpact, id),
            PackageImpactRank = Record.FieldOrDefault(Record.Field(PackageImpact, package), id),
            PortfolioOutlierRank = Record.FieldOrDefault(PortfolioOutliers, id),
            PackageOutlierRank = Record.FieldOrDefault(Record.Field(PackageOutliers, package), id)]})),
    SumMatched = (items as table, fieldName as text) as nullable number =>
        if Table.IsEmpty(items) then null else List.Sum(Table.Column(items, fieldName)),
    Summary = (package as text, all as table, coverage as list) as record => let
        matches = Table.SelectRows(all, each [RecordType] = "Matched"),
        quantified = Table.SelectRows(matches, each [Status] = "MATCHED"),
        knownProject = Table.SelectRows(all, each [Currency] = PortfolioCurrency and [ProjectExtended] <> null),
        knownUnmatched = Table.SelectRows(knownProject, each [RecordType] = "Unmatched"),
        baseline = SumMatched(quantified, "BaselineExtended"),
        project = SumMatched(quantified, "ProjectExtended"),
        impact = SumMatched(quantified, "Impact"),
        uncovered = List.Select(coverage, each [Status] <> "PACKAGE_READ"),
        matchedCount = Table.RowCount(matches),
        quantifiedCount = Table.RowCount(quantified),
        status = if List.IsEmpty(coverage) then "NO_PACKAGE" else if Table.IsEmpty(all) then "NO_DATA"
            else if quantifiedCount = 0 then "NO_QUANTIFIED_MATCHES" else if baseline = 0 then "ZERO_MATCHED_BASELINE"
            else if not List.IsEmpty(uncovered) or matchedCount > quantifiedCount then "PARTIAL_MATCHED_SCOPE"
            else "MATCHED_SCOPE"
    in
        [RecordType = "Summary", Package = package, Status = status, Currency = PortfolioCurrency,
            DetailRowCount = Table.RowCount(all), MatchedCount = matchedCount,
            QuantifiedCount = quantifiedCount,
            RateOnlyCount = Table.RowCount(Table.SelectRows(matches, each [Status] = "RATE_ONLY_NO_USABLE_QUANTITY")),
            ZeroQtyCount = Table.RowCount(Table.SelectRows(matches, each [Status] = "MATCHED_ZERO_QUANTITY")),
            UnmatchedCount = Table.RowCount(Table.SelectRows(all, each [RecordType] = "Unmatched")),
            ExceptionCount = Table.RowCount(Table.SelectRows(all, each [RecordType] = "Exception")),
            OutlierCount = Table.RowCount(Table.SelectRows(matches, each [RateFlag] <> null)),
            ProjectExtended = project, BaselineExtended = baseline, Impact = impact,
            KnownProjectTotal = SumMatched(knownProject, "ProjectExtended"),
            KnownProjectRowCount = Table.RowCount(knownProject),
            KnownUnmatchedTotal = SumMatched(knownUnmatched, "ProjectExtended"),
            KnownUnmatchedRowCount = Table.RowCount(knownUnmatched),
            VariancePct = if baseline = null or baseline = 0 then null else impact / baseline,
            PackagesRead = List.Count(coverage) - List.Count(uncovered), PackagesExpected = List.Count(coverage),
            Note = "Movement covers matched rows with positive quantities. Compare both sets of rates at the same project quantities. Estimated quantities are indicative."],
    SummaryRows = {Summary("PORTFOLIO", Detail, CoverageRows)} & List.Transform(ExpectedPackages, (package) =>
        Summary(package, Table.SelectRows(Detail, each [Package] = package), List.Select(CoverageRows, each [Package] = package))),
    AllAudits = HistoryAudit & HistoryRowAudits & HistoryKeyAudits & FileAudits & List.Combine(List.Transform(Packages, each [Audits])),
    OrderedColumns = DetailColumns & {"PortfolioImpactRank", "PackageImpactRank", "PortfolioOutlierRank", "PackageOutlierRank",
        "DetailRowCount", "MatchedCount", "QuantifiedCount", "RateOnlyCount", "ZeroQtyCount", "UnmatchedCount", "ExceptionCount", "OutlierCount",
        "PackagesRead", "PackagesExpected", "Sch5Sheets", "Sch5SheetsRead", "KnownProjectTotal", "KnownProjectRowCount",
        "KnownUnmatchedTotal", "KnownUnmatchedRowCount"},
    Result = Table.FromRecords(SummaryRows & CoverageRows & RankedDetails & AllAudits, OrderedColumns, MissingField.UseNull),
    DecimalColumns = {"Quantity", "ProjectRate", "StatedSubtotal", "ProjectExtended", "HistoricalOriginalRate",
        "Historical2026Rate", "VariancePerUnit", "BaselineExtended", "Impact", "AbsoluteImpact", "KnownProjectTotal", "KnownUnmatchedTotal"},
    IntegerColumns = {"PriceLevel", "ProjectRow", "HistoricalRow", "PortfolioImpactRank", "PackageImpactRank", "PortfolioOutlierRank",
        "PackageOutlierRank", "DetailRowCount", "MatchedCount", "QuantifiedCount", "RateOnlyCount", "ZeroQtyCount", "UnmatchedCount", "ExceptionCount",
        "OutlierCount", "PackagesRead", "PackagesExpected", "Sch5Sheets", "Sch5SheetsRead", "KnownProjectRowCount", "KnownUnmatchedRowCount"},
    TextColumns = List.Difference(OrderedColumns, DecimalColumns & IntegerColumns & {"VariancePct"}),
    Typed = Table.TransformColumnTypes(Result, List.Transform(TextColumns, each {_, type text}) &
        List.Transform(DecimalColumns, each {_, type number}) & List.Transform(IntegerColumns, each {_, Int64.Type}) &
        {{"VariancePct", Percentage.Type}}, "en-US")
in
    Typed
