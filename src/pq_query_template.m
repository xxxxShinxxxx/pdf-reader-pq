let
    Source = __PDF_CALL__,
    RawCols = Table.SelectColumns(Source, {"Id", "Name", "Kind", "Data"}, MissingField.UseNull),
    SelectedRows = __SELECT_ROWS__,
    MaxRows = __MAX_ROWS__,
    MaxColumns = __MAX_COLUMNS__,
    MaxCells = __MAX_CELLS__,
    MaxTextUnits = __MAX_TEXT_UNITS__,
    MaxCellUnits = __MAX_CELL_UNITS__,
    Reject = (code as text, detail as text) => error Error.Record(code, "PDFPQ:" & code & ": " & detail, null),
    CellText = (v as any) as text => try (if v = null then "" else Text.From(v)) otherwise Reject("INVALID_PQ_DATA", "PDF cell contains an unreadable value"),
    UnitLength = (s as text) as number => Binary.Length(Text.ToBinary(s, TextEncoding.Unicode, false)) / 2,
    Normalize = (item as record) as record =>
        let
            kind = Text.From(item[Kind]),
            originalId = try CellText(item[Id]) otherwise Reject("INVALID_PQ_DATA", "PDF item Id contains an unreadable value"),
            itemName = try CellText(item[Name]) otherwise Reject("INVALID_PQ_DATA", "PDF item Name contains an unreadable value"),
            itemId = if originalId <> "" then originalId else if itemName <> "" then itemName else Reject("INVALID_PQ_SCHEMA", "Missing PDF item identity"),
            sourceTable = if (try Value.Is(item[Data], type table) otherwise false) then item[Data] else Reject("INVALID_PQ_SCHEMA", "PDF Data is not a table"),
            width = Table.ColumnCount(sourceTable),
            count = Table.RowCount(sourceTable),
            outputCount = if count = 0 then 1 else count,
            rows = List.Buffer(List.Transform(Table.ToRows(sourceTable), (row) => List.Buffer(List.Transform(List.Positions(row), (i) => try CellText(row{i}) otherwise Reject("INVALID_PQ_DATA", "PDF cell contains an unreadable value"))))),
            tooLong = UnitLength(itemId) > MaxCellUnits or UnitLength(itemName) > MaxCellUnits or
                List.AnyTrue(List.Transform(rows, (row) => List.AnyTrue(List.Transform(row, (s) => UnitLength(s) > MaxCellUnits)))),
            textUnits = (UnitLength(itemId) + UnitLength(itemName)) * outputCount +
                List.Sum({0} & List.Transform(rows, (row) => List.Sum({0} & List.Transform(row, UnitLength))))
        in
            [Kind = kind, Id = itemId, Name = itemName, Width = width, OutputCount = outputCount, Rows = rows, TooLong = tooLong, TextUnits = textUnits],
    Items = List.Buffer(List.Transform(Table.ToRecords(SelectedRows), Normalize)),
    MaxWidth = if List.IsEmpty(Items) then 0 else List.Max(List.Transform(Items, each [Width])),
    OutputCount = if List.IsEmpty(Items) then 0 else List.Sum(List.Transform(Items, each [OutputCount])),
    ShapeChecked = if MaxWidth > MaxColumns or OutputCount > MaxRows or OutputCount * (MaxWidth + 4) > MaxCells then
        Reject("PDF_TOO_LARGE", "PDF extraction exceeds the configured row, column or cell limit") else Items,
    TextChecked = if List.AnyTrue(List.Transform(ShapeChecked, each [TooLong])) then
        Reject("CELL_TEXT_TOO_LONG", "A PDF cell exceeds the Excel transfer limit; no text was truncated") else ShapeChecked,
    TextUnits = List.Sum({0} & List.Transform(TextChecked, each [TextUnits])),
    SizeChecked = if TextUnits > MaxTextUnits then Reject("PDF_TOO_LARGE", "PDF extraction exceeds the configured text limit") else TextChecked,
    DataNames = if MaxWidth = 0 then {} else List.Transform({1..MaxWidth}, each "Column" & Number.ToText(_, "0", "en-US")),
    ColumnNames = {"__PQ_Kind", "__PQ_Id", "__PQ_Name", "__PQ_Width"} & DataNames,
    Prefix = (s as text) as text => if s = "" then "" else "|" & s,
    OutputRows = List.Combine(List.Transform(SizeChecked, (item) =>
        let
            rows = if List.IsEmpty(item[Rows]) then {List.Repeat({""}, item[Width])} else item[Rows]
        in
            List.Transform(rows, (row) =>
                {item[Kind], Prefix(item[Id]), Prefix(item[Name]), item[Width]} &
                List.Transform(row, Prefix) & List.Repeat({""}, MaxWidth - item[Width])))),
    Output = #table(ColumnNames, OutputRows),
    TypePairs = {{"__PQ_Kind", type text}, {"__PQ_Id", type text}, {"__PQ_Name", type text}, {"__PQ_Width", Int64.Type}} & List.Transform(DataNames, each {_, type text}),
    Typed = Table.TransformColumnTypes(Output, TypePairs)
in
    Typed
