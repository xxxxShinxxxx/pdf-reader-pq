# Engine-independent checks for the public reader Dictionary and its recorded COM payload.
function Assert-ReaderFields([object]$Result,[hashtable]$Fields) {
    foreach ($key in $Fields.Keys) {
        if (-not $Result.Exists($key)) { throw "Missing reader key $key" }
        $type = $Fields[$key]
        if ($Result.Item($key) -isnot $type) { throw "Incorrect VBA type for $key (expected $type)" }
    }
}

function Get-VbaCollectionCount([object]$Collection) {
    if ($Collection.PSObject.Members['Count'] -is [Management.Automation.PSMethodInfo]) { return [int]$Collection.Count() }
    return [int]$Collection.Count
}
function Convert-PqMatrix([object]$Value) {
    if ($null -eq $Value) { return [ordered]@{kind='Empty'} }
    if ($Value -isnot [Array] -or $Value.Rank -ne 2) { throw 'Expected a two-dimensional VBA result array.' }
    $rows = [Collections.Generic.List[object]]::new()
    for ($r=$Value.GetLowerBound(0);$r -le $Value.GetUpperBound(0);$r++) {
        $cells = [Collections.Generic.List[object]]::new()
        for ($c=$Value.GetLowerBound(1);$c -le $Value.GetUpperBound(1);$c++) {
            $cell = $Value.GetValue($r,$c)
            if ($null -eq $cell) { $cells.Add([ordered]@{type='Empty';value=$null}) }
            elseif ($cell -is [string] -or $cell -is [ValueType]) { $cells.Add([ordered]@{type=$cell.GetType().FullName;value=$cell}) }
            else { throw 'A result array contains an unsupported non-scalar value.' }
        }
        $rows.Add($cells.ToArray())
    }
    return [ordered]@{kind='Array2D';lower_bounds=@($Value.GetLowerBound(0),$Value.GetLowerBound(1));shape=@($Value.GetLength(0),$Value.GetLength(1));rows=$rows.ToArray()}
}

function Convert-PqResult([object]$Result) {
    foreach ($key in @('RawRows','Tables','TableInfo')) {
        if (-not $Result.Exists($key)) { throw ('The result is missing an API key: ' + $key) }
    }
    Assert-ReaderFields $Result @{Success=[bool]; ErrorCode=[string]; ErrorMessage=[string]; PdfPath=[string]; Text=[string]; PageCount=[int]}
    $tables = $Result.Item('Tables')
    $info = $Result.Item('TableInfo')
    $tableCount = Get-VbaCollectionCount $tables
    $infoCount = Get-VbaCollectionCount $info
    if ($tableCount -ne $infoCount) { throw 'Tables and TableInfo have different counts.' }
    $tableRows = [Collections.Generic.List[object]]::new()
    $tableInfo = [Collections.Generic.List[object]]::new()
    for ($i=1;$i -le $tableCount;$i++) {
        $tableRows.Add((Convert-PqMatrix ($tables.Item($i))))
        $meta = $info.Item($i)
        Assert-ReaderFields $meta @{Id=[string]; Name=[string]; RowCount=[int]; ColumnCount=[int]}
        $tableInfo.Add([ordered]@{Id=[string]$meta.Item('Id');Name=[string]$meta.Item('Name');RowCount=[int]$meta.Item('RowCount');ColumnCount=[int]$meta.Item('ColumnCount')})
    }
    # Localized ErrorMessage and run-specific PdfPath are checked separately.
    # Every machine-readable result field, cell type, value and bound is retained.
    return [ordered]@{Success=[bool]$Result.Item('Success');ErrorCode=[string]$Result.Item('ErrorCode');Text=[string]$Result.Item('Text');PageCount=[int]$Result.Item('PageCount');RawRows=(Convert-PqMatrix ($Result.Item('RawRows')));Tables=$tableRows.ToArray();TableInfo=$tableInfo.ToArray()}
}

function Read-ReaderDiagnostic([object]$Result) {
    Assert-ReaderFields $Result @{
        ErrorCode=[string]; ErrorMessage=[string]; OutputState=[string]; Severity=[int]
        ErrorStage=[string]; NativeErrorNumber=[int]; NativeErrorSource=[string]; NativeErrorDescription=[string]
        Warnings=[string]; RecoveryRequired=[bool]; RecoveryScope=[string]
    }
    $diag=[ordered]@{code=[string]$Result.Item('ErrorCode');message=[string]$Result.Item('ErrorMessage');state=[string]$Result.Item('OutputState');severity=[int]$Result.Item('Severity')}
    foreach ($key in @('ErrorStage','NativeErrorNumber','NativeErrorSource','NativeErrorDescription','Warnings','RecoveryRequired','RecoveryScope')) {
        if ($Result.Exists($key)) { $diag[$key]=$Result.Item($key) }
    }
    return $diag
}
function Assert-ReaderMatrix([object]$Matrix,[bool]$PageRows) {
    if ($Matrix.kind -cne 'Array2D' -or ($Matrix.lower_bounds -join ',') -cne '1,1' -or
        $Matrix.shape.Count -ne 2 -or $Matrix.shape[0] -lt 1 -or $Matrix.shape[1] -lt 1 -or
        $Matrix.rows.Count -ne $Matrix.shape[0]) { throw 'Expected a nonempty 1-based two-dimensional Variant array.' }
    foreach ($row in $Matrix.rows) {
        if ($row.Count -ne $Matrix.shape[1]) { throw 'Inconsistent result row width.' }
        for ($c=0; $c -lt $row.Count; $c++) {
            $cell = $row[$c]
            if ($PageRows -and $c -eq 0) {
                if ($cell.type -cne 'System.Int32' -or $cell.value -lt 1) { throw 'RawRows column 1 must be a positive VBA Long.' }
            } elseif ($cell.type -cne 'System.String') { throw 'Expected a VBA String in the result matrix.' }
        }
    }
}

function Assert-ReaderDataContract([object]$Payload,[object]$Diagnostic) {
    if ($Diagnostic.state -cne 'UNTOUCHED' -or $Diagnostic.severity -notin 0,1,2,3 -or
        $Payload.Success -ne ($Diagnostic.severity -lt 2) -or
        $Payload.ErrorCode -cne $Diagnostic.code -or
        $Diagnostic.RecoveryRequired -ne ($Diagnostic.severity -eq 3)) { throw 'Inconsistent data API diagnostic.' }
    if ($Payload.Tables.Count -ne $Payload.TableInfo.Count) { throw 'Table metadata count differs.' }
    if (-not $Payload.Success) {
        if (-not $Diagnostic.code -or -not $Diagnostic.message -or $Payload.Text -cne '' -or
            $Payload.PageCount -ne 0 -or $Payload.RawRows.kind -cne 'Empty' -or $Payload.Tables.Count) {
            throw 'A failed read must return a diagnostic and an empty payload.'
        }
        return
    }
    if ($Diagnostic.code -or $Diagnostic.message -or $Payload.PageCount -lt 0) { throw 'Unexpected success payload.' }
    if ($Payload.RawRows.kind -cne 'Empty') { Assert-ReaderMatrix $Payload.RawRows $true }
    for ($i=0; $i -lt $Payload.Tables.Count; $i++) {
        $table=$Payload.Tables[$i]
        $meta=$Payload.TableInfo[$i]
        Assert-ReaderMatrix $table $false
        if ($table.shape[0] -ne $meta.RowCount -or $table.shape[1] -ne $meta.ColumnCount) { throw 'Table dimensions differ from TableInfo.' }
    }
}
