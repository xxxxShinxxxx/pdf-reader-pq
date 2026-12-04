# Unmodified distribution BAS acceptance. Run sequentially under the owning
# SEVORIS work unit and GUI authority. Private owner PDFs use a separate runner.
param(
    [string]$ProjectRoot = '',
    [string]$SupportRoot = '',
    [string]$StageRoot = '',
    [string]$EvidenceRoot = '',
    [ValidateSet('Any','32','64')][string]$ExpectedBitness = 'Any',
    [ValidateSet('ja','en')][string]$Language = 'ja',
    [string]$ExpectedSourceSha256 = ''
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
if ($env:SEVORIS_PROJECT -cne 'PDF_Text_Reader_PQ' -or [string]::IsNullOrWhiteSpace($env:SEVORIS_SESSION) -or [string]::IsNullOrWhiteSpace($env:SEVORIS_WORKER)) {
    throw 'Run under the owning PDF_Text_Reader_PQ work unit; GUI authority is acquired by its orchestrator.'
}
if ([string]::IsNullOrWhiteSpace($ProjectRoot)) { $ProjectRoot = Split-Path $PSScriptRoot -Parent }
$repo = (Resolve-Path -LiteralPath $ProjectRoot).ProviderPath
if ([string]::IsNullOrWhiteSpace($SupportRoot)) { $SupportRoot = Join-Path $repo 'tests' }
. (Join-Path $SupportRoot 'excel_environment.ps1')
. (Join-Path $SupportRoot 'excel_test_support.ps1')
. (Join-Path $SupportRoot 'excel_compile_support.ps1')
$releaseRelative = if ($Language -eq 'en') { 'import_ascii\modPdfReaderPQ.bas' } else { 'import_cp932\modPdfReaderPQ.bas' }
$release = Join-Path $repo $releaseRelative
$textSheetName = if ($Language -eq 'en') { 'PDF Text' } else { 'PDF文字' }
$layoutSheetName = if ($Language -eq 'en') { 'PDF Layout' } else { 'PDFレイアウト' }
$textHeader = if ($Language -eq 'en') { 'Text' } else { '文字' }
$pageHeader = if ($Language -eq 'en') { 'Page' } else { 'ページ' }
$runId = 'rebuild_acceptance_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '_' + [guid]::NewGuid().ToString('N').Substring(0,8)
if ([string]::IsNullOrWhiteSpace($StageRoot)) { $StageRoot = Join-Path $repo ('artifacts\runs\' + $runId) }
$stage = [IO.Path]::GetFullPath($StageRoot)
if ([string]::IsNullOrWhiteSpace($EvidenceRoot)) { $EvidenceRoot = Join-Path $stage 'evidence' }
$evidence = [IO.Path]::GetFullPath($EvidenceRoot)
if (Test-Path -LiteralPath $stage) { throw 'Choose a fresh stage directory.' }
if (Test-Path -LiteralPath (Join-Path $evidence 'result.json')) { throw 'Choose a fresh evidence directory.' }
New-Item -ItemType Directory -Path $stage,$evidence -Force | Out-Null
$sourceHash = (Get-FileHash -LiteralPath $release -Algorithm SHA256).Hash.ToLowerInvariant()
if ($ExpectedSourceSha256 -and $ExpectedSourceSha256.ToLowerInvariant() -cne $sourceHash) { throw 'Distribution BAS hash differs from the requested candidate.' }
$normal = Join-Path $repo 'tests\fixtures\normal.pdf'
$invoice = Join-Path $repo 'examples\fixtures\invoice_valid.pdf'
foreach ($fixture in @($normal,$invoice,(Join-Path $repo 'tests\fixtures\blank.pdf'),(Join-Path $repo 'tests\fixtures\encrypted.pdf'),(Join-Path $repo 'tests\fixtures\corrupt.pdf'),(Join-Path $repo 'tests\fixtures\wrong.txt'))) {
    if (-not (Test-Path -LiteralPath $fixture -PathType Leaf)) { throw ('Required existing fixture is unavailable: ' + $fixture) }
}
$report = [ordered]@{
    run_id=$runId;language=$Language;phase='rebuild_unmodified_acceptance';runner_pid=$PID
    session=$env:SEVORIS_SESSION;worker=$env:SEVORIS_WORKER;started=(Get-Date).ToString('o');status='RUNNING'
    project_root=$repo;stage=$stage;evidence=$evidence;source_path=$release;source_sha256=$sourceHash
    scope='Unmodified public BAS; full 8-input API contract, output data and ownership, ordinary recovery, settings and resources.'
    excluded='Fault injection, owner private PDF sequence, interactive Esc, UNC, exhaustive formatting, AutoRecover and button migration.'
    checks=@();calls=@();contract_cases=@();errors=@();cleanup=@();limitations=@();environment_exit=[ordered]@{}
}
$excel=$null;$books=$null;$book=$null;$components=$null;$component=$null
$textSheet=$null;$layoutSheet=$null;$verification=$null;$conflictSheet=$null;$otherBook=$null;$userShape=$null
$ownedExcelIdentity=$null;$excelOwnershipConfirmed=$false

function Save-Report {
    [IO.File]::WriteAllText((Join-Path $script:evidence 'result.json'),($script:report|ConvertTo-Json -Depth 30),[Text.UTF8Encoding]::new($false))
}
function Check([string]$Name,[bool]$OK,[object]$Detail) {
    $script:report.checks += [ordered]@{name=$Name;pass=$OK;detail=$Detail}
    Save-Report
    [Console]::WriteLine('CHECK ' + $Name + ' ' + $OK)
    if (-not $OK) { throw ('Check failed: ' + $Name) }
}
function Release-Com([object]$Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) }
}
function Release-Ref([string]$Name) {
    $value=Get-Variable $Name -Scope Script -ValueOnly -ErrorAction SilentlyContinue
    try { Release-Com $value } finally { Set-Variable $Name -Value $null -Scope Script }
}
function Get-VbaCollectionCount([object]$Collection) {
    if ($Collection.PSObject.Members['Count'] -is [Management.Automation.PSMethodInfo]) { return [int]$Collection.Count() }
    return [int]$Collection.Count
}
function Run-Macro([string]$Name,[object[]]$Arguments=@()) {
    $qualified="'" + $script:book.Name.Replace("'","''") + "'!modPdfReaderPQ." + $Name
    switch ($Arguments.Count) {
        0 { $value=$script:excel.Run($qualified); break }
        1 { $value=$script:excel.Run($qualified,$Arguments[0]); break }
        2 { $value=$script:excel.Run($qualified,$Arguments[0],$Arguments[1]); break }
        3 { $value=$script:excel.Run($qualified,$Arguments[0],$Arguments[1],$Arguments[2]); break }
        default { throw 'Unexpected macro argument count.' }
    }
    return ,$value
}
function Read-Diagnostic([object]$Result) {
    foreach ($key in @('ErrorCode','ErrorMessage','OutputState','Severity','ErrorStage','NativeErrorNumber','NativeErrorSource','NativeErrorDescription','Warnings','RecoveryRequired','RecoveryScope')) {
        if (-not $Result.Exists($key)) { throw ('Diagnostic key missing: ' + $key) }
    }
    $diag=[ordered]@{code=[string]$Result.Item('ErrorCode');message=[string]$Result.Item('ErrorMessage');state=[string]$Result.Item('OutputState');severity=[int]$Result.Item('Severity')}
    foreach ($key in @('ErrorStage','NativeErrorNumber','NativeErrorSource','NativeErrorDescription','Warnings','RecoveryRequired','RecoveryScope')) {
        if ($Result.Exists($key)) { $diag[$key]=$Result.Item($key) }
    }
    return $diag
}
function Get-LastError {
    $result=$null
    try { $result=Run-Macro 'PDF_GetLastError'; return (Read-Diagnostic $result) }
    finally { Release-Com $result }
}
function Get-AppState {
    # Only contract-relevant settings/resources; no AutoRecover, window geometry,
    # comments or exhaustive cell-format inventory.
    return [ordered]@{
        events=[bool]$script:excel.EnableEvents;alerts=[bool]$script:excel.DisplayAlerts
        calculation=[int]$script:excel.Calculation;cancel=[int]$script:excel.EnableCancelKey
        workbooks=[int]$script:excel.Workbooks.Count;queries=[int]$script:book.Queries.Count
        connections=[int]$script:book.Connections.Count;worksheets=[int]$script:book.Worksheets.Count
    }
}
function Check-AppRestored([string]$Name,[object]$Before,[object]$After,[bool]$SheetCountMayChange) {
    $differences=@()
    foreach ($key in @('events','alerts','calculation','cancel','workbooks','queries','connections')) {
        if ($Before[$key] -ne $After[$key]) { $differences += $key }
    }
    if (-not $SheetCountMayChange -and $Before.worksheets -ne $After.worksheets) { $differences += 'worksheets' }
    Check ($Name + ': settings and resources restored') ($differences.Count -eq 0) @{before=$Before;after=$After;differences=$differences}
}
function Assert-PayloadStructure([object]$Payload) {
    if ($Payload.RawRows.kind -eq 'Array2D') {
        Check 'RawRows has 1-based two-dimensional bounds' (($Payload.RawRows.lower_bounds -join ',') -ceq '1,1') $Payload.RawRows.shape
    }
    for ($i=0;$i -lt $Payload.Tables.Count;$i++) {
        $table=$Payload.Tables[$i];$meta=$Payload.TableInfo[$i]
        Check ('Table metadata and bounds ' + ($i+1)) ($table.kind -ceq 'Array2D' -and ($table.lower_bounds -join ',') -ceq '1,1' -and $table.shape[0] -eq $meta.RowCount -and $table.shape[1] -eq $meta.ColumnCount) $meta
    }
}
function Invoke-DataCase([string]$Name,[string]$Path,[bool]$ExpectedSuccess,[string]$ExpectedCode,[bool]$OmitProgress=$false) {
    $before=Get-AppState;$result=$null;$timer=[Diagnostics.Stopwatch]::StartNew()
    try {
        if ($OmitProgress) { $result=Run-Macro 'PDF_ReadTextFromPath' @($Path) }
        else { $result=Run-Macro 'PDF_ReadTextFromPath' @($Path,$false) }
        $timer.Stop()
        if ($null -eq $result) { throw ('No Dictionary returned for ordinary fixture: ' + $Name) }
        $payload=Convert-PqResult $result
        $diag=Read-Diagnostic $result
        $last=Get-LastError
        $actualPath=[string]$result.Item('PdfPath')
        $expectedPath=[IO.Path]::GetFullPath($Path)
        $pathExact=[StringComparer]::OrdinalIgnoreCase.Equals($actualPath,$expectedPath)
        $fixtureHash=if (Test-Path -LiteralPath $Path -PathType Leaf) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant() } else { $null }
        $script:report.contract_cases += [ordered]@{name=$Name;fixture_sha256=$fixtureHash;requested_path=$Path;returned_path=$actualPath;expected_path=$expectedPath;path_matches_normalized=$pathExact;payload=$payload;diagnostic=$diag;elapsed_ms=$timer.Elapsed.TotalMilliseconds}
        Assert-PayloadStructure $payload
        $outcome=$payload.Success -eq $ExpectedSuccess -and $payload.ErrorCode -ceq $ExpectedCode -and $pathExact
        if ($ExpectedSuccess) { $outcome=$outcome -and $diag.severity -in @(0,1) -and $diag.message -ceq '' }
        else {
            $empty=$payload.Text -ceq '' -and $payload.PageCount -eq 0 -and $payload.RawRows.kind -ceq 'Empty' -and $payload.Tables.Count -eq 0 -and $payload.TableInfo.Count -eq 0
            $outcome=$outcome -and $diag.severity -eq 2 -and $empty -and $diag.message.Length -gt 0
        }
        Check ($Name + ': API contract and severity') $outcome @{diagnostic=$diag;path_matches_normalized=$pathExact;success=$payload.Success}
        Check ($Name + ': last error agrees') ($diag.code -ceq $last.code -and $diag.severity -eq $last.severity -and $diag.state -ceq $last.state) $last
        return ,$payload
    } finally {
        Release-Com $result
        $after=Get-AppState
        Check-AppRestored $Name $before $after $false
    }
}
function Invoke-SheetCase([string]$Name,[string]$Path,[bool]$ExpectedSuccess,[string]$ExpectedCode='',[bool]$ShowText=$true,[bool]$ShowLayout=$true,[bool]$OmitVisibility=$false) {
    $before=Get-AppState
    if ($OmitVisibility) { $ok=[bool](Run-Macro 'PDF_ReadText' @($Path)) }
    else { $ok=[bool](Run-Macro 'PDF_ReadText' @($Path,$ShowText,$ShowLayout)) }
    $last=Get-LastError;$after=Get-AppState
    $script:report.calls += [ordered]@{name=$Name;api='PDF_ReadText';success=$ok;diagnostic=$last;before=$before;after=$after}
    $outcome=$ok -eq $ExpectedSuccess -and $last.code -ceq $ExpectedCode
    if ($ExpectedSuccess) { $outcome=$outcome -and $last.severity -in @(0,1) -and $last.state -ceq 'PUBLISHED' }
    else { $outcome=$outcome -and $last.severity -eq 2 -and $last.state -ceq 'UNTOUCHED' }
    Check ($Name + ': outcome') $outcome $last
    Check-AppRestored $Name $before $after $ExpectedSuccess
}
function Get-Extent([object]$Sheet,[string]$Role) {
    $props=$null;$prop=$null;$tags=@()
    try {
        $props=$Sheet.CustomProperties
        for ($i=1;$i -le $props.Count;$i++) {
            $prop=$props.Item($i)
            if ([string]$prop.Name -ceq 'PdfReaderPQOutput') { $tags += [string]$prop.Value }
            Release-Com $prop;$prop=$null
        }
    } finally { Release-Com $prop;Release-Com $props }
    if ($tags.Count -ne 1 -or $tags[0] -cnotmatch ('^PQP1\|' + $Role + '\|([0-9]+)\|([0-9]+)$')) { throw ('Invalid output tag on ' + $Sheet.Name) }
    $lastRow=[int]$Matches[1];$lastCol=[int]$Matches[2]
    if ($lastRow -lt 9 -or ($Role -ceq 'TEXT' -and $lastCol -ne 4) -or ($Role -ceq 'LAYOUT' -and $lastCol -lt 8)) { throw 'Unexpected managed extent.' }
    return [ordered]@{tag=$tags[0];rows=$lastRow;cols=$lastCol}
}
function Get-Area([object]$Sheet,[int]$FirstRow,[int]$FirstCol,[int]$Rows,[int]$Cols) {
    $cells=$null;$first=$null
    try { $cells=$Sheet.Cells;$first=$cells.Item($FirstRow,$FirstCol);$area=$first.Resize($Rows,$Cols);return ,$area }
    # Resize(1,1) can share an RCW with the anchor. Do not final-release an alias
    # of the Range being returned; transient references are collected at exit.
    finally { $first=$null;$cells=$null }
}
function Snapshot-Output {
    $surfaces=@()
    foreach ($pair in @(@($script:textSheet,'TEXT'),@($script:layoutSheet,'LAYOUT'))) {
        $ws=$pair[0];$extent=Get-Extent $ws $pair[1];$area=$null
        try {
            $area=Get-Area $ws 1 1 $extent.rows $extent.cols
            $surfaces += [ordered]@{name=[string]$ws.Name;codename=[string]$ws.CodeName;visible=[int]$ws.Visible;extent=$extent;values=(Convert-PqMatrix $area.Value2)}
        } finally { Release-Com $area }
    }
    return ($surfaces|ConvertTo-Json -Depth 20 -Compress)
}
function Check-BodyMatches([string]$Name,[object]$Payload) {
    $textExtent=Get-Extent $script:textSheet 'TEXT';$layoutExtent=Get-Extent $script:layoutSheet 'LAYOUT'
    $textArea=$null;$layoutArea=$null
    try {
        $textArea=Get-Area $script:textSheet 9 1 ($textExtent.rows-8) 4
        $layoutArea=Get-Area $script:layoutSheet 9 1 ($layoutExtent.rows-8) $layoutExtent.cols
        $text=$textArea.Value2;$layout=$layoutArea.Value2
        $rows=$Payload.RawRows.rows;$dataCols=$Payload.RawRows.shape[1]-1
        $matched=$textExtent.rows -eq (8+$rows.Count)
        $firstDifference=$null;$priorPage=-1;$line=0;$layoutIndex=0;$groups=0;$formulaLike=0;$hasText=@{}
        foreach ($row in $rows) {
            $page=[int]$row[0].value
            foreach ($cell in @($row|Select-Object -Skip 1)) {
                if ([string]$cell.value -match '[^\x09-\x0D\x20\u00A0\u3000]') { $hasText[$page]=$true }
            }
        }
        for ($r=0;$r -lt $rows.Count;$r++) {
            $row=$rows[$r];$page=[int]$row[0].value;$parts=@()
            if ($page -ne $priorPage) {
                if ($groups -gt 0) { $layoutIndex+=2 }
                $layoutIndex++;$groups++;$line=0
            }
            $line++;$layoutIndex++
            for ($c=1;$c -le $dataCols;$c++) {
                $value=[string]$row[$c].value
                if ($value -match '[^\x09-\x0D\x20\u00A0\u3000]') { $parts+=$value }
                if ($value -match '^[=+@-]') { $formulaLike++ }
                # Empty-page notices are localized generated content, not raw PDF cells.
                if ($hasText.ContainsKey($page) -and [string]$layout.GetValue($layoutIndex,$c) -cne $value) {
                    $matched=$false
                    if ($null -eq $firstDifference) { $firstDifference="Layout body row $layoutIndex col $c" }
                }
            }
            if ([string]$text.GetValue($r+1,1) -cne ($parts -join ' ') -or [int]$text.GetValue($r+1,2) -ne $page -or [int]$text.GetValue($r+1,3) -ne $line) {
                $matched=$false
                if ($null -eq $firstDifference) { $firstDifference="Text body row $($r+1)" }
            }
            $priorPage=$page
        }
        $matched=$matched -and $layoutExtent.rows -eq (8+$layoutIndex)
        Check ($Name + ': both output bodies match RawRows') $matched @{text_extent=$textExtent;layout_extent=$layoutExtent;first_difference=$firstDifference;formula_like_cells=$formulaLike}
        Check ($Name + ': output contains no formulas') ($textArea.HasFormula -eq $false -and $layoutArea.HasFormula -eq $false) @{formula_like_input_cells=$formulaLike}
        if ($formulaLike -eq 0 -and $Name -ceq 'Normal PDF') { $script:report.limitations += 'normal.pdf has no formula-like RawRows values; dedicated injection coverage must come from the separate focused tests.' }
    } finally { Release-Com $textArea;Release-Com $layoutArea }
}
function Check-ObsoleteAreaEmpty([object]$Sheet,[object]$Old,[object]$New) {
    $regions=@()
    if ($Old.rows -gt $New.rows) { $regions+=@{r=$New.rows+1;c=1;h=$Old.rows-$New.rows;w=$Old.cols} }
    if ($Old.cols -gt $New.cols) { $regions+=@{r=1;c=$New.cols+1;h=[Math]::Min($Old.rows,$New.rows);w=$Old.cols-$New.cols} }
    foreach ($region in $regions) {
        $area=$null;$functions=$null
        try {
            $area=Get-Area $Sheet $region.r $region.c $region.h $region.w
            $functions=$script:excel.WorksheetFunction
            Check ('Obsolete values cleared: ' + $Sheet.Name) ([double]$functions.CountA($area) -eq 0) $region
        } finally { Release-Com $functions;Release-Com $area }
    }
}
function Get-ShapeSignature {
    return [ordered]@{name=[string]$script:userShape.Name;id=[int]$script:userShape.ID;type=[int]$script:userShape.Type;action=[string]$script:userShape.OnAction;alt=[string]$script:userShape.AlternativeText;left=[double]$script:userShape.Left;top=[double]$script:userShape.Top;width=[double]$script:userShape.Width;height=[double]$script:userShape.Height}
}
function Check-UserShape([object]$Expected) {
    $actual=Get-ShapeSignature
    Check 'User shape is neither changed nor duplicated; no generated buttons' (($Expected|ConvertTo-Json -Compress) -ceq ($actual|ConvertTo-Json -Compress) -and $script:textSheet.Shapes.Count -eq 1 -and $script:layoutSheet.Shapes.Count -eq 0) $actual
}

# The shared test-only helper observes the real Debug/Compile command through
# IDispatch; it never imports instrumentation into the product module.
function Observe-And-Compile {
    $script:report.compile=[ordered]@{}
    Invoke-PqObservedVbeCompile -Excel $script:excel -Component $script:component -Diagnostic $script:report.compile -Checkpoint { Save-Report }
    Check 'Actual VBE Compile command completed' ($script:report.compile.status -ceq 'PASS' -and $script:report.compile.executed) $script:report.compile
}

Save-Report
try {
    $beforeIds=@(Get-Process EXCEL -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id)
    $report.preexisting_excel_pids=$beforeIds
    if ($beforeIds.Count -ne 0) { throw 'Preexisting Excel process observed; sequential acceptance run was not started.' }
    $excel=New-Object -ComObject Excel.Application
    $ownedExcelIdentity=Get-OwnedExcelProcess $excel $beforeIds;$excelOwnershipConfirmed=$true
    $report.excel=[ordered]@{identity=$ownedExcelIdentity;version=[string]$excel.Version;build=[string]$excel.Build;operating_system=[string]$excel.OperatingSystem}
    $excel.Visible=$true;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false
    $books=$excel.Workbooks;$book=$books.Add(-4167)
    $verification=$book.Worksheets.Item(1);$verification.Name='Verification'
    $verification.Range('A1').Value2='Unrelated sheet must remain unchanged'
    $verification.Range('A2').Formula='=17+25'
    $bookPath=Join-Path $evidence 'PQ_Rebuild_Acceptance.xlsm';$book.SaveAs($bookPath,52)
    $report.excel.binary=Get-ExcelBinaryEvidence $ownedExcelIdentity.pid
    $report.excel.vba_bitness=Get-ExcelVbaBitness $excel $book
    $bitnessMatches=($report.excel.vba_bitness -ceq '64' -and $report.excel.binary.pe_machine -in @('0x8664','0xAA64')) -or ($report.excel.vba_bitness -ceq '32' -and $report.excel.binary.pe_machine -ceq '0x014C')
    Check 'Actual Excel binary and VBA bitness agree' ($bitnessMatches -and ($ExpectedBitness -ceq 'Any' -or $report.excel.vba_bitness -ceq $ExpectedBitness)) $report.excel
    $components=$book.VBProject.VBComponents;$component=$components.Import($release)
    Check 'Distribution BAS imported without instrumentation' ([string]$component.Name -ceq 'modPdfReaderPQ') $sourceHash
    Observe-And-Compile
    $last=Get-LastError
    Check 'Initial public diagnostic' ($last.code -ceq '' -and $last.state -ceq 'UNTOUCHED' -and $last.severity -eq 0) $last
    $excel.EnableEvents=$true;$excel.DisplayAlerts=$true;$excel.ScreenUpdating=$true
    $excel.Calculation=-4105;$excel.EnableCancelKey=1;$excel.DisplayStatusBar=$true
    $excel.StatusBar='PQ acceptance original status'
    $normalPayload=Invoke-DataCase 'mixed_pdf' $normal $true '' $true
    Check 'Normal PDF returns known complete content' ($normalPayload.Text.Contains('00123') -and $normalPayload.Text.Contains('PQ-END-002') -and $normalPayload.PageCount -gt 0) @{pages=$normalPayload.PageCount;tables=$normalPayload.Tables.Count}
    Check 'Default progress restores captured string status' ([string]$excel.StatusBar -ceq 'PQ acceptance original status' -and [bool]$excel.DisplayStatusBar) $null
    $unicodeFolder=Join-Path $stage '日本語フォルダ';New-Item -ItemType Directory -Path $unicodeFolder|Out-Null
    $unicodePath=Join-Path $unicodeFolder '日本語#(literal).pdf';Copy-Item -LiteralPath $normal -Destination $unicodePath
    $unicodePayload=Invoke-DataCase 'unicode_path' $unicodePath $true ''
    Check 'Unicode path preserves every language-independent result field' (($normalPayload|ConvertTo-Json -Depth 25 -Compress) -ceq ($unicodePayload|ConvertTo-Json -Depth 25 -Compress)) $null
    $invoicePayload=Invoke-DataCase 'english_invoice' $invoice $true ''
    Check 'Invoice returns expected content' ($invoicePayload.Text.Contains('INV-00123') -and $invoicePayload.PageCount -gt 0) @{pages=$invoicePayload.PageCount;tables=$invoicePayload.Tables.Count}
    foreach ($entry in @(@('blank.pdf','NO_TEXT_EXTRACTED'),@('encrypted.pdf','PDF_ENCRYPTED'),@('corrupt.pdf','PQ_REFRESH_ERROR'),@('wrong.txt','INVALID_EXTENSION'),@('missing.pdf','FILE_NOT_FOUND'))) {
        $path=Join-Path $repo ('tests\fixtures\'+$entry[0])
        $null=Invoke-DataCase $entry[0] $path $false $entry[1]
    }
    Check 'All eight complete public API inputs recorded' ($report.contract_cases.Count -eq 8) @($report.contract_cases|ForEach-Object {$_.name})

    # A same-name user sheet is rejected before any generated output is created.
    $conflictSheet=$book.Worksheets.Add();$conflictSheet.Name=$textSheetName
    $conflictSheet.Range('A1').Value2='USER OWNED';$conflictSheet.Range('A2').Formula='=23+19'
    Invoke-SheetCase 'Unmanaged same-name sheet' $normal $false 'SHEET_CONFLICT'
    Check 'Unmanaged values, formulas and sheet count unchanged' ([string]$conflictSheet.Range('A1').Value2 -ceq 'USER OWNED' -and [string]$conflictSheet.Range('A2').Formula -ceq '=23+19' -and $book.Worksheets.Count -eq 2 -and $conflictSheet.CustomProperties.Count -eq 0) $null
    $excel.DisplayAlerts=$false
    try { $conflictSheet.Delete() } finally { Release-Ref 'conflictSheet';$excel.DisplayAlerts=$true }
    Invoke-SheetCase 'Normal PDF after failures, default visibility' $normal $true '' $true $true $true
    $textSheet=$book.Worksheets.Item($textSheetName);$layoutSheet=$book.Worksheets.Item($layoutSheetName)
    Check 'Headers and default visibility are retained' ([string]$textSheet.Range('A8').Value2 -ceq $textHeader -and [string]$textSheet.Range('B8').Value2 -ceq $pageHeader -and $textSheet.Visible -eq -1 -and $layoutSheet.Visible -eq -1) $null
    Check 'Generated output contains no shapes or buttons' ($textSheet.Shapes.Count -eq 0 -and $layoutSheet.Shapes.Count -eq 0) $null
    Check 'Only the two intended output sheets were added' ($book.Worksheets.Count -eq 3) $null
    Check-BodyMatches 'Normal PDF' $normalPayload
    $textCodeName=[string]$textSheet.CodeName;$layoutCodeName=[string]$layoutSheet.CodeName
    $shapes=$textSheet.Shapes
    try { $userShape=$shapes.AddShape(1,20,20,80,25) } finally { Release-Com $shapes }
    $userShape.Name='UserKeepShape';$userShape.AlternativeText='User-created shape; preserve'
    $userShape.OnAction='UserOwnedMacro_NotInvoked';$userShape.Placement=3
    $shapeBefore=Get-ShapeSignature

    $snapshot=Snapshot-Output
    $textSheet.Protect('rebuild-test-only')
    try {
        Invoke-SheetCase 'Protected output' $normal $false 'SHEET_PROTECTED'
        Check 'Protection refusal leaves managed values and metadata unchanged' ((Snapshot-Output) -ceq $snapshot) $null
    } finally { $textSheet.Unprotect('rebuild-test-only') }
    Invoke-SheetCase 'Explicit empty path' '' $false 'EMPTY_PATH'
    Check 'Empty-path refusal leaves managed values unchanged' ((Snapshot-Output) -ceq $snapshot) $null

    # Existing normal/invoice fixtures supply the short/long pair; no new PDFs.
    if ($normalPayload.RawRows.rows.Count -gt $invoicePayload.RawRows.rows.Count) {
        $longPath=$normal;$longPayload=$normalPayload;$shortPath=$invoice;$shortPayload=$invoicePayload
    } else {
        $longPath=$invoice;$longPayload=$invoicePayload;$shortPath=$normal;$shortPayload=$normalPayload
    }
    Check 'Existing fixtures provide distinct output lengths' ($longPayload.RawRows.rows.Count -gt $shortPayload.RawRows.rows.Count) @{long_rows=$longPayload.RawRows.rows.Count;short_rows=$shortPayload.RawRows.rows.Count}
    Invoke-SheetCase 'Long output' $longPath $true
    Check-BodyMatches 'Long output' $longPayload
    $longText=Get-Extent $textSheet 'TEXT';$longLayout=Get-Extent $layoutSheet 'LAYOUT'
    $outsideRow=[Math]::Max($longText.rows,$longLayout.rows)+20;$outsideCol=[Math]::Max($longText.cols,$longLayout.cols)+2
    $guardValue=Get-Area $textSheet $outsideRow $outsideCol 1 1
    $guardFormula=Get-Area $layoutSheet $outsideRow $outsideCol 1 1
    try {
        $guardValue.Value2='Outside managed output';$guardFormula.Formula='=19+23'
        Invoke-SheetCase 'Long to short' $shortPath $true
        Check-BodyMatches 'Short output' $shortPayload
        $shortText=Get-Extent $textSheet 'TEXT';$shortLayout=Get-Extent $layoutSheet 'LAYOUT'
        Check-ObsoleteAreaEmpty $textSheet $longText $shortText
        Check-ObsoleteAreaEmpty $layoutSheet $longLayout $shortLayout
        $snapshot=Snapshot-Output
        $collision=Get-Area $textSheet ($shortText.rows+1) 1 1 1
        try {
            $collision.Value2='Expansion user value'
            Invoke-SheetCase 'Expansion occupied by value' $longPath $false 'OUTPUT_RANGE_CONFLICT'
            Check 'Expansion value and existing output preserved' ([string]$collision.Value2 -ceq 'Expansion user value' -and (Snapshot-Output) -ceq $snapshot) $null
            $collision.ClearContents();$collision.ClearFormats();$collision.Formula='=""'
            Invoke-SheetCase 'Expansion occupied by empty-string formula' $longPath $false 'OUTPUT_RANGE_CONFLICT'
            Check 'Empty-string formula is retained as occupied content' ([bool]$collision.HasFormula -and [string]$collision.Formula -ceq '=""' -and (Snapshot-Output) -ceq $snapshot) $null
        } finally { $collision.ClearContents();Release-Com $collision }
        Invoke-SheetCase 'Short to long after expansion refusals' $longPath $true
        Check-BodyMatches 'Regrown output' $longPayload
        Check 'Data outside both managed ranges is preserved' ([string]$guardValue.Value2 -ceq 'Outside managed output' -and [string]$guardFormula.Formula -ceq '=19+23' -and [double]$guardFormula.Value2 -eq 42) $null
    } finally { Release-Com $guardValue;Release-Com $guardFormula }

    foreach ($pair in @(@($true,$true),@($true,$false),@($false,$true),@($false,$false))) {
        Invoke-SheetCase ('Visibility ' + $pair[0] + '/' + $pair[1]) $normal $true '' $pair[0] $pair[1]
        Check 'Visibility combination and hidden output updates' ($textSheet.Visible -eq $(if ($pair[0]) {-1} else {0}) -and $layoutSheet.Visible -eq $(if ($pair[1]) {-1} else {0}) -and $verification.Visible -eq -1) @{text=[int]$textSheet.Visible;layout=[int]$layoutSheet.Visible}
        Check-BodyMatches ('Visibility ' + $pair[0] + '/' + $pair[1]) $normalPayload
    }
    # The macro lives in book; a different active workbook must stay untouched.
    $otherBook=$books.Add(-4167);$otherSheet=$otherBook.Worksheets.Item(1)
    try {
        $otherSheet.Range('A1').Value2='OTHER BOOK';$otherBook.Activate()
        Invoke-SheetCase 'Output uses ThisWorkbook' $normal $true
        Check 'Other active workbook stays unchanged' ($otherBook.Worksheets.Count -eq 1 -and [string]$otherSheet.Range('A1').Value2 -ceq 'OTHER BOOK' -and $otherBook.Queries.Count -eq 0) $null
    } finally { Release-Com $otherSheet;$otherBook.Close($false);Release-Ref 'otherBook' }
    Check 'Worksheet identities survive all updates' ([string]$textSheet.CodeName -ceq $textCodeName -and [string]$layoutSheet.CodeName -ceq $layoutCodeName) @{text=$textCodeName;layout=$layoutCodeName}
    Check-UserShape $shapeBefore
    Check 'Unrelated worksheet values and formulas are untouched' ([string]$verification.Range('A1').Value2 -ceq 'Unrelated sheet must remain unchanged' -and [string]$verification.Range('A2').Formula -ceq '=17+25') $null
    Check 'Final resource counts are clean' ($excel.Workbooks.Count -eq 1 -and $book.Worksheets.Count -eq 3 -and $book.Queries.Count -eq 0 -and $book.Connections.Count -eq 0) (Get-AppState)
    $export=Join-Path $evidence 'modPdfReaderPQ_exported.bas';$component.Export($export)
    $codePage=if ($Language -ceq 'en') {20127} else {932}
    $encoding=[Text.Encoding]::GetEncoding($codePage,[Text.EncoderFallback]::ExceptionFallback,[Text.DecoderFallback]::ExceptionFallback)
    $comparison=Compare-VbaExportText ([IO.File]::ReadAllText($release,$encoding)) ([IO.File]::ReadAllText($export,$encoding))
    $comparison.import_sha256=$sourceHash;$comparison.export_sha256=(Get-FileHash -LiteralPath $export).Hash.ToLowerInvariant()
    $report.vbe_export_comparison=$comparison
    Check 'Executed BAS remains equivalent to the distribution file' ([bool]$comparison.identifier_case_equivalent) @{status=$comparison.status;unexpected=$comparison.first_unexpected_difference}
    $book.Save();$report.workbook=$bookPath;$report.status='PASS'
} catch {
    $report.status='FAIL';$report.errors+=$_.Exception.ToString()
    $report.error_context=@{position=$_.InvocationInfo.PositionMessage;stack=$_.ScriptStackTrace}
    [Console]::WriteLine('ERROR ' + $_.Exception.Message)
} finally {
    if ($excelOwnershipConfirmed) {
        if ($null -ne $otherBook) { try { $otherBook.Close($false) } catch { $report.cleanup+=('Other test book Close: ' + $_.Exception.Message) } }
        if ($null -ne $book) { try { $excel.DisplayAlerts=$false;$book.Close($false) } catch { $report.cleanup+=('Test book Close: ' + $_.Exception.Message) } }
    }
    foreach ($name in @('userShape','conflictSheet','otherBook','verification','textSheet','layoutSheet','component','components','book','books')) {
        try { Release-Ref $name } catch { $report.cleanup+=('Release '+$name+': '+$_.Exception.Message) }
    }
    if ($excelOwnershipConfirmed -and $null -ne $excel) {
        try { $report.environment_exit.workbooks_before_quit=[int]$excel.Workbooks.Count;$excel.Quit();$report.environment_exit.quit_returned=$true }
        catch { $report.cleanup+=('Owned Excel Quit: '+$_.Exception.Message) }
    }
    try { Release-Ref 'excel' } catch { $report.cleanup+=('Release Excel: '+$_.Exception.Message) }
    [GC]::Collect();[GC]::WaitForPendingFinalizers();[GC]::Collect()
    if ($excelOwnershipConfirmed) {
        $report.environment_exit.natural_exit=Test-OwnedExcelExited $ownedExcelIdentity
        if (-not $report.environment_exit.natural_exit) { $report.limitations+='Owned Excel process remained after Quit and reference release; no process termination was attempted. Resolve the environment before another run.' }
    }
    $report.source_sha256_after=(Get-FileHash -LiteralPath $release -Algorithm SHA256).Hash.ToLowerInvariant()
    $report.product_source_unchanged=$report.source_sha256_after -ceq $sourceHash
    if (-not $report.product_source_unchanged -or $report.cleanup.Count -gt 0) { $report.status='FAIL' }
    $report.finished=(Get-Date).ToString('o');Save-Report
}
[Console]::WriteLine('RESULT ' + $report.status + ' ' + (Join-Path $evidence 'result.json'))
if ($report.status -cne 'PASS') { exit 1 }
exit 0
