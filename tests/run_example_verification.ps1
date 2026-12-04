param(
    [string]$ProjectRoot = '',
    [string]$SupportRoot = '',
    [string]$StageRoot = '',
    [string]$ExpectedSourceSha256 = '',
    [ValidateSet('Any','32','64')][string]$ExpectedBitness = 'Any',
    [ValidateSet('ja','en')][string]$Language = 'ja'
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
if ($env:SEVORIS_PROJECT -cne 'PDF_Text_Reader_PQ' -or [string]::IsNullOrWhiteSpace($env:SEVORIS_SESSION) -or [string]::IsNullOrWhiteSpace($env:SEVORIS_WORKER)) {
    throw 'Run under the owning PDF_Text_Reader_PQ work unit; its orchestrator acquires GUI authority.'
}
if ([string]::IsNullOrWhiteSpace($ProjectRoot)) { $ProjectRoot = Split-Path $PSScriptRoot -Parent }
$repo = (Resolve-Path -LiteralPath $ProjectRoot).ProviderPath
if ([string]::IsNullOrWhiteSpace($SupportRoot)) { $SupportRoot = Join-Path $repo 'tests' }
. (Join-Path $SupportRoot 'excel_environment.ps1')
. (Join-Path $SupportRoot 'excel_test_support.ps1')
. (Join-Path $SupportRoot 'excel_compile_support.ps1')
$releaseRelative = if ($Language -eq 'en') { 'import_ascii\modPdfReaderPQ.bas' } else { 'import_cp932\modPdfReaderPQ.bas' }
$runId = 'example_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '_' + [guid]::NewGuid().ToString('N').Substring(0,8)
if ([string]::IsNullOrWhiteSpace($StageRoot)) { $StageRoot = Join-Path $repo ('artifacts\runs\' + $runId) }
$stage = [IO.Path]::GetFullPath($StageRoot)
if (Test-Path -LiteralPath $stage) { throw 'Choose a fresh stage directory.' }
New-Item -ItemType Directory -Path $stage | Out-Null
$release=Join-Path $repo $releaseRelative
$sourceHash=(Get-FileHash -LiteralPath $release -Algorithm SHA256).Hash.ToLowerInvariant()
if ($ExpectedSourceSha256 -and $sourceHash -cne $ExpectedSourceSha256.ToLowerInvariant()) { throw 'Distribution BAS hash differs from the requested candidate.' }
$report = [ordered]@{
    run_id=$runId;language=$Language;phase='invoice_example';execution_mode='LOCAL_EXCEL_TEST';runner_pid=$PID
    session=$env:SEVORIS_SESSION;worker=$env:SEVORIS_WORKER;started=(Get-Date).ToString('o');status='RUNNING'
    checks=@();errors=@();cleanup=@();limitations=@();source_hashes=@();source_sha256=$sourceHash;stage=$stage
    environment_exit=[ordered]@{}
}
$excel=$null;$books=$null;$book=$null;$components=$null;$component=$null
$ownedExcelIds=@();$ownedExcelIdentity=$null;$excelOwnershipConfirmed=$false

function Save-Report {
    [IO.File]::WriteAllText((Join-Path $script:stage 'result.json'),($script:report|ConvertTo-Json -Depth 12),[Text.UTF8Encoding]::new($false))
}
function Check([string]$Name,[bool]$OK,[object]$Detail) {
    $script:report.checks += [ordered]@{name=$Name;pass=$OK;detail=$Detail}
    Save-Report
    [Console]::WriteLine('CHECK ' + $Name + ' ' + $OK)
    if (-not $OK) { throw ('Check failed: ' + $Name) }
}
function Release-OwnedComVariable([string]$Name) {
    $value = Get-Variable -Name $Name -Scope Script -ValueOnly -ErrorAction SilentlyContinue
    try {
        if ($null -ne $value -and [Runtime.InteropServices.Marshal]::IsComObject($value)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($value) }
    } finally { Set-Variable -Name $Name -Scope Script -Value $null }
}

Save-Report
try {
    $beforeIds=@(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $report.preexisting_excel_pids=$beforeIds
    if ($beforeIds.Count -ne 0) { throw 'Preexisting Excel process observed; sequential example run was not started.' }
    $excel=New-Object -ComObject Excel.Application
    $ownedExcelIdentity=Get-OwnedExcelProcess $excel $beforeIds
    $ownedExcelIds=@([int]$ownedExcelIdentity.pid)
    $report.excel=[ordered]@{version=[string]$excel.Version;build=[string]$excel.Build;owned_pids=$ownedExcelIds;preexisting_pids=$beforeIds}
    if ($ownedExcelIds.Count -ne 1) { throw 'Unique Excel process ownership could not be established; unconfirmed processes will not be quit.' }
    $excelOwnershipConfirmed=$true
    $report.excel.process_identity=$ownedExcelIdentity
    $excel.Visible=$true;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false
    $books=$excel.Workbooks;$book=$books.Add(-4167)
    $book.Worksheets.Item(1).Name='InvoiceVerification'
    $book.SaveAs((Join-Path $stage 'Invoice_Verification.xlsm'),52)
    $report.excel.binary=Get-ExcelBinaryEvidence $ownedExcelIds[0]
    $report.excel.vba_bitness=Get-ExcelVbaBitness $excel $book
    $binaryMatches=($report.excel.vba_bitness -eq '64' -and $report.excel.binary.pe_machine -in @('0x8664','0xAA64')) -or ($report.excel.vba_bitness -eq '32' -and $report.excel.binary.pe_machine -eq '0x014C')
    Check 'Actual Excel binary and VBA bitness agree' ($binaryMatches -and ($ExpectedBitness -eq 'Any' -or $report.excel.vba_bitness -eq $ExpectedBitness)) $report.excel

    $components=$book.VBProject.VBComponents
    $importedModules=@()
    foreach ($relative in @($releaseRelative,'examples\ReadInvoice.bas','tests\vba_invoice_tests.bas')) {
        $file=Join-Path $repo $relative
        $hash=(Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash.ToLowerInvariant()
        $report.source_hashes += [ordered]@{file=$relative;sha256=$hash}
        $component=$components.Import($file)
        $importedModules += [string]$component.Name
        Release-OwnedComVariable 'component'
    }
    Check 'Reader example and separate test modules imported' (($importedModules -join '|') -eq 'modPdfReaderPQ|modInvoiceExample|modInvoiceTests') $report.source_hashes
    $component=$components.Item('modInvoiceExample')
    $report.compile=[ordered]@{}
    Invoke-PqObservedVbeCompile -Excel $excel -Component $component -Diagnostic $report.compile -Checkpoint { Save-Report }
    Check 'Actual VBE Compile command completed for reader example and tests' ($report.compile.status -ceq 'PASS' -and $report.compile.executed) $report.compile
    Release-OwnedComVariable 'component'
    $qualified="'" + $book.Name.Replace("'","''") + "'!modInvoiceTests.Invoice_TestSuite"
    $json=[string]$excel.Run($qualified,(Join-Path $repo 'examples\fixtures'))
    [IO.File]::WriteAllText((Join-Path $stage 'invoice_suite.json'),$json,[Text.UTF8Encoding]::new($false))
    $suite=$json|ConvertFrom-Json
    $report.example_suite=$suite
    Check 'Invoice parser and PDF fixtures: fourteen cases' ([bool]$suite.success -and [int]$suite.count -eq 14 -and @($suite.cases|Where-Object { -not $_.pass }).Count -eq 0) $suite
    Check 'Invoice example leaves no output sheets workbooks queries or connections' ($book.Worksheets.Count -eq 1 -and $excel.Workbooks.Count -eq 1 -and $book.Queries.Count -eq 0 -and $book.Connections.Count -eq 0) @{sheets=[int]$book.Worksheets.Count;workbooks=[int]$excel.Workbooks.Count;queries=[int]$book.Queries.Count;connections=[int]$book.Connections.Count}
    $book.Save()
    $report.status='PASS'
} catch {
    $report.status='FAIL';$report.errors += $_.Exception.ToString()
    $report.error_context=@{position=$_.InvocationInfo.PositionMessage;stack=$_.ScriptStackTrace}
    [Console]::WriteLine('ERROR ' + $_.Exception.Message)
} finally {
    if ($excelOwnershipConfirmed -and $null -ne $book) { try { $book.Close($false) } catch { $report.cleanup += $_.Exception.Message } }
    foreach ($comName in @('component','components','book','books')) {
        try { Release-OwnedComVariable $comName } catch { $report.cleanup += ('COM release ' + $comName + ': ' + $_.Exception.Message) }
    }
    if ($null -ne $excel -and $excelOwnershipConfirmed) {
        try { $report.environment_exit.workbooks_before_quit=[int]$excel.Workbooks.Count;$excel.Quit();$report.environment_exit.quit_returned=$true }
        catch { $report.cleanup += ('Owned Excel Quit: ' + $_.Exception.Message) }
    }
    try { Release-OwnedComVariable 'excel' } catch { $report.cleanup += ('COM release Excel: ' + $_.Exception.Message) }
    [GC]::Collect();[GC]::WaitForPendingFinalizers();[GC]::Collect()
    if ($excelOwnershipConfirmed) {
        $report.environment_exit.natural_exit=Test-OwnedExcelExited $ownedExcelIdentity
        if (-not $report.environment_exit.natural_exit) { $report.limitations+='Owned Excel process remained after Quit and reference release; no process termination was attempted. Resolve the environment before another run.' }
    }
    $report.product_source_unchanged=$true
    foreach ($item in $report.source_hashes) {
        $item.sha256_after=(Get-FileHash -LiteralPath (Join-Path $repo $item.file) -Algorithm SHA256).Hash.ToLowerInvariant()
        if ($item.sha256 -cne $item.sha256_after) { $report.product_source_unchanged=$false }
    }
    if ($report.cleanup.Count -gt 0 -or -not $report.product_source_unchanged) { $report.status='FAIL' }
    $report.finished=(Get-Date).ToString('o')
    Save-Report
}
Write-Output ('RESULT ' + $report.status + ' ' + (Join-Path $stage 'result.json'))
if ($report.status -ne 'PASS') { exit 1 }
exit 0
