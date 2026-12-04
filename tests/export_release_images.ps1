# Export real Excel-generated output using its standard PDF exporter.
# These files are exported output, not screenshots. No product BAS changes.
# Config keys: project_root, support, stage, source_ja, sha_ja,
# source_en, sha_en, normal_fixture.
param([Parameter(Mandatory=$true)][string]$Config)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
if ($env:SEVORIS_PROJECT -cne 'PDF_Text_Reader_PQ' -or [string]::IsNullOrWhiteSpace($env:SEVORIS_SESSION) -or [string]::IsNullOrWhiteSpace($env:SEVORIS_WORKER)) {
    throw 'Run under the owning PDF_Text_Reader_PQ work unit and GUI orchestrator.'
}
$cfg=Get-Content -LiteralPath $Config -Raw -Encoding UTF8|ConvertFrom-Json
foreach ($key in @('project_root','support','stage','source_ja','sha_ja','source_en','sha_en','normal_fixture')) {
    if ([string]::IsNullOrWhiteSpace([string]$cfg.$key)) { throw ('Missing config key: '+$key) }
}
$repo=(Resolve-Path -LiteralPath $cfg.project_root).ProviderPath
$support=(Resolve-Path -LiteralPath $cfg.support).ProviderPath
. (Join-Path $support 'excel_environment.ps1')
. (Join-Path $support 'excel_test_support.ps1')
$stage=[IO.Path]::GetFullPath([string]$cfg.stage)
if (Test-Path -LiteralPath $stage) { throw 'Choose a fresh stage directory.' }
New-Item -ItemType Directory -Path $stage|Out-Null
$fixture=(Resolve-Path -LiteralPath $cfg.normal_fixture).ProviderPath
$publicFixture=Join-Path $repo 'tests\fixtures\normal.pdf'
$fixtureHash=(Get-FileHash -LiteralPath $fixture -Algorithm SHA256).Hash.ToLowerInvariant()
if ($fixtureHash -cne (Get-FileHash -LiteralPath $publicFixture -Algorithm SHA256).Hash.ToLowerInvariant()) {
    throw 'Only the existing synthetic normal.pdf fixture is accepted.'
}
$sources=@(
    [ordered]@{language='ja';path=[string]$cfg.source_ja;sha256=([string]$cfg.sha_ja).ToLowerInvariant()},
    [ordered]@{language='en';path=[string]$cfg.source_en;sha256=([string]$cfg.sha_en).ToLowerInvariant()}
)
foreach ($source in $sources) {
    if ($source.sha256 -cnotmatch '^[0-9a-f]{64}$' -or (Get-FileHash -LiteralPath $source.path -Algorithm SHA256).Hash.ToLowerInvariant() -cne $source.sha256) {
        throw ('Distribution BAS hash mismatch: '+$source.language)
    }
}
$report=[ordered]@{
    phase='release_images_pdf_export';status='RUNNING';started=(Get-Date).ToString('o');runner_pid=$PID
    session=$env:SEVORIS_SESSION;worker=$env:SEVORIS_WORKER;stage=$stage
    fixture_sha256=$fixtureHash;sources=$sources;exports=@();calls=@();errors=@();cleanup=@();limitations=@()
    manual_pdf_render_review_required=$true;environment_exit=[ordered]@{}
    rendering_kind='Excel exported output (not a screenshot)'
    export_method='Worksheet.ExportAsFixedFormat; PDF; page setup on owned disposable sheets only'
}
$excel=$null;$books=$null;$book=$null;$components=$null;$component=$null;$sheet=$null
$data=$null;$tables=$null;$range=$null;$identity=$null;$owned=$false;$guiGeneration=$null
function Save-Report {
    [IO.File]::WriteAllText((Join-Path $script:stage 'result.json'),($script:report|ConvertTo-Json -Depth 18),[Text.UTF8Encoding]::new($false))
}
function Release-Com([object]$Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) }
}
function Release-Ref([string]$Name) {
    $value=Get-Variable $Name -Scope Script -ValueOnly -ErrorAction SilentlyContinue
    try { Release-Com $value } finally { Set-Variable $Name -Scope Script -Value $null }
}
function Get-VbaCollectionCount([object]$Collection) {
    if ($Collection.PSObject.Members['Count'] -is [Management.Automation.PSMethodInfo]) { return [int]$Collection.Count() }
    return [int]$Collection.Count
}
function Assert-GuiOwner {
    $gui=Invoke-RestMethod -Uri 'http://127.0.0.1:8765/v1/gui-display' -TimeoutSec 3
    if (-not $gui.active -or -not $gui.ready -or $gui.state -cne 'READY' -or
        $gui.binding.project -cne $env:SEVORIS_PROJECT -or $gui.binding.session_id -cne $env:SEVORIS_SESSION -or $gui.binding.worker -cne $env:SEVORIS_WORKER) {
        throw 'The current work unit does not have READY GUI authority.'
    }
    if ($null -eq $script:guiGeneration) { $script:guiGeneration=[string]$gui.generation;$script:report.gui_generation=$script:guiGeneration }
    elseif ([string]$gui.generation -cne $script:guiGeneration) { throw 'GUI generation changed during export.' }
}
function Record-Diagnostic([string]$Language,[string]$Api,[bool]$Success) {
    $diag=$null
    try {
        $prefix="'"+$script:book.Name.Replace("'","''")+"'!modPdfReaderPQ."
        $diag=$script:excel.Run(($prefix+'PDF_GetLastError'))
        if ($null -eq $diag) { throw 'No diagnostic Dictionary was returned.' }
        $entry=[ordered]@{language=$Language;api=$Api;success=$Success;code=[string]$diag.Item('ErrorCode');message=[string]$diag.Item('ErrorMessage');severity=[int]$diag.Item('Severity');warnings=[string]$diag.Item('Warnings');state=[string]$diag.Item('OutputState')}
        $script:report.calls+=$entry;Save-Report
        if (-not $Success -or $entry.severity -gt 1) { throw ('Export input failed: '+$Api+' '+$entry.code+' '+$entry.message) }
    } finally { Release-Com $diag }
}

# Standard Excel PDF export; no ActivePrinter changes or foreground operation.
# https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.exportasfixedformat
# https://learn.microsoft.com/en-us/office/vba/api/excel.pagesetup.fittopagestall
function Get-ManagedLast([object]$Sheet,[string]$Role) {
    $props=$null;$prop=$null;$tags=@()
    try {
        $props=$Sheet.CustomProperties
        for ($i=1;$i -le $props.Count;$i++) {
            $prop=$props.Item($i)
            if ([string]$prop.Name -ceq 'PdfReaderPQOutput') { $tags += [string]$prop.Value }
            Release-Com $prop;$prop=$null
        }
    } finally { Release-Com $prop;Release-Com $props }
    if ($tags.Count -ne 1 -or $tags[0] -cnotmatch ('^PQP1\|' + $Role + '\|([0-9]+)\|([0-9]+)$')) { throw 'Generated output tag is unavailable.' }
    $last=[int]$Matches[1]
    if ($last -lt 9) { throw 'Generated output has no body rows.' }
    return $last
}
function Export-Sheet([object]$Sheet,[string]$FileName,[object]$Source,[string]$Kind,[int]$LastRow,[int]$LastCol) {
    $area=$null;$page=$null
    Assert-GuiOwner
    try {
        $area=$Sheet.Range('A1').Resize($LastRow,$LastCol)
        $printArea=[string]$area.Address()
        $page=$Sheet.PageSetup
        $page.PrintArea=$printArea
        $page.PrintTitleRows='';$page.PrintTitleColumns=''
        $page.Zoom=$false;$page.FitToPagesWide=1;$page.FitToPagesTall=1
        $page.PaperSize=9;$page.Orientation=2
        $page.LeftMargin=18;$page.RightMargin=18;$page.TopMargin=18;$page.BottomMargin=18
        $page.HeaderMargin=0;$page.FooterMargin=0
        $page.DifferentFirstPageHeaderFooter=$false;$page.OddAndEvenPagesHeaderFooter=$false
        $page.LeftHeader='';$page.CenterHeader='';$page.RightHeader=''
        $page.LeftFooter='';$page.CenterFooter='';$page.RightFooter=''
        $page.PrintHeadings=$false;$page.PrintGridlines=$false
        $path=Join-Path $script:stage $FileName
        # Export every page rather than silently truncating if Excel ignores fit.
        # Root checks page count, renders the PDF, and reviews the actual output.
        $Sheet.ExportAsFixedFormat(0,$path,0,$false,$false,[Type]::Missing,[Type]::Missing,$false)
        if (-not (Test-Path -LiteralPath $path -PathType Leaf) -or (Get-Item -LiteralPath $path).Length -eq 0) { throw 'Excel did not create a nonempty PDF.' }
        $script:report.exports += [ordered]@{
            file=$FileName;sheet=[string]$Sheet.Name;language=$Source.language;kind=$Kind
            source_sha256=$Source.sha256;fixture_sha256=$script:fixtureHash
            print_area=$printArea;paper='A4';orientation='landscape';fit_pages_wide=1;fit_pages_tall=1
            doc_properties_included=$false;header_footer_cleared=$true
            rendering_kind='Excel exported output (not a screenshot)'
            pdf_sha256=(Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
        }
        Save-Report
        [Console]::WriteLine('EXPORT '+$FileName)
    } finally { Release-Com $page;Release-Com $area }
}

Save-Report
try {
    Assert-GuiOwner
    $before=@(Get-Process EXCEL -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id)
    $report.preexisting_excel_pids=$before
    if ($before.Count -ne 0) { throw 'Preexisting Excel process observed; export was not started.' }
    $excel=New-Object -ComObject Excel.Application
    $identity=Get-OwnedExcelProcess $excel $before;$owned=$true
    $report.excel=[ordered]@{identity=$identity;version=[string]$excel.Version;build=[string]$excel.Build;binary=(Get-ExcelBinaryEvidence $identity.pid)}
    $excel.Visible=$true;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.ScreenUpdating=$true
    $books=$excel.Workbooks
    foreach ($source in $sources) {
        $book=$books.Add(-4167);$book.Worksheets.Item(1).Name='Export Notes'
        $book.SaveAs((Join-Path $stage ('PDF_Reader_PQ_'+$source.language+'.xlsm')),52)
        $components=$book.VBProject.VBComponents;$component=$components.Import($source.path)
        if ([string]$component.Name -cne 'modPdfReaderPQ') { throw 'Unexpected imported module name.' }
        Release-Ref 'component'
        $prefix="'"+$book.Name.Replace("'","''")+"'!modPdfReaderPQ."
        $ok=[bool]$excel.Run(($prefix+'PDF_ReadText'),$fixture,$true,$true)
        Record-Diagnostic $source.language 'PDF_ReadText' $ok
        if ($source.language -ceq 'ja') {
            $textName='PDF'+[char]0x6587+[char]0x5B57
            $layoutName='PDF'+[char]0x30EC+[char]0x30A4+[char]0x30A2+[char]0x30A6+[char]0x30C8
            $textFile='text-output.pdf';$layoutFile='layout-output.pdf'
        } else {
            $textName='PDF Text';$layoutName='PDF Layout';$textFile='text-output.en.pdf';$layoutFile='layout-output.en.pdf'
        }
        $sheet=$book.Worksheets.Item($textName)
        if ($sheet.Shapes.Count -ne 0) { throw 'Unexpected shape on generated text output.' }
        Export-Sheet $sheet $textFile $source 'library_text_output' (Get-ManagedLast $sheet 'TEXT') 4;Release-Ref 'sheet'
        $sheet=$book.Worksheets.Item($layoutName)
        if ($sheet.Shapes.Count -ne 0) { throw 'Unexpected shape on generated layout output.' }
        Export-Sheet $sheet $layoutFile $source 'library_layout_output' (Get-ManagedLast $sheet 'LAYOUT') 8;Release-Ref 'sheet'
        if ($source.language -ceq 'en') {
            $data=$excel.Run(($prefix+'PDF_ReadTextFromPath'),$fixture,$false)
            if ($null -eq $data) { throw 'No data Dictionary returned for the table PDF.' }
            Record-Diagnostic 'en' 'PDF_ReadTextFromPath' ([bool]$data.Item('Success'))
            $tables=$data.Item('Tables')
            if ((Get-VbaCollectionCount $tables) -lt 1) { throw 'Synthetic normal.pdf has no first table.' }
            $matrix=$tables.Item(1)
            if ($matrix -isnot [Array] -or $matrix.Rank -ne 2) { throw 'The first table is not a two-dimensional array.' }
            $rows=$matrix.GetLength(0);$cols=$matrix.GetLength(1)
            $safe=[Array]::CreateInstance([object],[int[]]@($rows,$cols))
            for ($r=0;$r -lt $rows;$r++) {
                for ($c=0;$c -lt $cols;$c++) {
                    $value=$matrix.GetValue($r+$matrix.GetLowerBound(0),$c+$matrix.GetLowerBound(1))
                    if ($value -is [string]) { $value="'"+$value }
                    $safe.SetValue($value,$r,$c)
                }
            }
            $sheet=$book.Worksheets.Add();$sheet.Name='Table API Example'
            $sheet.Range('A1').Value2='PDF Reader PQ 1.00 - Table data'
            $sheet.Range('A1').Font.Size=16;$sheet.Range('A1').Font.Bold=$true
            $sheet.Range('A3').Value2='Tables(1) from normal.pdf; displayed by the example caller'
            $range=$sheet.Range('A5').Resize($rows,$cols)
            $range.NumberFormat='@';$range.Value2=$safe
            if ($null -eq $range.HasFormula -or [bool]$range.HasFormula) { throw 'The table preview unexpectedly contains a formula.' }
            $range.Font.Name='Yu Gothic UI';$range.Font.Size=10;$range.WrapText=$true
            $range.ColumnWidth=24;$range.Rows.AutoFit()
            $report.table_preview=[ordered]@{rows=$rows;cols=$cols;array_lower_bounds=@($matrix.GetLowerBound(0),$matrix.GetLowerBound(1));destination='Table API Example!A5';source='Tables(1)';generated_by='export caller, not PDF_ReadText'}
            Export-Sheet $sheet 'table-output.en.pdf' $source 'caller_display_of_data_api_table' ($rows+4) $cols
            Release-Ref 'range';Release-Ref 'tables';Release-Ref 'data';Release-Ref 'sheet'
        }
        if ($excel.Workbooks.Count -ne 1 -or $book.Queries.Count -ne 0 -or $book.Connections.Count -ne 0) { throw 'Unexpected retained reading resources after export.' }
        $book.Save();$book.Close($false);Release-Ref 'components';Release-Ref 'book'
    }
    if ($report.exports.Count -ne 5) { throw 'Expected five exported output PDFs.' }
    $report.status='PASS'
} catch {
    $report.status='FAIL';$report.errors+=$_.Exception.ToString()
    $report.error_context=@{position=$_.InvocationInfo.PositionMessage;stack=$_.ScriptStackTrace}
    [Console]::WriteLine('ERROR '+$_.Exception.Message)
} finally {
    if ($owned -and $null -ne $book) { try { $book.Close($false) } catch { $report.cleanup+=('Book Close: '+$_.Exception.Message) } }
    foreach ($name in @('range','tables','data','sheet','component','components','book','books')) {
        try { Release-Ref $name } catch { $report.cleanup+=('Release '+$name+': '+$_.Exception.Message) }
    }
    if ($owned -and $null -ne $excel) {
        try { $report.environment_exit.workbooks_before_quit=[int]$excel.Workbooks.Count;$excel.Quit();$report.environment_exit.quit_returned=$true }
        catch { $report.cleanup+=('Owned Excel Quit: '+$_.Exception.Message) }
    }
    try { Release-Ref 'excel' } catch { $report.cleanup+=('Release Excel: '+$_.Exception.Message) }
    [GC]::Collect();[GC]::WaitForPendingFinalizers();[GC]::Collect()
    if ($owned) {
        $report.environment_exit.natural_exit=Test-OwnedExcelExited $identity
        if (-not $report.environment_exit.natural_exit) { $report.limitations+='Owned Excel remained after normal Quit; no forced process termination was attempted.' }
    }
    $report.product_source_unchanged=$true
    foreach ($source in $sources) {
        try {
            $source.sha256_after=(Get-FileHash -LiteralPath $source.path -Algorithm SHA256).Hash.ToLowerInvariant()
            if ($source.sha256_after -cne $source.sha256) { $report.product_source_unchanged=$false }
        } catch { $report.product_source_unchanged=$false;$report.cleanup+=('Source hash: '+$_.Exception.Message) }
    }
    if ($report.cleanup.Count -gt 0 -or -not $report.product_source_unchanged) { $report.status='FAIL' }
    $report.finished=(Get-Date).ToString('o');Save-Report
}
[Console]::WriteLine('RESULT '+$report.status+' '+(Join-Path $stage 'result.json'))
if ($report.status -cne 'PASS') { exit 1 }
exit 0
