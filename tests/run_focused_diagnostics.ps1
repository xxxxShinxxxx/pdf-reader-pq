param([Parameter(Mandatory=$true)][string]$Config)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
$cfg=Get-Content -LiteralPath $Config -Raw -Encoding UTF8|ConvertFrom-Json
if($env:SEVORIS_PROJECT -cne 'PDF_Text_Reader_PQ' -or -not $env:SEVORIS_SESSION -or -not $env:SEVORIS_WORKER){throw 'Owning work unit required'}
. (Join-Path $cfg.support 'excel_environment.ps1')
. (Join-Path $cfg.support 'excel_test_support.ps1')
. (Join-Path $cfg.support 'excel_compile_support.ps1')
$stage=[string]$cfg.stage
if(Test-Path -LiteralPath $stage){throw 'Fresh stage required'}
New-Item -ItemType Directory -Path $stage|Out-Null
$manifest=Get-Content -LiteralPath $cfg.manifest -Raw -Encoding UTF8|ConvertFrom-Json
$report=[ordered]@{status='RUNNING';started=(Get-Date).ToString('o');session=$env:SEVORIS_SESSION;worker=$env:SEVORIS_WORKER;source_sha256=$cfg.sha256;product_source_sha256=$manifest.product_source.sha256;scope='Disposable diagnostic copy; representative failure paths only, not an unmodified product acceptance';checks=@();errors=@();cleanup=@();environment_exit=@{}}
$excel=$null;$books=$null;$book=$null;$components=$null;$component=$null;$results=$null;$identity=$null;$owned=$false
function Save-Report{[IO.File]::WriteAllText((Join-Path $script:stage 'result.json'),($script:report|ConvertTo-Json -Depth 25),[Text.UTF8Encoding]::new($false))}
function Release-Ref([string]$Name){$v=Get-Variable $Name -Scope Script -ValueOnly -ErrorAction SilentlyContinue;try{if($null -ne $v -and [Runtime.InteropServices.Marshal]::IsComObject($v)){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($v)}}finally{Set-Variable $Name -Value $null -Scope Script}}
function Get-VbaCollectionCount([object]$Collection){
 if($Collection.PSObject.Members['Count'] -is [Management.Automation.PSMethodInfo]){return [int]$Collection.Count()}
 return [int]$Collection.Count
}
function Check([string]$Name,[bool]$OK,[object]$Detail){$script:report.checks += [ordered]@{name=$Name;pass=$OK;detail=$Detail};Save-Report;[Console]::WriteLine('CHECK '+$Name+' '+$OK)}
Save-Report
try{
 if((Get-FileHash -LiteralPath $cfg.source).Hash.ToLowerInvariant() -cne $cfg.sha256){throw 'Diagnostic BAS hash differs'}
 if((Get-FileHash -LiteralPath $cfg.product_source).Hash.ToLowerInvariant() -cne $manifest.product_source.sha256){throw 'Product source hash differs from instrumentation manifest'}
 if((Get-FileHash -LiteralPath $cfg.fixture).Hash.ToLowerInvariant() -cne $cfg.fixture_sha256){throw 'Fixture hash differs'}
 Copy-Item -LiteralPath $cfg.manifest -Destination (Join-Path $stage 'instrumentation_manifest.json')
 Copy-Item -LiteralPath $cfg.source -Destination (Join-Path $stage 'diagnostic_import.bas')
 $before=@(Get-Process EXCEL -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id);$report.preexisting_excel_pids=$before
 if($before.Count){throw 'Preexisting Excel; refused new launch'}
 $excel=New-Object -ComObject Excel.Application;$identity=Get-OwnedExcelProcess $excel $before;$owned=$true
 $report.excel_identity=$identity;$excel.Visible=$true;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false
 $books=$excel.Workbooks;$book=$books.Add(-4167);$bookPath=Join-Path $stage 'focused_diagnostics.xlsm';$book.SaveAs($bookPath,52)
 $report.binary=Get-ExcelBinaryEvidence $identity.pid;$report.bitness=Get-ExcelVbaBitness $excel $book
 $expected=[string]$cfg.expected_bitness
 if($report.bitness -cne $expected -or ($expected -ceq '32' -and $report.binary.pe_machine -cne '0x014C') -or ($expected -ceq '64' -and $report.binary.pe_machine -notin @('0x8664','0xAA64'))){throw 'Excel bitness differs from requested test'}
 $components=$book.VBProject.VBComponents;$component=$components.Import([string]$cfg.source)
 $report.compile=[ordered]@{}
 Invoke-PqObservedVbeCompile -Excel $excel -Component $component -Diagnostic $report.compile -Checkpoint {Save-Report}
 if($report.compile.status -cne 'PASS' -or -not $report.compile.executed){throw 'Observed VBE compilation did not complete'}
 Check 'Diagnostic BAS VBE compilation' $true $report.compile.status
 $prefix="'"+$book.Name.Replace("'","''")+"'!modPdfReaderPQ."
 $results=$excel.Run(($prefix+'PQ_TestRun'),[string]$cfg.fixture)
 $count=Get-VbaCollectionCount $results
 for($i=1;$i -le $count;$i++){
  $record=$results.Item($i)
  try{Check ([string]$record.Item('name')) ([bool]$record.Item('pass')) ([string]$record.Item('detail'))}
  finally{if([Runtime.InteropServices.Marshal]::IsComObject($record)){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($record)};$record=$null}
 }
 Check 'Expected diagnostic cases returned' ($count -eq [int]$cfg.expected_cases) @{actual=$count;expected=[int]$cfg.expected_cases}
 Check 'Diagnostic-owned resources were explicitly closed' ($excel.Workbooks.Count -eq 1 -and $book.Queries.Count -eq 0 -and $book.Connections.Count -eq 0) @{workbooks=[int]$excel.Workbooks.Count;queries=[int]$book.Queries.Count;connections=[int]$book.Connections.Count}
 $book.Save();$report.workbook=$bookPath
 $report.status=if(@($report.checks|Where-Object {-not $_.pass}).Count -eq 0){'PASS'}else{'FAIL'}
}catch{$report.errors+=$_.Exception.ToString();$report.error_context=@{position=$_.InvocationInfo.PositionMessage;stack=$_.ScriptStackTrace};$report.status='FAIL'}
finally{
 if($owned -and $null -ne $book){try{$excel.DisplayAlerts=$false;$book.Close($false)}catch{$report.cleanup+=('Host Close: '+$_.Exception.Message)}}
 foreach($n in @('results','component','components','book','books')){try{Release-Ref $n}catch{$report.cleanup+=('Release '+$n+': '+$_.Exception.Message)}}
 if($owned -and $null -ne $excel){try{$report.environment_exit.workbooks_before_quit=[int]$excel.Workbooks.Count;$excel.Quit();$report.environment_exit.quit_returned=$true}catch{$report.cleanup+=('Owned Quit: '+$_.Exception.Message)}}
 try{Release-Ref 'excel'}catch{$report.cleanup+=$_.Exception.Message}
 [GC]::Collect();[GC]::WaitForPendingFinalizers();[GC]::Collect()
 if($owned){$report.environment_exit.natural_exit=Test-OwnedExcelExited $identity}
 $report.product_source_unchanged=(Get-FileHash -LiteralPath $cfg.product_source).Hash.ToLowerInvariant() -ceq $manifest.product_source.sha256
 $report.source_sha256_after=(Get-FileHash -LiteralPath $cfg.source).Hash.ToLowerInvariant()
 if(-not $report.product_source_unchanged -or $report.source_sha256_after -cne $cfg.sha256 -or $report.cleanup.Count){$report.status='FAIL'}
 $report.finished=(Get-Date).ToString('o');Save-Report
}
[Console]::WriteLine('RESULT '+$report.status)
if($report.status -ceq 'PASS'){exit 0};exit 1
