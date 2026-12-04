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
$report=[ordered]@{status='RUNNING';phase='SETUP';started=(Get-Date).ToString('o');session=$env:SEVORIS_SESSION;worker=$env:SEVORIS_WORKER;source_sha256=$cfg.sha256;scope='Unmodified product: dialog cancellation, read/retry, and verified OS input when available';physical_esc_input=$false;checks=@();errors=@();cleanup=@();limitations=@();environment_exit=@{}}
$excel=$null;$books=$null;$book=$null;$components=$null;$component=$null;$result=$null;$diag=$null;$identity=$null;$owned=$false
function Save-Report{[IO.File]::WriteAllText((Join-Path $script:stage 'result.json'),($script:report|ConvertTo-Json -Depth 25),[Text.UTF8Encoding]::new($false))}
function Release-Ref([string]$Name){$v=Get-Variable $Name -Scope Script -ValueOnly -ErrorAction SilentlyContinue;try{if($null -ne $v -and [Runtime.InteropServices.Marshal]::IsComObject($v)){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($v)}}finally{Set-Variable $Name -Value $null -Scope Script}}
function Check([string]$Name,[bool]$OK,[object]$Detail){$script:report.checks += [ordered]@{name=$Name;pass=$OK;detail=$Detail};Save-Report;if(-not $OK){throw ('Failed: '+$Name)}}
function Read-Diagnostic([object]$Value){$d=[ordered]@{};foreach($k in @('ErrorCode','ErrorMessage','Severity','RecoveryRequired','RecoveryScope','OutputState','NativeErrorNumber','Warnings')){$d[$k]=$Value.Item($k)};return $d}
function App-State{return [ordered]@{events=[bool]$script:excel.EnableEvents;alerts=[bool]$script:excel.DisplayAlerts;screen=[bool]$script:excel.ScreenUpdating;cancel=[int]$script:excel.EnableCancelKey;calculation=[int]$script:excel.Calculation;workbooks=[int]$script:excel.Workbooks.Count;worksheets=[int]$script:book.Worksheets.Count;queries=[int]$script:book.Queries.Count;connections=[int]$script:book.Connections.Count}}
Save-Report
try{
 if((Get-FileHash -LiteralPath $cfg.source).Hash.ToLowerInvariant() -cne $cfg.sha256){throw 'BAS hash differs'}
 $before=@(Get-Process EXCEL -ErrorAction SilentlyContinue|Select-Object -ExpandProperty Id)
 if($before.Count){throw 'Preexisting Excel; refused new launch'}
 $excel=New-Object -ComObject Excel.Application;$identity=Get-OwnedExcelProcess $excel $before;$owned=$true
 $report.excel_identity=$identity;$excel.Visible=$true;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false
 $books=$excel.Workbooks;$book=$books.Add(-4167);$book.SaveAs((Join-Path $stage 'Interactive_Verification.xlsm'),52)
 $report.binary=Get-ExcelBinaryEvidence $identity.pid;$report.bitness=Get-ExcelVbaBitness $excel $book
 $expected=if($cfg.expected_bitness){[string]$cfg.expected_bitness}else{'32'}
 if($report.bitness -cne $expected -or ($expected -ceq '32' -and $report.binary.pe_machine -cne '0x014C') -or ($expected -ceq '64' -and $report.binary.pe_machine -notin @('0x8664','0xAA64'))){throw 'Excel bitness differs from requested test'}
 $components=$book.VBProject.VBComponents;$component=$components.Import([string]$cfg.source)
 $report.compile=[ordered]@{};Invoke-PqObservedVbeCompile -Excel $excel -Component $component -Diagnostic $report.compile -Checkpoint {Save-Report}
 if($report.compile.status -cne 'PASS' -or -not $report.compile.executed){throw 'Observed compile failed'}
 $prefix="'"+$book.Name.Replace("'","''")+"'!modPdfReaderPQ."
 $excel.EnableEvents=$true;$excel.DisplayAlerts=$true;$excel.EnableCancelKey=1;$excel.ScreenUpdating=$true
 $book.Activate();$report.before=App-State
 $report.phase='PICKER_WAIT';Save-Report
 $ok=[bool]$excel.Run(($prefix+'PDF_ReadText'))
 $diag=$excel.Run(($prefix+'PDF_GetLastError'));$report.picker=Read-Diagnostic $diag
 Check 'File picker cancellation returns ordinary failure' (-not $ok -and $report.picker.ErrorCode -ceq 'CANCELLED' -and $report.picker.Severity -eq 2) $report.picker
 Release-Ref 'diag'
 Check 'Picker cancellation leaves settings and resources intact' ((App-State|ConvertTo-Json -Compress) -ceq ($report.before|ConvertTo-Json -Compress)) (App-State)
 $book.Activate();$report.phase='READ_WAIT';Save-Report
 $result=$excel.Run(($prefix+'PDF_ReadTextFromPath'),[string]$cfg.large_pdf,$false)
 $report.read=Read-Diagnostic $result;$report.read.Success=[bool]$result.Item('Success')
 $cancelled=-not $report.read.Success -and $report.read.ErrorCode -ceq 'CANCELLED' -and $report.read.Severity -eq 2
 $completed=$report.read.Success -and $report.read.Severity -in @(0,1)
 $report.esc_outcome=if($cancelled){'CANCELLED'}elseif($completed){'COMPLETED_WITHOUT_OBSERVED_CANCEL'}else{'UNSAFE_OR_OTHER_FAILURE'}
 $inputReceipt=Join-Path $stage 'os_escape_READ_WAIT.json'
 if(Test-Path -LiteralPath $inputReceipt){
  $received=Get-Content -LiteralPath $inputReceipt -Raw -Encoding UTF8|ConvertFrom-Json
  $report.physical_esc_input=($received.phase -ceq 'READ_WAIT' -and [int]$received.identity.pid -eq [int]$identity.pid -and $received.identity.started_utc -ceq $identity.started_utc)
 }
 Check 'Read phase returns safely without recovery restriction' (($cancelled -or $completed) -and -not $report.read.RecoveryRequired) $report.read
 if(-not $report.physical_esc_input){$report.limitations+='No verified OS Esc input receipt was available. Physical cancellation was not tested; normal return and cleanup are recorded separately.'}
 elseif(-not $cancelled){$report.limitations+='A single Esc did not yield an observed cancellation; synchronous Power Query immediate cancellation is not guaranteed. Do not report this as a successful physical cancel.'}
 if($cancelled){Check 'Cancelled data payload is empty' ([string]$result.Item('Text') -ceq '' -and [int]$result.Item('PageCount') -eq 0 -and $null -eq $result.Item('RawRows')) $null}
 Release-Ref 'result'
 Check 'Read phase restores settings and resources' ((App-State|ConvertTo-Json -Compress) -ceq ($report.before|ConvertTo-Json -Compress)) (App-State)
 $report.phase='NORMAL_RETRY';Save-Report
 $result=$excel.Run(($prefix+'PDF_ReadTextFromPath'),[string]$cfg.normal_pdf,$false)
 Check 'Normal read remains available after cancellation test' ([bool]$result.Item('Success') -and [int]$result.Item('Severity') -in @(0,1)) (Read-Diagnostic $result)
 Release-Ref 'result';$report.phase='COMPLETE';$report.status=if($report.physical_esc_input){'PASS'}else{'BLOCKED_ENVIRONMENT'}
}catch{$report.status='FAIL';$report.errors+=$_.Exception.ToString();$report.error_context=@{position=$_.InvocationInfo.PositionMessage;stack=$_.ScriptStackTrace}}
finally{
 if($owned -and $null -ne $book){try{$excel.DisplayAlerts=$false;$book.Close($false)}catch{$report.cleanup+=('Close: '+$_.Exception.Message)}}
 foreach($n in @('diag','result','component','components','book','books')){try{Release-Ref $n}catch{$report.cleanup+=('Release '+$n+': '+$_.Exception.Message)}}
 if($owned -and $null -ne $excel){try{$report.environment_exit.workbooks_before_quit=[int]$excel.Workbooks.Count;$excel.Quit();$report.environment_exit.quit_returned=$true}catch{$report.cleanup+=('Quit: '+$_.Exception.Message)}}
 try{Release-Ref 'excel'}catch{$report.cleanup+=$_.Exception.Message}
 [GC]::Collect();[GC]::WaitForPendingFinalizers();[GC]::Collect()
 if($owned){$report.environment_exit.natural_exit=Test-OwnedExcelExited $identity}
 $report.source_sha256_after=(Get-FileHash -LiteralPath $cfg.source).Hash.ToLowerInvariant()
 $report.product_source_unchanged=$report.source_sha256_after -ceq $cfg.sha256
 if(-not $report.product_source_unchanged -or $report.cleanup.Count){$report.status='FAIL'}
 $report.finished=(Get-Date).ToString('o');Save-Report
}
if($report.status -ceq 'PASS'){exit 0};if($report.status -ceq 'BLOCKED_ENVIRONMENT'){exit 2};exit 1
