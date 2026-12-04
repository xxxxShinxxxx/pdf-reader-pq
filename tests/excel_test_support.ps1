# Test infrastructure only. No Win32 declarations or additional references are
# added to the distributed VBA module.
function Get-OwnedExcelProcess([object]$Excel,[int[]]$PreexistingIds) {
    if (-not ('PdfReaderPqTestNative' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class PdfReaderPqTestNative {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
}
'@
    }
    $window = [IntPtr][long]$Excel.Hwnd
    [uint32]$excelProcessId = 0
    $threadId = [PdfReaderPqTestNative]::GetWindowThreadProcessId($window,[ref]$excelProcessId)
    if ($threadId -eq 0 -or $excelProcessId -eq 0 -or $excelProcessId -in $PreexistingIds) {
        throw 'The Excel COM window could not be bound to a newly created process. It will not be quit.'
    }
    $process = Get-Process -Id $excelProcessId -ErrorAction Stop
    if ($process.ProcessName -ine 'EXCEL' -or $Excel.Workbooks.Count -ne 0) {
        throw 'The Excel instance is not an empty, newly created EXCEL process. It will not be modified or quit.'
    }
    return [ordered]@{pid=[int]$process.Id;started_utc=$process.StartTime.ToUniversalTime().ToString('o');hwnd=[long]$window}
}

function Test-OwnedExcelExited([object]$Identity) {
    if ($null -eq $Identity) { return $true }
    try {
        $process = Get-Process -Id ([int]$Identity.pid) -ErrorAction SilentlyContinue
        if ($null -eq $process) { return $true }
        if ($process.StartTime.ToUniversalTime().ToString('o') -cne [string]$Identity.started_utc) {
            # A reused PID is a different process and is never touched by this test.
            return $true
        }
        return [bool]$process.WaitForExit(5000)
    } catch {
        # A process can exit between enumeration and reading StartTime.
        # Inconclusive observation is a cleanup failure, never a reason to kill.
        return ($null -eq (Get-Process -Id ([int]$Identity.pid) -ErrorAction SilentlyContinue))
    }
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
    foreach ($key in @('Success','ErrorCode','ErrorMessage','PdfPath','Text','PageCount','RawRows','Tables','TableInfo')) {
        if (-not $Result.Exists($key)) { throw ('The result is missing an API key: ' + $key) }
    }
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
        foreach ($key in @('Id','Name','RowCount','ColumnCount')) {
            if (-not $meta.Exists($key)) { throw ('TableInfo is missing an API key: ' + $key) }
        }
        $tableInfo.Add([ordered]@{Id=[string]$meta.Item('Id');Name=[string]$meta.Item('Name');RowCount=[int]$meta.Item('RowCount');ColumnCount=[int]$meta.Item('ColumnCount')})
    }
    # Localized ErrorMessage and run-specific PdfPath are checked separately.
    # Every machine-readable result field, cell type, value and bound is retained.
    return [ordered]@{Success=[bool]$Result.Item('Success');ErrorCode=[string]$Result.Item('ErrorCode');Text=[string]$Result.Item('Text');PageCount=[int]$Result.Item('PageCount');RawRows=(Convert-PqMatrix ($Result.Item('RawRows')));Tables=$tableRows.ToArray();TableInfo=$tableInfo.ToArray()}
}

function Get-ExcelMemoryObservation([object]$Identity) {
    $process = Get-Process -Id ([int]$Identity.pid) -ErrorAction Stop
    if ($process.StartTime.ToUniversalTime().ToString('o') -cne [string]$Identity.started_utc) { throw 'Excel process identity changed.' }
    return [ordered]@{excel_private_bytes=[long]$process.PrivateMemorySize64;excel_working_set_bytes=[long]$process.WorkingSet64;excel_peak_working_set_bytes_since_process_start=[long]$process.PeakWorkingSet64;scope='Excel process only; Mashup child-process memory is not included.'}
}

function Get-VbaExportTokens([string]$Text) {
    # VBE rewrites identifier casing. Nothing inside literals, comments, or
    # bracket expressions is eligible for that normalization.
    $identifierPattern = [regex]'\G[A-Za-z_][A-Za-z0-9_]*'
    $numberPattern = [regex]'\G(?:&[Hh][0-9A-Fa-f]+|&[Oo][0-7]+|(?:[0-9]+\.[0-9]*|\.[0-9]+|[0-9]+)(?:[EeDd][+-]?[0-9]+)?)(?:[%&@!#^])?(?![A-Za-z0-9_])'
    $whitespacePattern = [regex]'\G\s+'
    $tokens = [Collections.Generic.List[object]]::new()
    $position = 0; $line = 1; $column = 1; $lineStart = 0
    $previousCodeToken = $null
    while ($position -lt $Text.Length) {
        $start = $position; $kind = 'Punctuation'; $character = $Text[$position]
        if ($character -eq [char]39) {
            $kind = 'Comment'; $end = $Text.IndexOf("`n", $position)
            if ($end -lt 0) { $end = $Text.Length }
            $position = $end
        } elseif ($character -eq [char]34) {
            $kind = 'String'; $position++; $closed = $false
            while ($position -lt $Text.Length) {
                if ($Text[$position] -eq [char]34) {
                    if ($position + 1 -lt $Text.Length -and $Text[$position + 1] -eq [char]34) { $position += 2; continue }
                    $position++; $closed = $true; break
                }
                if ($Text[$position] -eq [char]10) { break }
                $position++
            }
            if (-not $closed) { throw ('Unterminated VBA string at line ' + $line + ', column ' + $column) }
        } elseif ($character -eq '[') {
            # Excel's bracket shorthand is an expression, not a plain identifier.
            $kind = 'BracketExpression'; $depth = 1; $position++; $quoted = $false
            while ($position -lt $Text.Length -and $depth -gt 0) {
                $current = $Text[$position]
                if ($current -eq [char]34) {
                    if ($quoted -and $position + 1 -lt $Text.Length -and $Text[$position + 1] -eq [char]34) { $position += 2; continue }
                    $quoted = -not $quoted
                } elseif (-not $quoted) {
                    if ($current -eq '[') { $depth++ }
                    elseif ($current -eq ']') { $depth-- }
                }
                $position++
            }
            if ($depth -ne 0) { throw ('Unterminated VBA bracket expression at line ' + $line + ', column ' + $column) }
        } elseif ([char]::IsWhiteSpace($character)) {
            $kind = 'Whitespace'; $position += $whitespacePattern.Match($Text, $position).Length
        } else {
            $number = $numberPattern.Match($Text, $position)
            $identifier = $identifierPattern.Match($Text, $position)
            if ($number.Success) {
                $kind = 'Number'; $position += $number.Length
            } elseif ($identifier.Success) {
                $kind = 'Identifier'; $position += $identifier.Length
                $memberName = $null -ne $previousCodeToken -and $previousCodeToken.Text -in @('.', '!')
                if (-not $memberName -and $identifier.Value -ieq 'Rem' -and ($position -eq $Text.Length -or [char]::IsWhiteSpace($Text[$position]))) {
                    $kind = 'Comment'; $end = $Text.IndexOf("`n", $position)
                    if ($end -lt 0) { $end = $Text.Length }
                    $position = $end
                }
            } elseif ($character -eq '#') {
                $prefix = $Text.Substring($lineStart, $position - $lineStart)
                $directive = $prefix -match '^[\t ]*$' -and $Text.Substring($position) -match '(?i)^#[\t ]*(If|ElseIf|Else|End|Const)\b'
                $typeSuffix = $null -ne $previousCodeToken -and $previousCodeToken.Kind -eq 'Identifier' -and ($previousCodeToken.Offset + $previousCodeToken.Text.Length -eq $position)
                $dateEnd = $Text.IndexOf('#', $position + 1)
                $lineEnd = $Text.IndexOf("`n", $position)
                if (-not $directive -and -not $typeSuffix -and $dateEnd -ge 0 -and ($lineEnd -lt 0 -or $dateEnd -lt $lineEnd)) {
                    $kind = 'Date'; $position = $dateEnd + 1
                } else { $position++ }
            } else { $position++ }
        }
        $tokenText = $Text.Substring($start, $position - $start)
        $token = [pscustomobject]@{Kind=$kind;Text=$tokenText;Offset=$start;Line=$line;Column=$column}
        $tokens.Add($token)
        if ($kind -ne 'Whitespace') { $previousCodeToken = $token }
        $lastBreak = $tokenText.LastIndexOf("`n")
        if ($lastBreak -ge 0) {
            $line += [regex]::Matches($tokenText, "`n").Count
            $column = $tokenText.Length - $lastBreak
            $lineStart = $start + $lastBreak + 1
            $previousCodeToken = $null
        } else { $column += $tokenText.Length }
    }
    return ,$tokens.ToArray()
}

function Compare-VbaExportText([string]$Expected, [string]$Actual) {
    $expectedText = $Expected.Replace("`r`n", "`n").TrimEnd([char[]]"`r`n")
    $actualText = $Actual.Replace("`r`n", "`n").TrimEnd([char[]]"`r`n")
    $expectedTokens = Get-VbaExportTokens $expectedText
    $actualTokens = Get-VbaExportTokens $actualText
    $caseChanges = [Collections.Generic.List[object]]::new()
    $firstDifference = $null
    $limit = [Math]::Min($expectedTokens.Count, $actualTokens.Count)
    for ($index = 0; $index -lt $limit; $index++) {
        $left = $expectedTokens[$index]; $right = $actualTokens[$index]
        if ($left.Kind -ceq $right.Kind -and $left.Text -ceq $right.Text) { continue }
        if ($left.Kind -ceq 'Identifier' -and $right.Kind -ceq 'Identifier' -and [string]::Equals($left.Text, $right.Text, [StringComparison]::OrdinalIgnoreCase)) {
            $caseChanges.Add([ordered]@{line=$left.Line;column=$left.Column;expected=$left.Text;actual=$right.Text})
        } elseif ($null -eq $firstDifference) {
            $firstDifference = [ordered]@{token_index=$index;expected=[ordered]@{kind=$left.Kind;line=$left.Line;column=$left.Column;text=$left.Text};actual=[ordered]@{kind=$right.Kind;line=$right.Line;column=$right.Column;text=$right.Text}}
        }
    }
    if ($expectedTokens.Count -ne $actualTokens.Count -and $null -eq $firstDifference) {
        $firstDifference = [ordered]@{token_index=$limit;reason='Token counts differ';expected_count=$expectedTokens.Count;actual_count=$actualTokens.Count}
    }
    $exact = [string]::Equals($expectedText, $actualText, [StringComparison]::Ordinal)
    $equivalent = $null -eq $firstDifference
    return [ordered]@{
        exact_text_match=$exact
        identifier_case_equivalent=$equivalent
        status=$(if ($exact) { 'EXACT' } elseif ($equivalent) { 'IDENTIFIER_CASE_ONLY' } else { 'DIFFERENT' })
        normalization='CRLF/LF and terminal line breaks; ASCII identifier-token case only. Comments, strings, dates, numbers, bracket expressions, punctuation and whitespace stay exact.'
        expected_token_count=$expectedTokens.Count;actual_token_count=$actualTokens.Count
        identifier_case_change_count=$caseChanges.Count;identifier_case_changes=$caseChanges.ToArray()
        first_unexpected_difference=$firstDifference
    }
}
