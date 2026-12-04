# Test infrastructure only. Read IDispatch properties without PSObject adaptation.
function Get-ComProperty([object]$Target,[string]$Name) {
    if ($null -eq $Target) { throw ('COM target is null while reading property: ' + $Name) }
    try {
        if ([Runtime.InteropServices.Marshal]::IsComObject($Target)) {
            $flags=[Reflection.BindingFlags]::GetProperty -bor [Reflection.BindingFlags]::Public -bor [Reflection.BindingFlags]::Instance
            $value=$Target.GetType().InvokeMember($Name,$flags,$null,$Target,[object[]]@())
        } else {
            throw ('Expected a COM object while reading ' + $Name + '; actual type: ' + $Target.GetType().FullName)
        }
    } catch {
        throw [InvalidOperationException]::new(('Cannot read COM property ' + $Name + ': ' + $_.Exception.Message),$_.Exception)
    }
    # Keep COM collections as one object; their callers enumerate them explicitly.
    return ,$value
}

function Invoke-PqObservedVbeCompile {
    param(
        [Parameter(Mandatory=$true)][object]$Excel,
        [Parameter(Mandatory=$true)][object]$Component,
        [Parameter(Mandatory=$true)][System.Collections.IDictionary]$Diagnostic,
        [scriptblock]$Checkpoint=$null
    )
    $Diagnostic.Clear()
    $Diagnostic.inventory=@()
    $Diagnostic.found=0
    $Diagnostic.executed=$false
    $Diagnostic.status='UNAVAILABLE'
    $Diagnostic.step='initializing'
    $mainWindow=$null
    $priorVisible=$false
    $visibilityCaptured=$false
    $observed=$null
    $commands=@()
    $debugJapanese=-join ([char[]]@(0x30C7,0x30D0,0x30C3,0x30B0))
    $compileJapanese=-join ([char[]]@(0x30B3,0x30F3,0x30D1,0x30A4,0x30EB))
    $debugPattern='(?i)debug|' + [regex]::Escape($debugJapanese)
    $compilePattern='(?i)compile|' + [regex]::Escape($compileJapanese)
    try {
        $Diagnostic.step='Excel.VBE'
        $vbe=Get-ComProperty $Excel 'VBE'
        $Diagnostic.step='VBE.MainWindow'
        $mainWindow=Get-ComProperty $vbe 'MainWindow'
        $priorVisible=[bool](Get-ComProperty $mainWindow 'Visible')
        $visibilityCaptured=$true
        $Diagnostic.step='VBComponent.CodeModule'
        $codeModule=Get-ComProperty $Component 'CodeModule'
        $Diagnostic.step='CodeModule.CodePane'
        $codePane=Get-ComProperty $codeModule 'CodePane'
        $Diagnostic.step='CodePane.Show'
        $codePane.Show()
        $Diagnostic.step='MainWindow.Visible'
        $mainWindow.Visible=$true
        $Diagnostic.step='VBE.CommandBars'
        $bars=Get-ComProperty $vbe 'CommandBars'
        foreach ($bar in $bars) {
            $Diagnostic.step='CommandBar.Type'
            if ([int](Get-ComProperty $bar 'Type') -ne 1) { continue }
            $Diagnostic.step='CommandBar.Controls'
            $menus=Get-ComProperty $bar 'Controls'
            foreach ($menu in $menus) {
                $Diagnostic.step='Menu.Caption'
                $caption=[string](Get-ComProperty $menu 'Caption')
                if ($caption -notmatch $debugPattern) { continue }
                $Diagnostic.step='DebugMenu.Controls'
                $controls=Get-ComProperty $menu 'Controls'
                foreach ($control in $controls) {
                    $Diagnostic.step='DebugControl.Properties'
                    $item=[ordered]@{
                        bar=[string](Get-ComProperty $bar 'Name');menu=$caption
                        caption=[string](Get-ComProperty $control 'Caption');id=[int](Get-ComProperty $control 'Id')
                        enabled=[bool](Get-ComProperty $control 'Enabled');type=[int](Get-ComProperty $control 'Type')
                    }
                    $Diagnostic.inventory += $item
                    if ($item.caption -match $compilePattern) { $commands += $control }
                }
            }
        }
        $Diagnostic.found=$commands.Count
        if ($commands.Count -ne 1) { throw 'Exactly one observed Debug/Compile command is required.' }
        $observed=$commands[0]
        $Diagnostic.step='Compile.EnabledBefore'
        $Diagnostic.enabled_before=[bool](Get-ComProperty $observed 'Enabled')
        if (-not $Diagnostic.enabled_before) {
            $Diagnostic.status='ALREADY_DISABLED'
            throw 'Compile is already disabled; explicit execution has not been demonstrated.'
        }
        $Diagnostic.step='Compile.Execute'
        if ($null -ne $Checkpoint) { $null=& $Checkpoint }
        $observed.Execute()
        $Diagnostic.executed=$true
        $Diagnostic.status='EXECUTED'
        $Diagnostic.step='Compile.EnabledAfter'
        $Diagnostic.enabled_after=[bool](Get-ComProperty $observed 'Enabled')
        if ($Diagnostic.enabled_after) { throw 'Compile remains enabled after explicit execution.' }
        $Diagnostic.status='PASS'
        $Diagnostic.step='complete'
    } catch {
        $Diagnostic.failure_step=$Diagnostic.step
        $Diagnostic.detail=$_.Exception.ToString()
        $Diagnostic.script_stack_trace=$_.ScriptStackTrace
        $Diagnostic.invocation_position=$_.InvocationInfo.PositionMessage
        if ($Diagnostic.status -ne 'ALREADY_DISABLED') { $Diagnostic.status='FAIL' }
        throw
    } finally {
        if ($null -ne $mainWindow -and $visibilityCaptured) {
            try {
                $mainWindow.Visible=$priorVisible
                $Diagnostic.window_visibility_restored=([bool](Get-ComProperty $mainWindow 'Visible') -eq $priorVisible)
                if (-not $Diagnostic.window_visibility_restored) {
                    $Diagnostic.status='FAIL'
                    $Diagnostic.window_restore_error='The VBE visibility preimage was not restored.'
                }
            } catch {
                $Diagnostic.status='FAIL'
                $Diagnostic.window_restore_error=$_.Exception.ToString()
            }
        }
        if ($null -ne $Checkpoint) { $null=& $Checkpoint }
    }
}
