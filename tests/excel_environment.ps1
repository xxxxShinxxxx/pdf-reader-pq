function Get-ExcelBinaryEvidence([int]$ExcelProcessId) {
    $process = Get-Process -Id $ExcelProcessId -ErrorAction Stop
    $path = [string]$process.Path
    $stream = [IO.File]::OpenRead($path)
    try {
        $reader = [IO.BinaryReader]::new($stream)
        $stream.Position = 60
        $headerOffset = $reader.ReadInt32()
        $stream.Position = $headerOffset + 4
        $machine = $reader.ReadUInt16()
    } finally { $stream.Dispose() }
    return [ordered]@{
        path = $path
        pe_machine = ('0x{0:X4}' -f $machine)
        file_version = (Get-Item -LiteralPath $path).VersionInfo.FileVersion
    }
}

function Get-ExcelVbaBitness([object]$Excel,[object]$Book) {
    # The probe is separate from the release module and removed before product tests.
    $probe = $null
    try {
        $probe = $Book.VBProject.VBComponents.Add(1)
        $probe.Name = 'PQEnvironmentProbe'
        $probe.CodeModule.AddFromString(@'
Option Explicit
Public Function PQExcelBitness() As String
#If Win64 Then
    PQExcelBitness = "64"
#Else
    PQExcelBitness = "32"
#End If
End Function
'@)
        return [string]$Excel.Run(("'" + $Book.Name + "'!PQEnvironmentProbe.PQExcelBitness"))
    } finally {
        if ($null -ne $probe) { $Book.VBProject.VBComponents.Remove($probe) }
        $probe = $null
    }
}
