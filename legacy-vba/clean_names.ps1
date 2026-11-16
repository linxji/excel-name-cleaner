param(
    [Parameter(Mandatory=$true)][string]$Path,
    [string]$KeepPattern = '',
    [string]$Log = ''
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression | Out-Null
Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null
function Write-Result([string]$s) {
    if ([string]::IsNullOrEmpty($Log)) { Write-Output $s }
    else { Set-Content -LiteralPath $Log -Value $s -Encoding ASCII -Force }
}
if (-not (Test-Path -LiteralPath $Path)) { Write-Result 'ERR:FILE_NOT_FOUND'; exit 2 }
$sw = [System.Diagnostics.Stopwatch]::StartNew()
$zip = $null
try {
    $zip = [System.IO.Compression.ZipFile]::Open($Path, 'Update')
    $entry = $zip.GetEntry('xl/workbook.xml')
    if ($null -eq $entry) { Write-Result 'ERR:NO_WORKBOOK_XML'; exit 3 }
    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    $xml = $reader.ReadToEnd()
    $reader.Close()
    $start = $xml.IndexOf('<definedNames')
    if ($start -lt 0) { Write-Result 'OK:removed=0;kept=0;ms=0'; exit 0 }
    $closeTag = $xml.IndexOf('</definedNames>', $start)
    if ($closeTag -lt 0) {
        $selfClose = $xml.IndexOf('/>', $start)
        if ($selfClose -lt 0) { Write-Result 'ERR:BAD_XML'; exit 4 }
        $end = $selfClose + 2
    } else {
        $end = $closeTag + '</definedNames>'.Length
    }
    $block = $xml.Substring($start, $end - $start)
    $origCount = ([regex]::Matches($block, '<definedName\b')).Count
    $keptCount = 0
    if ([string]::IsNullOrEmpty($KeepPattern)) {
        $newXml = $xml.Substring(0, $start) + $xml.Substring($end)
    } else {
        $inner = $block -replace '(?s)^<definedNames[^>]*>', ''
        $inner = $inner -replace '(?s)</definedNames>\s*$', ''
        $sb = New-Object System.Text.StringBuilder
        $pat = '(?s)<definedName\b[^>]*>.*?</definedName>|<definedName\b[^>]*/>'
        $npat = 'name=(\u0022[^\u0022]*\u0022|[^\s>]+)'
        foreach ($m in [regex]::Matches($inner, $pat)) {
            $nm = ''
            $nmMatch = [regex]::Match($m.Value, $npat)
            if ($nmMatch.Success) { $nm = $nmMatch.Groups[1].Value.Trim([char]34) }
            if ($nm -match $KeepPattern) { [void]$sb.Append($m.Value); $keptCount++ }
        }
        if ($sb.Length -gt 0) {
            $newXml = $xml.Substring(0, $start) + '<definedNames>' + $sb.ToString() + '</definedNames>' + $xml.Substring($end)
        } else {
            $newXml = $xml.Substring(0, $start) + $xml.Substring($end)
        }
    }
    $entry.Delete()
    $newEntry = $zip.CreateEntry('xl/workbook.xml', [System.IO.Compression.CompressionLevel]::Optimal)
    $st = $newEntry.Open()
    $writer = New-Object System.IO.StreamWriter($st, (New-Object System.Text.UTF8Encoding($false)))
    $writer.Write($newXml)
    $writer.Flush()
    $writer.Close()
    $st.Close()
    $sw.Stop()
    $removed = $origCount - $keptCount
    Write-Result ('OK:removed={0};kept={1};ms={2}' -f $removed, $keptCount, $sw.ElapsedMilliseconds)
    exit 0
}
catch {
    Write-Result ('ERR:' + $_.Exception.Message)
    exit 5
}
finally {
    if ($null -ne $zip) { $zip.Dispose() }
}
