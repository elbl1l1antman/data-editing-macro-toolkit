param([string]$ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path)
$ErrorActionPreference = 'Stop'

# 듀얼 모니터: 팝업 폼과 입력 상자가 모두 마우스가 있는 모니터 기준 위치를 쓰는지 확인한다.
$failures = New-Object System.Collections.Generic.List[string]
foreach ($file in Get-ChildItem -LiteralPath (Join-Path $ProjectRoot 'src') -Filter '*.bas') {
    $lines = Get-Content -LiteralPath $file.FullName -Encoding UTF8
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match '^\s*(\w+)\.Show(\s+vbModeless)?\s*$') {
            $expected = "Toolkit_CenterOnCursorMonitor $($Matches[1])"
            if ($i -eq 0 -or $lines[$i - 1].Trim() -ne $expected) {
                $failures.Add("$($file.Name):$($i + 1) form is shown without '$expected'")
            }
        }
    }

    $text = $lines -join "`n"
    $appCalls = [regex]::Matches($text, 'Application\.InputBox\(').Count
    $appPlaced = [regex]::Matches($text, [regex]::Escape('Left:=Toolkit_DialogLeft(), Top:=Toolkit_DialogTop(), Type:=')).Count
    if ($appCalls -ne $appPlaced) { $failures.Add("$($file.Name): Application.InputBox $appCalls, positioned $appPlaced") }

    $vbaCalls = [regex]::Matches($text, '(?<![\w.])InputBox\(').Count
    $vbaPlaced = [regex]::Matches($text, [regex]::Escape('XPos:=Toolkit_DialogLeft() * 20, YPos:=Toolkit_DialogTop() * 20)')).Count
    if ($vbaCalls -ne $vbaPlaced) { $failures.Add("$($file.Name): InputBox $vbaCalls, positioned $vbaPlaced") }
}

if ($failures.Count -gt 0) { throw ($failures -join [Environment]::NewLine) }
Write-Host 'Dialog position tests passed.'
