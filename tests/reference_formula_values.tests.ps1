param(
    [string]$ProjectRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
)
. (Join-Path $PSScriptRoot "test_helpers.ps1")

$ErrorActionPreference = "Stop"
$source = Get-ToolkitVbaSource -ProjectRoot $ProjectRoot
$publish = Get-Content -LiteralPath (Join-Path $ProjectRoot "scripts\publish_release.ps1") -Raw -Encoding UTF8
$manual = Get-Content -LiteralPath (Join-Path $ProjectRoot "docs\USER_MANUAL.md") -Raw -Encoding UTF8

foreach ($token in @(
    "DataCleanup_ConvertReferenceFormulasToValues",
    "Ribbon_DataCleanupConvertReferenceFormulas",
    "12. 참조 수식 값 변환",
    'label="참조 수식 값 변환"'
)) {
    if (-not ($source.Contains($token) -or $publish.Contains($token))) {
        throw "Reference formula token missing: $token"
    }
}
if (-not $manual.Contains("### 참조 수식 값 변환")) { throw "USER_MANUAL section missing" }

function Get-VbaBlock([string]$ProcedureName) {
    $start = [regex]::Match($source, "(?m)^(Public|Private)\s+(Function|Sub)\s+$([regex]::Escape($ProcedureName))\b.*$")
    if (-not $start.Success) { throw "Procedure not found: $ProcedureName" }
    $kind = $start.Groups[2].Value
    $tail = $source.Substring($start.Index)
    $finish = [regex]::Match($tail, "(?m)^End $kind\s*$")
    if (-not $finish.Success) { throw "Procedure end not found: $ProcedureName" }
    $tail.Substring(0, $finish.Index + $finish.Length)
}

$consts = ([regex]::Matches($source, "(?m)^Private Const FORMULA_[A-Z_]+ As Long = \d+\s*$") | ForEach-Object { $_.Value.Trim() }) -join "`r`n"
$blocks = @(
    "DataCleanup_IsFormulaValue",
    "DataCleanup_FormulaReferenceKind",
    "DataCleanup_FormulaReferenceKindForTest",
    "DataCleanup_StripFormulaStrings",
    "DataCleanup_ValueForFormulaWrite",
    "DataCleanup_TextNeedsPrefix",
    "DataCleanup_ValueForFormulaWriteForTest",
    "DataCleanup_ConvertFormulaAreaByArray",
    "DataCleanup_ConvertFormulaAreaByCell",
    "DataCleanup_AreaNeedsCellPath",
    "DataCleanup_IsSpillAnchor",
    "DataCleanup_IsSpillChild",
    "DataCleanup_ReadAreaMatrix",
    "DataCleanup_AddFormulaValueLog",
    "DataCleanup_FormulaKindLabel",
    "DataCleanup_WriteFormulaValueLog",
    "DataCleanup_UniqueSheetName"
) | ForEach-Object { Get-VbaBlock $_ }

$wrapper = @'
Public Sub Toolkit_RaiseIfCancelled()
End Sub

Public Function TestConvert(ByVal address As String, ByVal minKind As Long) As String
    Dim counts(0 To 3) As Long, skippedArray As Long, skippedSpill As Long
    Dim logRows As New Collection
    Dim area As Range
    Set area = ThisWorkbook.Worksheets("Data").Range(address).SpecialCells(xlCellTypeFormulas)
    Dim a As Range
    For Each a In area.Areas
        If DataCleanup_AreaNeedsCellPath(a) Then
            DataCleanup_ConvertFormulaAreaByCell a, "Data", minKind, counts, skippedArray, skippedSpill, logRows
        Else
            DataCleanup_ConvertFormulaAreaByArray a, "Data", minKind, counts, logRows
        End If
    Next a
    DataCleanup_WriteFormulaValueLog ThisWorkbook.Worksheets("Data"), logRows, logRows.Count
    TestConvert = counts(0) & "," & counts(1) & "," & counts(2) & "," & counts(3) & "," & logRows.Count & "," & skippedArray
End Function
'@
$moduleCode = "Option Explicit`r`n" + $consts + "`r`n`r`n" + ($blocks -join "`r`n`r`n") + "`r`n`r`n" + $wrapper

$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $workbook = $excel.Workbooks.Add()
    $module = $workbook.VBProject.VBComponents.Add(1)
    $module.CodeModule.AddFromString($moduleCode)

    $kindCases = @(
        @("=A1+B1", 0),
        @("=SUM(A1:A10)*2", 0),
        @("=Data!A1+1", 0),
        @("='Data'!A1", 0),
        @("=VLOOKUP(A1,`$C:`$D,2,0)", 1),
        @("=_xlfn.XLOOKUP(A1,C:C,D:D)", 1),
        @("=IFERROR(INDEX(C:C,MATCH(A1,D:D,0)),`"`")", 1),
        @("=SUMIFS(C:C,D:D,A1)", 0),
        @("=SUMIFS(Ref!C:C,Ref!D:D,A1)", 2),
        @("='Ref Sheet'!B2", 2),
        @("='It''s'!B2", 2),
        @("=`"Ref!A1`"&A1", 0),
        @("=`"VLOOKUP(`"&A1", 0),
        @("=[Book1.xlsx]Sheet1!`$A`$1", 3),
        @("='C:\work\[보고 2026.xlsx]주간보고'!B5", 3),
        @("='C:\work\Book1.xlsx'!MyName", 3),
        @("=SUM(Table1[금액],Ref!A1)", 2),
        @("=SUM(Table1[[#This Row],[금액]])", 0),
        @("=SUBTOTAL(103,A1:A10)", 0)
    )
    foreach ($case in $kindCases) {
        $actual = [int]$excel.Run("DataCleanup_FormulaReferenceKindForTest", $case[0], "Data")
        if ($actual -ne $case[1]) { throw "Kind mismatch for $($case[0]): expected $($case[1]) got $actual" }
    }

    foreach ($text in @("001", "1-2", "2026-11-30", "TRUE", "=A1", "+82", "50%", "12:30", "#N/A", "1.5")) {
        $written = [string]$excel.Run("DataCleanup_ValueForFormulaWriteForTest", $text)
        if ($written -ne ("'" + $text)) { throw "Text '$text' must be protected, got '$written'" }
    }
    foreach ($text in @("주식회사 한빛", "abc", "A-1동")) {
        $written = [string]$excel.Run("DataCleanup_ValueForFormulaWriteForTest", $text)
        if ($written -ne $text) { throw "Text '$text' must be written as is, got '$written'" }
    }

    $data = $workbook.Worksheets.Item(1)
    $data.Name = "Data"
    $ref = $workbook.Worksheets.Add([Type]::Missing, $data)
    $ref.Name = "Ref"
    $ref.Range("A1").Value2 = "K1"
    $ref.Range("B1").NumberFormat = "@"
    $ref.Range("B1").Value2 = "001"
    $ref.Range("A2").Value2 = "K2"
    $ref.Range("B2").Value2 = 25

    $data.Range("A1").Value2 = "K1"
    $data.Range("A2").Value2 = "K2"
    $data.Range("B1").Formula = "=VLOOKUP(A1,Ref!A:B,2,0)"
    $data.Range("B2").Formula = "=VLOOKUP(A2,Ref!A:B,2,0)"
    $data.Range("C1").Formula = "=IF(A1=`"K1`",`"`",1)"
    $data.Range("C2").Formula = "=B2*2"
    $data.Range("D1").Formula = "=VLOOKUP(`"none`",Ref!A:B,2,0)"
    $data.Range("D2").Formula = "=IFERROR(INDEX(A1:A2,2),`"`")"
    $data.Range("E1:E2").FormulaArray = "=A1:A2&`"x`""
    $data.Rows(2).Hidden = $true

    $result = [string]$excel.Run("TestConvert", "A1:E2", 1)
    if ($result -ne "2,1,3,0,4,2") { throw "Unexpected convert counts: $result" }
    if ($data.Range("B1").HasFormula) { throw "Other-sheet lookup must become a value" }
    if ([string]$data.Range("B1").Value2 -ne "001") { throw "Text 001 must stay text, got $($data.Range('B1').Value2)" }
    if ([double]$data.Range("B2").Value2 -ne 25) { throw "Hidden row lookup must become 25" }
    if ($data.Range("B2").HasFormula) { throw "Hidden row must be converted too" }
    if (-not $data.Range("C1").HasFormula -or -not $data.Range("C2").HasFormula) { throw "Simple formulas must stay" }
    if ([double]$data.Range("C2").Value2 -ne 50) { throw "Simple formula must still calculate" }
    if (-not $excel.WorksheetFunction.IsNA($data.Range("D1"))) { throw "Lookup error must stay as #N/A value" }
    if ($data.Range("D1").HasFormula) { throw "Error lookup must become a value" }
    if ([string]$data.Range("D2").Value2 -ne "K2" -or $data.Range("D2").HasFormula) { throw "Same-sheet INDEX must become value" }
    if (-not $data.Range("E1").HasArray) { throw "Array formula must be skipped" }
    $log = $workbook.Worksheets.Item("값변환_기록")
    if ([string]$log.Range("A6").Value2 -ne "B1" -or [string]$log.Range("C6").Value2 -ne "=VLOOKUP(A1,Ref!A:B,2,0)") { throw "Log row must record cell and original formula" }
    if ([string]$log.Range("B6").Value2 -ne "다른 시트 참조") { throw "Log kind label mismatch: $($log.Range('B6').Value2)" }

    $data.Range("F1").Formula = "=Ref!B2+1"
    $data.Range("F2").Formula = "=A1&`"\`""
    $result = [string]$excel.Run("TestConvert", "F1:F2", 0)
    if ($data.Range("F1").HasFormula -or $data.Range("F2").HasFormula) { throw "All mode must convert every formula" }

    $data.Range("H1").Formula2 = "=Ref!A1:A2"
    if (-not $data.Range("H1").HasSpill) { throw "Test setup: H1 must spill" }
    $result = [string]$excel.Run("TestConvert", "H1:H2", 1)
    if ($data.Range("H1").HasFormula -or [string]$data.Range("H2").Value2 -ne "K2" -or [string]$data.Range("H1").Value2 -ne "K1") {
        throw "Spill anchor must convert whole spill range: $result"
    }

    Write-Host "Reference formula value tests passed."
}
finally {
    if ($workbook -ne $null) { $workbook.Close($false) | Out-Null }
    if ($excel -ne $null) {
        $excel.Quit() | Out-Null
        [Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
}
