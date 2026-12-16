Attribute VB_Name = "DataCleanupTools"
Option Explicit

Private Const PHONE_NORMALIZE_CHUNK_ROWS As Long = 500
Private Const DATA_CLEANUP_CHUNK_ROWS As Long = 500
Private Const FORMULA_KIND_SIMPLE As Long = 0
Private Const FORMULA_KIND_LOOKUP As Long = 1
Private Const FORMULA_KIND_OTHER_SHEET As Long = 2
Private Const FORMULA_KIND_EXTERNAL As Long = 3
Private Const FORMULA_VALUE_LOG_LIMIT As Long = 100000


' ============================================================
' 프로시저 : ConvertTextNumbersInSelection
' 설  명  : 사용자가 선택한 셀 범위에서 텍스트 형식 숫자를
'           실제 숫자로 변환한다.
'           실행 전에 반드시 대상 셀을 선택해야 한다.
' ============================================================
Public Sub ConvertTextNumbersInSelection()
    ' 선택 영역이 Range 타입인지 확인 (차트, 도형 등 선택 시 오류 방지)
    If TypeName(Selection) <> "Range" Then
        MsgBox "변환할 셀을 먼저 선택하세요.", vbExclamation, "매크로 툴킷"
        Exit Sub
    End If
    ConvertTextNumbersInRange Selection
End Sub

' ============================================================
' 프로시저 : ConvertTextNumbersInUsedRange
' 설  명  : 현재 활성 시트의 사용 범위(UsedRange) 전체에서
'           텍스트 형식 숫자를 실제 숫자로 일괄 변환한다.
' ============================================================
Public Sub ConvertTextNumbersInUsedRange()
    ConvertTextNumbersInCurrentSheetDataRange
End Sub

' ============================================================
' 프로시저 : ConvertTextNumbersInCurrentSheetDataRange
' 설  명  : 현재 활성 시트에서 실제 데이터가 있는 마지막 행/열까지만 잡아
'           텍스트 형식 숫자를 실제 숫자로 일괄 변환한다.
' ============================================================
Public Sub ConvertTextNumbersInCurrentSheetDataRange()
    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "현재 활성화된 항목이 워크시트가 아닙니다.", vbExclamation, "시트 전체 숫자 변환"
        Exit Sub
    End If

    Dim targetRange As Range
    Set targetRange = Toolkit_GetActualDataRange(ActiveSheet)
    If targetRange Is Nothing Then
        MsgBox "현재 시트에서 변환할 데이터가 있는 범위를 찾지 못했습니다.", vbInformation, "시트 전체 숫자 변환"
        Exit Sub
    End If

    If MsgBox("현재 시트의 실제 데이터 영역만 변환합니다." & vbCrLf & _
              "범위: " & targetRange.Address(False, False) & vbCrLf & vbCrLf & _
              "계속할까요?", vbQuestion + vbYesNo, "시트 전체 숫자 변환") = vbNo Then Exit Sub

    ConvertTextNumbersInRange targetRange
End Sub

' ============================================================
' 프로시저 : ConvertTextNumbersInColumns
' 설  명  : 사용자가 지정한 범위에서 텍스트 형식 숫자를
'           실제 숫자로 변환한다.
'           범위 지정 방법 (둘 다 지원):
'             - 마우스로 셀/열을 클릭하거나 드래그하여 선택
'             - 입력창에 범위 주소를 직접 입력 (예: A:A, B1:B100)
'           Ctrl 키를 누른 채 클릭하면 복수 영역 선택 가능
' ============================================================
Public Sub ConvertTextNumbersInColumns()
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm("숫자 변환", _
        "엑셀 시트에서 변환할 범위를 먼저 선택하세요. Ctrl+Shift+방향키, Shift+방향키, 마우스 드래그를 모두 사용할 수 있습니다.", _
        targetRange) Then Exit Sub
    ConvertTextNumbersInRange targetRange
End Sub

Public Sub ConvertTextNumbersWithForm()
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm("숫자 변환", _
        "텍스트로 저장된 숫자를 실제 숫자값으로 변환합니다. 변환할 셀/열/범위를 선택하세요.", _
        targetRange) Then Exit Sub
    ConvertTextNumbersInRange targetRange
End Sub

' ============================================================
' 프로시저 : NormalizePhonesInSelection
' 설  명  : 사용자가 선택한 셀 범위의 전화번호를
'           표준 형식(지역번호-국번-번호)으로 정규화한다.
'           실행 전에 반드시 대상 셀을 선택해야 한다.
' ============================================================
Public Sub NormalizePhonesInSelection()
    ' 선택 영역이 Range 타입인지 확인
    If TypeName(Selection) <> "Range" Then
        MsgBox "전화번호 셀을 먼저 선택하세요.", vbExclamation, "매크로 툴킷"
        Exit Sub
    End If

    Dim options As Object
    Set options = Phone_GetNormalizeOptionsFromUser()
    NormalizePhonesToCopiedColumns Selection, options
End Sub

' ============================================================
' 프로시저 : NormalizePhonesInColumns
' 설  명  : 사용자가 지정한 범위의 전화번호를 표준 형식으로 정규화한다.
'           범위 지정 방법 (둘 다 지원):
'             - 마우스로 셀/열을 클릭하거나 드래그하여 선택
'             - 입력창에 범위 주소를 직접 입력 (예: B:B, C1:C100)
'           Ctrl 키를 누른 채 클릭하면 복수 영역 선택 가능
' ============================================================
Public Sub NormalizePhonesInColumns()
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm("전화번호 정리", _
        "엑셀 시트에서 전화번호 범위를 먼저 선택하세요. Ctrl+Shift+방향키, Shift+방향키, 마우스 드래그를 모두 사용할 수 있습니다.", _
        targetRange) Then Exit Sub

    Dim options As Object
    Set options = Phone_GetNormalizeOptionsFromUser()
    NormalizePhonesToCopiedColumns targetRange, options
End Sub

Public Sub NormalizePhonesWithForm()
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm("전화번호 정리", _
        "한국 전화번호 형식을 하이픈 포함 표준 형식으로 정리합니다. 정리할 셀/열/범위를 선택하세요.", _
        targetRange) Then Exit Sub

    Dim options As Object
    Set options = Phone_GetNormalizeOptionsFromUser()
    NormalizePhonesToCopiedColumns targetRange, options
End Sub

Public Sub Phone_CombineThreeColumns()
    Dim target As Range, work As Range, ws As Worksheet, values As Variant, result() As Variant
    Dim r As Long, c As Long, pieces(1 To 3) As String, value As Variant, shown As String
    Dim combined As String, invalid As Long, count As Long, outputCol As Long, inserted As Boolean
    Dim failure As String, failureNumber As Long, hasError As Boolean, oldAlerts As Boolean
    On Error GoTo Failed
    If Not Toolkit_GetRangeFromUserForm("전화번호 세 열 합치기", _
        "앞자리, 중간자리, 끝자리의 연속된 세 열을 선택하세요. 머리글은 제외하세요.", target) Then Exit Sub
    If target.Areas.Count <> 1 Or target.Columns.Count <> 3 Then
        MsgBox "연속된 세 열을 선택하세요.", vbExclamation, "전화번호 세 열 합치기"
        Exit Sub
    End If
    Set work = Intersect(target, target.Worksheet.UsedRange)
    If work Is Nothing Then Exit Sub
    If work.Columns.Count <> 3 Then
        MsgBox "세 열 모두 데이터가 있는 범위를 선택하세요.", vbExclamation, "전화번호 세 열 합치기"
        Exit Sub
    End If
    Set ws = work.Worksheet
    outputCol = work.Column + 3
    If Not Toolkit_CanInsertColumns(ws, outputCol, 1, "전화번호 세 열 합치기") Then Exit Sub
    values = work.Value2
    ReDim result(1 To work.Rows.Count, 1 To 1)
    Toolkit_RowProgressStart "전화번호 세 열 합치기", work.Rows.Count, "통합할 번호 확인 중"
    For r = 1 To work.Rows.Count
        hasError = False
        For c = 1 To 3
            value = values(r, c): pieces(c) = ""
            If IsError(value) Then hasError = True
            If Not IsError(value) And Not IsEmpty(value) Then
                pieces(c) = Trim$(CStr(value))
                If IsNumeric(value) Then
                    shown = Trim$(CStr(work.Cells(r, c).Text))
                    If InStr(shown, "#") > 0 Then shown = ""
                    If Len(shown) > 0 And Not shown Like "*[!0-9]*" Then pieces(c) = shown
                End If
            End If
        Next c
        combined = Phone_CombineParts(pieces(1), pieces(2), pieces(3))
        If Len(combined) > 0 And Not hasError Then
            result(r, 1) = combined: count = count + 1
        ElseIf Len(pieces(1) & pieces(2) & pieces(3)) > 0 Or hasError Then
            result(r, 1) = "확인 필요": invalid = invalid + 1
        End If
        If r Mod 500 = 0 Then Toolkit_RowProgressUpdate r, work.Rows.Count, "번호 확인 중"
    Next r
    Toolkit_RaiseIfCancelled
    Toolkit_RowProgressClose work.Rows.Count
    ws.Columns(outputCol).Insert Shift:=xlToRight: inserted = True
    With ws.Cells(work.Row, outputCol).Resize(work.Rows.Count, 1)
        .NumberFormat = "@"
        .Value2 = result
        .EntireColumn.AutoFit
    End With
    MsgBox count & "개 번호를 합쳤습니다." & vbCrLf & _
        "빈 부분 또는 숫자 외 문자가 있는 확인 필요 행: " & invalid & "개" & vbCrLf & _
        "알려진 지역·휴대전화·050 번호의 앞자리 0은 복원했습니다. 원본을 함께 확인하세요.", vbInformation, "전화번호 세 열 합치기"
    Exit Sub
Failed:
    failureNumber = Err.Number: failure = Err.Description
    On Error Resume Next
    If Not work Is Nothing Then Toolkit_RowProgressClose work.Rows.Count
    If inserted Then
        oldAlerts = Application.DisplayAlerts
        Application.DisplayAlerts = False
        ws.Columns(outputCol).Delete
        Application.DisplayAlerts = oldAlerts
    End If
    On Error GoTo 0
    If failureNumber <> TOOLKIT_CANCEL_ERROR_NUMBER Then MsgBox "전화번호를 합치지 못했습니다." & vbCrLf & failure, vbExclamation, "전화번호 세 열 합치기"
End Sub

Public Function Phone_CombineParts(ByVal firstPart As String, ByVal middlePart As String, ByVal lastPart As String) As String
    If Len(firstPart) = 0 Or Len(middlePart) = 0 Or Len(lastPart) = 0 Then Exit Function
    If (firstPart & middlePart & lastPart) Like "*[!0-9]*" Then Exit Function
    If Left$(firstPart, 1) <> "0" Then
        If Len(lastPart) <> 4 Or (Len(middlePart) <> 3 And Len(middlePart) <> 4) Then Exit Function
        Select Case firstPart
            Case "2", "10", "11", "16", "17", "18", "19", "31", "32", "33", "41", "42", "43", "44", _
                 "51", "52", "53", "54", "55", "61", "62", "63", "64", "70", "80"
                firstPart = "0" & firstPart
            Case Else
                If firstPart Like "50#" Then firstPart = "0" & firstPart Else Exit Function
        End Select
    End If
    Phone_CombineParts = firstPart & "-" & middlePart & "-" & lastPart
End Function

Public Sub RemovePhoneDashesToCopiedColumns()
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm("전화번호 대시 제거", _
        "대시를 제거할 전화번호 범위를 선택하세요. 원본 오른쪽에 복사본 열을 만들고 숫자만 남깁니다.", _
        targetRange) Then Exit Sub
    StripDigitsToCopiedColumns targetRange, "전화번호 대시 제거"
End Sub

Public Sub RemoveBizNoDashesToCopiedColumns()
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm("사업자등록번호 대시 제거", _
        "대시를 제거할 사업자등록번호 범위를 선택하세요. 원본 오른쪽에 복사본 열을 만들고 숫자만 남깁니다.", _
        targetRange) Then Exit Sub
    StripDigitsToCopiedColumns targetRange, "사업자등록번호 대시 제거"
End Sub

' ============================================================
' 프로시저 : ConvertTextNumbersInRange (내부 전용)
' 설  명  : 주어진 Range 내 각 셀을 순회하며
'           텍스트 형식 숫자를 실제 Double 숫자로 변환한다.
'           수식 셀은 건너뛰고 완료 후 통계를 표시한다.
' 파라미터 : target - 변환 대상 Range
' ============================================================
Private Sub ConvertTextNumbersInRange(ByVal target As Range)
    Dim convertedCount As Long   ' 변환 성공 셀 수
    Dim skippedFormulaCount As Long  ' 수식 셀이라 건너뛴 수
    Dim processedCells As Long
    Dim totalCells As Long
    Dim snapshot As Collection
    totalCells = target.Cells.CountLarge

    On Error GoTo ErrHandler
    Set snapshot = Toolkit_CreateRangeSnapshot(target)
    ' 화면 갱신 중지: 셀 업데이트마다 화면을 다시 그리지 않아 속도 향상
    Application.ScreenUpdating = False
    Toolkit_RowProgressStart "텍스트 숫자 변환", totalCells, "변환 준비 중"

    Dim area As Range
    Dim chunkRange As Range
    Dim rowOffset As Long
    Dim chunkRows As Long
    For Each area In target.Areas
        For rowOffset = 1 To area.Rows.Count Step DATA_CLEANUP_CHUNK_ROWS
            chunkRows = DATA_CLEANUP_CHUNK_ROWS
            If rowOffset + chunkRows - 1 > area.Rows.Count Then chunkRows = area.Rows.Count - rowOffset + 1

            Set chunkRange = area.Rows(rowOffset).Resize(chunkRows, area.Columns.Count)
            DataCleanup_ConvertTextNumberChunk chunkRange, convertedCount, skippedFormulaCount

            processedCells = processedCells + chunkRange.Cells.CountLarge
            Toolkit_RowProgressUpdate processedCells, totalCells, _
                "텍스트 숫자 변환 중: " & CStr(processedCells) & "/" & CStr(totalCells) & "셀"
        Next rowOffset
    Next area

    Toolkit_RowProgressClose totalCells
    Application.ScreenUpdating = True
    MsgBox convertedCount & "개 셀이 변환되었습니다." & vbCrLf & _
           skippedFormulaCount & "개 수식 셀은 건너뛰었습니다.", _
           vbInformation, "텍스트 숫자 변환"
    Exit Sub

ErrHandler:
    Dim errorNumber As Long, errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error Resume Next
    Toolkit_RestoreRangeSnapshot snapshot
    On Error GoTo 0
    Toolkit_RowProgressClose totalCells
    Application.ScreenUpdating = True
    If Toolkit_IsCancelError(errorNumber) Then
        MsgBox "작업을 취소해 변경 전 값으로 복구했습니다.", vbInformation, "텍스트 숫자 변환"
        Exit Sub
    End If
    MsgBox "오류가 발생해 변경 전 값으로 복구했습니다." & vbCrLf & errorDescription, _
           vbExclamation, "텍스트 숫자 변환"
End Sub

Private Sub DataCleanup_ConvertTextNumberChunk(ByVal chunkRange As Range, _
                                               ByRef convertedCount As Long, _
                                               ByRef skippedFormulaCount As Long)
    Dim values As Variant
    Dim formulas As Variant
    values = DataCleanup_ReadRangeMatrix(chunkRange, False)
    formulas = DataCleanup_ReadRangeMatrix(chunkRange, True)

    Dim changedCells() As Boolean
    ReDim changedCells(1 To chunkRange.Rows.Count, 1 To chunkRange.Columns.Count)

    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim newValue As Variant
    Dim hasFormula As Boolean
    For rowIndex = 1 To chunkRange.Rows.Count
        For columnIndex = 1 To chunkRange.Columns.Count
            If DataCleanup_IsFormulaValue(formulas(rowIndex, columnIndex)) Then
                skippedFormulaCount = skippedFormulaCount + 1
                hasFormula = True
            ElseIf TryNumberFromText(values(rowIndex, columnIndex), newValue) Then
                values(rowIndex, columnIndex) = newValue
                changedCells(rowIndex, columnIndex) = True
                convertedCount = convertedCount + 1
            End If
        Next columnIndex
    Next rowIndex

    If Not hasFormula Then
        chunkRange.Value2 = values
        Exit Sub
    End If

    For rowIndex = 1 To chunkRange.Rows.Count
        For columnIndex = 1 To chunkRange.Columns.Count
            If changedCells(rowIndex, columnIndex) Then
                chunkRange.Cells(rowIndex, columnIndex).Value2 = values(rowIndex, columnIndex)
            End If
        Next columnIndex
    Next rowIndex
End Sub

Private Function DataCleanup_ReadRangeMatrix(ByVal sourceRange As Range, ByVal readFormulas As Boolean) As Variant
    Dim rawValues As Variant
    If readFormulas Then
        rawValues = sourceRange.Formula
    Else
        rawValues = sourceRange.Value2
    End If

    If sourceRange.Cells.CountLarge > 1 Then
        DataCleanup_ReadRangeMatrix = rawValues
        Exit Function
    End If

    Dim result(1 To 1, 1 To 1) As Variant
    result(1, 1) = rawValues
    DataCleanup_ReadRangeMatrix = result
End Function

Private Function DataCleanup_IsFormulaValue(ByVal valueIn As Variant) As Boolean
    If VarType(valueIn) <> vbString Then Exit Function
    DataCleanup_IsFormulaValue = (Left$(CStr(valueIn), 1) = "=")
End Function

Public Sub DataCleanup_ClearResidualBlankValues()
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm("수식 빈값 정리", _
        "XLOOKUP, VLOOKUP 등의 결과를 값으로 붙여넣은 범위를 선택하세요. 빈 문자열만 실제 빈셀로 바꿉니다.", _
        targetRange) Then Exit Sub

    If Not Toolkit_ValidateWorksheet(targetRange.Worksheet, "수식 빈값 정리", True) Then Exit Sub
    If MsgBox("선택 범위에서 값 붙여넣기 후 남은 빈 문자열만 실제 빈셀로 변경합니다." & vbCrLf & vbCrLf & _
              "수식 셀, 숫자 0, 일반 텍스트, 공백 문자는 유지됩니다." & vbCrLf & _
              "이 작업은 선택한 셀을 제자리에서 수정합니다. 계속할까요?", _
              vbQuestion + vbYesNo, "수식 빈값 정리") <> vbYes Then Exit Sub

    Dim workRange As Range
    Set workRange = Intersect(targetRange, targetRange.Worksheet.UsedRange)
    If workRange Is Nothing Then
        MsgBox "선택한 범위에 정리할 값이 없습니다.", vbInformation, "수식 빈값 정리"
        Exit Sub
    End If

    Dim candidates As Range
    On Error Resume Next
    Set candidates = workRange.SpecialCells(xlCellTypeConstants, xlTextValues)
    On Error GoTo 0
    If candidates Is Nothing Then
        MsgBox "선택한 범위에 값으로 붙여넣은 빈 문자열이 없습니다.", vbInformation, "수식 빈값 정리"
        Exit Sub
    End If

    Dim totalCells As Long, processedCells As Long, clearedCount As Long
    Dim snapshot As Collection
    totalCells = candidates.Cells.CountLarge

    Dim cell As Range
    On Error GoTo ErrHandler
    Set snapshot = Toolkit_CreateRangeSnapshot(candidates)
    Application.ScreenUpdating = False
    Toolkit_RowProgressStart "수식 빈값 정리", totalCells, "빈 문자열 확인 준비 중"
    For Each cell In candidates.Cells
        If DataCleanup_IsResidualBlankValue(cell.Value2, cell.HasFormula) Then
            cell.ClearContents
            clearedCount = clearedCount + 1
        End If
        processedCells = processedCells + 1
        Toolkit_RowProgressUpdate processedCells, totalCells, _
            "수식 빈값 정리 중: " & CStr(processedCells) & "/" & CStr(totalCells) & "셀"
    Next cell

    Toolkit_RowProgressClose totalCells
    Application.ScreenUpdating = True
    MsgBox CStr(clearedCount) & "개 셀을 실제 빈셀로 변경했습니다.", vbInformation, "수식 빈값 정리"
    Exit Sub

ErrHandler:
    Dim errorNumber As Long, errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error Resume Next
    Toolkit_RestoreRangeSnapshot snapshot
    On Error GoTo 0
    Toolkit_RowProgressClose totalCells
    Application.ScreenUpdating = True
    If Toolkit_IsCancelError(errorNumber) Then
        MsgBox "작업을 취소해 변경 전 값으로 복구했습니다.", vbInformation, "수식 빈값 정리"
        Exit Sub
    End If
    MsgBox "수식 빈값 정리 중 오류가 발생해 변경 전 값으로 복구했습니다." & vbCrLf & errorDescription, vbExclamation, "수식 빈값 정리"
End Sub

Private Function DataCleanup_IsResidualBlankValue(ByVal cellValue As Variant, ByVal hasFormula As Boolean) As Boolean
    If hasFormula Then Exit Function
    DataCleanup_IsResidualBlankValue = (VarType(cellValue) = vbString And Len(CStr(cellValue)) = 0)
End Function

Public Function DataCleanup_IsResidualBlankForTest(ByVal cellValue As Variant, ByVal hasFormula As Boolean) As Boolean
    DataCleanup_IsResidualBlankForTest = DataCleanup_IsResidualBlankValue(cellValue, hasFormula)
End Function

Public Sub DataCleanup_ClearErrorAndZeroValues()
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm("오류값/0 지우기", _
        "#N/A, #VALUE!, #REF!, #DIV/0! 등의 Excel 오류값과 숫자 0을 지울 범위를 선택하세요.", _
        targetRange) Then Exit Sub

    If Not Toolkit_ValidateWorksheet(targetRange.Worksheet, "오류값/0 지우기", True) Then Exit Sub
    If MsgBox("선택 범위에서 Excel 오류값과 숫자 0이 있는 셀의 내용을 지웁니다." & vbCrLf & vbCrLf & _
              "수식 결과가 오류 또는 0인 셀은 수식도 함께 지워집니다." & vbCrLf & _
              "문자열 '0', 빈셀, 일반 텍스트, 0이 아닌 숫자는 유지됩니다." & vbCrLf & _
              "행과 열은 삭제하지 않습니다. 계속할까요?", _
              vbQuestion + vbYesNo, "오류값/0 지우기") <> vbYes Then Exit Sub

    Dim workRange As Range
    Set workRange = Intersect(targetRange, targetRange.Worksheet.UsedRange)
    If workRange Is Nothing Then
        MsgBox "선택한 범위에 확인할 값이 없습니다.", vbInformation, "오류값/0 지우기"
        Exit Sub
    End If

    Dim snapshot As Collection
    Dim values As Variant
    Dim rowIndex As Long, columnIndex As Long
    Dim totalRows As Long, errorCount As Long, zeroCount As Long
    Dim valueKind As Long

    totalRows = workRange.Rows.Count
    values = workRange.Value2

    On Error GoTo ErrHandler
    Set snapshot = Toolkit_CreateRangeSnapshot(workRange)
    Application.ScreenUpdating = False
    Toolkit_RowProgressStart "오류값/0 지우기", totalRows, "정리할 셀 확인 준비 중"

    For rowIndex = 1 To workRange.Rows.Count
        For columnIndex = 1 To workRange.Columns.Count
            If workRange.Cells.CountLarge = 1 Then
                valueKind = DataCleanup_ClearValueKind(values)
            Else
                valueKind = DataCleanup_ClearValueKind(values(rowIndex, columnIndex))
            End If

            If valueKind > 0 Then
                workRange.Cells(rowIndex, columnIndex).ClearContents
                If valueKind = 1 Then
                    errorCount = errorCount + 1
                Else
                    zeroCount = zeroCount + 1
                End If
            End If
        Next columnIndex
        Toolkit_RowProgressUpdate rowIndex, totalRows, _
            "오류값/0 지우는 중: " & CStr(rowIndex) & "/" & CStr(totalRows) & "행"
    Next rowIndex

    Toolkit_RowProgressClose totalRows
    Application.ScreenUpdating = True
    MsgBox "Excel 오류값 " & CStr(errorCount) & "개와 숫자 0 " & CStr(zeroCount) & _
           "개 셀의 내용을 지웠습니다.", vbInformation, "오류값/0 지우기"
    Exit Sub

ErrHandler:
    Dim errorNumber As Long, errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error Resume Next
    Toolkit_RestoreRangeSnapshot snapshot
    On Error GoTo 0
    Toolkit_RowProgressClose totalRows
    Application.ScreenUpdating = True
    If Toolkit_IsCancelError(errorNumber) Then
        MsgBox "작업을 취소해 변경 전 값으로 복구했습니다.", vbInformation, "오류값/0 지우기"
        Exit Sub
    End If
    MsgBox "오류값/0 정리 중 문제가 발생해 변경 전 값으로 복구했습니다." & vbCrLf & _
           errorDescription, vbExclamation, "오류값/0 지우기"
End Sub

Private Function DataCleanup_ClearValueKind(ByVal cellValue As Variant) As Long
    If IsError(cellValue) Then
        DataCleanup_ClearValueKind = 1
        Exit Function
    End If

    Select Case VarType(cellValue)
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            If CDbl(cellValue) = 0 Then DataCleanup_ClearValueKind = 2
    End Select
End Function

Public Function DataCleanup_ClearValueKindForTest(ByVal cellValue As Variant) As Long
    DataCleanup_ClearValueKindForTest = DataCleanup_ClearValueKind(cellValue)
End Function

' ============================================================
' 참조 수식 값 변환
' 설  명  : 다른 시트/다른 파일을 참조하거나 조회 함수를 쓰는 수식만
'           값으로 바꾸고, 같은 시트 안의 단순 계산식은 유지한다.
'           필터가 걸린 시트에서도 숨은 행까지 제자리에서 처리하도록
'           복사/붙여넣기 대신 배열 쓰기를 사용한다.
' ============================================================

Public Sub DataCleanup_ConvertReferenceFormulasToValues()
    Const TITLE As String = "참조 수식 값 변환"
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm(TITLE, _
        "값으로 바꿀 수식이 있는 범위를 선택하세요. 시트 전체나 여러 열을 한 번에 선택해도 됩니다.", _
        targetRange) Then Exit Sub
    If Not Toolkit_ValidateWorksheet(targetRange.Worksheet, TITLE, True) Then Exit Sub

    Dim mode As String
    mode = Toolkit_ButtonMenu(TITLE, _
        "값으로 바꿀 수식 종류를 선택하세요. 선택하지 않은 수식은 그대로 남습니다.", _
        "reference" & vbTab & "참조 수식만: 다른 시트·다른 파일 참조, XLOOKUP·VLOOKUP·INDEX 등 조회 함수" & vbLf & _
        "external" & vbTab & "다른 파일(외부 링크) 참조 수식만" & vbLf & _
        "all" & vbTab & "선택 범위의 모든 수식", _
        "reference")
    If Len(mode) = 0 Then Exit Sub
    Dim minKind As Long
    Select Case mode
        Case "reference": minKind = FORMULA_KIND_LOOKUP
        Case "external": minKind = FORMULA_KIND_EXTERNAL
        Case "all": minKind = FORMULA_KIND_SIMPLE
        Case Else: Exit Sub
    End Select

    Dim workRange As Range
    Set workRange = Intersect(targetRange, targetRange.Worksheet.UsedRange)
    Dim formulaCells As Range
    If Not workRange Is Nothing Then
        On Error Resume Next
        Set formulaCells = workRange.SpecialCells(xlCellTypeFormulas)
        On Error GoTo 0
    End If
    If formulaCells Is Nothing Then
        MsgBox "선택한 범위에 수식이 없습니다.", vbInformation, TITLE
        Exit Sub
    End If

    If MsgBox("선택 범위의 수식 " & Format$(formulaCells.Cells.CountLarge, "#,##0") & "개 중 '" & _
              DataCleanup_FormulaModeLabel(mode) & "'에 해당하는 수식을 현재 결과값으로 바꿉니다." & vbCrLf & vbCrLf & _
              "필터로 숨겨진 행도 함께 처리합니다. 빈 문자열 결과는 실제 빈셀이 되고, " & _
              "'001'처럼 숫자로 바뀔 수 있는 텍스트는 텍스트로 유지합니다." & vbCrLf & _
              "변경한 셀과 원래 수식은 새 '값변환_기록' 시트에 남깁니다(최대 " & _
              Format$(FORMULA_VALUE_LOG_LIMIT, "#,##0") & "건). 계속할까요?", _
              vbQuestion + vbYesNo, TITLE) <> vbYes Then Exit Sub

    Dim snapshot As Collection
    Dim counts(0 To 3) As Long
    Dim skippedArray As Long, skippedSpill As Long
    Dim logRows As Collection
    Set logRows = New Collection
    Dim totalCells As Long, processedCells As Long
    totalCells = formulaCells.Cells.CountLarge

    On Error GoTo ErrHandler
    Set snapshot = Toolkit_CreateRangeSnapshot(formulaCells)
    Application.ScreenUpdating = False
    Toolkit_RowProgressStart TITLE, totalCells, "수식 확인 준비 중"

    Dim ws As Worksheet
    Set ws = formulaCells.Worksheet
    Dim area As Range
    For Each area In formulaCells.Areas
        If DataCleanup_AreaNeedsCellPath(area) Then
            DataCleanup_ConvertFormulaAreaByCell area, ws.Name, minKind, counts, skippedArray, skippedSpill, logRows
        Else
            DataCleanup_ConvertFormulaAreaByArray area, ws.Name, minKind, counts, logRows
        End If
        processedCells = processedCells + area.Cells.CountLarge
        Toolkit_RowProgressUpdate processedCells, totalCells, _
            "참조 수식 값 변환 중: " & Format$(processedCells, "#,##0") & "/" & Format$(totalCells, "#,##0") & "셀"
    Next area

    Toolkit_RowProgressClose totalCells
    Dim convertedCount As Long
    convertedCount = counts(1) + counts(2) + counts(3)
    If minKind = FORMULA_KIND_SIMPLE Then convertedCount = convertedCount + counts(0)
    If convertedCount > 0 Then DataCleanup_WriteFormulaValueLog ws, logRows, convertedCount
    ws.Activate
    Application.ScreenUpdating = True

    Dim summary As String
    summary = "값으로 바꾼 수식: " & Format$(convertedCount, "#,##0") & "개" & vbCrLf & _
              "  - 다른 파일 참조: " & Format$(counts(3), "#,##0") & vbCrLf & _
              "  - 다른 시트 참조: " & Format$(IIf(minKind <= FORMULA_KIND_OTHER_SHEET, counts(2), 0), "#,##0") & vbCrLf & _
              "  - 조회 함수: " & Format$(IIf(minKind <= FORMULA_KIND_LOOKUP, counts(1), 0), "#,##0")
    If minKind = FORMULA_KIND_SIMPLE Then summary = summary & vbCrLf & "  - 단순 계산식: " & Format$(counts(0), "#,##0")
    If minKind > FORMULA_KIND_SIMPLE Then
        Dim keptCount As Long
        keptCount = totalCells - convertedCount - skippedArray - skippedSpill
        summary = summary & vbCrLf & "유지한 수식: " & Format$(keptCount, "#,##0") & "개"
    End If
    If skippedArray > 0 Then summary = summary & vbCrLf & "배열 수식(Ctrl+Shift+Enter)이라 건너뜀: " & Format$(skippedArray, "#,##0") & "개"
    If skippedSpill > 0 Then summary = summary & vbCrLf & "동적 배열 시작 셀이 선택 범위 밖이라 건너뜀: " & Format$(skippedSpill, "#,##0") & "개"
    MsgBox summary, vbInformation, TITLE
    Exit Sub

ErrHandler:
    Dim errorNumber As Long, errorDescription As String
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error Resume Next
    Toolkit_RestoreRangeSnapshot snapshot
    On Error GoTo 0
    Toolkit_RowProgressClose totalCells
    Application.ScreenUpdating = True
    If Toolkit_IsCancelError(errorNumber) Then
        MsgBox "작업을 취소해 변경 전 수식으로 복구했습니다.", vbInformation, TITLE
        Exit Sub
    End If
    MsgBox "참조 수식 값 변환 중 오류가 발생해 변경 전 수식으로 복구했습니다." & vbCrLf & errorDescription, vbExclamation, TITLE
End Sub

Private Function DataCleanup_FormulaModeLabel(ByVal mode As String) As String
    Select Case mode
        Case "reference": DataCleanup_FormulaModeLabel = "참조 수식"
        Case "external": DataCleanup_FormulaModeLabel = "다른 파일 참조 수식"
        Case Else: DataCleanup_FormulaModeLabel = "모든 수식"
    End Select
End Function

Private Function DataCleanup_AreaNeedsCellPath(ByVal area As Range) As Boolean
    Dim flag As Variant
    flag = area.HasArray
    If IsNull(flag) Then DataCleanup_AreaNeedsCellPath = True: Exit Function
    If CBool(flag) Then DataCleanup_AreaNeedsCellPath = True: Exit Function

    On Error Resume Next
    flag = False
    flag = area.HasSpill
    If Err.Number <> 0 Then flag = False
    On Error GoTo 0
    If IsNull(flag) Then DataCleanup_AreaNeedsCellPath = True: Exit Function
    DataCleanup_AreaNeedsCellPath = CBool(flag)
End Function

Private Sub DataCleanup_ConvertFormulaAreaByArray(ByVal area As Range, ByVal ownSheetName As String, _
                                                  ByVal minKind As Long, ByRef counts() As Long, _
                                                  ByVal logRows As Collection)
    Dim formulas As Variant, values As Variant
    formulas = DataCleanup_ReadAreaMatrix(area, True)
    values = DataCleanup_ReadAreaMatrix(area, False)

    Dim r As Long, c As Long, kind As Long, changed As Boolean
    For r = 1 To UBound(formulas, 1)
        For c = 1 To UBound(formulas, 2)
            If DataCleanup_IsFormulaValue(formulas(r, c)) Then
                kind = DataCleanup_FormulaReferenceKind(CStr(formulas(r, c)), ownSheetName)
                counts(kind) = counts(kind) + 1
                If kind >= minKind Then
                    DataCleanup_AddFormulaValueLog logRows, area.Cells(r, c), kind, CStr(formulas(r, c)), values(r, c)
                    formulas(r, c) = DataCleanup_ValueForFormulaWrite(values(r, c))
                    changed = True
                End If
            End If
        Next c
        If (r Mod 500) = 0 Then Toolkit_RaiseIfCancelled
    Next r

    If changed Then
        If area.Cells.CountLarge = 1 Then
            area.Formula2 = formulas(1, 1)
        Else
            area.Formula2 = formulas
        End If
    End If
End Sub

Private Sub DataCleanup_ConvertFormulaAreaByCell(ByVal area As Range, ByVal ownSheetName As String, _
                                                 ByVal minKind As Long, ByRef counts() As Long, _
                                                 ByRef skippedArray As Long, ByRef skippedSpill As Long, _
                                                 ByVal logRows As Collection)
    Dim cell As Range, kind As Long, formulaText As String
    For Each cell In area.Cells
        If cell.HasArray Then
            skippedArray = skippedArray + 1
        ElseIf DataCleanup_IsSpillChild(cell) Then
            ' 동적 배열의 하위 셀은 시작 셀을 처리할 때 함께 값으로 바뀐다.
            If Intersect(cell.SpillParent, area) Is Nothing Then skippedSpill = skippedSpill + 1
        ElseIf cell.HasFormula Then
            formulaText = CStr(cell.Formula2)
            kind = DataCleanup_FormulaReferenceKind(formulaText, ownSheetName)
            counts(kind) = counts(kind) + 1
            If kind >= minKind Then
                If DataCleanup_IsSpillAnchor(cell) Then
                    Dim spillRange As Range, spillValues As Variant
                    Set spillRange = cell.SpillingToRange
                    spillValues = DataCleanup_ReadAreaMatrix(spillRange, False)
                    DataCleanup_AddFormulaValueLog logRows, cell, kind, formulaText, spillValues(1, 1)
                    Dim r As Long, c As Long
                    For r = 1 To UBound(spillValues, 1)
                        For c = 1 To UBound(spillValues, 2)
                            spillValues(r, c) = DataCleanup_ValueForFormulaWrite(spillValues(r, c))
                        Next c
                    Next r
                    cell.ClearContents
                    If spillRange.Cells.CountLarge = 1 Then
                        spillRange.Formula2 = spillValues(1, 1)
                    Else
                        spillRange.Formula2 = spillValues
                    End If
                Else
                    DataCleanup_AddFormulaValueLog logRows, cell, kind, formulaText, cell.Value2
                    cell.Formula2 = DataCleanup_ValueForFormulaWrite(cell.Value2)
                End If
            End If
        End If
    Next cell
End Sub

Private Function DataCleanup_IsSpillAnchor(ByVal cell As Range) As Boolean
    On Error Resume Next
    DataCleanup_IsSpillAnchor = cell.HasSpill And (cell.SpillParent.Address = cell.Address)
    On Error GoTo 0
End Function

Private Function DataCleanup_IsSpillChild(ByVal cell As Range) As Boolean
    On Error Resume Next
    DataCleanup_IsSpillChild = cell.HasSpill And (cell.SpillParent.Address <> cell.Address)
    On Error GoTo 0
End Function

Private Function DataCleanup_ReadAreaMatrix(ByVal area As Range, ByVal readFormulas As Boolean) As Variant
    Dim raw As Variant
    If readFormulas Then raw = area.Formula2 Else raw = area.Value2
    If area.Cells.CountLarge > 1 Then
        DataCleanup_ReadAreaMatrix = raw
        Exit Function
    End If
    Dim result(1 To 1, 1 To 1) As Variant
    result(1, 1) = raw
    DataCleanup_ReadAreaMatrix = result
End Function

' 반환값: 0 단순 계산식, 1 조회 함수, 2 다른 시트 참조, 3 다른 파일 참조
Private Function DataCleanup_FormulaReferenceKind(ByVal formulaText As String, ByVal ownSheetName As String) As Long
    Dim body As String
    body = DataCleanup_StripFormulaStrings(formulaText)

    Static externalRx As Object, sheetRx As Object, lookupRx As Object
    If externalRx Is Nothing Then
        Set externalRx = CreateObject("VBScript.RegExp")
        externalRx.Global = False
        externalRx.IgnoreCase = True
        externalRx.Pattern = "'[^']*\[[^\]]+\][^']*'!|\[[^\[\]]+\][^\s'!(),=+\-*/&<>^;:{}\[\]""]+!|'[^']*\.(xls|xlsx|xlsm|xlsb|xlam|csv)'!|[^\s'!(),=+\-*/&<>^;:{}\[\]""]+\.(xls|xlsx|xlsm|xlsb|xlam|csv)!"
        Set sheetRx = CreateObject("VBScript.RegExp")
        sheetRx.Global = True
        sheetRx.Pattern = "'((?:[^']|'')+)'!|([^\s'!(),=+\-*/&<>^;:{}\[\]""]+)!"
        Set lookupRx = CreateObject("VBScript.RegExp")
        lookupRx.Global = False
        lookupRx.IgnoreCase = True
        lookupRx.Pattern = "(^|[^A-Za-z0-9_.])(_xlfn\.)?(XLOOKUP|VLOOKUP|HLOOKUP|LOOKUP|INDEX|MATCH|XMATCH|INDIRECT|OFFSET|GETPIVOTDATA|FILTER)\s*\("
    End If

    If externalRx.Test(body) Then
        DataCleanup_FormulaReferenceKind = FORMULA_KIND_EXTERNAL
        Exit Function
    End If

    Dim matches As Object, m As Object, sheetName As String
    Set matches = sheetRx.Execute(body)
    For Each m In matches
        If Len(m.SubMatches(0)) > 0 Then
            sheetName = Replace(m.SubMatches(0), "''", "'")
        Else
            sheetName = m.SubMatches(1)
        End If
        If StrComp(sheetName, ownSheetName, vbTextCompare) <> 0 Then
            DataCleanup_FormulaReferenceKind = FORMULA_KIND_OTHER_SHEET
            Exit Function
        End If
    Next m

    If lookupRx.Test(body) Then
        DataCleanup_FormulaReferenceKind = FORMULA_KIND_LOOKUP
    Else
        DataCleanup_FormulaReferenceKind = FORMULA_KIND_SIMPLE
    End If
End Function

Public Function DataCleanup_FormulaReferenceKindForTest(ByVal formulaText As String, ByVal ownSheetName As String) As Long
    DataCleanup_FormulaReferenceKindForTest = DataCleanup_FormulaReferenceKind(formulaText, ownSheetName)
End Function

' 수식 안의 "문자열" 상수를 지워 시트명·함수명 판정에서 제외한다.
Private Function DataCleanup_StripFormulaStrings(ByVal formulaText As String) As String
    Dim i As Long, ch As String, inString As Boolean
    Dim result As String
    result = formulaText
    For i = 1 To Len(formulaText)
        ch = Mid$(formulaText, i, 1)
        If ch = """" Then
            inString = Not inString
            Mid$(result, i, 1) = """"
        ElseIf inString Then
            Mid$(result, i, 1) = " "
        End If
    Next i
    DataCleanup_StripFormulaStrings = result
End Function

' 값 쓰기 시 Excel이 숫자·날짜·논리값·수식으로 다시 해석할 수 있는 텍스트는
' 앞에 작은따옴표를 붙여 텍스트로 유지한다.
Private Function DataCleanup_ValueForFormulaWrite(ByVal cellValue As Variant) As Variant
    If VarType(cellValue) <> vbString Then
        DataCleanup_ValueForFormulaWrite = cellValue
        Exit Function
    End If

    Dim textValue As String
    textValue = CStr(cellValue)
    If Len(textValue) = 0 Then
        DataCleanup_ValueForFormulaWrite = Empty
    ElseIf DataCleanup_TextNeedsPrefix(textValue) Then
        DataCleanup_ValueForFormulaWrite = "'" & textValue
    Else
        DataCleanup_ValueForFormulaWrite = textValue
    End If
End Function

Private Function DataCleanup_TextNeedsPrefix(ByVal textValue As String) As Boolean
    Dim firstChar As String, trimmed As String
    firstChar = Left$(textValue, 1)
    If InStr(1, "=+-@'#", firstChar, vbBinaryCompare) > 0 Then DataCleanup_TextNeedsPrefix = True: Exit Function
    trimmed = Trim$(textValue)
    If Len(trimmed) = 0 Then Exit Function
    Select Case UCase$(trimmed)
        Case "TRUE", "FALSE", "참", "거짓"
            DataCleanup_TextNeedsPrefix = True: Exit Function
    End Select
    If IsNumeric(trimmed) Or IsDate(trimmed) Then DataCleanup_TextNeedsPrefix = True: Exit Function
    If Right$(trimmed, 1) = "%" Then
        If IsNumeric(Left$(trimmed, Len(trimmed) - 1)) Then DataCleanup_TextNeedsPrefix = True: Exit Function
    End If
    If trimmed Like "*#/#*" Or trimmed Like "*#:#*" Or trimmed Like "*#-#*" Or trimmed Like "*#.#*" Then
        If Not trimmed Like "*[!0-9 ./:-]*" Then DataCleanup_TextNeedsPrefix = True
    End If
End Function

Public Function DataCleanup_ValueForFormulaWriteForTest(ByVal cellValue As Variant) As Variant
    DataCleanup_ValueForFormulaWriteForTest = DataCleanup_ValueForFormulaWrite(cellValue)
End Function

Private Sub DataCleanup_AddFormulaValueLog(ByVal logRows As Collection, ByVal cell As Range, ByVal kind As Long, _
                                           ByVal formulaText As String, ByVal cellValue As Variant)
    If logRows.Count >= FORMULA_VALUE_LOG_LIMIT Then Exit Sub
    Dim valueText As String
    If IsError(cellValue) Then
        valueText = CStr(cell.Text)
    ElseIf IsEmpty(cellValue) Then
        valueText = ""
    Else
        valueText = CStr(cellValue)
    End If
    logRows.Add Array(cell.Address(False, False), DataCleanup_FormulaKindLabel(kind), formulaText, valueText)
End Sub

Private Function DataCleanup_FormulaKindLabel(ByVal kind As Long) As String
    Select Case kind
        Case FORMULA_KIND_EXTERNAL: DataCleanup_FormulaKindLabel = "다른 파일 참조"
        Case FORMULA_KIND_OTHER_SHEET: DataCleanup_FormulaKindLabel = "다른 시트 참조"
        Case FORMULA_KIND_LOOKUP: DataCleanup_FormulaKindLabel = "조회 함수"
        Case Else: DataCleanup_FormulaKindLabel = "단순 계산식"
    End Select
End Function

Private Sub DataCleanup_WriteFormulaValueLog(ByVal sourceWs As Worksheet, ByVal logRows As Collection, ByVal convertedCount As Long)
    Dim wb As Workbook, sourceName As String
    Set wb = sourceWs.Parent
    sourceName = sourceWs.Name
    Dim logWs As Worksheet
    Set logWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    logWs.Name = DataCleanup_UniqueSheetName(wb, "값변환_기록")

    logWs.Range("A1").Value = "참조 수식 값 변환 기록"
    logWs.Range("A2").Value = "대상 시트: " & sourceName & " / 실행: " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & _
                              " / 변환 " & Format$(convertedCount, "#,##0") & "개"
    If convertedCount > logRows.Count Then
        logWs.Range("A3").Value = "기록은 처음 " & Format$(logRows.Count, "#,##0") & "건까지만 남겼습니다."
    End If

    Dim output() As Variant
    ReDim output(1 To logRows.Count + 1, 1 To 4)
    output(1, 1) = "셀"
    output(1, 2) = "유형"
    output(1, 3) = "원래 수식"
    output(1, 4) = "변환 값"
    Dim i As Long, item As Variant
    i = 1
    For Each item In logRows
        i = i + 1
        output(i, 1) = item(0)
        output(i, 2) = item(1)
        output(i, 3) = item(2)
        output(i, 4) = item(3)
    Next item

    With logWs.Range("A5").Resize(UBound(output, 1), 4)
        .NumberFormat = "@"
        .Value = output
        .Rows(1).Font.Bold = True
    End With
    logWs.Columns("A:B").AutoFit
    logWs.Columns("C:D").ColumnWidth = 60
End Sub

Private Function DataCleanup_UniqueSheetName(ByVal wb As Workbook, ByVal baseName As String) As String
    Dim candidate As String, suffix As Long, ws As Worksheet, exists As Boolean
    candidate = baseName
    Do
        exists = False
        For Each ws In wb.Worksheets
            If StrComp(ws.Name, candidate, vbTextCompare) = 0 Then exists = True: Exit For
        Next ws
        If Not exists Then Exit Do
        suffix = suffix + 1
        candidate = baseName & "_" & CStr(suffix)
    Loop
    DataCleanup_UniqueSheetName = candidate
End Function

' ============================================================
' 프로시저 : NormalizePhonesToCopiedColumns (내부 전용)
' 설  명  : 선택 범위를 오른쪽 새 열에 복사한 뒤 복사본만 전화번호
'           표준 형식으로 정규화한다.
' ============================================================
Private Function Phone_GetNormalizeOptionsFromUser() As Object
    Dim options As Object
    Set options = Phone_DefaultNormalizeOptions()

    Dim optionsText As String
    optionsText = "prepend_zero" & vbTab & "앞자리가 0이 아니면 0을 붙인 후 정리 (우선 실행)" & vbLf & _
                  "repeat_review" & vbTab & "같은 숫자 4개 이상 반복 시 번호 대신 '확인 필요' 입력" & vbLf & _
                  "mobile_010" & vbTab & "대표번호 접두어가 아닌 8자리 값을 휴대폰 010-XXXX-XXXX 형식으로 정리"

    Dim selectedKeys As String
    selectedKeys = Toolkit_CheckListMenu( _
        "전화번호 정리 옵션", _
        "필요한 옵션을 선택하세요. 선택하지 않으면 기존 방식으로 복사본 열을 정리합니다.", _
        optionsText, "")

    selectedKeys = "," & selectedKeys & ","
    If InStr(1, selectedKeys, ",prepend_zero,", vbTextCompare) > 0 Then options("prependLeadingZero") = True
    If InStr(1, selectedKeys, ",repeat_review,", vbTextCompare) > 0 Then options("repeatRunAsReview") = True
    If InStr(1, selectedKeys, ",mobile_010,", vbTextCompare) > 0 Then options("eightDigitAsMobile010") = True

    Set Phone_GetNormalizeOptionsFromUser = options
End Function

Private Sub NormalizePhonesToCopiedColumns(ByVal target As Range, Optional ByVal normalizeOptions As Variant)
    Dim workRange As Range
    Dim options As Object
    If IsObject(normalizeOptions) Then
        Set options = normalizeOptions
    Else
        Set options = Phone_DefaultNormalizeOptions()
    End If

    Set workRange = Toolkit_TrimRangeToActualData(target)
    If workRange Is Nothing Then
        MsgBox "선택한 범위에서 처리할 데이터를 찾지 못했습니다.", vbInformation, "전화번호 정리"
        Exit Sub
    End If

    Dim outputRange As Range
    Set outputRange = CopyRangeToAdjacentColumns(workRange, "전화번호_정리")
    If outputRange Is Nothing Then Exit Sub

    Dim splitCount As Long
    splitCount = Phone_CreateRepresentativeSplitColumns(workRange, outputRange)
    NormalizePhonesInRange outputRange, "전화번호 정리 복사본", options, splitCount
End Sub

Private Function Phone_CreateRepresentativeSplitColumns(ByVal sourceRange As Range, ByVal normalizedRange As Range) As Long
    Dim firstNumber As String
    Dim secondNumber As String
    Dim splitCount As Long
    Dim sourceValues As Variant
    Dim sourceFormulas As Variant
    sourceValues = DataCleanup_ReadRangeMatrix(sourceRange, False)
    sourceFormulas = DataCleanup_ReadRangeMatrix(sourceRange, True)

    Dim rowIndex As Long
    Dim columnIndex As Long
    For rowIndex = 1 To sourceRange.Rows.Count
        For columnIndex = 1 To sourceRange.Columns.Count
            If Not DataCleanup_IsFormulaValue(sourceFormulas(rowIndex, columnIndex)) Then
                If Not IsError(sourceValues(rowIndex, columnIndex)) Then
                    If Phone_TrySplitRepresentative(CStr(sourceValues(rowIndex, columnIndex)), firstNumber, secondNumber) Then
                        splitCount = splitCount + 1
                    End If
                End If
            End If
        Next columnIndex
    Next rowIndex
    If splitCount = 0 Then Exit Function

    Dim ws As Worksheet
    Dim secondOutputCol As Long
    Set ws = sourceRange.Worksheet
    secondOutputCol = normalizedRange.Column + normalizedRange.Columns.Count
    If Not Toolkit_CanInsertColumns(ws, secondOutputCol, sourceRange.Columns.Count, "복수 대표번호 분할") Then Exit Function

    ws.Columns(secondOutputCol).Resize(, sourceRange.Columns.Count).Insert Shift:=xlToRight

    Dim secondRange As Range
    Set secondRange = ws.Range(ws.Cells(sourceRange.Row, secondOutputCol), _
                               ws.Cells(sourceRange.Row + sourceRange.Rows.Count - 1, secondOutputCol + sourceRange.Columns.Count - 1))
    secondRange.NumberFormat = "@"

    Dim normalizedValues As Variant
    Dim secondValues() As Variant
    Dim changedFirst() As Boolean
    Dim hasFormula As Boolean
    normalizedValues = DataCleanup_ReadRangeMatrix(normalizedRange, False)
    ReDim secondValues(1 To sourceRange.Rows.Count, 1 To sourceRange.Columns.Count)
    ReDim changedFirst(1 To sourceRange.Rows.Count, 1 To sourceRange.Columns.Count)

    For columnIndex = 1 To sourceRange.Columns.Count
        If Not IsError(sourceValues(1, columnIndex)) Then
            If Len(Phone_DigitsForKoreanRules(CStr(sourceValues(1, columnIndex)))) < 7 Then
                normalizedValues(1, columnIndex) = CStr(sourceValues(1, columnIndex)) & "_정리1"
                secondValues(1, columnIndex) = CStr(sourceValues(1, columnIndex)) & "_정리2"
                changedFirst(1, columnIndex) = True
            End If
        End If

        For rowIndex = 1 To sourceRange.Rows.Count
            If DataCleanup_IsFormulaValue(sourceFormulas(rowIndex, columnIndex)) Then
                hasFormula = True
            ElseIf Not IsError(sourceValues(rowIndex, columnIndex)) Then
                If Phone_TrySplitRepresentative(CStr(sourceValues(rowIndex, columnIndex)), firstNumber, secondNumber) Then
                    normalizedValues(rowIndex, columnIndex) = firstNumber
                    secondValues(rowIndex, columnIndex) = secondNumber
                    changedFirst(rowIndex, columnIndex) = True
                End If
            End If
        Next rowIndex
    Next columnIndex

    If Not hasFormula Then
        normalizedRange.Value2 = normalizedValues
    Else
        For rowIndex = 1 To sourceRange.Rows.Count
            For columnIndex = 1 To sourceRange.Columns.Count
                If changedFirst(rowIndex, columnIndex) Then
                    normalizedRange.Cells(rowIndex, columnIndex).Value2 = normalizedValues(rowIndex, columnIndex)
                End If
            Next columnIndex
        Next rowIndex
    End If
    secondRange.Value2 = secondValues

    Phone_CreateRepresentativeSplitColumns = splitCount
End Function

' ============================================================
' 프로시저 : NormalizePhonesInRange (내부 전용)
' 설  명  : 주어진 Range를 행 청크 단위로 읽어
'           한국 전화번호를 표준 형식으로 정규화한다.
'           셀 서식을 텍스트(@)로 변경해 앞자리 0이 유지되도록 한다.
'           수식 셀은 건너뛰고 완료 후 통계를 표시한다.
' 파라미터 : target - 정규화 대상 Range
' ============================================================
Private Sub NormalizePhonesInRange(ByVal target As Range, Optional ByVal resultTitle As String = "전화번호 정규화", Optional ByVal normalizeOptions As Variant, Optional ByVal splitCount As Long = 0)
    Dim changedCount As Long         ' 실제 변경된 셀 수
    Dim skippedFormulaCount As Long  ' 수식 셀이라 건너뛴 수
    Dim processedCells As Long
    Dim totalCells As Long
    Dim options As Object
    totalCells = target.Cells.CountLarge
    If IsObject(normalizeOptions) Then
        Set options = normalizeOptions
    Else
        Set options = Phone_DefaultNormalizeOptions()
    End If

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Toolkit_RowProgressStart resultTitle, totalCells, "전화번호 정리 준비 중"

    Dim area As Range
    Dim chunkRange As Range
    Dim rowOffset As Long
    Dim chunkRowCount As Long
    For Each area In target.Areas
        For rowOffset = 1 To area.Rows.Count Step PHONE_NORMALIZE_CHUNK_ROWS
            chunkRowCount = PHONE_NORMALIZE_CHUNK_ROWS
            If rowOffset + chunkRowCount - 1 > area.Rows.Count Then
                chunkRowCount = area.Rows.Count - rowOffset + 1
            End If

            Set chunkRange = area.Rows(rowOffset).Resize(chunkRowCount, area.Columns.Count)
            Phone_NormalizeChunk chunkRange, options, changedCount, skippedFormulaCount

            processedCells = processedCells + chunkRange.Cells.CountLarge
            Toolkit_RowProgressUpdate processedCells, totalCells, _
                "전화번호 정리 중: " & CStr(processedCells) & "/" & CStr(totalCells) & "셀"
        Next rowOffset
    Next area

    Toolkit_RowProgressClose totalCells
    Application.ScreenUpdating = True
    Dim splitMessage As String
    If splitCount > 0 Then splitMessage = splitCount & "개 복수 대표번호를 두 개 열로 분할했습니다." & vbCrLf
    MsgBox changedCount & "개 전화번호가 정규화되었습니다." & vbCrLf & _
           splitMessage & _
           skippedFormulaCount & "개 수식 셀은 건너뛰었습니다." & vbCrLf & _
           "원본 범위는 변경하지 않았습니다.", _
           vbInformation, resultTitle
    Exit Sub

ErrHandler:
    Toolkit_RowProgressClose totalCells
    Application.ScreenUpdating = True
    If Toolkit_ShowCancelMessage(resultTitle) Then Exit Sub
    MsgBox "오류가 발생했습니다." & vbCrLf & Err.Description, _
           vbExclamation, resultTitle
End Sub

Private Sub Phone_NormalizeChunk(ByVal chunkRange As Range, ByVal options As Object, _
                                 ByRef changedCount As Long, ByRef skippedFormulaCount As Long)
    Dim values As Variant
    Dim formulas As Variant
    values = DataCleanup_ReadRangeMatrix(chunkRange, False)
    formulas = DataCleanup_ReadRangeMatrix(chunkRange, True)

    Dim changedCells() As Boolean
    ReDim changedCells(1 To chunkRange.Rows.Count, 1 To chunkRange.Columns.Count)

    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim normalized As String
    Dim sourceText As String
    Dim hasFormula As Boolean
    For rowIndex = 1 To chunkRange.Rows.Count
        For columnIndex = 1 To chunkRange.Columns.Count
            If DataCleanup_IsFormulaValue(formulas(rowIndex, columnIndex)) Then
                skippedFormulaCount = skippedFormulaCount + 1
                hasFormula = True
            ElseIf Not IsError(values(rowIndex, columnIndex)) Then
                sourceText = CStr(values(rowIndex, columnIndex))
                If NormalizeKoreanPhoneWithOptions(sourceText, normalized, options) Then
                    If sourceText <> normalized Then
                        values(rowIndex, columnIndex) = normalized
                        changedCells(rowIndex, columnIndex) = True
                        changedCount = changedCount + 1
                    End If
                End If
            End If
        Next columnIndex
    Next rowIndex

    If Not hasFormula Then
        chunkRange.Value2 = values
        Exit Sub
    End If

    ' 수식이 있는 청크는 수식을 보존하기 위해 변경된 일반 셀만 기록한다.
    For rowIndex = 1 To chunkRange.Rows.Count
        For columnIndex = 1 To chunkRange.Columns.Count
            If changedCells(rowIndex, columnIndex) Then
                chunkRange.Cells(rowIndex, columnIndex).Value2 = values(rowIndex, columnIndex)
            End If
        Next columnIndex
    Next rowIndex
End Sub

Public Function CopyRangeToAdjacentColumns(ByVal sourceRange As Range, ByVal headerSuffix As String) As Range
    On Error GoTo ErrHandler

    Dim ws As Worksheet
    Set ws = sourceRange.Worksheet

    If sourceRange.Areas.Count > 1 Then
        MsgBox "복사본 열 생성 기능은 한 번에 하나의 연속된 범위만 처리합니다." & vbCrLf & _
               "처리할 열 또는 표 범위를 다시 선택하세요.", vbExclamation, "복사본 열 생성"
        Exit Function
    End If

    Dim outputCol As Long
    outputCol = sourceRange.Column + sourceRange.Columns.Count
    If Not Toolkit_CanInsertColumns(ws, outputCol, sourceRange.Columns.Count, "복사본 열 생성") Then Exit Function

    Toolkit_BeginOperation "복사본 열을 생성하는 중입니다..."
    ws.Columns(outputCol).Resize(, sourceRange.Columns.Count).Insert Shift:=xlToRight

    Dim outputRange As Range
    Set outputRange = ws.Range(ws.Cells(sourceRange.Row, outputCol), _
                               ws.Cells(sourceRange.Row + sourceRange.Rows.Count - 1, outputCol + sourceRange.Columns.Count - 1))
    sourceRange.Copy Destination:=outputRange
    Application.CutCopyMode = False

    Dim c As Long
    For c = 1 To outputRange.Columns.Count
        outputRange.Columns(c).NumberFormat = "@"
    Next c

    Toolkit_EndOperation
    Set CopyRangeToAdjacentColumns = outputRange
    Exit Function

ErrHandler:
    Toolkit_EndOperation
    Application.CutCopyMode = False
    MsgBox "복사본 열을 생성하는 중 오류가 발생했습니다." & vbCrLf & Err.Description, _
           vbExclamation, "복사본 열 생성"
End Function

Private Sub StripDigitsToCopiedColumns(ByVal target As Range, ByVal resultTitle As String)
    Dim workRange As Range
    Set workRange = Toolkit_TrimRangeToActualData(target)
    If workRange Is Nothing Then
        MsgBox "선택한 범위에서 처리할 데이터를 찾지 못했습니다.", vbInformation, resultTitle
        Exit Sub
    End If

    Dim outputRange As Range
    Set outputRange = CopyRangeToAdjacentColumns(workRange, "대시제거")
    If outputRange Is Nothing Then Exit Sub

    Dim changedCount As Long
    Dim skippedFormulaCount As Long
    Dim processedCells As Long
    Dim totalCells As Long
    Dim isPhone As Boolean
    totalCells = outputRange.Cells.CountLarge
    isPhone = (InStr(1, resultTitle, "전화번호", vbTextCompare) > 0)

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Toolkit_RowProgressStart resultTitle, totalCells, "구분기호 제거 준비 중"

    Dim outputChunk As Range
    Dim rowOffset As Long
    Dim chunkRows As Long
    For rowOffset = 1 To outputRange.Rows.Count Step DATA_CLEANUP_CHUNK_ROWS
        chunkRows = DATA_CLEANUP_CHUNK_ROWS
        If rowOffset + chunkRows - 1 > outputRange.Rows.Count Then
            chunkRows = outputRange.Rows.Count - rowOffset + 1
        End If

        Set outputChunk = outputRange.Rows(rowOffset).Resize(chunkRows, outputRange.Columns.Count)
        DataCleanup_StripDigitsChunk outputChunk, isPhone, changedCount, skippedFormulaCount

        processedCells = processedCells + outputChunk.Cells.CountLarge
        Toolkit_RowProgressUpdate processedCells, totalCells, _
            "구분기호 제거 중: " & CStr(processedCells) & "/" & CStr(totalCells) & "셀"
    Next rowOffset

    Toolkit_RowProgressClose totalCells
    Application.ScreenUpdating = True
    MsgBox changedCount & "개 셀에서 대시/구분기호를 제거했습니다." & vbCrLf & _
           skippedFormulaCount & "개 수식 셀은 건너뛰었습니다." & vbCrLf & _
           "원본 범위는 변경하지 않았습니다.", vbInformation, resultTitle
    Exit Sub

ErrHandler:
    Toolkit_RowProgressClose totalCells
    Application.ScreenUpdating = True
    If Toolkit_ShowCancelMessage(resultTitle) Then Exit Sub
    MsgBox "오류가 발생했습니다." & vbCrLf & Err.Description, vbExclamation, resultTitle
End Sub

Private Sub DataCleanup_StripDigitsChunk(ByVal outputChunk As Range, ByVal isPhone As Boolean, _
                                         ByRef changedCount As Long, ByRef skippedFormulaCount As Long)
    Dim values As Variant
    Dim formulas As Variant
    values = DataCleanup_ReadRangeMatrix(outputChunk, False)
    formulas = DataCleanup_ReadRangeMatrix(outputChunk, True)

    Dim changedCells() As Boolean
    ReDim changedCells(1 To outputChunk.Rows.Count, 1 To outputChunk.Columns.Count)

    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim sourceText As String
    Dim digits As String
    Dim hasFormula As Boolean
    For rowIndex = 1 To outputChunk.Rows.Count
        For columnIndex = 1 To outputChunk.Columns.Count
            If DataCleanup_IsFormulaValue(formulas(rowIndex, columnIndex)) Then
                skippedFormulaCount = skippedFormulaCount + 1
                hasFormula = True
            ElseIf Not IsError(values(rowIndex, columnIndex)) Then
                sourceText = CStr(values(rowIndex, columnIndex))
                If isPhone Then
                    digits = Phone_DigitsForKoreanRules(sourceText)
                Else
                    digits = DigitsOnly(sourceText)
                End If
                If Len(digits) > 0 And sourceText <> digits Then
                    values(rowIndex, columnIndex) = digits
                    changedCells(rowIndex, columnIndex) = True
                    changedCount = changedCount + 1
                End If
            End If
        Next columnIndex
    Next rowIndex

    If Not hasFormula Then
        outputChunk.Value2 = values
        Exit Sub
    End If

    For rowIndex = 1 To outputChunk.Rows.Count
        For columnIndex = 1 To outputChunk.Columns.Count
            If changedCells(rowIndex, columnIndex) Then
                outputChunk.Cells(rowIndex, columnIndex).Value2 = values(rowIndex, columnIndex)
            End If
        Next columnIndex
    Next rowIndex
End Sub

' ============================================================
' 함  수 : TryNumberFromText (내부 전용)
' 설  명  : 셀 값이 텍스트 형식의 숫자이면 Double로 변환하여
'           valueOut에 저장하고 True를 반환한다.
'           처리하는 형식:
'             - 앞의 작은따옴표(') 제거  → '1234  =>  1234
'             - 비표시 공백(NBSP, U+00A0) 제거
'             - 천 단위 쉼표 제거          → 1,234  =>  1234
'             - 원화 기호(\, U+20A9) 제거  → \1000  =>  1000
'             - 괄호 음수 처리             → (500)  =>  -500
'             - 퍼센트 처리               → 75%    =>  0.75
' 파라미터 : valueIn  - 원본 셀 값 (Variant)
'            valueOut - 변환된 숫자 (ByRef, 호출자에게 반환)
' 반환값  : 변환 성공 시 True, 실패 시 False
' ============================================================
Private Function TryNumberFromText(ByVal valueIn As Variant, ByRef valueOut As Variant) As Boolean
    Dim textValue As String
    Dim negativeValue As Boolean  ' 괄호로 감싸진 음수 여부
    Dim percentValue As Boolean   ' 퍼센트(%) 값 여부

    ' 오류 값이거나 빈 셀이면 변환 불필요
    If IsError(valueIn) Or IsEmpty(valueIn) Then Exit Function
    ' 이미 숫자 타입(String이 아닌)이면 변환 불필요
    If IsNumeric(valueIn) And VarType(valueIn) <> vbString Then Exit Function

    textValue = Trim$(CStr(valueIn))
    If Len(textValue) = 0 Then Exit Function

    ' 엑셀이 숫자 앞에 자동으로 붙이는 작은따옴표(') 제거
    If Left$(textValue, 1) = "'" Then textValue = Mid$(textValue, 2)

    ' 비표시 공백(Non-Breaking Space, U+00A0) 및 일반 공백 제거
    textValue = Replace(textValue, ChrW(160), "")
    textValue = Replace(textValue, " ", "")
    ' 천 단위 구분 쉼표 제거
    textValue = Replace(textValue, ",", "")
    ' 원화 기호 두 종류 모두 제거 (역슬래시형 \, 유니코드 U+20A9)
    textValue = Replace(textValue, "\", "")
    textValue = Replace(textValue, ChrW$(8361), "")

    ' "(500)" 형태의 괄호 음수 처리
    If Left$(textValue, 1) = "(" And Right$(textValue, 1) = ")" Then
        negativeValue = True
        textValue = Mid$(textValue, 2, Len(textValue) - 2)  ' 괄호 제거
    End If

    ' "75%" 형태의 퍼센트 처리
    If Right$(textValue, 1) = "%" Then
        percentValue = True
        textValue = Left$(textValue, Len(textValue) - 1)  ' % 기호 제거
    End If

    ' 정리 후에도 숫자가 아니면 변환 실패
    If Len(textValue) = 0 Or Not IsNumeric(textValue) Then Exit Function

    valueOut = CDbl(textValue)
    If negativeValue Then valueOut = -CDbl(valueOut)      ' 음수 부호 적용
    If percentValue Then valueOut = CDbl(valueOut) / 100  ' 퍼센트 → 소수 변환
    TryNumberFromText = True
End Function

' ============================================================
' 함  수 : NormalizeKoreanPhone (내부 전용)
' 설  명  : 입력 문자열에서 숫자만 추출한 뒤
'           한국 전화번호 규칙에 따라 표준 형식(XXX-XXXX-XXXX 또는 XXXX-XXXX-XXXX)으로
'           정규화하여 valueOut에 저장하고 True를 반환한다.
'           지원 형식:
'             - 서울 지역번호 (02): 02-XXX-XXXX / 02-XXXX-XXXX
'             - 휴대전화 (01X): 01X-XXX-XXXX / 01X-XXXX-XXXX
'             - 기타 지역번호 (0XX): 0XX-XXX-XXXX / 0XX-XXXX-XXXX
'             - 안심번호 (050X): 050X-XXX-XXXX / 050X-XXXX-XXXX
'             - 국제번호 +82 또는 0082 → 0으로 치환 후 처리
' 파라미터 : valueIn  - 원본 전화번호 문자열
'            valueOut - 정규화된 전화번호 (ByRef, 호출자에게 반환)
' 반환값  : 정규화 성공 시 True, 인식 불가 형식이면 False
' ============================================================
Private Function NormalizeKoreanPhone(ByVal valueIn As String, ByRef valueOut As String) As Boolean
    Dim options As Object
    Set options = Phone_DefaultNormalizeOptions()
    NormalizeKoreanPhone = NormalizeKoreanPhoneWithOptions(valueIn, valueOut, options)
End Function

Private Function Phone_DefaultNormalizeOptions() As Object
    Dim options As Object
    Set options = CreateObject("Scripting.Dictionary")
    options("prependLeadingZero") = False
    options("repeatRunAsReview") = False
    options("eightDigitAsMobile010") = False
    Set Phone_DefaultNormalizeOptions = options
End Function

Private Function Phone_NormalizeOptionEnabled(ByVal options As Object, ByVal key As String) As Boolean
    On Error GoTo SafeExit
    If Not options Is Nothing Then
        If options.Exists(key) Then Phone_NormalizeOptionEnabled = CBool(options(key))
    End If
SafeExit:
End Function

Private Function Phone_ApplyLeadingZeroOption(ByVal digits As String, ByVal options As Object) As String
    Phone_ApplyLeadingZeroOption = digits
    If Not Phone_NormalizeOptionEnabled(options, "prependLeadingZero") Then Exit Function
    If Len(digits) = 0 Then Exit Function
    If Left$(digits, 1) = "0" Then Exit Function
    If Left$(digits, 4) = "0082" Or Left$(digits, 2) = "82" Then Exit Function
    If Phone_IsKnownRepresentativePrefix(digits) Then Exit Function
    Phone_ApplyLeadingZeroOption = "0" & digits
End Function

Private Function Phone_ShouldWriteReviewInstead(ByVal digits As String, ByVal options As Object) As Boolean
    If Not Phone_NormalizeOptionEnabled(options, "repeatRunAsReview") Then Exit Function
    Phone_ShouldWriteReviewInstead = Phone_HasRepeatedDigitRun(digits, 4)
End Function

Private Function Phone_IsKnownRepresentativePrefix(ByVal digits As String) As Boolean
    If Len(digits) < 4 Then Exit Function

    Select Case Left$(digits, 4)
        Case "1588", "1577", "1899", _
             "1544", "1644", "1661", _
             "1566", "1600", "1670", _
             "1688", "1666", "1599", _
             "1877", "1855", "1800"
            Phone_IsKnownRepresentativePrefix = True
    End Select
End Function

Private Function Phone_TrySplitRepresentative(ByVal valueIn As String, ByRef firstNumber As String, ByRef secondNumber As String) As Boolean
    firstNumber = ""
    secondNumber = ""

    Dim digits As String
    digits = Phone_DigitsForKoreanRules(valueIn)
    If Len(digits) <> 9 Then Exit Function
    If Not Phone_IsKnownRepresentativePrefix(digits) Then Exit Function
    If Mid$(digits, 8, 1) = Mid$(digits, 9, 1) Then Exit Function

    Dim sharedDigits As String
    sharedDigits = Mid$(digits, 5, 3)
    firstNumber = Left$(digits, 4) & "-" & sharedDigits & Mid$(digits, 8, 1)
    secondNumber = Left$(digits, 4) & "-" & sharedDigits & Mid$(digits, 9, 1)
    Phone_TrySplitRepresentative = True
End Function

Private Function Phone_SubscriberDigitsForSequenceCheck(ByVal digits As String) As String
    If Len(digits) = 0 Then Exit Function

    If Phone_IsSafeNumberDigits(digits) And (Len(digits) = 11 Or Len(digits) = 12) Then
        Phone_SubscriberDigitsForSequenceCheck = Mid$(digits, 5)
    ElseIf Left$(digits, 2) = "02" And (Len(digits) = 9 Or Len(digits) = 10) Then
        Phone_SubscriberDigitsForSequenceCheck = Mid$(digits, 3)
    ElseIf Left$(digits, 3) Like "01#" And (Len(digits) = 10 Or Len(digits) = 11) Then
        Phone_SubscriberDigitsForSequenceCheck = Mid$(digits, 4)
    ElseIf Left$(digits, 3) Like "0##" And (Len(digits) = 10 Or Len(digits) = 11) Then
        Phone_SubscriberDigitsForSequenceCheck = Mid$(digits, 4)
    Else
        Phone_SubscriberDigitsForSequenceCheck = digits
    End If
End Function

Private Function Phone_IsSequentialRun(ByVal digits As String) As Boolean
    If Len(digits) < 7 Then Exit Function

    Dim i As Long
    Dim prevDigit As Long
    Dim currentDigit As Long
    Dim ascending As Boolean
    Dim descending As Boolean

    ascending = True
    descending = True
    prevDigit = CLng(Left$(digits, 1))
    For i = 2 To Len(digits)
        currentDigit = CLng(Mid$(digits, i, 1))
        If currentDigit <> ((prevDigit + 1) Mod 10) Then ascending = False
        If currentDigit <> ((prevDigit + 9) Mod 10) Then descending = False
        prevDigit = currentDigit
    Next i

    Phone_IsSequentialRun = (ascending Or descending)
End Function

Private Function Phone_IsSequentialPlaceholderDigits(ByVal digits As String) As Boolean
    Phone_IsSequentialPlaceholderDigits = Phone_IsSequentialRun(Phone_SubscriberDigitsForSequenceCheck(digits))
End Function

Private Function Phone_BlockHasDistinctDigits(ByVal blockText As String) As Boolean
    If Len(blockText) < 2 Then Exit Function

    Dim i As Long
    For i = 2 To Len(blockText)
        If Mid$(blockText, i, 1) <> Left$(blockText, 1) Then
            Phone_BlockHasDistinctDigits = True
            Exit Function
        End If
    Next i
End Function

Private Function Phone_HasRepeatedBlockPattern(ByVal digits As String) As Boolean
    Dim subscriberDigits As String
    subscriberDigits = Phone_SubscriberDigitsForSequenceCheck(digits)
    If Len(subscriberDigits) < 4 Then Exit Function

    Dim blockLength As Long
    Dim startPos As Long
    Dim blockText As String
    For blockLength = 2 To Len(subscriberDigits) \ 2
        For startPos = 1 To Len(subscriberDigits) - (blockLength * 2) + 1
            blockText = Mid$(subscriberDigits, startPos, blockLength)
            If Phone_BlockHasDistinctDigits(blockText) Then
                If blockText = Mid$(subscriberDigits, startPos + blockLength, blockLength) Then
                    Phone_HasRepeatedBlockPattern = True
                    Exit Function
                End If
            End If
        Next startPos
    Next blockLength
End Function

Private Function NormalizeKoreanPhoneWithOptions(ByVal valueIn As String, ByRef valueOut As String, ByVal options As Object) As Boolean
    Dim source As String
    Dim digits As String  ' 숫자만 추출한 문자열
    Dim rawDigits As String

    source = Trim$(valueIn)
    If Len(source) = 0 Then Exit Function

    ' 괄호, 공백, 하이픈 등 비숫자 문자를 모두 제거하여 순수 숫자열 획득
    ' 예: 02)123-4567, (031)1234-5678, +82-10-1234-5678
    source = Replace(source, "(", "")
    source = Replace(source, ")", "")
    rawDigits = DigitsOnly(source)
    If Len(rawDigits) = 0 Then Exit Function
    rawDigits = Phone_ApplyLeadingZeroOption(rawDigits, options)
    digits = Phone_DigitsForKoreanRules(rawDigits)
    If Len(digits) = 0 Then Exit Function

    If Phone_IsSequentialPlaceholderDigits(digits) Then
        valueOut = ""
    ElseIf Phone_ShouldWriteReviewInstead(digits, options) Then
        valueOut = "확인 필요"
    ElseIf Phone_IsKnownRepresentativePrefix(digits) And Len(digits) = 8 Then
        valueOut = Left$(digits, 4) & "-" & Right$(digits, 4)
    ElseIf Phone_IsKnownRepresentativePrefix(digits) And Len(digits) = 9 Then
        Dim secondRepresentative As String
        If Not Phone_TrySplitRepresentative(valueIn, valueOut, secondRepresentative) Then Exit Function
    ElseIf Phone_IsSafeNumberText(valueIn, digits) Then
        ' ── 안심번호 (0507 등 050X 계열) ─────────────────────
        ' 11자리: 050X-XXX-XXXX
        ' 12자리: 050X-XXXX-XXXX
        Select Case Len(digits)
            Case 11
                valueOut = Left$(digits, 4) & "-" & Mid$(digits, 5, 3) & "-" & Right$(digits, 4)
            Case 12
                valueOut = Left$(digits, 4) & "-" & Mid$(digits, 5, 4) & "-" & Right$(digits, 4)
            Case Else
                Exit Function
        End Select
    ElseIf Left$(digits, 3) = "050" Then
        Exit Function
    ElseIf Len(digits) = 8 And Phone_NormalizeOptionEnabled(options, "eightDigitAsMobile010") Then
        ' ── 휴대폰 본문 8자리만 있는 경우 사용자가 선택하면 010을 붙여 처리
        valueOut = "010-" & Left$(digits, 4) & "-" & Right$(digits, 4)
    ElseIf Len(digits) = 8 Then
        ' ── 국번 없는 대표번호 (1588-1222 등) ────────────────
        valueOut = Left$(digits, 4) & "-" & Right$(digits, 4)
    ElseIf Left$(digits, 2) = "02" Then
        ' ── 서울 지역번호 (02) ──────────────────────────────
        ' 02 포함 9자리: 02-XXX-XXXX
        ' 02 포함 10자리: 02-XXXX-XXXX
        Select Case Len(digits)
            Case 9
                valueOut = "02-" & Mid$(digits, 3, 3) & "-" & Right$(digits, 4)
            Case 10
                valueOut = "02-" & Mid$(digits, 3, 4) & "-" & Right$(digits, 4)
            Case Else
                Exit Function  ' 자릿수가 맞지 않으면 정규화 불가
        End Select
    ElseIf Left$(digits, 3) Like "01#" Then
        ' ── 휴대전화 (010, 011, 016, 017, 018, 019) ─────────
        ' 10자리: 01X-XXX-XXXX
        ' 11자리: 01X-XXXX-XXXX
        Select Case Len(digits)
            Case 10
                valueOut = Left$(digits, 3) & "-" & Mid$(digits, 4, 3) & "-" & Right$(digits, 4)
            Case 11
                valueOut = Left$(digits, 3) & "-" & Mid$(digits, 4, 4) & "-" & Right$(digits, 4)
            Case Else
                Exit Function
        End Select
    ElseIf Left$(digits, 2) = "10" Then
        ' 엑셀이 숫자로 읽으며 휴대전화의 선행 0을 제거한 경우 복원
        digits = "0" & digits
        Select Case Len(digits)
            Case 11
                valueOut = Left$(digits, 3) & "-" & Mid$(digits, 4, 4) & "-" & Right$(digits, 4)
            Case Else
                Exit Function
        End Select
    ElseIf Left$(digits, 3) Like "0##" Then
        ' ── 기타 지역번호 (031, 032, 051, 052 … 등) ─────────
        ' 10자리: 0XX-XXX-XXXX
        ' 11자리: 0XX-XXXX-XXXX
        Select Case Len(digits)
            Case 10
                valueOut = Left$(digits, 3) & "-" & Mid$(digits, 4, 3) & "-" & Right$(digits, 4)
            Case 11
                valueOut = Left$(digits, 3) & "-" & Mid$(digits, 4, 4) & "-" & Right$(digits, 4)
            Case Else
                Exit Function
        End Select
    Else
        ' 위 패턴에 해당하지 않으면 인식 불가 → False 반환
        Exit Function
    End If

    NormalizeKoreanPhoneWithOptions = True
End Function

' ============================================================
' 함  수 : DigitsOnly (내부 전용)
' 설  명  : 입력 문자열에서 0~9 사이의 문자만 추출하여 반환한다.
'           전화번호의 하이픈, 괄호, 공백 등을 제거할 때 사용한다.
' 파라미터 : source - 원본 문자열
' 반환값  : 숫자 문자만으로 이루어진 문자열
' ============================================================
Public Function DigitsOnly(ByVal source As String) As String
    Dim i As Long
    Dim ch As String
    For i = 1 To Len(source)
        ch = Mid$(source, i, 1)
        If ch >= "0" And ch <= "9" Then DigitsOnly = DigitsOnly & ch
    Next i
End Function

Public Function Phone_DigitsForKoreanRules(ByVal source As String) As String
    Dim digits As String
    digits = DigitsOnly(source)
    If Len(digits) = 0 Then Exit Function

    ' 국제전화 접두어(0082 또는 82)를 국내 형식(0)으로 변환
    If Left$(digits, 4) = "0082" Then digits = "0" & Mid$(digits, 5)
    If Left$(digits, 2) = "82" Then digits = "0" & Mid$(digits, 3)

    ' Excel이 0507 안심번호의 선행 0을 제거한 경우 복원
    If Left$(digits, 3) = "507" And (Len(digits) = 10 Or Len(digits) = 11) Then digits = "0" & digits

    Phone_DigitsForKoreanRules = digits
End Function

Private Function Phone_IsSafeNumberDigits(ByVal digits As String) As Boolean
    If Len(digits) < 4 Then Exit Function
    Phone_IsSafeNumberDigits = (Left$(digits, 4) Like "050#")
End Function

Private Function Phone_IsSafeNumberText(ByVal source As String, ByVal normalizedDigits As String) As Boolean
    If Not Phone_IsSafeNumberDigits(normalizedDigits) Then Exit Function

    Dim firstGroup As String
    Dim secondGroup As String
    Dim currentGroup As String
    Dim groupCount As Long
    Dim i As Long
    Dim ch As String

    For i = 1 To Len(source) + 1
        If i <= Len(source) Then ch = Mid$(source, i, 1) Else ch = ""
        If ch >= "0" And ch <= "9" Then
            currentGroup = currentGroup & ch
        ElseIf Len(currentGroup) > 0 Then
            groupCount = groupCount + 1
            If groupCount = 1 Then firstGroup = currentGroup
            If groupCount = 2 Then secondGroup = currentGroup
            currentGroup = ""
            If groupCount = 2 Then Exit For
        End If
    Next i

    If groupCount <= 1 Then
        If Left$(firstGroup, 4) Like "050#" Then
            Phone_IsSafeNumberText = True
        ElseIf Left$(firstGroup, 3) Like "50#" And Left$(normalizedDigits, 4) = "0" & Left$(firstGroup, 3) Then
            Phone_IsSafeNumberText = True
        End If
    ElseIf Len(firstGroup) = 4 And firstGroup Like "050#" Then
        Phone_IsSafeNumberText = True
    ElseIf Len(firstGroup) = 3 And firstGroup Like "50#" Then
        Phone_IsSafeNumberText = True
    ElseIf firstGroup = "82" Or firstGroup = "0082" Then
        If (Len(secondGroup) = 3 And secondGroup Like "50#") Or _
           (Len(secondGroup) = 4 And secondGroup Like "050#") Then Phone_IsSafeNumberText = True
    End If
End Function

Private Function Phone_IsPlaceholderZeroPattern(ByVal digits As String) As Boolean
    If Len(digits) < 7 Then Exit Function

    Dim i As Long
    For i = 1 To Len(digits)
        If Mid$(digits, i, 1) <> "0" Then Exit Function
    Next i

    Phone_IsPlaceholderZeroPattern = True
End Function

Private Function Phone_HasRepeatedDigitRun(ByVal digits As String, ByVal minRunLength As Long) As Boolean
    If minRunLength < 2 Then minRunLength = 2

    Dim i As Long
    Dim previousDigit As String
    Dim runLength As Long
    For i = 1 To Len(digits)
        Dim currentDigit As String
        currentDigit = Mid$(digits, i, 1)
        If currentDigit = previousDigit Then
            runLength = runLength + 1
        Else
            previousDigit = currentDigit
            runLength = 1
        End If
        If runLength >= minRunLength Then
            Phone_HasRepeatedDigitRun = True
            Exit Function
        End If
    Next i
End Function

Public Sub Phone_ValidateSelection()
    Dim phoneRange As Range
    If Not Toolkit_GetRangeFromUserForm("전화번호 유효성 검사", _
        "전화번호 범위를 선택하세요. 오른쪽에 전화번호 유형과 유효성 결과를 생성합니다.", _
        phoneRange) Then Exit Sub
    Set phoneRange = phoneRange.Areas(1)
    If phoneRange.Columns.Count > 1 Then Set phoneRange = phoneRange.Columns(1)

    Dim ws As Worksheet: Set ws = phoneRange.Worksheet
    Dim firstRow As Long: firstRow = phoneRange.Row
    Dim lastRow As Long: lastRow = phoneRange.Row + phoneRange.Rows.Count - 1
    Dim dataStart As Long: dataStart = firstRow
    If Len(DigitsOnly(CStr(ws.Cells(firstRow, phoneRange.Column).Value))) = 0 Then dataStart = firstRow + 1

    Dim outCol As Long: outCol = phoneRange.Column + phoneRange.Columns.Count
    If Not Toolkit_CanInsertColumns(ws, outCol, 2, "전화번호 유효성 검사") Then Exit Sub

    Dim totalRows As Long
    totalRows = Application.Max(0, lastRow - dataStart + 1)

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    ws.Columns(outCol).Resize(, 2).Insert Shift:=xlToRight
    Roster_WriteArray ws, firstRow, outCol, Array("전화번호 유형", "전화번호 유효성")

    Dim r As Long, result As Variant
    Toolkit_RowProgressStart "전화번호 유효성 검사", totalRows, "전화번호 검사 준비 중"
    For r = dataStart To lastRow
        result = Phone_ClassifyOne(CStr(ws.Cells(r, phoneRange.Column).Value))
        Roster_WriteArray ws, r, outCol, result
        Toolkit_RowProgressUpdate r - dataStart + 1, totalRows, "전화번호 검사 중: " & CStr(r - dataStart + 1) & "/" & CStr(totalRows) & "행"
    Next r
    ws.Columns(outCol).Resize(, 2).AutoFit
    Toolkit_RowProgressClose totalRows
    Application.ScreenUpdating = True
    MsgBox "전화번호 유효성 검사를 완료했습니다.", vbInformation, "전화번호 유효성 검사"
    Exit Sub

ErrHandler:
    Toolkit_RowProgressClose totalRows
    Application.ScreenUpdating = True
    If Toolkit_ShowCancelMessage("전화번호 유효성 검사") Then Exit Sub
    MsgBox "전화번호 유효성 검사 중 오류가 발생했습니다." & vbCrLf & Err.Description, vbExclamation, "전화번호 유효성 검사"
End Sub

Public Function Phone_ClassifyOne(ByVal phoneText As String) As Variant
    Dim digits As String: digits = Phone_DigitsForKoreanRules(phoneText)
    Dim phoneType As String
    Dim statusText As String
    Dim firstNumber As String
    Dim secondNumber As String

    If Len(digits) = 0 Then
        phoneType = "빈값"
        statusText = "확인 필요"
    ElseIf Phone_IsPlaceholderZeroPattern(digits) Then
        phoneType = "오류 패턴"
        statusText = "오류"
    ElseIf Phone_IsSequentialPlaceholderDigits(digits) Then
        phoneType = "오류 패턴"
        statusText = "오류"
    ElseIf Phone_HasRepeatedDigitRun(digits, 6) Then
        phoneType = "오류 패턴"
        statusText = "오류"
    ElseIf Phone_HasRepeatedBlockPattern(digits) Then
        phoneType = "오류 패턴"
        statusText = "오류"
    ElseIf Phone_IsSafeNumberText(phoneText, digits) Then
        phoneType = "안심번호"
        If Len(digits) = 11 Or Len(digits) = 12 Then statusText = "정상" Else statusText = "확인 필요"
    ElseIf Left$(digits, 3) = "050" Then
        phoneType = "알 수 없음"
        statusText = "확인 필요"
    ElseIf Left$(digits, 3) = "010" And Len(digits) = 11 Then
        phoneType = "휴대폰"
        statusText = "정상"
    ElseIf Left$(digits, 2) = "02" And (Len(digits) = 9 Or Len(digits) = 10) Then
        phoneType = "서울 지역번호"
        statusText = "정상"
    ElseIf Phone_IsKnownRepresentativePrefix(digits) Then
        phoneType = "대표번호"
        If Len(digits) = 8 Then
            statusText = "정상"
        ElseIf Len(digits) = 9 And Phone_TrySplitRepresentative(phoneText, firstNumber, secondNumber) Then
            statusText = "대표번호 복수 확인 필요"
        Else
            statusText = "확인 필요"
        End If
    ElseIf Left$(digits, 2) = "15" Or Left$(digits, 2) = "16" Or Left$(digits, 2) = "18" Then
        phoneType = "대표번호"
        If Len(digits) = 8 Then statusText = "정상" Else statusText = "확인 필요"
    ElseIf Len(digits) = 8 Then
        phoneType = "대표번호"
        statusText = "정상"
    ElseIf Len(digits) = 10 Or Len(digits) = 11 Then
        phoneType = "지역/일반번호"
        statusText = "정상"
    Else
        phoneType = "알 수 없음"
        statusText = "확인 필요"
    End If

    If statusText = "정상" And Phone_HasRepeatedDigitRun(digits, 5) Then statusText = "확인 필요"
    Phone_ClassifyOne = Array(phoneType, statusText)
End Function

Public Function Phone_NormalizeForTest(ByVal phoneText As String) As String
    Dim normalized As String
    If NormalizeKoreanPhone(phoneText, normalized) Then Phone_NormalizeForTest = normalized
End Function

Public Function Phone_NormalizeResultForTest(ByVal phoneText As String) As String
    Dim normalized As String
    If NormalizeKoreanPhone(phoneText, normalized) Then
        Phone_NormalizeResultForTest = "TRUE|" & normalized
    Else
        Phone_NormalizeResultForTest = "FALSE|"
    End If
End Function

Public Function Phone_NormalizeForTestWithOptions(ByVal phoneText As String, _
                                                  ByVal prependLeadingZero As Boolean, _
                                                  ByVal repeatRunAsReview As Boolean, _
                                                  ByVal eightDigitAsMobile010 As Boolean) As String
    Dim options As Object
    Set options = Phone_DefaultNormalizeOptions()
    options("prependLeadingZero") = prependLeadingZero
    options("repeatRunAsReview") = repeatRunAsReview
    options("eightDigitAsMobile010") = eightDigitAsMobile010

    Dim normalized As String
    If NormalizeKoreanPhoneWithOptions(phoneText, normalized, options) Then Phone_NormalizeForTestWithOptions = normalized
End Function

Public Function Phone_ClassifyForTest(ByVal phoneText As String) As String
    Dim result As Variant
    result = Phone_ClassifyOne(phoneText)
    Phone_ClassifyForTest = CStr(result(0)) & "|" & CStr(result(1))
End Function

Public Function Phone_SplitRepresentativeForTest(ByVal phoneText As String) As String
    Dim firstNumber As String
    Dim secondNumber As String
    If Phone_TrySplitRepresentative(phoneText, firstNumber, secondNumber) Then
        Phone_SplitRepresentativeForTest = "TRUE|" & firstNumber & "|" & secondNumber
    Else
        Phone_SplitRepresentativeForTest = "FALSE||"
    End If
End Function
