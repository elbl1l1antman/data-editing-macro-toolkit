Attribute VB_Name = "CompanyNameTools"
Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function CompanyName_NormalizeString Lib "Normaliz.dll" Alias "NormalizeString" (ByVal form As Long, ByVal source As LongPtr, ByVal sourceLength As Long, ByVal destination As LongPtr, ByVal destinationLength As Long) As Long
#Else
Private Declare Function CompanyName_NormalizeString Lib "Normaliz.dll" Alias "NormalizeString" (ByVal form As Long, ByVal source As Long, ByVal sourceLength As Long, ByVal destination As Long, ByVal destinationLength As Long) As Long
#End If

Private Const COMPANY_NAME_CHUNK_ROWS As Long = 500


Public Sub CompanyName_CleanWithOptions()
    On Error GoTo Failed
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm("기업/사업체명 정리", _
        "정리할 기업체명 또는 사업체명 범위를 선택하세요. 원본 오른쪽에 복사본 열을 만들고 선택한 규칙을 적용합니다.", _
        targetRange) Then Exit Sub

    Dim options As Object
    Set options = CompanyName_GetOptionsFromUser()
    If options Is Nothing Then Exit Sub

    If CBool(options("removeLocationUnits")) Then
        Set options("locationNames") = CompanyName_LoadLocationNames()
    End If

    CompanyName_CleanRangeToCopiedColumns targetRange, options
    Exit Sub
Failed:
    MsgBox "기업/사업체명 정리를 시작하지 못했습니다." & vbCrLf & _
           CStr(Err.Number) & ": " & Err.Description, vbExclamation, "기업/사업체명 정리"
End Sub

Private Function CompanyName_GetOptionsFromUser() As Object
    On Error GoTo Fallback

    Dim form As Object
    Set form = VBA.UserForms.Add("frmCompanyNameOptions")
    Toolkit_CenterOnCursorMonitor form
    form.Show

    If form.Cancelled Then
        Unload form
        Exit Function
    End If

    Dim options As Object
    Set options = CreateObject("Scripting.Dictionary")
    options("trimOuter") = CBool(form.TrimOuter)
    options("removeSpaces") = CBool(form.RemoveSpaces)
    options("normalizeCorpSymbol") = CBool(form.NormalizeCorpSymbol)
    options("normalizeCorpText") = CBool(form.NormalizeCorpText)
    options("moveCorpToFront") = CBool(form.MoveCorpToFront)
    options("moveCorpToEnd") = CBool(form.MoveCorpToEnd)
    options("removeCorpMarkers") = CBool(form.RemoveCorpMarkers)
    options("addCorpPrefix") = CBool(form.AddCorpPrefix)
    options("addCorpSuffix") = CBool(form.AddCorpSuffix)
    options("cutBeforePossessive") = CBool(form.CutBeforePossessive)
    options("removeBranchMarkers") = CBool(form.RemoveBranchMarkers)
    options("removeLocationUnits") = CBool(form.RemoveLocationUnits)
    options("removeLegalEntityMarkers") = CBool(form.RemoveLegalEntityMarkers)
    options("removeParentheticalText") = CBool(form.RemoveParentheticalText)
    options("removeSpecialChars") = CBool(form.RemoveSpecialChars)
    options("pronounceEnglishWords") = CBool(form.PronounceEnglishWords)
    options("spellAlphabetKorean") = CBool(form.SpellAlphabetKorean)
    options("removeBilingualDuplicates") = CBool(form.RemoveBilingualDuplicates)
    options("preserveEstablishment") = CBool(form.PreserveEstablishment)
    options("operationOrder") = CStr(form.OperationOrder)

    Unload form
    Set CompanyName_GetOptionsFromUser = options
    Exit Function

Fallback:
    Set CompanyName_GetOptionsFromUser = CompanyName_DefaultOptions()
End Function

Public Function CompanyName_DefaultOptions() As Object
    Dim options As Object
    Set options = CreateObject("Scripting.Dictionary")
    options("trimOuter") = False
    options("removeSpaces") = True
    options("normalizeCorpSymbol") = False
    options("normalizeCorpText") = False
    options("moveCorpToFront") = False
    options("moveCorpToEnd") = False
    options("removeCorpMarkers") = True
    options("addCorpPrefix") = False
    options("addCorpSuffix") = False
    options("cutBeforePossessive") = False
    options("removeBranchMarkers") = False
    options("removeLocationUnits") = False
    options("removeLegalEntityMarkers") = False
    options("removeParentheticalText") = False
    options("removeSpecialChars") = False
    options("pronounceEnglishWords") = False
    options("spellAlphabetKorean") = True
    options("removeBilingualDuplicates") = True
    options("preserveEstablishment") = False
    options("operationOrder") = CompanyName_DefaultOperationOrder()
    Set CompanyName_DefaultOptions = options
End Function

Private Function CompanyName_DefaultOperationOrder() As String
    CompanyName_DefaultOperationOrder = _
        "cutBeforePossessive,trimOuter,removeParentheticalText,removeBilingualDuplicates,pronounceEnglishWords,removeSpaces," & _
        "normalizeCorpSymbol,normalizeCorpText,moveCorpToFront,moveCorpToEnd,removeCorpMarkers,removeLocationUnits,removeBranchMarkers," & _
        "removeLegalEntityMarkers,removeSpecialChars,addCorpPrefix,addCorpSuffix,spellAlphabetKorean"
End Function

Private Function CompanyName_UserRequestedOperationOrder() As String
    CompanyName_UserRequestedOperationOrder = _
        "removeSpaces,removeBilingualDuplicates,removeCorpMarkers,removeSpecialChars,removeParentheticalText," & _
        "cutBeforePossessive,trimOuter,pronounceEnglishWords,normalizeCorpSymbol,normalizeCorpText,moveCorpToFront,moveCorpToEnd," & _
        "removeLocationUnits,removeBranchMarkers,removeLegalEntityMarkers,addCorpPrefix,addCorpSuffix,spellAlphabetKorean"
End Function

Private Function CompanyName_PreserveParentheticalFirstOrder() As String
    CompanyName_PreserveParentheticalFirstOrder = _
        "trimOuter,removeParentheticalText,removeLegalEntityMarkers,removeLocationUnits,removeBranchMarkers,removeCorpMarkers,removeBilingualDuplicates," & _
        "pronounceEnglishWords,removeSpecialChars,removeSpaces,normalizeCorpSymbol,normalizeCorpText,moveCorpToFront,moveCorpToEnd," & _
        "addCorpPrefix,addCorpSuffix,spellAlphabetKorean"
End Function

Private Sub CompanyName_CleanRangeToCopiedColumns(ByVal target As Range, ByVal options As Object)
    Dim workRange As Range
    Set workRange = Toolkit_TrimRangeToActualData(target)
    If workRange Is Nothing Then
        MsgBox "선택한 범위에서 처리할 기업체명/사업체명을 찾지 못했습니다.", vbInformation, "기업/사업체명 정리"
        Exit Sub
    End If

    Dim outputRange As Range
    Set outputRange = CopyRangeToAdjacentColumns(workRange, "기업명_정리")
    If outputRange Is Nothing Then Exit Sub

    Dim changedCount As Long
    Dim skippedFormulaCount As Long
    Dim blankPreventedCount As Long
    Dim totalRows As Long
    totalRows = outputRange.Rows.Count

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Toolkit_RowProgressStart "기업/사업체명 정리", totalRows, "정리 준비 중"
    Dim sourceChunk As Range
    Dim outputChunk As Range
    Dim rowOffset As Long
    Dim chunkRows As Long
    Dim processedRows As Long
    For rowOffset = 1 To totalRows Step COMPANY_NAME_CHUNK_ROWS
        chunkRows = COMPANY_NAME_CHUNK_ROWS
        If rowOffset + chunkRows - 1 > totalRows Then chunkRows = totalRows - rowOffset + 1

        Set sourceChunk = workRange.Rows(rowOffset).Resize(chunkRows, workRange.Columns.Count)
        Set outputChunk = outputRange.Rows(rowOffset).Resize(chunkRows, outputRange.Columns.Count)
        CompanyName_CleanChunk sourceChunk, outputChunk, options, changedCount, skippedFormulaCount, blankPreventedCount

        processedRows = rowOffset + chunkRows - 1
        Toolkit_RowProgressUpdate processedRows, totalRows, _
            "기업/사업체명 정리 중: " & CStr(processedRows) & "/" & CStr(totalRows) & "행"
    Next rowOffset

    outputRange.Columns.AutoFit
    Toolkit_RowProgressClose totalRows
    Application.ScreenUpdating = True
    MsgBox changedCount & "개 기업체명/사업체명을 정리했습니다." & vbCrLf & _
           blankPreventedCount & "개 비공란 원본은 공란화를 방지해 원본값을 유지했습니다." & vbCrLf & _
           skippedFormulaCount & "개 수식 셀은 건너뛰었습니다." & vbCrLf & _
           "원본 범위는 변경하지 않았습니다.", vbInformation, "기업/사업체명 정리"
    Exit Sub

ErrHandler:
    Toolkit_RowProgressClose totalRows
    Application.ScreenUpdating = True
    If Toolkit_ShowCancelMessage("기업/사업체명 정리") Then Exit Sub
    MsgBox "기업/사업체명 정리 중 오류가 발생했습니다." & vbCrLf & Err.Description, vbExclamation, "기업/사업체명 정리"
End Sub

Private Sub CompanyName_CleanChunk(ByVal sourceChunk As Range, ByVal outputChunk As Range, _
                                   ByVal options As Object, ByRef changedCount As Long, _
                                   ByRef skippedFormulaCount As Long, ByRef blankPreventedCount As Long)
    Dim sourceValues As Variant
    Dim sourceFormulas As Variant
    Dim outputValues As Variant
    sourceValues = CompanyName_ReadRangeMatrix(sourceChunk, False)
    sourceFormulas = CompanyName_ReadRangeMatrix(sourceChunk, True)
    outputValues = CompanyName_ReadRangeMatrix(outputChunk, False)

    Dim changedCells() As Boolean
    ReDim changedCells(1 To sourceChunk.Rows.Count, 1 To sourceChunk.Columns.Count)

    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim originalText As String
    Dim cleaned As String
    Dim hasFormula As Boolean
    For rowIndex = 1 To sourceChunk.Rows.Count
        For columnIndex = 1 To sourceChunk.Columns.Count
            If CompanyName_IsFormulaValue(sourceFormulas(rowIndex, columnIndex)) Then
                skippedFormulaCount = skippedFormulaCount + 1
                hasFormula = True
            ElseIf Not IsError(sourceValues(rowIndex, columnIndex)) Then
                originalText = CStr(sourceValues(rowIndex, columnIndex))
                cleaned = CompanyName_CleanOne(originalText, options)
                If Len(Trim$(originalText)) > 0 And Len(Trim$(cleaned)) = 0 Then
                    cleaned = originalText
                    blankPreventedCount = blankPreventedCount + 1
                End If
                If originalText <> cleaned Then
                    outputValues(rowIndex, columnIndex) = cleaned
                    changedCells(rowIndex, columnIndex) = True
                    changedCount = changedCount + 1
                End If
            End If
        Next columnIndex
    Next rowIndex

    If Not hasFormula Then
        outputChunk.Value2 = outputValues
        Exit Sub
    End If

    For rowIndex = 1 To sourceChunk.Rows.Count
        For columnIndex = 1 To sourceChunk.Columns.Count
            If changedCells(rowIndex, columnIndex) Then
                outputChunk.Cells(rowIndex, columnIndex).Value2 = outputValues(rowIndex, columnIndex)
            End If
        Next columnIndex
    Next rowIndex
End Sub

Private Function CompanyName_ReadRangeMatrix(ByVal sourceRange As Range, ByVal readFormulas As Boolean) As Variant
    Dim rawValues As Variant
    If readFormulas Then
        rawValues = sourceRange.Formula
    Else
        rawValues = sourceRange.Value2
    End If

    If sourceRange.Cells.CountLarge > 1 Then
        CompanyName_ReadRangeMatrix = rawValues
        Exit Function
    End If

    Dim result(1 To 1, 1 To 1) As Variant
    result(1, 1) = rawValues
    CompanyName_ReadRangeMatrix = result
End Function

Private Function CompanyName_IsFormulaValue(ByVal valueIn As Variant) As Boolean
    If VarType(valueIn) <> vbString Then Exit Function
    CompanyName_IsFormulaValue = (Left$(CStr(valueIn), 1) = "=")
End Function

Private Function CompanyName_GetRegex(ByVal cacheKey As String, ByVal patternText As String, _
                                      ByVal isGlobal As Boolean, ByVal ignoreCase As Boolean) As Object
    Static cache As Object
    If cache Is Nothing Then Set cache = CreateObject("Scripting.Dictionary")

    If Not cache.Exists(cacheKey) Then
        Dim re As Object
        Set re = CreateObject("VBScript.RegExp")
        re.Global = isGlobal
        re.IgnoreCase = ignoreCase
        re.Pattern = patternText
        cache.Add cacheKey, re
    End If
    Set CompanyName_GetRegex = cache(cacheKey)
End Function

' ============================================================
' 프로시저 : DataCheck_CreateCharacterCheckFormula
' 설  명  : 선택한 데이터 범위 오른쪽에 문자 구성 검진 수식을 생성한다.
'           Excel 365의 SEQUENCE를 우선 사용하고, 구버전에서는 Formula로 재시도한다.
' ============================================================
Public Sub DataCheck_CreateCharacterCheckFormula()
    Dim targetRange As Range
    If Not Toolkit_GetRangeFromUserForm("문자 검진 함수 생성", _
        "검진할 데이터 셀 범위를 선택하세요. 헤더가 있으면 제외하고 실제 데이터만 선택합니다." & vbCrLf & _
        "선택 범위 오른쪽에 알파벳/특수기호/정상 판정 수식 열이 생성됩니다.", _
        targetRange) Then Exit Sub

    Dim workRange As Range
    Set workRange = Toolkit_TrimRangeToActualData(targetRange)
    If workRange Is Nothing Then
        MsgBox "선택한 범위에서 검진할 데이터를 찾지 못했습니다.", vbInformation, "문자 검진 함수 생성"
        Exit Sub
    End If

    Dim outputRange As Range
    Set outputRange = CopyRangeToAdjacentColumns(workRange, "문자검진")
    If outputRange Is Nothing Then Exit Sub

    Dim alphaChars As String
    alphaChars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
    Dim specialChars As String
    specialChars = "!@#$%^&*()_+-=[]{}|\" & Chr$(34) & "<>,.?/~" & Chr$(96)

    Dim sourceCell As Range
    Dim outputCell As Range
    Dim formulaText As String
    Dim q As String
    q = Chr$(34)

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Toolkit_RowProgressStart "문자 검진 함수 생성", workRange.Rows.Count, "수식 생성 준비 중"

    Dim relRow As Long
    Dim relCol As Long
    For relRow = 1 To workRange.Rows.Count
        For relCol = 1 To workRange.Columns.Count
            Set sourceCell = workRange.Cells(relRow, relCol)
            Set outputCell = outputRange.Cells(relRow, relCol)
            formulaText = "=IF(" & sourceCell.Address(False, False) & "=" & q & q & "," & q & q & _
                ",IF(SUMPRODUCT(--ISNUMBER(FIND(MID(" & sourceCell.Address(False, False) & ",SEQUENCE(LEN(" & sourceCell.Address(False, False) & ")),1)," & q & alphaChars & q & ")))>0," & _
                q & "알파벳 포함" & q & ",IF(SUMPRODUCT(--ISNUMBER(FIND(MID(" & sourceCell.Address(False, False) & ",SEQUENCE(LEN(" & sourceCell.Address(False, False) & ")),1)," & q & specialChars & q & ")))>0," & _
                q & "특수기호 포함" & q & "," & q & "정상" & q & ")))"
            On Error Resume Next
            outputCell.Formula2 = formulaText
            If Err.Number <> 0 Then
                Err.Clear
                outputCell.Formula = formulaText
            End If
            On Error GoTo ErrHandler
        Next relCol
        Toolkit_RowProgressUpdate relRow, workRange.Rows.Count, "문자 검진 수식 생성 중: " & CStr(relRow) & "/" & CStr(workRange.Rows.Count) & "행"
    Next relRow

    outputRange.Columns.AutoFit
    Toolkit_RowProgressClose workRange.Rows.Count
    Application.ScreenUpdating = True
    MsgBox "문자 검진 수식을 " & CStr(outputRange.Cells.Count) & "개 생성했습니다." & vbCrLf & _
           "결과 열에서 알파벳 포함, 특수기호 포함, 정상 여부를 확인하세요.", vbInformation, "문자 검진 함수 생성"
    Exit Sub

ErrHandler:
    Toolkit_RowProgressClose workRange.Rows.Count
    Application.ScreenUpdating = True
    If Toolkit_ShowCancelMessage("문자 검진 함수 생성") Then Exit Sub
    MsgBox "문자 검진 수식 생성 중 오류가 발생했습니다." & vbCrLf & Err.Description, vbExclamation, "문자 검진 함수 생성"
End Sub

Public Function CompanyName_CleanOne(ByVal valueIn As String, ByVal options As Object) As String
    If options.Exists("preserveEstablishment") Then
        If CBool(options("preserveEstablishment")) Then
            CompanyName_CleanOne = CompanyName_NormalizeEstablishment(valueIn)
            Exit Function
        End If
    End If
    Dim textValue As String
    textValue = CStr(valueIn)

    Dim orderText As String
    If options.Exists("operationOrder") Then
        orderText = CStr(options("operationOrder"))
    End If
    If Len(Trim$(orderText)) = 0 Then orderText = CompanyName_DefaultOperationOrder()

    Dim steps As Variant
    steps = Split(orderText, ",")

    Dim i As Long
    For i = LBound(steps) To UBound(steps)
        textValue = CompanyName_ApplyOperation(textValue, Trim$(CStr(steps(i))), options)
    Next i

    CompanyName_CleanOne = textValue
End Function

Private Function CompanyName_NormalizeNFKC(ByVal textValue As String) As String
    If Len(textValue) = 0 Then Exit Function
    Dim required As Long, written As Long, result As String
    required = CompanyName_NormalizeString(5, StrPtr(textValue), Len(textValue), 0, 0)
    If required <= 0 Then Err.Raise 5, "CompanyName_NormalizeNFKC", "유니코드 정규화에 실패했습니다."
    result = Space$(required)
    written = CompanyName_NormalizeString(5, StrPtr(textValue), Len(textValue), StrPtr(result), required)
    If written <= 0 Then Err.Raise 5, "CompanyName_NormalizeNFKC", "유니코드 정규화에 실패했습니다."
    CompanyName_NormalizeNFKC = Left$(result, written)
End Function

Private Function CompanyName_NormalizeEstablishment(ByVal textValue As String) As String
    Dim result As String, candidate As String, re As Object
    result = CompanyName_NormalizeNFKC(textValue)
    Set re = CompanyName_GetRegex("establishmentLeadingCode", "^\s*\(\s*[0-9]+\s*\)\s*", False, False)
    candidate = re.Replace(result, "")
    If re.Test(result) And Len(Trim$(candidate)) = 0 Then
        CompanyName_NormalizeEstablishment = textValue
        Exit Function
    End If
    result = candidate
    Set re = CompanyName_GetRegex("establishmentCorpMarker", _
        "\(\s*(주식회사|유한책임회사|유한회사|합자회사|합명회사|재단법인|사단법인|학교법인|의료법인|사회복지법인|농업회사법인|주)\s*\)|(^|\s)주\s*\)", True, False)
    result = re.Replace(result, "")
    Set re = CompanyName_GetRegex("establishmentOpenCorpMarker", "^\s*\(\s*주\s+(?=\S)", False, False)
    result = re.Replace(result, "")
    result = CompanyName_RemoveLegalMarkerAtEdges(result, "주식회사")
    result = CompanyName_RemoveKoreanLegalEntityMarkers(result)
    Set re = CompanyName_GetRegex("establishmentForeignParenthesis", _
        "\(\s*(co\.?\s*,?\s*ltd\.?|company\s+limited|ltd\.?|limited|inc\.?|incorporated|corp\.?|corporation|llc|l\.l\.c\.?)\s*\)", True, True)
    result = re.Replace(result, "")
    Set re = CompanyName_GetRegex("establishmentForeignSuffix", _
        "[\s,;]+(co\.?\s*,?\s*ltd\.?|company\s+limited|ltd\.?|limited|inc\.?|incorporated|corp\.?|corporation|llc|l\.l\.c\.?)\s*[.,;]*$", False, True)
    result = re.Replace(result, "")
    Set re = CompanyName_GetRegex("establishmentSeparators", "[\s\u00A0\(\)\[\]{}.,;:'""!?_\-]+", True, False)
    result = re.Replace(result, "")
    Dim i As Long, ch As String, code As Long
    For i = 1 To Len(result)
        ch = Mid$(result, i, 1)
        code = AscW(ch)
        If code >= 97 And code <= 122 Then Mid$(result, i, 1) = ChrW$(code - 32)
    Next i
    If Len(Trim$(textValue)) > 0 And Len(result) = 0 Then result = textValue
    CompanyName_NormalizeEstablishment = result
End Function

Private Function CompanyName_ApplyOperation(ByVal textValue As String, ByVal operationName As String, ByVal options As Object) As String
    Select Case operationName
        Case "cutBeforePossessive"
            If CBool(options("cutBeforePossessive")) Then
                Dim cutPos As Long
                cutPos = InStr(1, textValue, "의 ", vbTextCompare)
                If cutPos > 0 Then textValue = Left$(textValue, cutPos - 1)
            End If
        Case "trimOuter"
            If CBool(options("trimOuter")) Then textValue = Trim$(textValue)
        Case "removeParentheticalText"
            If CBool(options("removeParentheticalText")) Then textValue = CompanyName_RemoveParentheticalText(textValue)
        Case "removeBilingualDuplicates"
            If CBool(options("removeBilingualDuplicates")) Then textValue = CompanyName_RemoveBilingualDuplicates(textValue)
        Case "pronounceEnglishWords"
            If CBool(options("pronounceEnglishWords")) Then textValue = CompanyName_PronounceEnglishWords(textValue)
        Case "removeSpaces"
            If CBool(options("removeSpaces")) Then textValue = CompanyName_RemoveSpaces(textValue)
        Case "normalizeCorpSymbol"
            If CBool(options("normalizeCorpSymbol")) Then textValue = CompanyName_NormalizeCorpSymbol(textValue)
        Case "normalizeCorpText"
            If CBool(options("normalizeCorpText")) Then textValue = Replace(textValue, "주식회사", "(주)")
        Case "moveCorpToFront"
            If CBool(options("moveCorpToFront")) Then textValue = CompanyName_MoveCorpMarker(textValue, True)
        Case "moveCorpToEnd"
            If CBool(options("moveCorpToEnd")) Then textValue = CompanyName_MoveCorpMarker(textValue, False)
        Case "removeCorpMarkers"
            If CBool(options("removeCorpMarkers")) Then textValue = CompanyName_RemoveCorpMarkers(textValue)
        Case "removeBranchMarkers"
            If CBool(options("removeBranchMarkers")) Then textValue = CompanyName_RemoveBranchMarkers(textValue)
        Case "removeLocationUnits"
            If options.Exists("removeLocationUnits") Then
                If CBool(options("removeLocationUnits")) Then
                    If Not options.Exists("locationNames") Then Set options("locationNames") = CompanyName_LoadLocationNames()
                    textValue = CompanyName_RemoveLocationUnits(textValue, options("locationNames"))
                End If
            End If
        Case "removeLegalEntityMarkers"
            If CBool(options("removeLegalEntityMarkers")) Then textValue = CompanyName_RemoveLegalEntityMarkers(textValue)
        Case "removeSpecialChars"
            If CBool(options("removeSpecialChars")) Then
                If Not CBool(options("removeLegalEntityMarkers")) Then textValue = CompanyName_ReplaceBusinessSymbols(textValue)
                textValue = CompanyName_RemoveSpecialChars(textValue)
            End If
        Case "addCorpPrefix"
            If CBool(options("addCorpPrefix")) Then
                If Not CompanyName_HasCorpMarker(textValue) Then textValue = "(주)" & textValue
            End If
        Case "addCorpSuffix"
            If CBool(options("addCorpSuffix")) Then
                If Not CompanyName_HasCorpMarker(textValue) Then textValue = textValue & "(주)"
            End If
        Case "spellAlphabetKorean"
            If CBool(options("spellAlphabetKorean")) Then textValue = CompanyName_SpellAlphabetKorean(textValue)
    End Select

    CompanyName_ApplyOperation = textValue
End Function

Private Function CompanyName_RemoveSpaces(ByVal textValue As String) As String
    textValue = Replace(textValue, ChrW(160), "")
    textValue = Replace(textValue, vbTab, "")
    textValue = Replace(textValue, " ", "")
    CompanyName_RemoveSpaces = textValue
End Function

Private Function CompanyName_HasCorpMarker(ByVal textValue As String) As Boolean
    Dim re As Object
    Set re = CompanyName_GetRegex("hasCorpMarker", CompanyName_CorpMarkerPattern(), False, True)
    CompanyName_HasCorpMarker = re.Test(textValue)
End Function

Private Function CompanyName_RemoveCorpMarkers(ByVal textValue As String) As String
    Dim re As Object
    Set re = CompanyName_GetRegex("removeCorpMarkers", CompanyName_CorpMarkerPattern(), True, True)
    CompanyName_RemoveCorpMarkers = Trim$(re.Replace(textValue, ""))
End Function

Private Function CompanyName_CorpMarkerPattern(Optional ByVal includeText As Boolean = True) As String
    CompanyName_CorpMarkerPattern = "[\(（][\s　\u00A0]*주[\s　\u00A0]*[\)）]|㈜|(^|[\s　\u00A0])주[\s　\u00A0]*[\)）]"
    If includeText Then CompanyName_CorpMarkerPattern = CompanyName_CorpMarkerPattern & "|주식회사"
End Function

Private Function CompanyName_LoadLocationNames() As Object
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets("행정동_마스터")
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets("_NaverLocalDongMaster")
    On Error GoTo 0
    If ws Is Nothing Then Err.Raise vbObjectError + 2101, , "행정동 마스터를 찾을 수 없습니다. 행정동 양식을 먼저 생성하세요."
    If CStr(ws.Cells(1, 1).Value2) <> "광역시도" Or CStr(ws.Cells(1, 2).Value2) <> "시군구" Or CStr(ws.Cells(1, 3).Value2) <> "읍면동" Then
        Err.Raise vbObjectError + 2102, , "행정동 마스터의 A:C 헤더가 광역시도, 시군구, 읍면동인지 확인하세요."
    End If
    Dim lastRow As Long, c As Long
    For c = 1 To 3
        If ws.Cells(ws.Rows.Count, c).End(xlUp).Row > lastRow Then lastRow = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
    Next c
    Dim names As Object
    Set names = CreateObject("Scripting.Dictionary")
    names.CompareMode = vbTextCompare
    names.Add "_maxLength", 0
    Dim values As Variant, r As Long, parts As Variant, part As Variant
    If lastRow > 1 Then
        values = ws.Range("A2:C" & CStr(lastRow)).Value2
        For r = 1 To UBound(values, 1)
            For c = 1 To 3
                If Not IsError(values(r, c)) Then
                    parts = Split(Trim$(CStr(values(r, c))), " ")
                    For Each part In parts
                        CompanyName_AddLocationToken names, Trim$(CStr(part))
                    Next part
                End If
            Next c
        Next r
    End If
    If names.Count <= 1 Then Err.Raise vbObjectError + 2103, , "행정동 마스터에 사용할 지명이 없습니다."
    For Each part In Array("서울", "부산", "대구", "인천", "광주", "대전", "울산", "세종", _
                           "경기", "강원", "충북", "충남", "전북", "전남", "경북", "경남", "제주")
        CompanyName_AddLocationToken names, CStr(part)
    Next part
    Set CompanyName_LoadLocationNames = names
End Function

Private Sub CompanyName_AddLocationToken(ByVal names As Object, ByVal token As String)
    If Len(token) < 2 Then Exit Sub
    names(token) = True
    If Len(token) > CLng(names("_maxLength")) Then names("_maxLength") = Len(token)
    Dim suffix As Variant, shortened As String, re As Object
    For Each suffix In Array("특별자치도", "특별자치시", "특별시", "광역시", "도", "시", "군", "구", "읍", "면", "동")
        If Right$(token, Len(CStr(suffix))) = CStr(suffix) Then
            shortened = Left$(token, Len(token) - Len(CStr(suffix)))
            If Len(shortened) >= 2 Then
                names(shortened) = True
                Set re = CompanyName_GetRegex("locationDistrictNumber", "[0-9]+$", False, False)
                shortened = re.Replace(shortened, "")
                If Len(shortened) >= 2 Then names(shortened) = True
            End If
            Exit For
        End If
    Next suffix
End Sub

Private Function CompanyName_RemoveLocationUnits(ByVal textValue As String, ByVal names As Object) As String
    Dim re As Object, matches As Object, item As Object
    Set re = CompanyName_GetRegex("locationUnits", CompanyName_BusinessUnitPattern() & "(?=$|[\s　\u00A0\u200B\uFEFF,·/()（）\[\]\-])", True, False)
    Set matches = re.Execute(textValue)
    Dim result As String, i As Long, unitStart As Long, candidateLen As Long, maxLen As Long
    Dim candidate As String, roadSuffix As Variant, found As Boolean
    Dim removeStart As Long, removeEnd As Long, leftEdge As Long, rightEdge As Long
    result = textValue
    For i = matches.Count - 1 To 0 Step -1
        Set item = matches(i)
        unitStart = item.FirstIndex + 1
        maxLen = CLng(names("_maxLength")) + 2
        If maxLen >= unitStart Then maxLen = unitStart - 1
        For candidateLen = maxLen To 2 Step -1
            candidate = Mid$(result, unitStart - candidateLen, candidateLen)
            found = names.Exists(candidate)
            If Not found Then
                For Each roadSuffix In Array("대로", "로", "길")
                    If Len(candidate) > Len(CStr(roadSuffix)) Then
                        If Right$(candidate, Len(CStr(roadSuffix))) = CStr(roadSuffix) Then
                            found = names.Exists(Left$(candidate, Len(candidate) - Len(CStr(roadSuffix))))
                            If found Then Exit For
                        End If
                    End If
                Next roadSuffix
            End If
            If found Then
                removeStart = unitStart - candidateLen
                removeEnd = unitStart + item.Length - 1
                leftEdge = removeStart - 1
                rightEdge = removeEnd + 1
                Do While leftEdge > 0
                    If Mid$(result, leftEdge, 1) <> " " Then Exit Do
                    leftEdge = leftEdge - 1
                Loop
                Do While rightEdge <= Len(result)
                    If Mid$(result, rightEdge, 1) <> " " Then Exit Do
                    rightEdge = rightEdge + 1
                Loop
                If leftEdge > 0 And rightEdge <= Len(result) Then
                    If InStr(1, "(（", Mid$(result, leftEdge, 1), vbBinaryCompare) > 0 And _
                       InStr(1, ")）", Mid$(result, rightEdge, 1), vbBinaryCompare) > 0 Then
                        removeStart = leftEdge
                        removeEnd = rightEdge
                    End If
                End If
                candidate = Trim$(Left$(result, removeStart - 1) & Mid$(result, removeEnd + 1))
                If Len(candidate) > 0 Then result = candidate
                Exit For
            End If
        Next candidateLen
    Next i
    CompanyName_RemoveLocationUnits = result
End Function

Private Function CompanyName_RemoveParentheticalText(ByVal textValue As String) As String
    Dim re As Object
    Set re = CompanyName_GetRegex("removeParentheticalText", "[\(（][^\)）]*[\)）]", True, True)
    CompanyName_RemoveParentheticalText = Trim$(re.Replace(textValue, ""))
End Function

Private Function CompanyName_RemoveBranchMarkers(ByVal textValue As String) As String
    Dim result As String
    result = Trim$(textValue)

    Dim re As Object
    Set re = CompanyName_GetRegex("removeBranchMarkers", _
        "[\(（]\s*(" & CompanyName_BusinessUnitPattern() & "|[A-Za-z0-9가-힣]{1,4}점)\s*[\)）]", True, True)
    result = Trim$(re.Replace(result, ""))

    result = CompanyName_RemoveLeadingBranchMarker(result)
    result = CompanyName_RemoveTrailingBranchMarker(result)

    CompanyName_RemoveBranchMarkers = Trim$(result)
End Function

Private Function CompanyName_BusinessUnitPattern() As String
    CompanyName_BusinessUnitPattern = "(?:제[\s　]*[0-9]+[\s　]*)?(?:영업소|사업소|본사|공장|지점|본점|분점|지사)"
End Function

Private Function CompanyName_RemoveLegalEntityMarkers(ByVal textValue As String) As String
    Dim result As String
    result = Trim$(textValue)
    If Len(result) = 0 Then Exit Function

    result = CompanyName_RemoveKoreanLegalEntityMarkers(result)
    result = CompanyName_RemoveForeignLegalEntityMarkers(result)
    result = CompanyName_CleanTrailingSeparators(result)

    CompanyName_RemoveLegalEntityMarkers = Trim$(result)
End Function

Private Function CompanyName_RemoveKoreanLegalEntityMarkers(ByVal textValue As String) As String
    Dim result As String
    result = Trim$(textValue)

    Dim re As Object
    Set re = CompanyName_GetRegex("removeKoreanLegalMarkers", _
        "[\(（]\s*(유|유한|유한회사|유한책임회사|합자|합명)\s*[\)）]", True, True)
    result = Trim$(re.Replace(result, ""))

    Dim markers As Variant
    markers = Array("유한책임회사", "유한회사", "합자회사", "합명회사", "사단법인", "재단법인", _
                    "학교법인", "의료법인", "농업회사법인", "영농조합법인", "사회복지법인", _
                    "법무법인", "세무법인", "회계법인", "특허법인")

    Dim i As Long
    For i = LBound(markers) To UBound(markers)
        result = CompanyName_RemoveLegalMarkerAtEdges(result, CStr(markers(i)))
    Next i

    CompanyName_RemoveKoreanLegalEntityMarkers = Trim$(result)
End Function

Private Function CompanyName_RemoveLegalMarkerAtEdges(ByVal textValue As String, ByVal markerText As String) As String
    Dim result As String
    result = Trim$(textValue)

    Do While Len(result) > Len(markerText) And Left$(result, Len(markerText)) = markerText
        result = Trim$(Mid$(result, Len(markerText) + 1))
        result = CompanyName_CleanLeadingSeparators(result)
    Loop

    Do While Len(result) > Len(markerText) And Right$(result, Len(markerText)) = markerText
        result = Trim$(Left$(result, Len(result) - Len(markerText)))
        result = CompanyName_CleanTrailingSeparators(result)
    Loop

    CompanyName_RemoveLegalMarkerAtEdges = Trim$(result)
End Function

Private Function CompanyName_RemoveForeignLegalEntityMarkers(ByVal textValue As String) As String
    Dim result As String
    result = Trim$(textValue)

    Dim re As Object
    Set re = CompanyName_GetRegex("removeForeignLegalMarkers", _
        "[\s,\.·ㆍ・\-_/\(\)（）]*(co\.?\s*,?\s*ltd\.?|company\s+limited|pvt\.?\s*ltd\.?|pte\.?\s*ltd\.?|ltd\.?|limited|inc\.?|incorporated|corp\.?|corporation|llc|l\.l\.c\.?|llp|l\.l\.p\.?|plc|gmbh)[\s,\.·ㆍ・\-_/\(\)（）]*$", _
        True, True)

    Do While re.Test(result)
        result = Trim$(re.Replace(result, ""))
    Loop

    Set re = CompanyName_GetRegex("removeForeignLegalMarkersShort", _
        "[\s,\.·ㆍ・\-_/\(\)（）]+(s\.?a\.?|ag)[\s,\.·ㆍ・\-_/\(\)（）]*$", True, True)
    Do While re.Test(result)
        result = Trim$(re.Replace(result, ""))
    Loop

    CompanyName_RemoveForeignLegalEntityMarkers = Trim$(result)
End Function

Private Function CompanyName_CleanLeadingSeparators(ByVal textValue As String) As String
    Dim result As String
    result = Trim$(textValue)
    Do While Len(result) > 0 And CompanyName_IsLegalSeparator(Left$(result, 1))
        result = Trim$(Mid$(result, 2))
    Loop
    CompanyName_CleanLeadingSeparators = result
End Function

Private Function CompanyName_CleanTrailingSeparators(ByVal textValue As String) As String
    Dim result As String
    result = Trim$(textValue)
    Do While Len(result) > 0 And CompanyName_IsLegalSeparator(Right$(result, 1))
        result = Trim$(Left$(result, Len(result) - 1))
    Loop
    CompanyName_CleanTrailingSeparators = result
End Function

Private Function CompanyName_IsLegalSeparator(ByVal ch As String) As Boolean
    CompanyName_IsLegalSeparator = (ch = " " Or ch = "," Or ch = "." Or ch = "-" Or ch = "_" Or _
                                   ch = "/" Or ch = "·" Or ch = "ㆍ" Or ch = "・" Or _
                                   ch = "(" Or ch = ")" Or ch = "（" Or ch = "）")
End Function

Private Function CompanyName_RemoveLeadingBranchMarker(ByVal textValue As String) As String
    Dim result As String
    result = Trim$(textValue)

    Dim re As Object
    Set re = CompanyName_GetRegex("removeLeadingBranchMarker", "^" & CompanyName_BusinessUnitPattern() & "[\s_\-]+", False, True)
    result = re.Replace(result, "")

    CompanyName_RemoveLeadingBranchMarker = Trim$(result)
End Function

Private Function CompanyName_RemoveTrailingBranchMarker(ByVal textValue As String) As String
    Dim result As String
    result = Trim$(textValue)
    If Len(result) = 0 Then Exit Function

    Dim re As Object, knownResult As String
    Set re = CompanyName_GetRegex("trailingBusinessUnit", CompanyName_BusinessUnitPattern() & "[\s　\u00A0\u200B\uFEFF]*$", False, False)
    If re.Test(result) Then
        knownResult = Trim$(re.Replace(result, ""))
        If CompanyName_VisibleLength(knownResult) >= 2 Then result = knownResult
        CompanyName_RemoveTrailingBranchMarker = result
        Exit Function
    End If

    If Right$(result, 1) = "점" Then
        Dim branchLen As Long
        For branchLen = 4 To 1 Step -1
            Dim suffixLen As Long
            suffixLen = branchLen + 1
            If Len(result) > suffixLen Then
                Dim baseName As String
                Dim suffixText As String
                baseName = Left$(result, Len(result) - suffixLen)
                suffixText = Right$(result, suffixLen)
                If CompanyName_VisibleLength(baseName) >= 2 And CompanyName_IsBranchSuffix(suffixText) Then
                    CompanyName_RemoveTrailingBranchMarker = Trim$(baseName)
                    Exit Function
                End If
            End If
        Next branchLen
    End If

    CompanyName_RemoveTrailingBranchMarker = result
End Function

Private Function CompanyName_IsBranchSuffix(ByVal suffixText As String) As Boolean
    If Len(suffixText) < 2 Or Len(suffixText) > 5 Then Exit Function
    If Right$(suffixText, 1) <> "점" Then Exit Function

    Dim stem As String
    stem = Left$(suffixText, Len(suffixText) - 1)
    CompanyName_IsBranchSuffix = (CompanyName_VisibleLength(stem) >= 1 And CompanyName_VisibleLength(stem) <= 4)
End Function

Private Function CompanyName_VisibleLength(ByVal textValue As String) As Long
    Dim i As Long
    For i = 1 To Len(textValue)
        Dim ch As String
        ch = Mid$(textValue, i, 1)
        If CompanyName_IsNameCharacter(ch) And ch <> " " Then CompanyName_VisibleLength = CompanyName_VisibleLength + 1
    Next i
End Function

Private Function CompanyName_NormalizeCorpSymbol(ByVal textValue As String) As String
    Dim re As Object
    Set re = CompanyName_GetRegex("normalizeCorpSymbol", CompanyName_CorpMarkerPattern(False), True, True)
    textValue = re.Replace(textValue, "(주)")
    textValue = Replace(textValue, "㈜", "(주)")
    CompanyName_NormalizeCorpSymbol = textValue
End Function

Private Function CompanyName_ReplaceBusinessSymbols(ByVal textValue As String) As String
    Dim result As String
    result = CStr(textValue)

    result = Replace(result, "&", "앤")
    result = Replace(result, "＆", "앤")
    result = Replace(result, "+", "플러스")
    result = Replace(result, "＋", "플러스")

    Dim re As Object
    Set re = CompanyName_GetRegex("replaceBusinessCo", "(^|[^A-Za-z])co\.(?=$|[^A-Za-z])", True, True)
    result = re.Replace(result, "$1컴패니")

    Set re = CompanyName_GetRegex("replaceBusinessCoTrailing", "(Co|CO)\.$", True, False)
    result = re.Replace(result, "컴패니")

    CompanyName_ReplaceBusinessSymbols = result
End Function

Private Function CompanyName_RemoveSpecialChars(ByVal textValue As String) As String
    textValue = CompanyName_ReplaceBusinessSymbols(textValue)

    Dim result As String
    Dim i As Long
    For i = 1 To Len(textValue)
        Dim ch As String
        ch = Mid$(textValue, i, 1)
        If CompanyName_IsNameCharacter(ch) Then result = result & ch
    Next i
    CompanyName_RemoveSpecialChars = Trim$(result)
End Function

Private Function CompanyName_IsNameCharacter(ByVal ch As String) As Boolean
    Dim codeValue As Long
    codeValue = AscW(ch)
    If codeValue < 0 Then codeValue = codeValue + 65536

    CompanyName_IsNameCharacter = _
        ((codeValue >= 48 And codeValue <= 57) Or _
         (codeValue >= 65 And codeValue <= 90) Or _
         (codeValue >= 97 And codeValue <= 122) Or _
         (codeValue >= &HAC00& And codeValue <= &HD7A3&) Or _
         (codeValue >= &H1100& And codeValue <= &H11FF&) Or _
         (codeValue >= &H3130& And codeValue <= &H318F&) Or _
         (codeValue >= &H4E00& And codeValue <= &H9FFF&) Or _
         ch = " ")
End Function

Private Function CompanyName_MoveCorpMarker(ByVal textValue As String, ByVal moveToFront As Boolean) As String
    If Not CompanyName_HasCorpMarker(textValue) Then
        CompanyName_MoveCorpMarker = textValue
        Exit Function
    End If

    Dim baseName As String
    baseName = CompanyName_RemoveCorpMarkers(textValue)
    If moveToFront Then
        CompanyName_MoveCorpMarker = "(주)" & baseName
    Else
        CompanyName_MoveCorpMarker = baseName & "(주)"
    End If
End Function

Private Function CompanyName_RemoveBilingualDuplicates(ByVal textValue As String) As String
    Dim result As String
    result = CStr(textValue)

    Dim changed As Boolean
    Do
        changed = False

        Dim i As Long
        i = 1
        Do While i <= Len(result)
            Dim ch As String
            ch = Mid$(result, i, 1)

            If CompanyName_IsHangulLetter(ch) Then
                Dim koreanStart As Long, koreanEnd As Long
                koreanStart = i
                koreanEnd = CompanyName_ReadKoreanBlockEnd(result, koreanStart)

                Dim englishStart As Long
                englishStart = CompanyName_SkipBilingualSeparators(result, koreanEnd + 1)
                If englishStart <= Len(result) And CompanyName_IsAsciiLetterOrDigit(Mid$(result, englishStart, 1)) Then
                    Dim englishEnd As Long
                    englishEnd = CompanyName_ReadEnglishBlockEnd(result, englishStart)
                    If CompanyName_BilingualBlocksMatch(Mid$(result, koreanStart, koreanEnd - koreanStart + 1), _
                                                        Mid$(result, englishStart, englishEnd - englishStart + 1)) Then
                        result = Left$(result, koreanEnd) & Mid$(result, CompanyName_ReadTrailingBilingualSeparators(result, englishEnd) + 1)
                        changed = True
                        Exit Do
                    End If
                End If

                i = koreanEnd + 1
            ElseIf CompanyName_IsAsciiLetterOrDigit(ch) Then
                Dim engStart As Long, engEnd As Long
                engStart = i
                engEnd = CompanyName_ReadEnglishBlockEnd(result, engStart)

                Dim korStart As Long
                korStart = CompanyName_SkipBilingualSeparators(result, engEnd + 1)
                If korStart <= Len(result) And CompanyName_IsHangulLetter(Mid$(result, korStart, 1)) Then
                    Dim korEnd As Long
                    korEnd = CompanyName_ReadKoreanBlockEnd(result, korStart)
                    If CompanyName_BilingualBlocksMatch(Mid$(result, korStart, korEnd - korStart + 1), _
                                                        Mid$(result, engStart, engEnd - engStart + 1)) Then
                        result = Left$(result, engStart - 1) & Mid$(result, korStart)
                        changed = True
                        Exit Do
                    End If
                End If

                i = engEnd + 1
            Else
                i = i + 1
            End If
        Loop
    Loop While changed

    CompanyName_RemoveBilingualDuplicates = Trim$(result)
End Function

Private Function CompanyName_BilingualBlocksMatch(ByVal koreanBlock As String, ByVal englishBlock As String) As Boolean
    Dim koreanText As String
    Dim englishKoreanText As String
    koreanText = CompanyName_KoreanComparable(koreanBlock)
    englishKoreanText = CompanyName_EnglishBlockKoreanComparable(englishBlock)

    If Len(koreanText) < 2 Or Len(englishKoreanText) < 2 Then Exit Function
    CompanyName_BilingualBlocksMatch = (StrComp(koreanText, englishKoreanText, vbTextCompare) = 0)
End Function

Private Function CompanyName_KoreanComparable(ByVal textValue As String) As String
    Dim result As String
    Dim i As Long
    For i = 1 To Len(textValue)
        Dim ch As String
        ch = Mid$(textValue, i, 1)
        If CompanyName_IsHangulLetter(ch) Then result = result & ch
    Next i
    CompanyName_KoreanComparable = result
End Function

Private Function CompanyName_EnglishBlockKoreanComparable(ByVal textValue As String) As String
    Dim result As String
    Dim token As String
    Dim i As Long

    For i = 1 To Len(textValue)
        Dim ch As String
        ch = Mid$(textValue, i, 1)
        If CompanyName_IsAsciiLetter(ch) Then
            token = token & ch
        ElseIf CompanyName_IsAsciiDigit(ch) Then
            If Len(token) > 0 Then
                result = result & CompanyName_SpellAlphabetKorean(CompanyName_PronounceEnglishToken(token))
                token = ""
            End If
            result = result & CompanyName_DigitKorean(ch)
        ElseIf Len(token) > 0 Then
            result = result & CompanyName_SpellAlphabetKorean(CompanyName_PronounceEnglishToken(token))
            token = ""
        End If
    Next i

    If Len(token) > 0 Then result = result & CompanyName_SpellAlphabetKorean(CompanyName_PronounceEnglishToken(token))
    CompanyName_EnglishBlockKoreanComparable = CompanyName_KoreanComparable(result)
End Function

Private Function CompanyName_ReadKoreanBlockEnd(ByVal textValue As String, ByVal startPos As Long) As Long
    Dim pos As Long
    pos = startPos
    Do While pos <= Len(textValue)
        If CompanyName_IsHangulLetter(Mid$(textValue, pos, 1)) Then
            CompanyName_ReadKoreanBlockEnd = pos
            pos = pos + 1
        ElseIf CompanyName_IsBilingualSeparator(Mid$(textValue, pos, 1)) And _
               CompanyName_NextNonBilingualSeparatorPos(textValue, pos + 1) <= Len(textValue) And _
               CompanyName_IsHangulLetter(Mid$(textValue, CompanyName_NextNonBilingualSeparatorPos(textValue, pos + 1), 1)) Then
            pos = pos + 1
        Else
            Exit Do
        End If
    Loop
End Function

Private Function CompanyName_ReadEnglishBlockEnd(ByVal textValue As String, ByVal startPos As Long) As Long
    Dim pos As Long
    pos = startPos
    Do While pos <= Len(textValue)
        If CompanyName_IsAsciiLetterOrDigit(Mid$(textValue, pos, 1)) Then
            CompanyName_ReadEnglishBlockEnd = pos
            pos = pos + 1
        ElseIf CompanyName_IsBilingualSeparator(Mid$(textValue, pos, 1)) And _
               CompanyName_NextNonBilingualSeparatorPos(textValue, pos + 1) <= Len(textValue) And _
               CompanyName_IsAsciiLetterOrDigit(Mid$(textValue, CompanyName_NextNonBilingualSeparatorPos(textValue, pos + 1), 1)) Then
            pos = pos + 1
        Else
            Exit Do
        End If
    Loop
End Function

Private Function CompanyName_SkipBilingualSeparators(ByVal textValue As String, ByVal startPos As Long) As Long
    Dim pos As Long
    pos = startPos
    Do While pos <= Len(textValue) And CompanyName_IsBilingualSeparator(Mid$(textValue, pos, 1))
        pos = pos + 1
    Loop
    CompanyName_SkipBilingualSeparators = pos
End Function

Private Function CompanyName_NextNonBilingualSeparatorPos(ByVal textValue As String, ByVal startPos As Long) As Long
    CompanyName_NextNonBilingualSeparatorPos = CompanyName_SkipBilingualSeparators(textValue, startPos)
End Function

Private Function CompanyName_ReadTrailingBilingualSeparators(ByVal textValue As String, ByVal endPos As Long) As Long
    Dim pos As Long
    pos = endPos + 1
    Do While pos <= Len(textValue) And CompanyName_IsBilingualSeparator(Mid$(textValue, pos, 1))
        pos = pos + 1
    Loop
    CompanyName_ReadTrailingBilingualSeparators = pos - 1
End Function

Private Function CompanyName_IsBilingualSeparator(ByVal ch As String) As Boolean
    CompanyName_IsBilingualSeparator = (ch = " " Or ch = vbTab Or ch = "-" Or ch = "_" Or ch = "." Or _
                                       ch = "/" Or ch = "(" Or ch = ")" Or ch = "（" Or ch = "）")
End Function

Private Function CompanyName_IsHangulLetter(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    Dim codeValue As Long
    codeValue = AscW(ch)
    If codeValue < 0 Then codeValue = codeValue + 65536
    CompanyName_IsHangulLetter = ((codeValue >= &HAC00& And codeValue <= &HD7A3&) Or _
                                  (codeValue >= &H1100& And codeValue <= &H11FF&) Or _
                                  (codeValue >= &H3130& And codeValue <= &H318F&))
End Function

Private Function CompanyName_PronounceEnglishWords(ByVal textValue As String) As String
    Dim result As String
    Dim token As String
    Dim i As Long

    For i = 1 To Len(textValue)
        Dim ch As String
        ch = Mid$(textValue, i, 1)
        If CompanyName_IsAsciiLetter(ch) Then
            token = token & ch
        Else
            If Len(token) > 0 Then
                result = result & CompanyName_PronounceEnglishToken(token)
                token = ""
            End If
            result = result & ch
        End If
    Next i

    If Len(token) > 0 Then result = result & CompanyName_PronounceEnglishToken(token)
    CompanyName_PronounceEnglishWords = result
End Function

Private Function CompanyName_PronounceEnglishToken(ByVal tokenText As String) As String
    Static cache As Object
    If cache Is Nothing Then
        Set cache = CreateObject("Scripting.Dictionary")
        cache.CompareMode = vbBinaryCompare
    End If
    If cache.Exists(tokenText) Then
        CompanyName_PronounceEnglishToken = cache(tokenText)
        Exit Function
    End If

    Dim result As String
    If Not CompanyName_TryEnglishWordKorean(tokenText, result) Then
        ' Prefer a split that covers the whole token with dictionary words (AI+system).
        ' Otherwise convert only dictionary words of 4+ letters (KT+mobile) so short
        ' words do not break brand names apart (Samsung stays Samsung, not Sam+sun+g).
        If Not CompanyName_SegmentEnglishToken(tokenText, 2, True, result) Then
            If Not CompanyName_SegmentEnglishToken(tokenText, 4, False, result) Then result = tokenText
        End If
    End If

    If cache.Count > 50000 Then cache.RemoveAll
    cache.Add tokenText, result
    CompanyName_PronounceEnglishToken = result
End Function

Private Function CompanyName_SegmentEnglishToken(ByVal tokenText As String, ByVal minWordLen As Long, ByVal requireFullCover As Boolean, ByRef koreanOut As String) As Boolean
    Const MAX_WORD_LEN As Long = 32
    Dim n As Long
    n = Len(tokenText)
    If n < minWordLen Or n > 64 Then Exit Function

    Dim covered() As Long, pieces() As Long, prevPos() As Long, stepText() As String, reached() As Boolean
    ReDim covered(0 To n): ReDim pieces(0 To n): ReDim prevPos(0 To n): ReDim stepText(0 To n): ReDim reached(0 To n)
    reached(0) = True

    Dim i As Long, wordLen As Long, nextPos As Long, wordKorean As String
    For i = 0 To n - 1
        If reached(i) Then
            If Not requireFullCover Then
                CompanyName_SegmentRelax covered, pieces, prevPos, stepText, reached, i, i + 1, covered(i), pieces(i), Mid$(tokenText, i + 1, 1)
            End If
            For wordLen = minWordLen To MAX_WORD_LEN
                nextPos = i + wordLen
                If nextPos > n Then Exit For
                If CompanyName_TryEnglishWordKorean(Mid$(tokenText, i + 1, wordLen), wordKorean) Then
                    CompanyName_SegmentRelax covered, pieces, prevPos, stepText, reached, i, nextPos, covered(i) + wordLen, pieces(i) + 1, wordKorean
                End If
            Next wordLen
        End If
    Next i

    If Not reached(n) Then Exit Function
    If covered(n) = 0 Then Exit Function

    Dim result As String
    i = n
    Do While i > 0
        result = stepText(i) & result
        i = prevPos(i)
    Loop
    koreanOut = result
    CompanyName_SegmentEnglishToken = True
End Function

Private Sub CompanyName_SegmentRelax(ByRef covered() As Long, ByRef pieces() As Long, ByRef prevPos() As Long, ByRef stepText() As String, ByRef reached() As Boolean, _
                                     ByVal fromPos As Long, ByVal toPos As Long, ByVal newCovered As Long, ByVal newPieces As Long, ByVal textPart As String)
    If reached(toPos) Then
        If newCovered < covered(toPos) Then Exit Sub
        If newCovered = covered(toPos) And newPieces >= pieces(toPos) Then Exit Sub
    End If
    reached(toPos) = True
    covered(toPos) = newCovered
    pieces(toPos) = newPieces
    prevPos(toPos) = fromPos
    stepText(toPos) = textPart
End Sub

Private Function CompanyName_TryEnglishWordKorean(ByVal wordText As String, ByRef koreanOut As String) As Boolean
    koreanOut = CompanyName_EnglishWordKorean(wordText)
    CompanyName_TryEnglishWordKorean = (StrComp(koreanOut, wordText, vbBinaryCompare) <> 0)
End Function

Private Function CompanyName_IsAsciiLetter(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    Dim codeValue As Long
    codeValue = AscW(ch)
    CompanyName_IsAsciiLetter = ((codeValue >= 65 And codeValue <= 90) Or (codeValue >= 97 And codeValue <= 122))
End Function

Private Function CompanyName_IsAsciiDigit(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    Dim codeValue As Long
    codeValue = AscW(ch)
    CompanyName_IsAsciiDigit = (codeValue >= 48 And codeValue <= 57)
End Function

Private Function CompanyName_IsAsciiLetterOrDigit(ByVal ch As String) As Boolean
    CompanyName_IsAsciiLetterOrDigit = (CompanyName_IsAsciiLetter(ch) Or CompanyName_IsAsciiDigit(ch))
End Function

Private Function CompanyName_DigitKorean(ByVal ch As String) As String
    Select Case ch
        Case "0": CompanyName_DigitKorean = "제로"
        Case "1": CompanyName_DigitKorean = "원"
        Case "2": CompanyName_DigitKorean = "투"
        Case "3": CompanyName_DigitKorean = "쓰리"
        Case "4": CompanyName_DigitKorean = "포"
        Case "5": CompanyName_DigitKorean = "파이브"
        Case "6": CompanyName_DigitKorean = "식스"
        Case "7": CompanyName_DigitKorean = "세븐"
        Case "8": CompanyName_DigitKorean = "에이트"
        Case "9": CompanyName_DigitKorean = "나인"
        Case Else: CompanyName_DigitKorean = ch
    End Select
End Function

Private Function CompanyName_EnglishWordKorean(ByVal wordText As String) As String
    Dim dict As Object
    Dim key As String
    Set dict = CompanyName_LoanwordDictionary()
    key = LCase$(wordText)
    If dict.Exists(key) Then
        CompanyName_EnglishWordKorean = dict(key)
    Else
        CompanyName_EnglishWordKorean = wordText
    End If
End Function

' BEGIN LOANWORD DICTIONARY
' Entries: 5545. Generated by scripts\build_loanword_dictionary.ps1. Do not edit by hand.
' Sources: data\company_name_word_overrides.tsv, data\business_loanwords.tsv, data\krdict_english_loanwords.tsv.
Private Function CompanyName_LoanwordDictionary() As Object
    Static dict As Object
    If dict Is Nothing Then
        Set dict = CreateObject("Scripting.Dictionary")
        dict.CompareMode = vbBinaryCompare
        CompanyName_AddLoanwordPairs dict, CompanyName_LoanwordData01()
        CompanyName_AddLoanwordPairs dict, CompanyName_LoanwordData02()
        CompanyName_AddLoanwordPairs dict, CompanyName_LoanwordData03()
        CompanyName_AddLoanwordPairs dict, CompanyName_LoanwordData04()
        CompanyName_AddLoanwordPairs dict, CompanyName_LoanwordData05()
        CompanyName_AddLoanwordPairs dict, CompanyName_LoanwordData06()
    End If
    Set CompanyName_LoanwordDictionary = dict
End Function

Private Sub CompanyName_AddLoanwordPairs(ByVal dict As Object, ByVal packed As String)
    Dim pairs() As String
    Dim i As Long
    Dim sep As Long
    pairs = Split(packed, "|")
    For i = LBound(pairs) To UBound(pairs)
        sep = InStr(1, pairs(i), "=", vbBinaryCompare)
        If sep > 1 Then
            If Not dict.Exists(Left$(pairs(i), sep - 1)) Then dict.Add Left$(pairs(i), sep - 1), Mid$(pairs(i), sep + 1)
        End If
    Next i
End Sub

Private Function CompanyName_LoanwordData01() As String
    Dim s As String
    s = "aaron=아론|abacus=애버커스|abel=아벨|able=에이블|about=어바웃|above=어버브|absolute=앱솔루트|abundance=어번던스|acacia=아카시아|academia=아카데미아|academic=아카데믹|academies=아카데미스|academy=아카데미|accel=액셀|accelerator=액셀러레이터|accent=악센트|access=액세스|accessories=액세서리스|accessory=액세서리|"
    s = s & "accord=어코드|accordion=아코디언|account=어카운트|accountant=어카운턴트|accounting=어카운팅|accounts=어카운츠|accurate=애큐릿|ace=에이스|aces=에이시스|acetone=아세톤|ache=에이크|achieve=어치브|achievement=어치브먼트|acme=애크미|acorn=에이콘|acoustic=어쿠스틱|acoustics=어쿠스틱스|acquisition=애퀴지션|acre=에이커|"
    s = s & "acrobat=애크러뱃|across=어크로스|acrylic=아크릴|action=액션|active=액티브|activity=액티비티|actor=액터|actress=액트리스|actual=액추얼|actuary=액추어리|ad=애드|adam=아담|adapter=어댑터|adapters=어댑터스|adaptive=어댑티브|add=애드|addict=애딕트|adjust=어저스트|admin=어드민|administration=어드미니스트레이션|admiral=애드미럴|"
    s = s & "admire=어드마이어|adore=어도어|adrian=에이드리언|ads=애드|adult=어덜트|advance=어드밴스|advanced=어드밴스드|advantage=어드밴티지|advent=애드벤트|adventure=어드벤처|adventureland=어드벤처랜드|adventures=어드벤처스|advertising=애드버타이징|adviser=어드바이저|advisor=어드바이저|advisors=어드바이저스|advisory=어드바이저리|"
    s = s & "aerial=에어리얼|aero=에어로|aerobic=에어로빅|aerospace=에어로스페이스|aerotech=에어로테크|aesthetic=에스테틱|aesthetics=에스테틱스|affair=어페어|affiliate=어필리에이트|afghanistan=아프가니스탄|africa=아프리카|after=애프터|afterservice=애프터서비스|again=어게인|age=에이지|ageless=에이지리스|agencies=에이전시스|agency=에이전시|"
    s = s & "agenda=어젠다|agent=에이전트|agents=에이전츠|agile=애자일|aging=에이징|agri=애그리|agriculture=애그리컬처|agritech=애그리테크|agro=아그로|agrotech=아그로테크|ai=에이아이|aid=에이드|aids=에이즈|aim=에임|air=에어|airbag=에어백|aircon=에어컨|airconditioner=에어컨디셔너|airfryer=에어프라이어|airline=에어라인|airlines=에어라인스|"
    s = s & "airport=에어포트|airtech=에어테크|airways=에어웨이즈|airy=에어리|alan=앨런|alarm=알람|alarmtech=알람테크|alaska=알래스카|albania=알바니아|albert=앨버트|album=앨범|alchemy=알케미|alcohol=알코올|ale=에일|alert=얼러트|alex=알렉스|alexander=알렉산더|alfa=알파|algorithm=알고리즘|algorithms=알고리즘스|alibi=알리바이|"
    s = s & "alice=앨리스|alien=에일리언|alive=얼라이브|alkali=알칼리|all=올|allah=알라|allday=올데이|allen=앨런|alley=앨리|alliance=얼라이언스|allied=얼라이드|alligator=앨리게이터|allin=올인|alloy=얼로이|allstar=올스타|allure=얼루어|ally=앨라이|almanac=알마낙|almighty=올마이티|almond=아몬드|aloe=알로에|aloha=알로하|along=얼롱|"
    s = s & "alpha=알파|alphabet=알파벳|alpine=알파인|alternative=얼터너티브|altitude=알티튜드|alto=알토|aluminium=알루미늄|aluminum=알루미늄|alumni=알럼나이|amanda=아만다|amateur=아마추어|amazing=어메이징|amazon=아마존|ambassador=앰배서더|amber=앰버|ambient=앰비언트|ambition=앰비션|amble=앰블|ambulance=앰뷸런스|amelia=아멜리아|"
    s = s & "amen=아멘|amenity=어메니티|america=아메리카|americano=아메리카노|amigo=아미고|ammonia=암모니아|amoeba=아메바|amor=아모르|amore=아모레|amortization=어모타이제이션|amour=아무르|ample=앰플|amplifier=앰플리파이어|amsterdam=암스테르담|amusement=어뮤즈먼트|amy=에이미|analog=아날로그|analogue=아날로그|analysis=애널리시스|"
    s = s & "analyst=애널리스트|analytics=애널리틱스|analyzer=애널라이저|anatomy=아나토미|anchor=앵커|anchorage=앵커리지|ancient=에인션트|andante=안단테|andantino=안단티노|andes=안데스|andrew=앤드루|android=안드로이드|andromeda=안드로메다|andy=앤디|anew=어뉴|angel=엔젤|angela=안젤라|angelic=앤젤릭|angels=엔젤스|angle=앵글|"
    s = s & "angola=앙골라|angora=앙고라|anima=아니마|animal=애니멀|animals=애니멀스|animation=애니메이션|anime=아니메|anna=안나|anne=앤|annex=아넥스|annie=애니|announcer=아나운서|annuity=애뉴이티|answer=앤서|ant=앤트|antenna=안테나|anthem=앤섬|anthony=앤서니|anti=안티|antiaging=안티에이징|antique=앤티크|anvil=앤빌|"
    s = s & "anytime=애니타임|anywhere=애니웨어|apartment=아파트먼트|apartments=아파트먼츠|apex=에이펙스|api=에이피아이|apollo=아폴로|apollon=아폴론|app=앱|apparel=어패럴|appeal=어필|apple=애플|appliance=어플라이언스|appliances=어플라이언시스|application=애플리케이션|applied=어플라이드|apply=어플라이|approach=어프로치|apps=앱스|"
    s = s & "apricot=애프리콧|apron=에이프런|aqua=아쿠아|aquamarine=아쿠아마린|aquapark=아쿠아파크|aquarium=아쿠아리움|aquatech=아쿠아테크|aqueous=아퀴어스|arab=아랍|arabemirates=아랍에미리트|arc=아크|arcade=아케이드|arch=아치|archery=아처리|architect=아키텍트|architects=아키텍츠|architecture=아키텍처|archive=아카이브|arctic=아크틱|"
    s = s & "arduino=아두이노|area=에어리어|arena=아레나|areum=아름|argentina=아르헨티나|aria=아리아|arizona=애리조나|ark=아크|armor=아머|aroma=아로마|arrange=어레인지|array=어레이|arrival=어라이벌|arrow=애로|arrows=애로스|art=아트|arte=아르테|artemis=아르테미스|arthall=아트홀|arthur=아서|artificial=아티피셜|artisan=아티장|"
    s = s & "artist=아티스트|artistry=아티스트리|arts=아트|arttech=아트테크|artwork=아트워크|ascend=어센드|ascent=어센트|ashley=애슐리|asia=아시아|asian=아시안|asiana=아시아나|aspect=애스펙트|asphalt=아스팔트|aspire=어스파이어|aspirin=아스피린|assembly=어셈블리|asset=애셋|assets=애셋|assistant=어시스턴트|associate=어소시에이트|"
    s = s & "associates=어소시에이츠|association=어소시에이션|assurance=어슈어런스|aster=애스터|astra=아스트라|astro=아스트로|atelier=아틀리에|athena=아테나|athens=아테네|athlete=애슬리트|athletic=애슬레틱|athletics=애슬레틱스|atlanta=애틀랜타|atlantic=애틀랜틱|atlantis=아틀란티스|atlas=아틀라스|atm=에이티엠|atmosphere=애트머스피어|"
    s = s & "atom=아톰|atomic=아토믹|attack=어택|attic=애틱|attitude=애티튜드|attorney=어토니|attorneys=어토니스|auckland=오클랜드|auction=옥션|audio=오디오|audit=오딧|audition=오디션|auditor=오디터|audrey=오드리|augmented=오그멘티드|aura=아우라|aurora=오로라|austin=오스틴|australia=오스트레일리아|austria=오스트리아|auth=오스|"
    s = s & "authority=오소리티|auto=오토|autocar=오토카|automate=오토메이트|automation=오토메이션|automotive=오토모티브|autonics=오토닉스|autoparts=오토파츠|autos=오토스|autotech=오토테크|autoworks=오토웍스|autumn=어텀|autumnal=오텀널|avant=아방|avatar=아바타|avenger=어벤저|avenue=애비뉴|avenues=애비뉴스|aviation=에이비에이션|"
    s = s & "avocado=아보카도|awake=어웨이크|award=어워드|awards=어워즈|awesome=어썸|axe=액스|axis=액시스|axle=액슬|azure=애저|babies=베이비스|baby=베이비|babysitter=베이비시터|back=백|backbone=백본|backend=백엔드|backpack=백팩|backpacker=백패커|backup=백업|backyard=백야드|bacon=베이컨|bacteria=박테리아|badge=배지|"
    s = s & "badminton=배드민턴|bag=백|bagel=베이글|bags=백스|baguette=바게트|bahrain=바레인|bake=베이크|bakehouse=베이크하우스|baker=베이커|bakers=베이커스|bakery=베이커리|bakeshop=베이크숍|baking=베이킹|bakingpowder=베이킹파우더|balance=밸런스|balancer=밸런서|balcony=발코니|bald=볼드|bali=발리|ball=볼|ballad=발라드|"
    s = s & "ballerina=발레리나|ballet=발레|ballon=벌룬|balloon=벌룬|ballroom=볼룸|balm=밤|baltic=발틱|bambi=밤비|bamboo=뱀부|banana=바나나|band=밴드|bandit=밴딧|bands=밴즈|bandwidth=밴드위스|bang=뱅|bangkok=방콕|bangladesh=방글라데시|bank=뱅크|banker=뱅커|bankers=뱅커스|banking=뱅킹|banks=뱅크스|banner=배너|"
    s = s & "banquet=뱅킷|bar=바|barbara=바바라|barbecue=바비큐|barbell=바벨|barcelona=바르셀로나|barcode=바코드|bargain=바겐|bargainsale=바겐세일|barista=바리스타|baritone=바리톤|barley=발리|barn=반|barometer=바로미터|baron=배런|baroque=바로크|barracks=배럭스|barrel=배럴|barricade=바리케이드|barrister=배리스터|bars=바스|"
    s = s & "bartender=바텐더|base=베이스|baseball=베이스볼|basic=베이직|basics=베이직스|basil=바질|basis=베이시스|basket=바스켓|basketball=바스켓볼|bass=베이스|bassoon=바순|bat=배트|bath=배스|bathroom=배스룸|baton=배턴|batteries=배터리스|battery=배터리|battle=배틀|bavaria=바바리아|bay=베이|bazaar=바자|bboy=비보이|bbq=비비큐|"
    s = s & "beach=비치|beacon=비컨|beacons=비컨스|beads=비즈|beaker=비커|beam=빔|bean=빈|beanie=비니|beans=빈스|bear=베어|bearer=베어러|bearing=베어링|bearings=베어링스|bears=베어스|beat=비트|beats=비츠|beauties=뷰티스|beautiful=뷰티풀|beauty=뷰티|beaver=비버|become=비컴|bed=베드|bedding=베딩|bedrock=베드록|"
    s = s & "bedroom=베드룸|beds=베즈|bee=비|beef=비프|beefsteak=비프스테이크|beehive=비하이브|beer=비어|bees=비즈|beige=베이지|beijing=베이징|belgium=벨기에|bell=벨|bella=벨라|bells=벨스|below=빌로|belt=벨트|ben=벤|bench=벤치|benchmark=벤치마크|benchmarking=벤치마킹|bene=베네|benefit=베네핏|benjamin=벤저민|berlin=베를린|"
    s = s & "berries=베리스|berry=베리|best=베스트|bestbuy=베스트바이|bestfriend=베스트프렌드|bestone=베스트원|bestseller=베스트셀러|beta=베타|betty=베티|beverly=베벌리|beyond=비욘드|bhutan=부탄|bible=바이블|bicycle=바이시클|bid=비드|bidet=비데|biennale=비엔날레|big=빅|bigbang=빅뱅|bigdata=빅데이터|bike=바이크|bikes=바이크스|"
    s = s & "bikini=비키니|bill=빌|billboard=빌보드|billiards=빌리어드|billing=빌링|billion=빌리언|billy=빌리|binary=바이너리|binder=바인더|bingo=빙고|bio=바이오|bioenergy=바이오에너지|biofuel=바이오퓨얼|biogen=바이오젠|biologics=바이오로직스|biology=바이올로지|biome=바이옴|biomedical=바이오메디컬|bionics=바이오닉스|"
    s = s & "biopharma=바이오파마|bioscience=바이오사이언스|biosciences=바이오사이언시스|biotec=바이오텍|biotech=바이오텍|birch=버치|bird=버드|birds=버즈|biscuit=비스킷|bison=바이슨|bistro=비스트로|bit=비트|bitcoin=비트코인|bites=바이츠|bitgoeul=빛고을|bits=비츠|bitter=비터|biz=비즈|black=블랙|blackbox=블랙박스|blackhole=블랙홀|"
    s = s & "blacklist=블랙리스트|blade=블레이드|blanket=블랭킷|blast=블래스트|blaze=블레이즈|blend=블렌드|bless=블레스|blessing=블레싱|blind=블라인드|blinds=블라인즈|blink=블링크|bliss=블리스|blitz=블리츠|block=블록|blockbuster=블록버스터|blockchain=블록체인|blocks=블록|blog=블로그|blogger=블로거|bloom=블룸|blooming=블루밍|"
    s = s & "blossom=블라섬|blouse=블라우스|blow=블로|blue=블루|blueberry=블루베리|bluecollar=블루칼라|blueprint=블루프린트|blues=블루스|bluesky=블루스카이|bluetech=블루테크|bluetooth=블루투스|bmw=비엠더블유|board=보드|boardgame=보드게임|boarding=보딩|boat=보트|bob=밥|boba=보바|bobby=바비|body=바디|bodybuilding=보디빌딩|"
    s = s & "bodyguard=보디가드|bodywash=보디워시|boiler=보일러|bold=볼드|bolero=볼레로|bolivia=볼리비아|bolt=볼트|bolts=볼츠|bonbon=봉봉|bond=본드|bonds=본즈|bonfire=본파이어|bonita=보니타|bonjour=봉주르|bonus=보너스|book=북|booking=부킹|bookmark=북마크|books=북스|bookshelf=북셸프|bookstore=북스토어|boom=붐|"
    s = s & "boomerang=부메랑|boost=부스트|booster=부스터|boot=부트|booth=부스|booting=부팅|boots=부츠|born=본|boss=보스|boston=보스턴|bot=봇|bots=봇스|bottle=보틀|boulder=볼더|boulevard=불러바드|bounce=바운스|bound=바운드|boundary=바운더리|bouquet=부케|bourgeois=부르주아|boutique=부티크|bow=보우|bowl=볼|bowling=볼링|"
    s = s & "box=박스|boxes=박시스|boxing=복싱|boy=보이|boycott=보이콧|boys=보이즈|bra=브라|brain=브레인|brains=브레인스|brainstorm=브레인스톰|brake=브레이크|bran=브랜|branch=브랜치|brand=브랜드|branding=브랜딩|brands=브랜즈|brandy=브랜디|brave=브레이브|bravo=브라보|brazil=브라질|bread=브레드|break=브레이크|breakfast=브렉퍼스트|"
    s = s & "breakthrough=브레이크스루|breeze=브리즈|brew=브루|brewers=브루어스|brewery=브루어리|brewing=브루잉|brian=브라이언|brick=브릭|bricks=브릭스|bridal=브라이덜|bride=브라이드|bridge=브릿지|bridges=브릿지스|briefing=브리핑|bright=브라이트|brightness=브라이트니스|brilliance=브릴리언스|brilliant=브릴리언트|bring=브링|"
    s = s & "brisk=브리스크|bristol=브리스틀|britain=브리튼|british=브리티시|bro=브로|broad=브로드|broadband=브로드밴드|broadcast=브로드캐스트|broadcaster=브로드캐스터|broadcasting=브로드캐스팅|broadway=브로드웨이|broccoli=브로콜리|brochure=브로슈어|broker=브로커|brokerage=브로커리지|brokers=브로커스|bronze=브론즈|brooch=브로치|"
    s = s & "brooklyn=브루클린|brother=브라더|brothers=브라더스|brown=브라운|brownie=브라우니|browser=브라우저|bruce=브루스|brunch=브런치|brush=브러시|brussels=브뤼셀|bubble=버블|bubbles=버블스|buckle=버클|bud=버드|budapest=부다페스트|buddy=버디|budget=버짓|buffalo=버펄로|buffet=뷔페|bug=버그|build=빌드|builder=빌더|"
    s = s & "builders=빌더스|building=빌딩|builds=빌즈|builtin=빌트인|bulb=벌브|bulgaria=불가리아|bull=불|bulldog=불도그|bulldozer=불도저|bulletin=불리틴|bulls=불스|bumper=범퍼|bundle=번들|bungalow=방갈로|bungee=번지|bungeejump=번지점프|bunker=벙커|bunny=버니|bunt=번트|bureau=뷰로|burger=버거|burgers=버거스|"
    s = s & "burgundy=버건디|burn=번|burner=버너|burst=버스트|bus=버스|busan=부산|business=비즈니스|butanegas=부탄가스|butcher=부처|butler=버틀러|butter=버터|butterfly=버터플라이|button=버튼|buyer=바이어|buying=바잉|buzz=버즈|buzzer=버저|bypass=바이패스|byte=바이트|bytes=바이츠|cab=캡|cabaret=카바레|cabin=캐빈|"
    s = s & "cabinet=캐비닛|cable=케이블|cablecar=케이블카|cables=케이블스|cacao=카카오|cactus=캑터스|cad=캐드|cadet=카데트|caesar=시저|cafe=카페|cafeteria=카페테리아|caffeine=카페인|cake=케이크|cakes=케이크스|calcium=칼슘|calendar=캘린더|caliber=캘리버|california=캘리포니아|call=콜|callcenter=콜센터|callgirl=콜걸|"
    s = s & "calltaxi=콜택시|calm=캄|calorie=칼로리|cambodia=캄보디아|cambridge=케임브리지|camel=캐멀|camellia=카멜리아|camera=카메라|cameras=카메라스|cameroon=카메룬|camisole=캐미솔|camp=캠프|campaign=캠페인|camper=캠퍼|campfire=캠프파이어|camping=캠핑|campsite=캠프사이트|campus=캠퍼스|can=캔|canada=캐나다|canberra=캔버라|"
    s = s & "cancun=칸쿤|candle=캔들|candlelight=캔들라이트|candy=캔디|canoe=카누|canopy=캐노피|canteen=캔틴|canvas=캔버스|canyon=캐니언|cap=캡|capacity=캐퍼시티|cape=케이프|capetown=케이프타운|capital=캐피탈|capitalist=캐피털리스트|capitals=캐피탈스|capitol=캐피톨|cappuccino=카푸치노|caps=캡스|capsule=캡슐|captain=캡틴|"
    s = s & "capture=캡처|car=카|caramel=캐러멜|carat=캐럿|caravan=캐러밴|carbon=카본|carcare=카케어|card=카드|cardigan=카디건|cardinal=카디널|cardio=카디오|cards=카즈|care=케어|career=커리어|careers=커리어스|cargo=카고|caribbean=캐리비안|carl=칼|carnation=카네이션|carnival=카니발|caro=카로|carol=캐럴|carolina=캐롤라이나|"
    s = s & "caroline=캐롤라인|carousel=캐러셀|carpenter=카펜터|carpentry=카펜트리|carpet=카펫|carphone=카폰|carpool=카풀|carracer=카레이서|carrier=캐리어|carrot=캐럿|carry=캐리|cars=카스|cart=카트|cartoon=카툰|cartridge=카트리지|carwash=카워시|casa=카사|cascade=캐스케이드|case=케이스|cash=캐시|cashback=캐시백|"
    s = s & "cashflow=캐시플로|cashier=캐셔|casino=카지노|cassette=카세트|cassettetape=카세트테이프|cast=캐스트|castanets=캐스터네츠|caster=캐스터|casting=캐스팅|castle=캐슬|casual=캐주얼|cat=캣|catalog=카탈로그|catalyst=카탈리스트|catch=캐치|catering=케이터링|catharsis=카타르시스|catherine=캐서린|catholic=가톨릭|cats=캣츠|"
    s = s & "catwalk=캣워크|cave=케이브|cd=시디|cdplayer=시디플레이어|cdrom=시디롬|cecilia=세실리아|cedar=시더|celeb=셀럽|celebration=셀러브레이션|celebrity=셀러브리티|celery=셀러리|celestial=셀레스티얼|cell=셀|cellar=셀러|cellist=첼리스트|cello=첼로|cellophane=셀로판|cells=셀스|cement=시멘트|cent=센트|center=센터|centers=센터스|"
    s = s & "centimeter=센티미터|central=센트럴|centre=센터|centum=센텀|century=센추리|ceramic=세라믹|ceramics=세라믹스|cereal=시리얼|certain=서튼|certificate=서티피케이트|certified=서티파이드|chain=체인|chair=체어|chairlift=체어리프트|chairman=체어맨|chairs=체어스|challenge=챌린지|chamber=챔버|chameleon=카멜레온|champ=챔프|"
    s = s & "champagne=샴페인|champion=챔피언|champions=챔피언스|champs=챔프스|chance=찬스|chandelier=샹들리에|change=체인지|changwon=창원|channel=채널|channels=채널스|chanson=샹송|chaos=카오스|chapel=채플|chapter=챕터|character=캐릭터|charcoal=차콜|charger=차저|charging=차징|charisma=카리스마|charles=찰스|"
    s = s & "charlie=찰리|charlotte=샬럿|charm=참|charming=차밍|chart=차트|charter=차터|chat=챗|chatbot=챗봇|chauvinism=쇼비니즘|check=체크|checkcard=체크카드|checkin=체크인|checkout=체크아웃|checkpoint=체크포인트|cheer=치어|cheerleader=치어리더|cheers=치어스|cheese=치즈|cheesecake=치즈케이크|cheetah=치타|chef=셰프|"
    s = s & "chefs=셰프스|chelsea=첼시|chem=켐|chemi=케미"
    CompanyName_LoanwordData01 = s
End Function

Private Function CompanyName_LoanwordData02() As String
    Dim s As String
    s = "chemical=케미컬|chemicals=케미컬|chemist=케미스트|chemistry=케미스트리|chemix=케믹스|chemtec=켐텍|chemtech=켐텍|cheque=체크|cherish=체리시|cherry=체리|chess=체스|chestnut=체스트넛|chic=시크|chicago=시카고|chicken=치킨|chief=치프|child=차일드|children=칠드런|chile=칠레|chili=칠리|chill=칠|chimney=침니|"
    s = s & "chimpanzee=침팬지|china=차이나|chip=칩|chips=칩스|chipset=칩셋|chloe=클로이|chlorella=클로렐라|choco=초코|chocolate=초콜릿|chocolatier=쇼콜라티에|choice=초이스|choir=콰이어|cholera=콜레라|cholesterol=콜레스테롤|chorus=코러스|chris=크리스|christian=크리스천|christina=크리스티나|christine=크리스틴|"
    s = s & "christmas=크리스마스|christmascarol=크리스마스캐럴|christmaseve=크리스마스이브|christmastree=크리스마스트리|christopher=크리스토퍼|chronicle=크로니클|chungbuk=충북|chungnam=충남|ciao=차오|cider=사이다|cigar=시가|cinderella=신데렐라|cine=시네|cinema=시네마|cinemas=시네마스|cinematic=시네마틱|cinnamon=시나몬|"
    s = s & "circle=서클|circuit=서킷|circuitry=서킷트리|circuits=서킷츠|circus=서커스|citadel=시타델|cities=시티스|citizen=시티즌|citizens=시티즌스|citrus=시트러스|city=시티|civic=시빅|civil=시빌|claim=클레임|claire=클레어|clan=클랜|clap=클랩|clara=클라라|clarinet=클라리넷|class=클래스|classes=클래시스|classic=클래식|"
    s = s & "classical=클래시컬|classroom=클래스룸|classy=클래시|clay=클레이|clean=클린|cleaner=클리너|cleaning=클리닝|cleanser=클렌저|clear=클리어|clearance=클리어런스|cleo=클레오|clever=클레버|click=클릭|client=클라이언트|clients=클라이언츠|cliff=클리프|climb=클라임|climbing=클라이밍|clinic=클리닉|clinical=클리니컬|"
    s = s & "clinics=클리닉스|clip=클립|clipper=클리퍼|clique=클리크|clock=클록|close=클로즈|closet=클로젯|closeup=클로즈업|cloth=클로스|clothes=클로스|clothing=클로딩|cloud=클라우드|clouds=클라우즈|cloudy=클라우디|clover=클로버|club=클럽|clubhouse=클럽하우스|cluster=클러스터|clutch=클러치|coach=코치|coaching=코칭|coast=코스트|"
    s = s & "coastal=코스탈|coaster=코스터|coastline=코스트라인|coat=코트|coating=코팅|coatings=코팅스|cobalt=코발트|cobra=코브라|cocaine=코카인|cockpit=콕핏|cocktail=칵테일|cocoa=코코아|coconut=코코넛|code=코드|codes=코즈|codex=코덱스|coding=코딩|coffee=커피|coffeebean=커피빈|coffeehouse=커피하우스|coffeepot=커피포트|"
    s = s & "coffees=커피스|coffeeshop=커피숍|cognitive=코그니티브|coin=코인|coinbase=코인베이스|coins=코인스|cola=콜라|cold=콜드|coldcream=콜드크림|collaboration=콜라보레이션|collagen=콜라겐|collar=칼라|collateral=콜래터럴|collection=컬렉션|collective=컬렉티브|collector=컬렉터|college=칼리지|colombia=콜롬비아|"
    s = s & "colonial=콜로니얼|colony=콜로니|color=컬러|colorado=콜로라도|colorful=컬러풀|colors=컬러스|colosseum=콜로세움|colour=컬러|columbia=컬럼비아|columbus=콜럼버스|column=칼럼|columnist=칼럼니스트|com=컴|combo=콤보|comeback=컴백|comedian=코미디언|comedy=코미디|comet=코멧|comfort=컴포트|comforter=컴포터|comic=코믹|"
    s = s & "comics=코믹스|comm=컴|command=커맨드|commander=커맨더|comment=코멘트|commerce=커머스|commercial=커머셜|commission=커미션|committee=커미티|commodity=커머디티|common=커먼|commons=커먼즈|comms=컴스|communication=커뮤니케이션|communications=커뮤니케이션|community=커뮤니티|compact=콤팩트|companies=컴퍼니스|"
    s = s & "companion=컴패니언|company=컴퍼니|compass=컴퍼스|competition=컴피티션|complete=컴플리트|complex=콤플렉스|compliance=컴플라이언스|component=컴포넌트|components=컴포넌츠|composer=컴포저|compound=컴파운드|compressor=컴프레서|computer=컴퓨터|computergame=컴퓨터게임|computers=컴퓨터스|computervirus=컴퓨터바이러스|"
    s = s & "computing=컴퓨팅|comtech=컴테크|concept=콘셉트|concepts=콘셉츠|concert=콘서트|concierge=컨시어지|concord=콩코드|concours=콩쿠르|concrete=콘크리트|condition=컨디션|condo=콘도|condom=콘돔|condominium=콘도미니엄|condor=콘도르|conductor=컨덕터|cone=콘|conference=콘퍼런스|confidence=컨피던스|connect=커넥트|"
    s = s & "connected=커넥티드|connection=커넥션|connectivity=커넥티비티|connector=커넥터|connectors=커넥터스|conquest=컨퀘스트|conservatory=컨서버토리|console=콘솔|consortium=컨소시엄|constellation=컨스텔레이션|construction=컨스트럭션|consult=컨설트|consultancy=컨설턴시|consultant=컨설턴트|consultants=컨설턴츠|"
    s = s & "consulting=컨설팅|consumer=컨슈머|contact=콘택트|contactlens=콘택트렌즈|container=컨테이너|conte=콩트|content=콘텐츠|contents=콘텐츠|contest=콘테스트|continental=콘티넨탈|contour=컨투어|contrabass=콘트라베이스|contract=컨트랙트|contractor=컨트랙터|control=컨트롤|controller=컨트롤러|controls=컨트롤스|"
    s = s & "convenience=컨비니언스|converter=컨버터|conveyor=컨베이어|cook=쿡|cookbook=쿡북|cookie=쿠키|cookies=쿠키스|cooking=쿠킹|cookware=쿡웨어|cool=쿨|cooler=쿨러|coop=코업|cooperation=코퍼레이션|cooperative=코퍼러티브|copenhagen=코펜하겐|copper=코퍼|copy=카피|copyright=카피라이트|copywriter=카피라이터|coral=코랄|"
    s = s & "core=코어|corea=코리아|coreana=코리아나|cork=코르크|corn=콘|corner=코너|cornerstone=코너스톤|corona=코로나|corp=코프|corporate=코퍼레이트|corporation=코퍼레이션|cosmetic=코스메틱|cosmetics=코스메틱스|cosmic=코스믹|cosmo=코스모|cosmos=코스모스|cost=코스트|cottage=코티지|cotton=코튼|couch=카우치|council=카운슬|"
    s = s & "counsel=카운슬|counseling=카운슬링|counselor=카운슬러|countdown=카운트다운|counter=카운터|country=컨트리|countryside=컨트리사이드|county=카운티|coupe=쿠페|couple=커플|coupon=쿠폰|courage=커리지|courier=쿠리어|course=코스|court=코트|couture=쿠튀르|covenant=커버넌트|cover=커버|cowboy=카우보이|cozy=코지|crab=크랩|"
    s = s & "cracker=크래커|cradle=크레이들|craft=크래프트|crafter=크래프터|crafts=크래프츠|craftsman=크래프츠맨|craftworks=크래프트웍스|crafty=크래프티|crane=크레인|cranes=크레인스|crayon=크레용|crazy=크레이지|cream=크림|creamery=크리머리|creamy=크리미|create=크리에이트|creation=크리에이션|creations=크리에이션스|creative=크리에이티브|"
    s = s & "creator=크리에이터|creators=크리에이터스|credential=크리덴셜|credit=크레딧|creditcard=크레디트카드|credits=크레딧츠|creek=크리크|crepe=크레페|crescent=크레센트|crest=크레스트|crew=크루|crimson=크림슨|crispy=크리스피|croatia=크로아티아|croissant=크루아상|cross=크로스|crossfit=크로스핏|crossing=크로싱|crossroad=크로스로드|"
    s = s & "crossroads=크로스로즈|crow=크로우|crowd=크라우드|crown=크라운|cruise=크루즈|cruises=크루즈스|crusader=크루세이더|crush=크러시|crypto=크립토|crystal=크리스털|crystalline=크리스탈린|crystals=크리스털스|ct=시티|cuba=쿠바|cube=큐브|cuddle=커들|cuisine=퀴진|culture=컬처|cuore=쿠오레|cup=컵|cupcake=컵케이크|cupid=큐피드|"
    s = s & "cups=컵스|curator=큐레이터|cure=큐어|curling=컬링|currency=커런시|curriculum=커리큘럼|curry=카레|cursor=커서|curtain=커튼|curtains=커튼스|curve=커브|cushion=쿠션|cushions=쿠션스|custom=커스텀|customer=커스터머|customs=커스텀스|cut=컷|cute=큐트|cutlet=커틀릿|cutter=커터|cutting=커팅|cyan=시안|cyber=사이버|"
    s = s & "cybersecurity=사이버시큐리티|cybertech=사이버테크|cyberterror=사이버테러|cycle=사이클|cycling=사이클링|cypress=사이프러스|daegu=대구|daejeon=대전|daily=데일리|dairy=데어리|daisy=데이지|dallas=댈러스|dam=댐|dance=댄스|dancer=댄서|dancing=댄싱|dandelion=댄딜라이언|danger=데인저|daniel=다니엘|dark=다크|"
    s = s & "darkcircle=다크서클|darkhorse=다크호스|darts=다츠|dasarang=다사랑|dash=대시|dashboard=대시보드|data=데이터|database=데이터베이스|datacenter=데이터센터|datatech=데이터테크|dataware=데이터웨어|date=데이트|david=데이비드|dawn=던|day=데이|daybreak=데이브레이크|daylight=데이라이트|days=데이즈|dazzle=대즐|deadline=데드라인|"
    s = s & "deal=딜|dealer=딜러|dealers=딜러스|dealership=딜러십|dear=디어|debate=디베이트|debt=뎁트|debug=디버그|debut=데뷔|deca=데카|decibel=데시벨|deciliter=데시리터|decision=디시전|deck=데크|deco=데코|decor=데코|decoration=데코레이션|deep=딥|deeplearning=딥러닝|deer=디어|defender=디펜더|defense=디펜스|deli=델리|"
    s = s & "delicious=딜리셔스|delight=딜라이트|delivery=딜리버리|delta=델타|deluxe=디럭스|demand=디맨드|demo=데모|democracy=데모크라시|den=덴|denim=데님|denmark=덴마크|dennis=데니스|dent=덴트|dental=덴탈|dentist=덴티스트|denver=덴버|department=디파트먼트|deploy=디플로이|deposit=디파짓|depot=디포|derivative=데리버티브|"
    s = s & "derma=더마|dermatology=더마톨로지|desert=데저트|design=디자인|designer=디자이너|designers=디자이너스|designhouse=디자인하우스|designlab=디자인랩|designs=디자인스|desk=데스크|desktop=데스크톱|desktopcomputer=데스크톱컴퓨터|dessert=디저트|desserts=디저츠|destination=데스티네이션|destiny=데스티니|detailing=디테일링|"
    s = s & "detective=디텍티브|detector=디텍터|detroit=디트로이트|dev=데브|develop=디벨로퍼|developer=디벨로퍼|developers=디벨로퍼|development=디벨롭먼트|developments=디벨롭먼츠|device=디바이스|devices=디바이시스|dew=듀|diagnosis=다이아그노시스|diagnostics=다이아그노스틱스|dial=다이얼|diamante=디아만테|diamond=다이아몬드|"
    s = s & "diamonds=다이아몬즈|diamondtech=다이아몬드테크|diana=다이애나|diary=다이어리|dice=다이스|die=다이|diesel=디젤|diet=다이어트|digest=다이제스트|digital=디지털|digitalcamera=디지털카메라|digitalization=디지털라이제이션|dignity=디그니티|dilemma=딜레마|dimension=디멘션|diner=다이너|dining=다이닝|dinner=디너|dino=디노|"
    s = s & "dinosaur=다이노소어|dinosaurs=다이노소어스|diode=다이오드|diploma=디플로마|diplomat=디플로맷|direct=다이렉트|director=디렉터|directors=디렉터스|disco=디스코|discount=디스카운트|discover=디스커버|discovery=디스커버리|dish=디시|disk=디스크|diskdrive=디스크드라이브|diskette=디스켓|dispenser=디스펜서|display=디스플레이|"
    s = s & "distribution=디스트리뷰션|distributor=디스트리뷰터|dive=다이브|diversity=다이버시티|dividend=디비던드|divine=디바인|diving=다이빙|division=디비전|diy=디아이와이|dj=디제이|dna=디엔에이|do=도|dock=독|doctor=닥터|doctorate=닥토레이트|doctors=닥터스|documentary=다큐멘터리|dog=도그|doggy=도기|dogma=도그마|dogs=도그스|"
    s = s & "dolce=돌체|doll=돌|dollar=달러|dolphin=돌핀|dolphins=돌핀스|dom=돔|domain=도메인|dome=돔|domestic=도메스틱|dominion=도미니언|domino=도미노|domo=도모|domus=도무스|donut=도넛|donuts=도넛츠|door=도어|doors=도어스|doorway=도어웨이|dorothy=도로시|dot=닷|dots=닷츠|double=더블|doublebass=더블베이스|doughnut=도넛|"
    s = s & "dove=도브|down=다운|downhill=다운힐|download=다운로드|downtown=다운타운|dracula=드라큘라|draft=드래프트|dragon=드래곤|dragonfly=드래곤플라이|dragons=드래곤스|drama=드라마|draw=드로|drawing=드로잉|dream=드림|dreamer=드리머|dreamers=드리머스|dreamland=드림랜드|dreams=드림스|dreamtech=드림테크|dress=드레스|dresser=드레서|"
    s = s & "dresses=드레시스|dressing=드레싱|drill=드릴|drilling=드릴링|drink=드링크|drinker=드링커|drinks=드링크스|drive=드라이브|driver=드라이버|driving=드라이빙|drizzle=드리즐|drone=드론|drones=드론스|drop=드롭|drug=드러그|drugs=드러그스|drum=드럼|dry=드라이|drycleaning=드라이클리닝|dryer=드라이어|dsp=디에스피|dual=듀얼|"
    s = s & "dubai=두바이|dubbing=더빙|dublin=더블린|duck=덕|duct=덕트|duet=듀엣|dumping=덤핑|dumpling=덤플링|dumptruck=덤프트럭|duo=듀오|dusk=더스크|dust=더스트|dutch=더치|duty=듀티|dvd=디브이디|dyna=다이나|dynamic=다이내믹|dynamics=다이내믹스|dynamite=다이너마이트|dynamix=다이나믹스|dynamo=다이너모|dynasty=다이너스티|"
    s = s & "dynatech=다이나테크|eagle=이글|eagles=이글스|early=얼리|earphone=이어폰|earth=어스|earthquake=어스퀘이크|east=이스트|eastern=이스턴|easy=이지|eatery=이터리|eats=이츠|echo=에코|eclipse=이클립스|eco=에코|ecoland=에코랜드|ecolife=에코라이프|ecology=이콜로지|ecommerce=이커머스|economic=이코노믹|economics=이코노믹스|"
    s = s & "economy=이코노미|ecotech=에코테크|ecuador=에콰도르|eden=에덴|edge=엣지|edinburgh=에든버러|edition=에디션|editor=에디터|editorial=에디토리얼|edu=에듀|education=에듀|educational=에듀케이셔널|eduhub=에듀허브|edutech=에듀테크|edward=에드워드|effect=이펙트|efficiency=이피션시|egg=에그|egoism=에고이즘|egypt=이집트|"
    s = s & "eight=에이트|elec=일렉|elect=일렉트|electric=일렉트릭|electrics=일렉트릭스|electricvehicle=일렉트릭비히클|electro=일렉트로|electron=일렉트론|electronic=일렉트로닉|electronica=일렉트로니카|electronics=일렉트로닉스|elegance=엘레건스|elegant=엘레강스|element=엘리먼트|elements=엘리먼츠|elena=엘레나|elephant=엘리펀트|"
    s = s & "elevate=엘리베이트|elevator=엘리베이터|eleven=일레븐|elite=엘리트|elixir=엘릭서|eliza=일라이자|elizabeth=엘리자베스|ella=엘라|ellie=엘리|elsalvador=엘살바도르|email=이메일|embassy=엠버시|embedded=임베디드|emblem=엠블럼|embrace=엠브레이스|emerald=에메랄드|emily=에밀리|emirates=에미리트|emma=엠마|emoticon=이모티콘|"
    s = s & "emotion=이모션|emperor=엠퍼러|empire=엠파이어|empty=엠티|emulator=에뮬레이터|enamel=에나멜|encoder=인코더|encore=앙코르|encounter=인카운터|end=엔드|endless=엔드리스|endorphin=엔도르핀|endurance=인듀어런스|energies=에너지스|energizer=에너자이저|energy=에너지|enertech=에너테크|eng=엔지|engage=인게이지|engine=엔진|"
    s = s & "engineer=엔지니어|engineered=엔지니어드|engineering=엔지니어링|engineers=엔지니어스|engines=엔진스|england=잉글랜드|enhance=인핸스|enigma=에니그마|enjoy=엔조이|ensemble=앙상블|ent=엔트|enterprise=엔터프라이즈|enterprises=엔터프라이지스|entertain=엔터테인|entertainment=엔터테인먼트|entrepreneur=앙트레프레너|entry=엔트리|"
    s = s & "envelope=엔벌로프|envi=엔비|enviro=인바이로|environment=인바이런먼트|environmental=인바이런멘털|envoy=엔보이|epic=에픽|episode=에피소드|epoch=에포크|epoxy=에폭시|epsilon=엡실론|equator=이퀘이터|equestrian=이퀘스트리언|equinox=이퀴녹스|equipment=이큅먼트|equity=에쿼티|era=에라|eric=에릭|eros=에로스|eroticism=에로티시즘|"
    s = s & "error=에러|escalator=에스컬레이터|escape=이스케이프|escort=에스코트|escrow=에스크로|esg=이에스지|espresso=에스프레소|essay=에세이|essence=에센스|essential=에센셜|essentials=에센셜스|estate=에스테이트|estates=에스테이츠|eternal=이터널|ethan=이선|ethernet=이더넷|ethiopia=에티오피아|eurasia=유라시아|euro=유로|europa=유로파|"
    s = s & "europe=유럽|european=유러피언|eva=에바|eve=이브|evelyn=에블린|evening=이브닝|event=이벤트|events=이벤트|ever=에버|everest=에베레스트|evergreen=에버그린|every=에브리|everyday=에브리데이|evolution=에볼루션|exam=이그잼|excalibur=엑스칼리버|excellence=엑설런스|excellent=엑설런트|exchange=익스체인지|executive=이그제큐티브|"
    s = s & "exhibition=익스비션|exit=엑시트|exotic=이그조틱|expansion=익스팬션|expedition=익스페디션|experience=익스피리언스|expert=엑스퍼트|experts=엑스퍼츠|exploration=익스플로레이션|explore=익스플로어|explorer=익스플로러|expo=엑스포|export=익스포트|exports=익스포츠|express=익스프레스|extra=엑스트라|extreme=익스트림|eye=아이|"
    s = s & "eyeglass=아이글라스|eyeliner=아이라이너|eyes=아이즈|eyeshadow=아이섀도|eyewear=아이웨어|ezen=이젠|eztech=이지테크|fa=파|fab=팹|fable=페이블|fabric=패브릭|fabrication=패브리케이션|fabrics=패브릭스|fabulous=패뷸러스|face=페이스|facial=페이셜|facilities=퍼실리티스|facility=퍼실리티|facsimile=팩시밀리|factory=팩토리|"
    s = s & "fair=페어|fairway=페어웨이|fairy=페어리|fairytale=페어리테일|faith=페이스|faithful=페이스풀|falcon=팰컨|falcons=팰컨스|fall=폴|fame=페임|family=패밀리|famous=페이머스|fan=팬|fancy=팬시|fandom=팬덤|fanfare=팡파르|fans=팬스|fantastic=판타스틱|fantasy=판타지|farm=팜|farmer=파머|farmers=파머스|farming=파밍|"
    s = s & "farms=팜|fascism=파시즘|fascist=파시스트|fashion=패션|fashionista=패셔니스타|fashionshow=패션쇼|fast=패스트|fastfood=패스트푸드|fat=팻|faucet=포싯|favorite=페이버릿|fax=팩스|feast=피스트|feather=페더|federation=페더레이션|feedback=피드백|feel=필|feeling=필링|feet=피트|feline=펠라인|felix=펠릭스|fellow=펠로|"
    s = s & "fellows=펠로스|feminism=페미니즘|feminist=페미니스트|fence=펜스|fencing=펜싱|fern=펀|ferry=페리|festival=페스티벌|fiber=파이버|fibre=파이버|fiction=픽션|fidelity=피델리티|field=필드|fieldhockey=필드하키|fields=필즈|fiesta=피에스타|fig=피그|fighter=파이터|fighting=파이팅|figure=피겨|figureskating=피겨스케이팅|"
    s = s & "fiji=피지|file=파일|files=파일스|film=필름|filmmaker=필름메이커|films=필름스|filter=필터|filters=필터스|finale=피날레|finance=파이낸스|financial=파이낸스|fine=파인|finger=핑거|finland=핀란드|fintech=핀테크|fiona=피오나|fiore=피오레|fire=파이어|firefly=파이어플라이|fireworks=파이어웍스|firm=펌|firmware=펌웨어|"
    s = s & "first=퍼스트|firsttech=퍼스트테크|fiscal=피스컬|fish=피시|fishing=피싱|fit=핏"
    CompanyName_LoanwordData02 = s
End Function

Private Function CompanyName_LoanwordData03() As String
    Dim s As String
    s = "fitness=피트니스|fitting=피팅|fittings=피팅스|five=파이브|fix=픽스|flag=플래그|flagship=플래그십|flame=플레임|flamingo=플라밍고|flash=플래시|flat=플랫|flavor=플레이버|fleet=플릿|flex=플렉스|flexible=플렉시블|flight=플라이트|flip=플립|float=플로트|floor=플로어|flooring=플로어링|floppy=플로피|floppydisk=플로피디스크|"
    s = s & "flora=플로라|florence=플로렌스|florida=플로리다|florist=플로리스트|flour=플라워|flow=플로|flower=플라워|flowerpot=플라워팟|flowers=플라워스|flute=플루트|fly=플라이|flying=플라잉|foam=폼|focus=포커스|fog=포그|folder=폴더|folk=포크|follow=팔로|font=폰트|food=푸드|foodcourt=푸드코트|foodie=푸디|foodies=푸디스|"
    s = s & "fooding=푸딩|foods=푸즈|foodtech=푸드테크|foodtruck=푸드트럭|football=풋볼|footwear=풋웨어|force=포스|forest=포레스트|forever=포에버|forex=포렉스|fork=포크|form=폼|format=포맷|formula=포뮬러|fort=포트|forte=포르테|fortress=포트리스|fortune=포춘|fortunes=포춘스|forum=포럼|forward=포워드|foul=파울|"
    s = s & "foundation=파운데이션|founder=파운더|founders=파운더스|foundry=파운드리|fountain=파운틴|four=포|fox=폭스|fragile=프래자일|fragrance=프래그런스|frame=프레임|frames=프레임스|france=프랑스|franchise=프랜차이즈|frank=프랭크|frankfurt=프랑크푸르트|fred=프레드|free=프리|freedom=프리덤|freelancer=프리랜서|freesia=프리지아|"
    s = s & "freestyle=프리스타일|freeway=프리웨이|freight=프레이트|french=프렌치|frenchtoast=프렌치토스트|fresco=프레스코|fresh=프레시|fridge=프리지|friedchicken=프라이드치킨|friend=프렌드|friendly=프렌들리|friends=프렌즈|fries=프라이스|frog=프로그|front=프런트|frontend=프런트엔드|frontier=프런티어|frontiers=프런티어스|"
    s = s & "frontline=프런트라인|frost=프로스트|frozen=프로즌|fruit=프루트|fruits=프루츠|fry=프라이|fuel=퓨얼|fullmoon=풀문|fulltime=풀타임|fun=펀|fund=펀드|funding=펀딩|fundraising=펀드레이징|funds=펀즈|funny=퍼니|furnace=퍼니스|furnishing=퍼니싱|furnishings=퍼니싱스|furniture=퍼니처|fuse=퓨즈|fusion=퓨전|futsal=풋살|"
    s = s & "future=퓨처|futures=퓨처스|futuretech=퓨처테크|gabon=가봉|gabriel=가브리엘|gadget=가젯|gadgetry=가젯트리|gadgets=가젯츠|gaia=가이아|gain=게인|gala=갈라|galaxy=갤럭시|gallant=갈란트|gallery=갤러리|gallon=갤런|game=게임|gamer=게이머|gamers=게이머스|games=게임|gaming=게임|gamma=감마|gang=갱|gangnam=강남|"
    s = s & "gangwon=강원|gap=갭|garage=개러지|garden=가든|gardener=가드너|gardenia=가드니아|gardening=가드닝|gardens=가든스|garlic=갈릭|garment=가먼트|garnet=가넷|gas=가스|gasboiler=가스보일러|gasket=개스킷|gasoline=가솔린|gasrange=가스레인지|gate=게이트|gateway=게이트웨이|gauge=게이지|gauze=거즈|gear=기어|gears=기어스|"
    s = s & "gel=젤|gelatin=젤라틴|gelato=젤라토|gem=젬|gemini=제미니|gems=젬스|gemstone=젬스톤|gen=젠|gender=젠더|gene=진|general=제너럴|generation=제너레이션|generator=제너레이터|genesis=제네시스|genetics=제네틱스|geneva=제네바|genic=제닉|genius=지니어스|genix=제닉스|genome=게놈|genomics=지노믹스|genre=장르|gentle=젠틀|"
    s = s & "gentleman=젠틀맨|genuine=제뉴인|geo=지오|george=조지|georgia=조지아|geosystem=지오시스템|geotech=지오테크|germany=저머니|gesture=제스처|ghana=가나|giant=자이언트|giants=자이언츠|gift=기프트|gifts=기프츠|giftshop=기프트숍|giga=기가|gigabit=기가비트|gigabyte=기가바이트|gimhae=김해|ginger=진저|gingerbread=진저브레드|"
    s = s & "giraffe=지라프|girdle=거들|girl=걸|girls=걸스|give=기브|glacier=글레이셔|glad=글래드|glam=글램|glamour=글래머|glamping=글램핑|glass=글라스|glasses=글라시스|glassware=글라스웨어|glaze=글레이즈|glider=글라이더|global=글로벌|globalization=글로벌라이제이션|globaltech=글로벌테크|globe=글로브|globus=글로버스|gloria=글로리아|"
    s = s & "glorious=글로리어스|glory=글로리|gloss=글로스|glossy=글로시|glove=글러브|gloves=글러브스|glow=글로우|goal=골|goalkeeper=골키퍼|goat=고트|goggles=고글|gogo=고고|gold=골드|golden=골든|goldfish=골드피시|golf=골프|golfclub=골프클럽|golfer=골퍼|gondola=곤돌라|good=굿|goodday=굿데이|goodlife=굿라이프|"
    s = s & "goodmorning=굿모닝|goods=굿즈|goodwill=굿윌|gorilla=고릴라|gospel=가스펠|gossip=가십|gothic=고딕|gourmand=고르망|gourmet=고메|governance=거버넌스|government=거버먼트|gown=가운|grace=그레이스|graceful=그레이스풀|grade=그레이드|graduate=그래주에이트|graffiti=그라피티|grain=그레인|grains=그레인스|gram=그램|"
    s = s & "grammar=그래머|grand=그랜드|grandeur=그랜저|grandma=그랜마|grandpa=그랜파|grandprix=그랑프리|granite=그래나이트|grant=그랜트|grape=그레이프|grapefruit=그레이프프루트|graph=그래프|graphic=그래픽|graphics=그래픽스|graphite=그래파이트|grass=그래스|gravity=그래비티|gray=그레이|grazie=그라치에|great=그레이트|greece=그리스|"
    s = s & "greek=그릭|green=그린|greenbelt=그린벨트|greenery=그리너리|greenhouse=그린하우스|greenland=그린랜드|greenlife=그린라이프|greentech=그린테크|greeting=그리팅|grey=그레이|grid=그리드|griffin=그리핀|grill=그릴|grilled=그릴드|grocery=그로서리|grooming=그루밍|groove=그루브|ground=그라운드|group=그룹|groups=그룹스|"
    s = s & "growth=그로스|guarantee=개런티|guard=가드|guardian=가디언|guardians=가디언스|guardrail=가드레일|guatemala=과테말라|guest=게스트|guesthouse=게스트하우스|guide=가이드|guidebook=가이드북|guideline=가이드라인|guild=길드|guinnessbook=기네스북|guitar=기타|gumi=구미|gummy=구미|gusto=구스토|gwangju=광주|gyeongbuk=경북|"
    s = s & "gyeonggi=경기|gyeongnam=경남|gym=짐|gymnastics=짐내스틱스|gypsy=집시|habit=해빗|hack=핵|hacker=해커|hacking=해킹|hair=헤어|haircut=헤어컷|hairdresser=헤어드레서|hairdryer=헤어드라이어|hairshop=헤어샵|hairstyle=헤어스타일|half=하프|hall=홀|hallelujah=할렐루야|hallmark=홀마크|halo=헤일로|ham=햄|hamburg=함부르크|"
    s = s & "hamburger=햄버거|hammer=해머|hammock=해먹|hana=하나|hanaro=하나로|hanbit=한빛|hanbok=한복|hand=핸드|handbag=핸드백|handball=핸드볼|handbrake=핸드브레이크|handcraft=핸드크래프트|handicap=핸디캡|handle=핸들|handmade=핸드메이드|hands=핸즈|handy=핸디|handyman=핸디맨|haneul=하늘|hangang=한강|hanger=행어|"
    s = s & "hangglider=행글라이더|hanguk=한국|hanmaum=한마음|hannah=한나|hanoi=하노이|hanyang=한양|happening=해프닝|happiness=해피니스|happy=해피|happyland=해피랜드|harbor=하버|harbour=하버|harbourside=하버사이드|hard=하드|harddisk=하드디스크|hardware=하드웨어|harmonia=하르모니아|harmonica=하모니카|harmony=하모니|harp=하프|"
    s = s & "harry=해리|harvard=하버드|harvest=하비스트|hat=햇|hats=햇츠|haus=하우스|hause=하우스|havana=하바나|haven=헤이븐|hawaii=하와이|hawk=호크|hawks=호크스|heading=헤딩|headlight=헤드라이트|headline=헤드라인|headphone=헤드폰|headquarters=헤드쿼터스|headset=헤드셋|heal=힐|healing=힐링|health=헬스케어|healthcare=헬스케어|"
    s = s & "healthcenter=헬스센터|healthclub=헬스클럽|hearing=히어링|heart=하트|heartbeat=하트비트|heartland=하트랜드|hearts=하츠|heater=히터|heating=히팅|heaven=헤븐|heavenly=헤븐리|heavy=헤비|hedge=헤지|heel=힐|heels=힐스|helen=헬렌|helicopter=헬리콥터|helium=헬륨|helix=헬릭스|hello=헬로|helmet=헬멧|help=헬프|"
    s = s & "helper=헬퍼|henry=헨리|hera=헤라|herb=허브|herbs=허브스|hercules=헤라클레스|heritage=헤리티지|hermes=에르메스|hero=히어로|heroes=히어로즈|hertz=헤르츠|hexa=헥사|hibiscus=히비스커스|hidden=히든|high=하이|highland=하이랜드|highlight=하이라이트|hightec=하이텍|hightech=하이테크|highway=하이웨이|hiking=하이킹|hill=힐|"
    s = s & "hills=힐스|hillside=힐사이드|hilltop=힐톱|hint=힌트|hip=힙|hiphop=힙합|hit=히트|hitec=하이텍|hitech=하이텍|hitek=하이텍|hobby=하비|hockey=하키|hola=올라|holdco=홀드코|holding=홀딩스|holdings=홀딩스|holiday=홀리데이|holidays=홀리데이스|hollywood=할리우드|hologram=홀로그램|holy=홀리|home=홈|homebanking=홈뱅킹|"
    s = s & "homecare=홈케어|homeland=홈랜드|homemade=홈메이드|homepage=홈페이지|homeplus=홈플러스|homerun=홈런|homes=홈즈|homeshopping=홈쇼핑|homestay=홈스테이|homestyle=홈스타일|homework=홈워크|homey=호미|homo=호모|honest=어니스트|honey=허니|honeybee=허니비|honeymoon=허니문|hongkong=홍콩|honor=아너|hoodie=후디|hop=홉|"
    s = s & "hope=호프|hopeful=호프풀|horizon=호라이즌|horizontal=호라이즌털|hormone=호르몬|horn=호른|horse=호스|horses=호시스|hose=호스|hospice=호스피스|hospital=호스피탈|hospitality=호스피탈리티|host=호스트|hostel=호스텔|hostess=호스티스|hosting=호스팅|hot=핫|hotdog=핫도그|hotel=호텔|hotline=핫라인|hotpants=핫팬츠|"
    s = s & "hotspot=핫스폿|hourglass=아워글래스|house=하우스|household=하우스홀드|houses=하우시스|housing=하우징|houston=휴스턴|hub=허브|hudson=허드슨|hug=허그|huge=휴즈|human=휴먼|humanist=휴머니스트|humanity=휴머니티|humans=휴먼스|humble=험블|humidifier=휴미디파이어|hummingbird=허밍버드|humor=유머|hungary=헝가리|hunter=헌터|"
    s = s & "hunting=헌팅|hurdle=허들|hurricane=허리케인|hybrid=하이브리드|hydraulic=하이드롤릭|hydraulics=하이드롤릭스|hydro=하이드로|hydrogen=하이드로젠|hydrotech=하이드로테크|hyena=하이에나|hyper=하이퍼|hyperion=하이페리온|hyphen=하이픈|icarus=이카루스|ice=아이스|iceberg=아이스버그|icebox=아이스박스|icecream=아이스크림|"
    s = s & "icehockey=아이스하키|iceland=아이슬란드|icetea=아이스티|icon=아이콘|icons=아이콘스|id=아이디|idea=아이디어|ideal=아이디얼|idealist=아이디얼리스트|ideas=아이디어스|identity=아이덴티티|idol=아이돌|idolgroup=아이돌그룹|igloo=이글루|ignite=이그나이트|iguana=이구아나|illumination=일루미네이션|illusion=일루전|illustration=일러스트레이션|"
    s = s & "image=이미지|imagination=이매지네이션|imagine=이매진|imaging=이미징|immune=이뮨|impact=임팩트|imperial=임페리얼|implant=임플란트|import=임포트|imports=임포츠|impulse=임펄스|inc=인크|incentive=인센티브|inch=인치|incheon=인천|income=인컴|incorporated=인코퍼레이티드|incredible=인크레더블|incubator=인큐베이터|"
    s = s & "index=인덱스|india=인디아|indiana=인디애나|indie=인디|indigo=인디고|indonesia=인도네시아|induction=인덕션|industrial=인더스트리얼|industries=인더스트리|industry=인더스트리|infinite=인피니트|infinito=인피니토|infinity=인피니티|inflation=인플레이션|influenza=인플루엔자|info=인포|infocom=인포컴|information=인포메이션|"
    s = s & "infosys=인포시스|infotech=인포테크|infotek=인포텍|infra=인프라|infrastructure=인프라스트럭처|initial=이니셜|initiative=이니셔티브|ink=잉크|inn=인|inner=이너|inning=이닝|inno=이노|innotech=이노테크|innotek=이노텍|innovation=이노베이션|innovations=이노베이션스|innovative=이노베이티브|input=인풋|inside=인사이드|"
    s = s & "insight=인사이트|insights=인사이츠|inspection=인스펙션|inspector=인스펙터|inspiration=인스피레이션|inspire=인스파이어|install=인스톨|instant=인스턴트|institute=인스티튜트|institution=인스티튜션|instrument=인스트루먼트|instruments=인스트루먼츠|insulation=인슐레이션|insulin=인슐린|insurance=인슈어런스|insure=인슈어|"
    s = s & "insurer=인슈어러|intech=인테크|integrated=인티그레이티드|integration=인티그레이션|intel=인텔|intelligence=인텔리전스|intelligent=인텔리전트|inter=인터|interactive=인터랙티브|interchange=인터체인지|intercom=인터컴|interest=인터레스트|interface=인터페이스|interglobal=인터글로벌|interior=인테리어|"
    s = s & "interiordesign=인테리어디자인|interiors=인테리어스|interlink=인터링크|intern=인턴|international=인터내셔널|internet=인터넷|internetbanking=인터넷뱅킹|internetshopping=인터넷쇼핑|internetsite=인터넷사이트|internship=인턴십|interphone=인터폰|intertech=인터테크|interview=인터뷰|invention=인벤션|inventor=인벤터|"
    s = s & "invest=인베스트|investment=인베스트먼트|investments=인베스트먼츠|investor=인베스터|investors=인베스터스|invoice=인보이스|ion=이온|iot=아이오티|iota=이오타|ipo=아이피오|iq=아이큐|iran=이란|iraq=이라크|ireland=아일랜드|iris=아이리스|iron=아이언|irony=아이러니|isaac=아이작|isabel=이사벨|isabella=이사벨라|islam=이슬람|island=아일랜드|"
    s = s & "islands=아일랜즈|israel=이스라엘|issue=이슈|istanbul=이스탄불|it=아이티|italia=이탈리아|italian=이탤리언|italy=이탈리아|itech=아이테크|item=아이템|items=아이템스|ivory=아이보리|ivy=아이비|jack=잭|jacket=재킷|jackpot=잭팟|jacob=제이콥|jade=제이드|jaguar=재규어|jakarta=자카르타|jam=잼|jamaica=자메이카|jamboree=잼버리|"
    s = s & "james=제임스|jane=제인|japan=재팬|jasmine=재스민|jason=제이슨|jay=제이|jazz=재즈|jean=진|jeans=진|jeep=지프|jeju=제주|jelly=젤리|jellyfish=젤리피시|jennifer=제니퍼|jenny=제니|jeonbuk=전북|jeonnam=전남|jersey=저지|jerusalem=예루살렘|jessica=제시카|jet=제트|jewel=주얼|jeweler=주얼러|jewellery=주얼리|"
    s = s & "jewelry=주얼리|jewels=주얼스|jimmy=지미|jinx=징크스|joe=조|jogging=조깅|john=존|johnny=조니|joint=조인트|joke=조크|joker=조커|jolly=졸리|jordan=요르단|joseph=조셉|joshua=조슈아|journal=저널|journalism=저널리즘|journalist=저널리스트|journey=저니|joy=조이|joya=호야|joyful=조이풀|jubilee=주빌리|judo=유도|"
    s = s & "judy=주디|juice=주스|juicy=주시|jukebox=주크박스|julia=줄리아|julian=줄리안|julie=줄리|jump=점프|jumper=점퍼|junction=정션|jungle=정글|junior=주니어|juno=주노|jupiter=주피터|just=저스트|justice=저스티스|justin=저스틴|kakao=카카오|kaleidoscope=칼레이도스코프|kalium=칼륨|kangaroo=캥거루|kansas=캔자스|kappa=카파|"
    s = s & "karaoke=가라오케|karate=가라테|kate=케이트|katusa=카투사|kayak=카약|kazakhstan=카자흐스탄|keep=키프|keeper=키퍼|kelly=켈리|kennel=켄넬|kentucky=켄터키|kenya=케냐|kernel=커널|ketchup=케첩|kevin=케빈|key=키|keyboard=키보드|keyboardist=키보디스트|keynote=키노트|keystone=키스톤|keyword=키워드|khaki=카키|"
    s = s & "kickboard=킥보드|kid=키드|kids=키즈|kilo=킬로|kilobyte=킬로바이트|kilogram=킬로그램|kilometer=킬로미터|kilowatt=킬로와트|kind=카인드|kinder=킨더|kindergarten=킨더가튼|kinetic=키네틱|king=킹|kingdom=킹덤|kingfisher=킹피셔|kiosk=키오스크|kiss=키스|kit=키트|kitchen=키친|kitchens=키친스|kitchentowel=키친타월|"
    s = s & "kitchenware=키친웨어|kitty=키티|kiwi=키위|knife=나이프|knight=나이트|knit=니트|knits=니츠|knock=노크|knot=노트|knowhow=노하우|knowledge=날리지|koala=코알라|kor=코르|koran=코란|korea=코리아|korean=코리안|koreana=코리아나|kosdaq=코스닥|kospi=코스피|kpop=케이팝|ks=케이에스|kuwait=쿠웨이트|kyoto=교토|la=라|lab=랩|"
    s = s & "label=라벨|labo=라보|labor=레이버|laboratory=래버러토리|labs=랩|lace=레이스|ladder=래더|ladies=레이디스|lady=레이디|lagoon=라군|lake=레이크|lakeside=레이크사이드|lamb=램|lambda=람다|lameduck=레임덕|lamp=램프|lamps=램프스|land=랜드|landing=랜딩|landmark=랜드마크|lands=랜즈|landscape=랜드스케이프|lane=레인|"
    s = s & "language=랭귀지|lantern=랜턴|laos=라오스|laptop=랩톱|laptopcomputer=랩톱컴퓨터|large=라지|laser=레이저|lasers=레이저스|lash=래시|lasik=라식|last=라스트|lasvegas=라스베이거스|late=레이트|latte=라테|lattice=래티스|laugh=래프|launch=론치|launcher=런처|launchpad=론치패드|laundry=런드리|laurel=로렐|lava=라바|"
    s = s & "lavender=라벤더|lavish=래비시|law=로|lawfirm=로펌|lawyer=로이어|lawyers=로이어스|layer=레이어|lead=리드|leader=리더|leaders=리더스|leadership=리더십|leaf=리프|leaflet=리플릿|league=리그|leap=리프|learning=러닝|lease=리스|leasing=리싱|leather=레더|leaves=리브스|lebanon=레바논|lecture=렉처|led=엘이디|"
    s = s & "legacy=레거시|legal=리걸|legalcare=리걸케어|legend=레전드|legends=레전즈|leggings=레깅스|legion=리전|leisure=레저|leisuresports=레포츠|lemon=레몬|lemonade=레모네이드|lending=렌딩|lens=렌즈|leopard=레오파드|lesson=레슨|lessons=레슨스|letter=레터|level=레벨|leverage=레버리지|liberty=리버티|libra=리브라|"
    s = s & "library=라이브러리|libre=리브레|libya=리비아|license=라이선스|lidar=라이다|life=라이프|lifeline=라이프라인|lifescience=라이프사이언스|lifesciences=라이프사이언시스|lifestyle=라이프스타일|lifetime=라이프타임|lift=리프트|light=라이트|lighter=라이터|lighthouse=라이트하우스|lighting=라이팅|lightning=라이트닝|lights=라이츠|"
    s = s & "like=라이크|lilac=라일락|lily=릴리|lime=라임|limelight=라임라이트|limit=리미트|limited=리미티드|limousine=리무진|linda=린다|line=라인|linen=리넨|liner=라이너|lines=라인스|lingerie=란제리|link=링크|linked=링크드|linker=링커|linkers=링커스|links=링크스|linux=리눅스|lion=라이온|lions=라이온스|lip=립|lipbalm=립밤|"
    s = s & "lipgloss=립글로스|lips=립스|lipstick=립스틱|lipsync=립싱크|liquidity=리퀴디티|lisa=리사|lisbon=리스본|list=리스트|liter=리터|literacy=리터러시|lithium=리튬|little=리틀|live=라이브|lively=라이블리|liverpool=리버풀|living=리빙|livingroom=리빙룸|llc=엘엘씨|loan=론|loans=론즈|lobby=로비|lobster=랍스터|local=로컬|"
    s = s & "lock=록|locksmith=록스미스|lodge=로지|logan=로건"
    CompanyName_LoanwordData03 = s
End Function

Private Function CompanyName_LoanwordData04() As String
    Dim s As String
    s = "logger=로거|logic=로직|logics=로직스|login=로그인|logis=로지스|logistic=로지스틱|logistics=로지스틱스|logitec=로지텍|logitech=로지텍|logix=로직스|logo=로고|logos=로고스|lollipop=롤리팝|london=런던|long=롱|longevity=롱제비티|look=룩|lookbook=룩북|loop=루프|lord=로드|losangeles=로스앤젤레스|lotion=로션|lotto=로또|"
    s = s & "lotus=로터스|loud=라우드|louis=루이스|lounge=라운지|love=러브|lovely=러블리|lover=러버|lovers=러버스|loyalty=로열티|ltd=엘티디|lucas=루카스|lucia=루시아|lucid=루시드|lucky=럭키|lucy=루시|luke=루크|lullaby=럴러바이|lumber=럼버|lumen=루멘|lumiere=뤼미에르|lumina=루미나|luminary=루미너리|luminous=루미너스|luna=루나|"
    s = s & "lunar=루나|lunch=런치|lunchbox=런치박스|lux=럭스|luxe=럭스|luxury=럭셔리|lymph=림프|lynch=린치|lynx=링크스|lyra=라이라|lyric=리릭|lyrics=리릭스|macaron=마카롱|macaroni=마카로니|macaroon=마카룬|machine=머신|machinelearning=머신러닝|machinery=머시너리|machines=머신|machining=머시닝|macro=매크로|mad=매드|"
    s = s & "madrid=마드리드|maestro=마에스트로|mafia=마피아|magazine=매거진|magenta=마젠타|magic=매직|magical=매지컬|magician=매지션|magma=마그마|magna=마그나|magnesium=마그네슘|magnet=마그넷|magnetic=마그네틱|magnolia=매그놀리아|magnum=매그넘|mail=메일|main=메인|mainframe=메인프레임|mainstream=메인스트림|majestic=머제스틱|"
    s = s & "majesty=머제스티|major=메이저|make=메이크|makeover=메이크오버|maker=메이커|makers=메이커스|makeup=메이크업|malaria=말라리아|malaysia=말레이시아|maldives=몰디브|malibu=말리부|mall=몰|malt=몰트|mama=마마|mammoth=매머드|man=맨|management=매니지먼트|manager=매니저|managers=매니저스|manchester=맨체스터|mandolin=만돌린|"
    s = s & "manga=망가|mango=망고|manhattan=맨해튼|mania=마니아|manicure=매니큐어|manila=마닐라|mannequin=마네킹|manner=매너|mannerism=매너리즘|mansion=맨션|manual=매뉴얼|manufacture=매뉴팩처|manufacturer=매뉴팩처러|manufacturing=매뉴팩처링|map=맵|maple=메이플|maps=맵스|marathon=마라톤|marble=마블|march=마치|mare=마레|"
    s = s & "margarine=마가린|margin=마진|maria=마리아|marina=마리나|marine=마린|mariner=마리너|mark=마크|market=마켓|marketing=마케팅|marketplace=마켓플레이스|marks=마크스|maroon=마룬|mars=마스|marshmallow=마시멜로|mart=마트|martial=마셜|martin=마틴|marvel=마블|mary=메리|mascara=마스카라|mascot=마스코트|mask=마스크|"
    s = s & "masks=마스크스|massage=마사지|master=마스터|masterpiece=마스터피스|masters=마스터스|mat=매트|match=매치|mate=메이트|material=머티리얼|materials=머티리얼즈|mates=메이츠|math=매스|mathematics=매스매틱스|matrix=매트릭스|matthew=매슈|mattress=매트리스|maui=마우이|max=맥스|maxim=맥심|maxima=막시마|maximum=맥시멈|"
    s = s & "maximus=맥시머스|maxtech=맥스테크|maxx=맥스|mayonnaise=마요네즈|mc=엠시|meadow=메도|meadows=메도스|meal=밀|meals=밀스|meat=미트|mecha=메카|mechanic=메카닉|mechanical=메카니컬|mechanics=메카닉스|mechanism=메커니즘|mechatronics=메카트로닉스|med=메드|medal=메달|medalist=메달리스트|medi=메디|media=미디어|medic=메딕|"
    s = s & "medica=메디카|medical=메디컬|medicare=메디케어|medicine=메디신|medics=메딕스|medipharm=메디팜|medix=메딕스|medtech=메드텍|mega=메가|megabyte=메가바이트|megahertz=메가헤르츠|megastore=메가스토어|melanin=멜라닌|melbourne=멜버른|melodrama=멜로드라마|melody=멜로디|melon=멜론|melting=멜팅|member=멤버|members=멤버스|"
    s = s & "membership=멤버십|membrane=멤브레인|memo=메모|memorial=메모리얼|memories=메모리스|memory=메모리|men=맨|mens=맨즈|mentor=멘토|mentoring=멘토링|menu=메뉴|merchant=머천트|merchants=머천츠|mercury=머큐리|meridian=메리디안|merit=메리트|merry=메리|mesh=메시|message=메시지|messenger=메신저|messiah=메시아|meta=메타|"
    s = s & "metal=메탈|metallic=메탈릭|metals=메탈|metaverse=메타버스|meteor=메테오|meter=미터|method=메소드|metro=메트로|metronome=메트로놈|metropolitan=메트로폴리탄|mexico=멕시코|mezzosoprano=메조소프라노|mi=미|mia=미아|miami=마이애미|michael=마이클|michelle=미셸|micro=마이크로|microchip=마이크로칩|micron=마이크론|"
    s = s & "microphone=마이크로폰|microsystems=마이크로시스템즈|microtech=마이크로테크|middle=미들|midnight=미드나잇|midtown=미드타운|midwest=미드웨스트|mike=마이크|mila=밀라|milan=밀라노|milano=밀라노|mild=마일드|mile=마일|mileage=마일리지|miles=마일스|milestone=마일스톤|milk=밀크|milkshake=밀크셰이크|milkyway=밀키웨이|mill=밀|"
    s = s & "millennium=밀레니엄|milligram=밀리그램|milliliter=밀리리터|millimeter=밀리미터|million=밀리언|mills=밀스|mind=마인드|mindmap=마인드맵|mineral=미네랄|minerals=미네랄스|minerva=미네르바|mini=미니|minicar=미니카|minimal=미니멀|mining=마이닝|miniskirt=미니스커트|mink=밍크|mint=민트|minuet=미뉴에트|minus=마이너스|"
    s = s & "minute=미닛|miracle=미러클|mirae=미래|mirror=미러|miss=미스|missile=미사일|mission=미션|mist=미스트|mistermr=미스터|mix=믹스|mixer=믹서|mobil=모빌|mobile=모바일|mobilebanking=모바일뱅킹|mobiles=모바일스|mobility=모빌리티|mocha=모카|moda=모다|mode=모드|model=모델|modeling=모델링|models=모델스|modem=모뎀|"
    s = s & "modern=모던|modernism=모더니즘|modernist=모더니스트|modular=모듈러|module=모듈|moisture=모이스처|mojo=모조|mold=몰드|molding=몰딩|mom=맘|moment=모먼트|momentum=모멘텀|moms=맘스|monaco=모나코|monarch=모나크|mondo=몬도|money=머니|mongolia=몽골|monica=모니카|monitor=모니터|monitoring=모니터링|monitors=모니터스|"
    s = s & "monkey=멍키|mono=모노|monodrama=모노드라마|monsoon=몬순|monster=몬스터|monsters=몬스터스|montage=몽타주|montana=몬태나|montessori=몬테소리|month=먼스|montreal=몬트리올|mood=무드|moon=문|moonlight=문라이트|moose=무스|mop=몹|more=모어|morning=모닝|morocco=모로코|morphine=모르핀|mortgage=모기지|mosaic=모자이크|"
    s = s & "moscow=모스크바|moss=모스|motel=모텔|motherboard=마더보드|motion=모션|motivation=모티베이션|motive=모티브|motor=모터|motorboat=모터보트|motorcycle=모터사이클|motors=모터|motorsport=모터스포츠|motorsports=모터스포츠|motto=모토|mould=몰드|mound=마운드|mountain=마운틴|mountaineer=마운티니어|mountains=마운틴스|"
    s = s & "mouse=마우스|mousse=무스|move=무브|movie=무비|movies=무비|moving=무빙|mozambique=모잠비크|mrs=미시즈|mtech=엠테크|much=머치|muffin=머핀|muffler=머플러|mug=머그|multi=멀티|multimedia=멀티미디어|multiplex=멀티플렉스|multitech=멀티테크|mundo=문도|munich=뮌헨|muse=뮤즈|muses=뮤즈|museum=뮤지엄|mushroom=머시룸|"
    s = s & "music=뮤직|musical=뮤지컬|musician=뮤지션|musicians=뮤지션스|muslim=무슬림|mustang=머스탱|mustard=머스터드|mutual=뮤추얼|mutualfund=뮤추얼펀드|myanmar=미얀마|mycin=마이신|mystery=미스터리|myth=미스|nail=네일|nailart=네일아트|nails=네일스|name=네임|nancy=낸시|nanny=내니|nano=나노|nanometer=나노미터|nanotec=나노텍|"
    s = s & "nanotech=나노테크|nanotek=나노텍|naphthalene=나프탈렌|napkin=냅킨|nara=나라|narration=내레이션|narrative=내러티브|narrator=내레이터|nashville=내슈빌|natalie=나탈리|nathan=네이선|nation=네이션|national=내셔널|native=네이티브|natrium=나트륨|natural=내추럴|nature=네이처|navi=내비|navigation=내비게이션|"
    s = s & "navigator=내비게이터|navitech=내비테크|navy=네이비|nebula=네뷸라|necklace=네클리스|necktie=넥타이|nectar=넥타|needle=니들|neo=네오|neon=네온|neonsign=네온사인|neotech=네오테크|neotek=네오텍|nepal=네팔|neptune=넵튠|nest=네스트|net=넷|netcom=넷컴|netherlands=네덜란드|netizen=네티즌|nettech=넷테크|netware=넷웨어|"
    s = s & "network=네트워크|networks=네트워크|neural=뉴럴|neutral=뉴트럴|nevada=네바다|new=뉴|newborn=뉴본|newcomer=뉴커머|newlife=뉴라이프|news=뉴스|newtec=뉴텍|newtech=뉴테크|newyork=뉴욕|newzealand=뉴질랜드|nex=넥스|nexen=넥센|next=넥스트|nextech=넥스테크|nexus=넥서스|nft=엔에프티|ng=엔지|nice=나이스|nick=닉|nickel=니켈|"
    s = s & "nicole=니콜|nicotine=니코틴|nigeria=나이지리아|night=나이트|nightclub=나이트클럽|nightgown=나이트가운|nightlife=나이트라이프|nike=나이키|nine=나인|ninja=닌자|noah=노아|nobel=노벨|noble=노블|noblesse=노블레스|node=노드|nodes=노즈|nomad=노마드|nominee=노미니|nonfiction=논픽션|nonsense=난센스|nonstop=논스톱|"
    s = s & "noodle=누들|noodles=누들스|nordic=노르딕|north=노스|northeast=노스이스트|northern=노던|northstar=노스스타|northwest=노스웨스트|norway=노르웨이|nostalgia=노스탤지어|nostra=노스트라|notary=노터리|note=노트|notebook=노트북|nova=노바|novel=노벨|nozzle=노즐|nuance=뉘앙스|nuclear=뉴클리어|nucleus=뉴클리어스|nude=누드|"
    s = s & "number=넘버|nuri=누리|nurse=너스|nursery=너서리|nursing=너싱|nut=너트|nutmeg=넛메그|nutrition=뉴트리션|nuts=너츠|nylon=나일론|oak=오크|oakland=오클랜드|oasis=오아시스|oat=오트|oatmeal=오트밀|oats=오츠|object=오브젝트|oboe=오보에|observatory=옵저버토리|ocean=오션|oceania=오세아니아|oceans=오션스|ochre=오커|octa=옥타|"
    s = s & "octave=옥타브|octopus=옥토퍼스|odd=오드|oddity=오디티|odin=오딘|odyssey=오디세이|offer=오퍼|office=오피스|officer=오피서|offices=오피시스|official=오피셜|offline=오프라인|offroad=오프로드|ohio=오하이오|oil=오일|oils=오일스|okay=오케이|oklahoma=오클라호마|old=올드|olive=올리브|oliver=올리버|olivia=올리비아|olympia=올림피아|"
    s = s & "olympiad=올림피아드|olympic=올림픽|olympus=올림푸스|omega=오메가|omelet=오믈렛|omni=옴니|omnitech=옴니테크|one=원|onepiece=원피스|onion=어니언|online=온라인|only=온리|onyx=오닉스|opal=오팔|open=오픈|openhouse=오픈하우스|opening=오프닝|opera=오페라|operation=오퍼레이션|operations=오퍼레이션스|operator=오퍼레이터|"
    s = s & "opportunity=오퍼튜니티|optic=옵틱|optical=옵티컬|optics=옵틱스|optima=옵티마|optimal=옵티멀|optimist=옵티미스트|optimum=옵티멈|option=옵션|options=옵션스|opto=옵토|optoelectronics=옵토일렉트로닉스|optometry=옵토메트리|optotech=옵토테크|oracle=오라클|orange=오렌지|orangutan=오랑우탄|orbit=오빗|orbital=오비탈|"
    s = s & "orca=오르카|orchard=오처드|orchestra=오케스트라|orchid=오키드|order=오더|ordinary=오디너리|oregon=오리건|organ=오르간|organic=오가닉|organization=오거니제이션|organizer=오거나이저|orient=오리엔트|oriental=오리엔탈|orientation=오리엔테이션|origin=오리진|original=오리지널|orion=오리온|ortho=오소|osaka=오사카|oscar=오스카|"
    s = s & "oslo=오슬로|other=아더|otter=오터|ounce=온스|our=아워|ours=아워스|out=아웃|outdoor=아웃도어|outdoors=아웃도어스|outfit=아웃핏|outlet=아웃렛|outlook=아웃룩|output=아웃풋|outsider=아웃사이더|outsourcing=아웃소싱|oval=오벌|oven=오븐|over=오버|overseas=오버시스|owl=아울|owner=오너|oxford=옥스퍼드|oyster=오이스터|"
    s = s & "ozone=오존|pace=페이스|pacific=퍼시픽|pack=팩|package=패키지|packaging=패키징|packer=패커|packing=패킹|pact=팩트|pad=패드|padding=패딩|paddingjumper=패딩점퍼|paddle=패들|paddock=패덕|page=페이지|pageant=페전트|paint=페인트|painter=페인터|painting=페인팅|paints=페인츠|pajamas=파자마|pakistan=파키스탄|pal=팔|"
    s = s & "palace=팰리스|palette=팔레트|pallet=팰릿|palm=팜|pals=팔스|pamphlet=팸플릿|pan=팬|panama=파나마|pancake=팬케이크|panda=판다|panel=패널|panels=패널스|pangyo=판교|panorama=파노라마|pansy=팬지|panther=팬서|pantomime=팬터마임|pantry=팬트리|pants=팬츠|papa=파파|paper=페이퍼|paperclip=페이퍼클립|papers=페이퍼스|"
    s = s & "papuanewguinea=파푸아뉴기니|papyrus=파피루스|parachute=패러슈트|parade=퍼레이드|paradigm=패러다임|paradise=파라다이스|paradox=패러독스|paragliding=패러글라이딩|paragon=패러건|paraguay=파라과이|paralegal=패러리걸|paramount=파라마운트|parasol=파라솔|parfait=파르페|paris=파리|parisienne=파리지엔|park=파크|parka=파카|"
    s = s & "parking=파킹|parkinglot=파킹랏|parody=패러디|parrot=패럿|parsley=파슬리|part=파트|partition=파티션|partner=파트너|partners=파트너스|partnership=파트너십|parts=파츠|parttime=파트타임|party=파티|pass=패스|passion=패션|passport=패스포트|password=패스워드|pasta=파스타|pastel=파스텔|pastry=페이스트리|patch=패치|"
    s = s & "patent=페이턴트|patents=페이턴츠|path=패스|pathfinder=패스파인더|patisserie=파티세리|patrick=패트릭|patriot=패트리어트|pattern=패턴|paul=폴|pause=포즈|pavilion=파빌리온|paw=포|paws=포즈|pay=페이|paycheck=페이체크|payment=페이먼트|paypal=페이팔|payroll=페이롤|pc=피시|pd=피디|peace=피스|peach=피치|peacock=피콕|"
    s = s & "peak=피크|peanut=피넛|peanuts=피넛츠|pear=페어|pearl=펄|pearls=펄스|pebble=페블|pedal=페달|pegasus=페가수스|pelican=펠리컨|pen=펜|penalty=페널티|pendant=펜던트|penguin=펭귄|peninsula=페닌슐라|penpal=펜팔|pension=펜션|penta=펜타|penthouse=펜트하우스|peony=피오니|people=피플|pepper=페퍼|peppermint=페퍼민트|"
    s = s & "percent=퍼센트|perfect=퍼펙트|performance=퍼포먼스|perfume=퍼퓸|perm=펌|permit=퍼밋|personal=퍼스널|peru=페루|pest=페스트|pet=펫|petcare=펫케어|peter=피터|petfood=펫푸드|pets=펫츠|petshop=펫샵|petticoat=페티코트|pharm=팜|pharma=파마|pharmaceutical=파마슈티컬|pharmaceuticals=파마슈티컬|pharmacist=파머시스트|"
    s = s & "pharmacy=파머시|pharmtech=팜테크|phase=페이즈|philadelphia=필라델피아|philip=필립|philippines=필리핀|phishing=피싱|phoenix=피닉스|phone=폰|phonebanking=폰뱅킹|phonics=파닉스|photo=포토|photographer=포토그래퍼|photography=포토그래피|photon=포톤|photonics=포토닉스|photos=포토스|photostudio=포토스튜디오|"
    s = s & "physio=피지오|pia=피아|pianist=피아니스트|piano=피아노|piazza=피아차|pick=픽|picket=피켓|pickle=피클|pickup=픽업|picnic=피크닉|picture=픽처|pictures=픽처스|pie=파이|piece=피스|pier=피어|pilates=필라테스|pillow=필로|pilot=파일럿|pin=핀|pine=파인|pineapple=파인애플|pingpong=핑퐁|pink=핑크|pinnacle=피너클|"
    s = s & "pint=파인트|pinwheel=핀휠|pioneer=파이오니어|pioneers=파이오니어스|pipe=파이프|pipeline=파이프라인|pipeorgan=파이프오르간|pipes=파이프스|piston=피스톤|pitching=피칭|pixel=픽셀|pixels=픽셀스|pizza=피자|pizzeria=피체리아|placard=플래카드|place=플레이스|plan=플랜|planet=플래닛|planetary=플래니터리|plankton=플랑크톤|"
    s = s & "planner=플래너|planners=플래너스|planning=플래닝|plant=플랜트|plants=플랜츠|plasma=플라스마|plastic=플라스틱|plastics=플라스틱|plate=플레이트|platform=플랫폼|plating=플레이팅|platinum=플래티넘|play=플레이|player=플레이어|players=플레이어스|playground=플레이그라운드|playhouse=플레이하우스|playland=플레이랜드|"
    s = s & "playlist=플레이리스트|playschool=플레이스쿨|plaza=플라자|pleasure=플레저|pledge=플레지|plot=플롯|plug=플러그|plugin=플러그인|plum=플럼|plumbing=플러밍|plus=플러스|pluto=플루토|pneumatic=뉴매틱|pocket=포켓|podcast=팟캐스트|poem=포엠|poet=포엣|poetry=포에트리|pohang=포항|point=포인트|points=포인츠|poland=폴란드|"
    s = s & "polar=폴라|polaris=폴라리스|pole=폴|policy=폴리시|polo=폴로|poly=폴리|polymer=폴리머|polymers=폴리머스|pony=포니|pool=풀|pop=팝|popcorn=팝콘|poppy=파피|popsicle=팝시클|popular=파퓰러|pork=포크|porkcutlet=포크커틀릿|port=포트|porta=포르타|portal=포털|portalsite=포털사이트|portfolio=포트폴리오|portland=포틀랜드|"
    s = s & "portrait=포트레이트|portugal=포르투갈|pos=포스|pose=포즈|poseidon=포세이돈|position=포지션|positive=포지티브|postcard=포스트카드|poster=포스터|pot=팟|potato=포테이토|pound=파운드|powder=파우더|power=파워|powers=파워스|powertech=파워테크|prague=프라하|prairie=프레리|precious=프레셔스|precision=프리시전|premier=프리미어|"
    s = s & "premium=프리미엄|premiums=프리미엄스|prep=프렙|preschool=프리스쿨|presentation=프레젠테이션|president=프레지던트|press=프레스|pressure=프레셔|prestige=프레스티지|pretzel=프레첼|pride=프라이드|prima=프리마|prime=프라임|primo=프리모|prince=프린스|princess=프린세스|print=프린팅|printer=프린터|printing=프린팅|"
    s = s & "printshop=프린트숍|prism=프리즘|privacy=프라이버시|private=프라이빗|prize=프라이즈|pro=프로|process=프로세스|processor=프로세서|procurement=프로큐어먼트|produce=프로듀스|producer=프로듀서|producers=프로듀서스|product=프로덕트|production=프로덕션|productions=프로덕션스|products=프로덕츠|professional=프로페셔널|"
    s = s & "professionals=프로페셔널스|profile=프로필|profit=프로핏|profits=프로핏츠|program=프로그램|programmer=프로그래머|programming=프로그래밍|programs=프로그램스|progress=프로그레스|project=프로젝트|projector=프로젝터|projects=프로젝츠|promax=프로맥스|promenade=프롬나드|prometheus=프로메테우스|promise=프로미스|promotion=프로모션|"
    s = s & "pronto=프론토|propane=프로판|propeller=프로펠러|properties=프로퍼티스|property=프로퍼티|pros=프로스|prospect=프로스펙트|prosper=프로스퍼|prosperity=프로스페리티|protec=프로텍|protech=프로테크|protein=프로틴|protek=프로텍|proto=프로토|protocol=프로토콜|prototype=프로토타입|proud=프라우드"
    CompanyName_LoanwordData04 = s
End Function

Private Function CompanyName_LoanwordData05() As String
    Dim s As String
    s = "provence=프로방스|providence=프로비던스|provider=프로바이더|proxy=프록시|psycho=사이코|pub=펍|public=퍼블릭|publisher=퍼블리셔|publishers=퍼블리셔스|publishing=퍼블리싱|pudding=푸딩|puertorico=푸에르토리코|pulse=펄스|puma=퓨마|pump=펌프|pumpkin=펌킨|pumps=펌프스|punch=펀치|puppet=퍼펫|puppies=퍼피스|puppy=퍼피|"
    s = s & "purchase=퍼처스|pure=퓨어|purifier=퓨리파이어|purple=퍼플|purse=퍼스|puzzle=퍼즐|px=피엑스|pyramid=피라미드|qatar=카타르|quad=쿼드|quality=퀄리티|quantum=퀀텀|quarter=쿼터|quartz=쿼츠|quattro=콰트로|quebec=퀘벡|queen=퀸|quest=퀘스트|quick=퀵|quiet=콰이어트|quilt=퀼트|quiz=퀴즈|quota=쿼터|rabbit=래빗|"
    s = s & "raccoon=라쿤|race=레이스|racer=레이서|rachel=레이첼|racing=레이싱|racket=라켓|radar=레이더|radiance=래디언스|radiant=래디언트|radiator=라디에이터|radio=라디오|rafting=래프팅|rail=레일|rain=레인|rainbow=레인보우|rainbowland=레인보우랜드|raincoat=레인코트|rainforest=레인포레스트|rally=랠리|ramen=라멘|ranch=랜치|"
    s = s & "ranger=레인저|rangers=레인저스|rank=랭크|ranking=랭킹|rap=랩|rapid=래피드|rapper=래퍼|rare=레어|rate=레이트|raven=레이븐|re=레|reading=리딩|ready=레디|real=리얼|realestate=리얼에스테이트|realism=리얼리즘|reality=리얼리티|realty=리얼티|rebel=레벨|rebound=리바운드|recall=리콜|receiver=리시버|reception=리셉션|"
    s = s & "recharge=리차지|recipe=레시피|recipes=레시피스|recital=리사이틀|record=레코드|recorder=레코더|recording=레코딩|records=레코즈|recreation=레크리에이션|recruit=리크루트|recruiting=리크루팅|recycle=리사이클|recycling=리사이클링|red=레드|redcard=레드카드|reef=리프|reels=릴스|refill=리필|refinery=리파이너리|reform=리폼|"
    s = s & "refresh=리프레시|refrigerator=리프리저레이터|regal=리갈|regent=리젠트|region=리전|regional=리저널|rehab=리햅|rehabilitation=리해빌리테이션|rehearsal=리허설|reinsurance=리인슈어런스|relax=릴랙스|relay=릴레이|reliance=릴라이언스|remake=리메이크|remedy=레메디|remember=리멤버|remodel=리모델|remodeling=리모델링|"
    s = s & "remote=리모트|renaissance=르네상스|render=렌더|rendering=렌더링|rendezvous=랑데부|renew=리뉴|renewable=리뉴어블|renewal=리뉴얼|rent=렌트|rentacar=렌터카|rental=렌털|rentals=렌털스|rentcar=렌터카|report=리포트|reporter=리포터|republic=리퍼블릭|rescue=레스큐|research=리서치|reserve=리저브|residence=레지던스|"
    s = s & "resident=레지던트|resin=레진|resolution=레졸루션|resonance=레조넌스|resort=리조트|resorts=리조트|resource=리소스|resources=리소시스|response=리스폰스|rest=레스트|restaurant=레스토랑|restaurants=레스토랑|retail=리테일|retirement=리타이어먼트|retro=레트로|return=리턴|reunion=리유니언|revenue=레버뉴|review=리뷰|"
    s = s & "revival=리바이벌|revolution=레볼루션|reward=리워드|rewards=리워즈|rheumatism=류머티즘|rhino=라이노|rhythm=리듬|ribbon=리본|rice=라이스|rich=리치|richard=리처드|ride=라이드|rider=라이더|riders=라이더스|riding=라이딩|right=라이트|ring=링|rings=링스|rink=링크|rinse=린스|rise=라이즈|rising=라이징|risk=리스크|"
    s = s & "rival=라이벌|river=리버|riverside=리버사이드|riviera=리비에라|road=로드|roadmap=로드맵|roaming=로밍|roast=로스트|roaster=로스터|roasters=로스터스|roastery=로스터리|roasting=로스팅|robert=로버트|robin=로빈|robot=로봇|robotics=로보틱스|robots=로보츠|rock=록|rocket=로켓|rocks=록스|rockstar=록스타|roi=알오아이|"
    s = s & "roller=롤러|rollercoaster=롤러코스터|rollerskate=롤러스케이트|romance=로맨스|romania=루마니아|romantic=로맨틱|rome=로마|roof=루프|rooftop=루프톱|room=룸|roommate=룸메이트|rooms=룸스|root=루트|roots=루츠|rope=로프|rosa=로사|rose=로즈|rosegold=로즈골드|rosemary=로즈메리|rosso=로소|round=라운드|route=루트|"
    s = s & "router=라우터|royal=로얄|royalty=로열티|rubber=러버|ruby=루비|rug=러그|rugby=럭비|rugbyfootball=럭비풋볼|rum=럼|rumor=루머|run=런|runner=러너|runners=러너스|running=러닝|runway=런웨이|rural=루럴|rush=러시|rushhour=러시아워|russia=러시아|rwanda=르완다|ryan=라이언|saddle=새들|saerom=새롬|saessak=새싹|"
    s = s & "safari=사파리|safe=세이프|safety=세이프티|saffron=사프란|sage=세이지|sahara=사하라|sailing=세일링|sailor=세일러|saint=세인트|sakura=사쿠라|salad=샐러드|salary=샐러리|sale=세일|sales=세일즈|salesman=세일즈맨|sally=샐리|salmon=새먼|salon=살롱|salsa=살사|salt=솔트|salud=살루드|salve=살베|sam=샘|sample=샘플|"
    s = s & "samuel=새뮤얼|sanctuary=생추어리|sand=샌드|sandal=샌들|sandra=샌드라|sandwich=샌드위치|sanfrancisco=샌프란시스코|sanitary=새니터리|santa=산타|santaclaus=산타클로스|sapling=새플링|sapphire=사파이어|sara=사라|sarah=사라|sarang=사랑|sardine=사딘|satan=사탄|satellite=새틀라이트|satin=새틴|satisfy=새티스파이|"
    s = s & "saturn=새턴|sauce=소스|saudi=사우디|saudiarabia=사우디아라비아|sauna=사우나|sausage=소시지|saving=세이빙|savings=세이빙스|saxophone=색소폰|scaffold=스캐폴드|scale=스케일|scaling=스케일링|scan=스캔|scandal=스캔들|scandinavia=스칸디나비아|scanner=스캐너|scarf=스카프|scarlet=스칼렛|scenario=시나리오|scene=신|scent=센트|"
    s = s & "schedule=스케줄|scholar=스칼러|scholarly=스칼럴리|scholars=스칼러스|scholarship=스칼러십|school=스쿨|schoolbus=스쿨버스|schools=스쿨스|science=사이언스|sciences=사이언시스|scoop=스쿱|scooter=스쿠터|scope=스코프|score=스코어|scotchtape=스카치테이프|scotland=스코틀랜드|scout=스카우트|scrap=스크랩|scrapbook=스크랩북|"
    s = s & "screen=스크린|screendoor=스크린도어|script=스크립트|scrum=스크럼|scuba=스쿠버|scubadiving=스쿠버다이빙|sculpture=스컬프처|sea=시|seafood=시푸드|seal=실|sealing=실링|sean=숀|search=서치|searchlight=서치라이트|seashell=시셸|seaside=시사이드|season=시즌|seasons=시즌스|seattle=시애틀|seaview=시뷰|secom=세콤|"
    s = s & "second=세컨드|secret=시크릿|secrets=시크릿츠|sector=섹터|secu=시큐|secure=시큐어|securitech=시큐리텍|securities=시큐리티즈|security=시큐리티|sedan=세단|seed=시드|seeds=시즈|seesaw=시소|sejong=세종|select=셀렉트|selection=셀렉션|self=셀프|selfservice=셀프서비스|seller=셀러|sellers=셀러스|semi=세미|semicon=세미콘|"
    s = s & "semiconductor=세미컨덕터|seminar=세미나|semitech=세미테크|senegal=세네갈|senior=시니어|sense=센스|sensing=센싱|sensor=센서|sensors=센서스|sentinel=센티널|seoul=서울|sepia=세피아|sequence=시퀀스|serbia=세르비아|serenade=세레나데|serenity=세레니티|series=시리즈|serum=세럼|serve=서브|server=서버|servers=서버스|"
    s = s & "service=서비스|servicecenter=서비스센터|services=서비스|serving=서빙|set=세트|seven=세븐|sex=섹스|shabushabu=샤부샤부|shadow=섀도|shake=셰이크|shamanism=샤머니즘|shampoo=샴푸|shanghai=상하이|share=셰어|shares=셰어스|sharing=셰어링|shark=샤크|sharks=샤크스|sheep=십|sheet=시트|shelf=셸프|shell=셸|"
    s = s & "shelter=셸터|sherpa=셰르파|shine=샤인|shining=샤이닝|ship=십|shipping=쉬핑|shirt=셔츠|shirts=셔츠|shock=쇼크|shoe=슈|shoes=슈즈|shop=샵|shopper=쇼퍼|shopping=쇼핑|shoppingbag=쇼핑백|shoppingcenter=쇼핑센터|shoppingmall=쇼핑몰|short=쇼트|shorts=쇼츠|shorttrack=쇼트트랙|shot=샷|shoulderbag=숄더백|"
    s = s & "show=쇼|showcase=쇼케이스|shower=샤워|showhost=쇼호스트|showroom=쇼룸|showwindow=쇼윈도|shrimp=슈림프|shutter=셔터|shuttle=셔틀|shuttlebus=셔틀버스|shuttlecock=셔틀콕|si=시|siberia=시베리아|sicily=시칠리아|side=사이드|sigma=시그마|sign=사인|signal=시그널|signature=시그니처|silent=사일런트|silhouette=실루엣|"
    s = s & "silica=실리카|silicon=실리콘|silk=실크|silver=실버|simple=심플|simply=심플리|simulation=시뮬레이션|simulator=시뮬레이터|sing=싱|singapore=싱가포르|singer=싱어|single=싱글|siren=사이렌|sirius=시리우스|sister=시스터|sisters=시스터스|sitcom=시트콤|site=사이트|six=식스|size=사이즈|skate=스케이트|skateboard=스케이트보드|"
    s = s & "skating=스케이팅|sketch=스케치|sketchbook=스케치북|ski=스키|skiing=스키잉|skill=스킬|skills=스킬스|skin=스킨|skincare=스킨케어|skinlotion=스킨로션|skip=스킵|skirt=스커트|sky=스카이|skydiving=스카이다이빙|skylight=스카이라이트|skyline=스카이라인|skywalk=스카이워크|sleep=슬립|slide=슬라이드|slider=슬라이더|sliding=슬라이딩|"
    s = s & "slim=슬림|slipper=슬리퍼|slogan=슬로건|slovakia=슬로바키아|slovenia=슬로베니아|slow=슬로|slump=슬럼프|small=스몰|smart=스마트|smartcare=스마트케어|smartcity=스마트시티|smartedu=스마트에듀|smartfactory=스마트팩토리|smarthome=스마트홈|smartlink=스마트링크|smartphone=스마트폰|smarttech=스마트테크|smile=스마일|smog=스모그|"
    s = s & "smoothie=스무디|snack=스낵|snacks=스낵스|snake=스네이크|snap=스냅|sneakers=스니커즈|snow=스노|snowboard=스노보드|snowflake=스노플레이크|snowman=스노맨|soap=솝|soapbox=솝박스|soccer=사커|social=소셜|socialmedia=소셜미디어|society=소사이어티|socket=소켓|socks=삭스|soda=소다|sofa=소파|soft=소프트|softball=소프트볼|"
    s = s & "softech=소프텍|software=소프트웨어|softwares=소프트웨어스|soho=소호|soil=소일|sol=솔|solar=솔라|solaris=솔라리스|solartech=솔라테크|sole=솔레|solicitor=솔리시터|solid=솔리드|solo=솔로|solution=솔루션|solutions=솔루션|somalia=소말리아|sommelier=소믈리에|sonata=소나타|song=송|songdo=송도|sonic=소닉|sophia=소피아|"
    s = s & "sophie=소피|soprano=소프라노|sos=에스오에스|soul=소울|sound=사운드|sounds=사운즈|soundtrack=사운드트랙|soup=수프|source=소스|sourcing=소싱|south=사우스|southeast=사우스이스트|southern=서던|southwest=사우스웨스트|souvenir=수비니어|sovereign=소버린|spa=스파|space=스페이스|spacetech=스페이스테크|spaghetti=스파게티|"
    s = s & "spain=스페인|spam=스팸|spammail=스팸메일|sparetire=스페어타이어|spark=스파크|sparkle=스파클|sparkling=스파클링|sparrow=스패로|spazio=스파치오|speaker=스피커|speakers=스피커스|speaking=스피킹|special=스페셜|specialist=스페셜리스트|specialty=스페셜티|spectrum=스펙트럼|speech=스피치|speed=스피드|speedway=스피드웨이|"
    s = s & "spelling=스펠링|sphere=스피어|sphinx=스핑크스|spice=스파이스|spices=스파이시스|spider=스파이더|spike=스파이크|spin=스핀|spinner=스피너|spirit=스피릿|splash=스플래시|splendid=스플렌디드|sponge=스펀지|sponsor=스폰서|spoon=스푼|sports=스포츠|sportscar=스포츠카|sportscenter=스포츠센터|sportsman=스포츠맨|sportswear=스포츠웨어|"
    s = s & "spot=스폿|spotlight=스포트라이트|spray=스프레이|spring=스프링|springs=스프링스|sprinkle=스프링클|sprinkler=스프링클러|sprint=스프린트|sprout=스프라우트|spy=스파이|squad=스쿼드|square=스퀘어|squash=스쿼시|squirrel=스쿼럴|srilanka=스리랑카|stable=스테이블|stadium=스타디움|staff=스태프|staffing=스태핑|stage=스테이지|"
    s = s & "stainless=스테인리스|stamp=스탬프|stand=스탠드|standard=스탠다드|stapler=스테이플러|star=스타|starfish=스타피시|starlight=스타라이트|starry=스타리|stars=스타즈|starship=스타십|start=스타트|startech=스타테크|startup=스타트업|startups=스타트업스|state=스테이트|station=스테이션|status=스테이터스|stay=스테이|stayhome=스테이홈|"
    s = s & "steady=스테디|steadyseller=스테디셀러|steak=스테이크|steakhouse=스테이크하우스|steam=스팀|steamer=스티머|steel=스틸|steels=스틸스|stella=스텔라|stellar=스텔라|stem=스템|step=스텝|stephen=스티븐|stereo=스테레오|steroid=스테로이드|steve=스티브|steven=스티븐|steward=스튜어드|stewardess=스튜어디스|stick=스틱|sticker=스티커|"
    s = s & "stitch=스티치|stock=스톡|stockholm=스톡홀름|stocking=스타킹|stocks=스톡스|stone=스톤|stop=스톱|stopwatch=스톱워치|storage=스토리지|store=스토어|stores=스토어|stories=스토리스|storm=스톰|story=스토리|storytelling=스토리텔링|stove=스토브|straight=스트레이트|strategic=스트래티직|strategy=스트래티지|"
    s = s & "strawberries=스트로베리스|strawberry=스트로베리|stream=스트림|streamer=스트리머|streaming=스트리밍|street=스트리트|stress=스트레스|stretching=스트레칭|strike=스트라이크|striker=스트라이커|strong=스트롱|structure=스트럭처|structures=스트럭처스|student=스튜던트|students=스튜던츠|studio=스튜디오|studios=스튜디오스|study=스터디|"
    s = s & "stuff=스터프|stuntman=스턴트맨|style=스타일|styles=스타일스|styling=스타일링|stylist=스타일리스트|styrofoam=스티로폼|suburb=서버브|success=석세스|sudan=수단|sugar=슈거|suit=슈트|suite=스위트|suits=슈츠|summer=서머|summit=서밋|sun=선|sunday=선데이|sunflower=선플라워|sunglass=선글라스|sunglasses=선글라스|sunny=서니|"
    s = s & "sunrise=선라이즈|sunset=선셋|sunshine=선샤인|suntech=선테크|super=슈퍼|supercomputer=슈퍼컴퓨터|superman=슈퍼맨|supermarket=슈퍼마켓|supernatural=슈퍼내추럴|supernova=슈퍼노바|superstar=슈퍼스타|superwoman=슈퍼우먼|supply=서플라이|support=서포트|supporters=서포터즈|supreme=슈프림|sure=슈어|surf=서프|"
    s = s & "surfing=서핑|surgery=서저리|surgical=서지컬|surplus=서플러스|surprise=서프라이즈|susan=수잔|sushi=스시|sustainable=서스테이너블|suwon=수원|swallow=스왈로|swan=스완|sweater=스웨터|sweden=스웨덴|sweet=스위트|sweetheart=스위트하트|sweets=스위츠|swim=스윔|swimming=스위밍|swimwear=스윔웨어|swing=스윙|swiss=스위스|"
    s = s & "switch=스위치|switzerland=스위스|sydney=시드니|symbol=심벌|symphony=심포니|symposium=심포지엄|sync=싱크|syndrome=신드롬|synergy=시너지|syria=시리아|syrup=시럽|sys=시스|systec=시스텍|systech=시스테크|system=시스템|systems=시스템|table=테이블|tablet=태블릿|tabletpc=태블릿피시|tableware=테이블웨어|tabloid=타블로이드|"
    s = s & "taboo=터부|tackle=태클|taco=타코|taekwondo=태권도|taeyang=태양|tag=태그|tail=테일|tailor=테일러|taipei=타이베이|taiwan=타이완|take=테이크|tale=테일|talent=탤런트|talk=토크|talkshow=토크쇼|tall=톨|tambourine=탬버린|tan=탠|tango=탱고|tank=탱크|tanks=탱크스|tanzania=탄자니아|tape=테이프|tapestry=태피스트리|"
    s = s & "target=타깃|tart=타르트|task=태스크|taste=테이스트|tasty=테이스티|tattoo=타투|tax=택스|taxes=택시스|taxi=택시|tea=티|teacher=티처|teachers=티처스|teaching=티칭|teacup=티컵|teahouse=티하우스|teal=틸|team=팀|teams=팀스|teamwork=팀워크|teas=티스|teaspoon=티스푼|tec=텍|tech=테크|techland=테크랜드|technet=테크넷|"
    s = s & "technical=테크니컬|technics=테크닉스|technique=테크닉|techno=테크노|technologies=테크놀로지|technology=테크놀로지|technos=테크노스|techpia=테크피아|techs=텍스|techwin=테크윈|teck=텍|teddy=테디|teen=틴|teens=틴스|tek=텍|tel=텔|telco=텔코|tele=텔레|telebanking=텔레뱅킹|telecom=텔레콤|"
    s = s & "telecommunication=텔레커뮤니케이션|telecommunications=텔레커뮤니케이션스|telecoms=텔레콤스|telepathy=텔레파시|telescope=텔레스코프|television=텔레비전|temple=템플|tempo=템포|ten=텐|tender=텐더|tennis=테니스|tenor=테너|tent=텐트|tera=테라|terminal=터미널|terra=테라|terrace=테라스|territory=테리토리|terror=테러|"
    s = s & "terrorism=테러리즘|terrorist=테러리스트|test=테스트|texas=텍사스|text=텍스트|textbook=텍스트북|textile=텍스타일|textiles=텍스타일|thailand=타이랜드|thank=땡큐|thanks=땡스|theater=시어터|theatre=시어터|theme=테마|themepark=테마파크|therapeutics=테라퓨틱스|therapy=테라피|thermal=서멀|thermos=서모스|theta=세타|"
    s = s & "think=싱크|thinking=싱킹|thinner=시너|thomas=토머스|thor=토르|three=스리|threshold=스레숄드|thrill=스릴|thriller=스릴러|thumb=섬|thunder=썬더|thunderbolt=선더볼트|thyme=타임|tibet=티베트|ticket=티켓|tickets=티켓츠|tide=타이드|tie=타이|tierra=티에라|tiger=타이거|tigers=타이거스|tights=타이츠|tile=타일|"
    s = s & "tiles=타일스|tim=팀|timber=팀버|time=타임|timecapsule=타임캡슐|timeless=타임리스|timeline=타임라인|timemachine=타임머신|timeout=타임아웃|times=타임스|timing=타이밍|timpani=팀파니|tiny=타이니|tip=팁|tips=팁스|tire=타이어|tires=타이어스|tissue=티슈|titan=타이탄|titanic=타이태닉|titanium=티타늄|title=타이틀|"
    s = s & "toast=토스트|toaster=토스터|today=투데이|toefl=토플|together=투게더|toilet=토일렛|token=토큰|tokyo=도쿄|tollgate=톨게이트|tom=톰|tomato=토마토|tomatoketchup=토마토케첩|tommy=토미|tomorrow=투모로|ton=톤|tone=톤|toner=토너|tony=토니|tool=툴|toolbox=툴박스|tooling=툴링|tools=툴스|toothbrush=투스브러시|top=톱|"
    s = s & "topaz=토파즈|topia=토피아|topic=토픽|topping=토핑|torch=토치|tornado=토네이도|toronto=토론토|toscana=토스카나|toss=토스|total=토털|totem=토템|totemism=토테미즘|touch=터치|touchdown=터치다운|touchscreen=터치스크린|tough=터프|tour=투어|tourism=투어리즘|tournament=토너먼트|tours=투어스|towel=타월|towels=타월스|"
    s = s & "tower=타워|towers=타워스|town=타운|towns=타운스|toy=토이|toys=토이즈|tracer=트레이서|track=트랙|tracker=트래커|tracking=트래킹|tracks=트랙스|tractor=트랙터|trade=트레이딩|trader=트레이더|traders=트레이더스|trading=트레이딩|traffic=트래픽|trail=트레일|trailer=트레일러|train=트레인|trainer=트레이너|training=트레이닝"
    CompanyName_LoanwordData05 = s
End Function

Private Function CompanyName_LoanwordData06() As String
    Dim s As String
    s = "trampoline=트램펄린|tranquil=트랭퀼|transfer=트랜스퍼|transformer=트랜스포머|transistor=트랜지스터|transit=트랜짓|transmission=트랜스미션|transport=트랜스포트|transportation=트랜스포테이션|trap=트랩|travel=트래블|travels=트래블스|treasure=트레저|treasury=트레저리|treat=트리트|tree=트리|treehouse=트리하우스|"
    s = s & "trees=트리스|trekking=트레킹|trench=트렌치|trenchcoat=트렌치코트|trend=트렌드|trends=트렌즈|triangle=트라이앵글|triathlon=트라이애슬론|tribe=트라이브|tribunal=트리뷰널|trick=트릭|trinity=트리니티|trio=트리오|trip=트립|triple=트리플|triumph=트라이엄프|troika=트로이카|trolley=트롤리|trombone=트롬본|tron=트론|tronic=트로닉|"
    s = s & "tronics=트로닉스|tronix=트로닉스|trophy=트로피|tropical=트로피컬|truck=트럭|trucks=트럭스|true=트루|truffle=트러플|trump=트럼프|trumpet=트럼펫|trunk=트렁크|trust=트러스트|trustee=트러스티|trustees=트러스티스|truth=트루스|try=트라이|tshirt=티셔츠|tsunami=쓰나미|tuba=튜바|tube=튜브|tulip=튤립|tumbler=텀블러|tuna=튜나|"
    s = s & "tune=튠|tuning=튜닝|tunnel=터널|turbine=터빈|turbo=터보|turkey=터키|turn=턴|turquoise=터쿼이즈|turtle=터틀|tuscany=토스카나|tutor=튜터|tutoring=튜터링|tutors=튜터스|tuxedo=턱시도|tv=티브이|tva=티바|tvasoft=티바소프트|twilight=트와일라잇|twin=트윈|twinkle=트윙클|twins=트윈스|two=투|twopiece=투피스|type=타입|"
    s = s & "typhoon=타이푼|typing=타이핑|tyre=타이어|ufo=유에프오|uganda=우간다|ukraine=우크라이나|ulsan=울산|ultra=울트라|umbrella=엄브렐라|un=유엔|under=언더|underground=언더그라운드|underwear=언더웨어|underwriting=언더라이팅|unesco=유네스코|uni=유니|unicorn=유니콘|unicorns=유니콘스|uniform=유니폼|union=유니온|uniq=유니크|"
    s = s & "unique=유니크|unis=유니스|unison=유니슨|unit=유닛|unitech=유니테크|united=유나이티드|unitek=유니텍|unity=유니티|universal=유니버설|universe=유니버스|universiade=유니버시아드|university=유니버시티|uniworld=유니월드|uno=우노|upcycle=업사이클|update=업데이트|upgrade=업그레이드|uplift=업리프트|upload=업로드|upper=어퍼|"
    s = s & "upsilon=입실론|uptown=업타운|uranium=우라늄|uranus=우라노스|urban=어반|uruguay=우루과이|usb=유에스비|user=유저|users=유저스|usual=유주얼|utah=유타|utopia=유토피아|uturn=유턴|uzbekistan=우즈베키스탄|vacance=바캉스|vacation=베케이션|vaccine=백신|vacuum=배큐엄|valentineday=밸런타인데이|valley=밸리|valleys=밸리스|"
    s = s & "valor=밸러|value=밸류|values=밸류스|valve=밸브|valves=밸브스|van=밴|vancouver=밴쿠버|vanguard=뱅가드|vanilla=바닐라|vanity=배니티|variety=버라이어티|varietyshow=버라이어티쇼|vaseline=바셀린|vector=벡터|vegan=비건|vegas=베가스|vegetable=베지터블|veggie=베지|vehicle=비히클|vehicles=비히클스|veil=베일|"
    s = s & "velocity=벨로시티|velvet=벨벳|vendor=벤더|vendors=벤더스|veneer=베니어|venezuela=베네수엘라|venice=베니스|vento=벤토|venture=벤처스|venturecapital=벤처캐피탈|venturecapitalist=벤처캐피털리스트|ventures=벤처스|venue=베뉴|venus=비너스|vera=베라|veranda=베란다|verde=베르데|verita=베리타|version=버전|vertex=버텍스|"
    s = s & "very=베리|vest=베스트|vet=벳|veterinary=베테리너리|via=비아|vibe=바이브|victor=빅터|victoria=빅토리아|victory=빅토리|video=비디오|vienna=비엔나|vietnam=베트남|view=뷰|viewer=뷰어|views=뷰스|viewtech=뷰테크|vigor=비거|viking=바이킹|vill=빌|villa=빌라|village=빌리지|ville=빌|vincent=빈센트|vino=비노|"
    s = s & "vintage=빈티지|vinyl=비닐|viola=비올라|violet=바이올렛|violin=바이올린|violinist=바이올리니스트|vip=브이아이피|virginia=버지니아|virtual=버추얼|virus=바이러스|visa=비자|vision=비전|visions=비전스|visiontech=비전테크|visit=비짓|vista=비스타|vistech=비스테크|visual=비주얼|visuals=비주얼스|vita=비타|vital=바이탈|"
    s = s & "vitamin=비타민|viva=비바|vivace=비바체|vivid=비비드|vivo=비보|vlog=브이로그|vocal=보컬|vodka=보드카|voice=보이스|voicephishing=보이스피싱|voila=부알라|volcano=볼케이노|volleyball=발리볼|volt=볼트|volume=볼륨|volunteer=발런티어|vortex=보텍스|voucher=바우처|voyage=보야지|voyager=보이저|waffle=와플|wagon=왜건|"
    s = s & "waiter=웨이터|wake=웨이크|wakeboard=웨이크보드|walk=워크|walker=워커|wall=월|wallet=월렛|walls=월스|walnut=월넛|walter=월터|waltz=왈츠|wanderer=원더러|want=원트|wardrobe=워드로브|ware=웨어|warehouse=웨어하우스|wares=웨어스|warm=웜|wash=워시|washer=워셔|washington=워싱턴|watch=워치|watches=워치스|water=워터|"
    s = s & "waterfall=워터폴|waterpark=워터파크|watt=와트|wave=웨이브|wavelength=웨이브렝스|waves=웨이브스|wax=왁스|way=웨이|wealth=웰스|wear=웨어|wearable=웨어러블|weaver=위버|web=웹|webpage=웹페이지|website=웹사이트|webtoon=웹툰|wedding=웨딩|weddingalbum=웨딩앨범|weddingdress=웨딩드레스|weddingshop=웨딩숍|week=위크|"
    s = s & "weekend=위켄드|weekly=위클리|welcome=웰컴|welding=웰딩|welfare=웰페어|well=웰|wellbeing=웰빙|wellington=웰링턴|wellness=웰니스|west=웨스트|western=웨스턴|whale=웨일|wheel=휠|wheelchair=휠체어|wheels=휠스|whiskey=위스키|whisky=위스키|whisper=위스퍼|white=화이트|whiteboard=화이트보드|whitecollar=화이트칼라|"
    s = s & "wide=와이드|widget=위젯|wifi=와이파이|wig=위그|wild=와일드|wildflower=와일드플라워|will=윌|william=윌리엄|willow=윌로|win=윈|wind=윈드|windmill=윈드밀|window=윈도우|windows=윈도우즈|wine=와인|winery=와이너리|wines=와인스|wing=윙|wings=윙스|wink=윙크|winner=위너|winners=위너스|winter=윈터|wiper=와이퍼|wire=와이어|"
    s = s & "wireless=와이어리스|wiring=와이어링|wisdom=위즈덤|wise=와이즈|wish=위시|wit=위트|with=위드|wizard=위저드|wolf=울프|wolves=울브스|women=우먼|womens=우먼스|wonder=원더|wonderful=원더풀|wonderland=원더랜드|wonderwall=원더월|wood=우드|woodland=우드랜드|woods=우즈|wool=울|woori=우리|word=워드|words=워즈|work=워크|"
    s = s & "worker=워커|workers=워커스|workflow=워크플로|working=워킹|workingholiday=워킹홀리데이|workout=워크아웃|workplace=워크플레이스|workroom=워크룸|works=웍스|workshop=워크숍|world=월드|worldcup=월드컵|worldwide=월드와이드|worx=웍스|wrestling=레슬링|writer=라이터|writers=라이터스|writing=라이팅|xylophone=실로폰|"
    s = s & "yacht=요트|yale=예일|yard=야드|year=이어|yearbook=이어북|yeast=이스트|yellow=옐로|yellowcard=옐로카드|yemen=예멘|yeosu=여수|yes=예스|yoga=요가|yogurt=요거트|york=요크|young=영|youth=유스|youthhostel=유스호스텔|youtube=유튜브|youtuber=유튜버|yoyo=요요|yukon=유콘|yummy=야미|zambia=잠비아|zebra=지브라|zen=젠|"
    s = s & "zenith=제니스|zephyr=제퍼|zero=제로|zest=제스트|zeta=제타|zeus=제우스|zigzag=지그재그|zinc=징크|zip=집|zipper=지퍼|zoe=조이|zone=존|zoo=주|zoom=줌|zurich=취리히"
    CompanyName_LoanwordData06 = s
End Function
' END LOANWORD DICTIONARY

Private Function CompanyName_SpellAlphabetKorean(ByVal textValue As String) As String
    Dim result As String
    Dim i As Long
    For i = 1 To Len(textValue)
        Dim ch As String
        ch = Mid$(textValue, i, 1)
        If CompanyName_IsAsciiLetter(ch) Then
            result = result & CompanyName_AlphabetKorean(ch)
        Else
            result = result & ch
        End If
    Next i
    CompanyName_SpellAlphabetKorean = result
End Function

Private Function CompanyName_AlphabetKorean(ByVal ch As String) As String
    Select Case UCase$(ch)
        Case "A": CompanyName_AlphabetKorean = "에이"
        Case "B": CompanyName_AlphabetKorean = "비"
        Case "C": CompanyName_AlphabetKorean = "씨"
        Case "D": CompanyName_AlphabetKorean = "디"
        Case "E": CompanyName_AlphabetKorean = "이"
        Case "F": CompanyName_AlphabetKorean = "에프"
        Case "G": CompanyName_AlphabetKorean = "지"
        Case "H": CompanyName_AlphabetKorean = "에이치"
        Case "I": CompanyName_AlphabetKorean = "아이"
        Case "J": CompanyName_AlphabetKorean = "제이"
        Case "K": CompanyName_AlphabetKorean = "케이"
        Case "L": CompanyName_AlphabetKorean = "엘"
        Case "M": CompanyName_AlphabetKorean = "엠"
        Case "N": CompanyName_AlphabetKorean = "엔"
        Case "O": CompanyName_AlphabetKorean = "오"
        Case "P": CompanyName_AlphabetKorean = "피"
        Case "Q": CompanyName_AlphabetKorean = "큐"
        Case "R": CompanyName_AlphabetKorean = "알"
        Case "S": CompanyName_AlphabetKorean = "에스"
        Case "T": CompanyName_AlphabetKorean = "티"
        Case "U": CompanyName_AlphabetKorean = "유"
        Case "V": CompanyName_AlphabetKorean = "브이"
        Case "W": CompanyName_AlphabetKorean = "더블유"
        Case "X": CompanyName_AlphabetKorean = "엑스"
        Case "Y": CompanyName_AlphabetKorean = "와이"
        Case "Z": CompanyName_AlphabetKorean = "지"
        Case Else: CompanyName_AlphabetKorean = ch
    End Select
End Function
