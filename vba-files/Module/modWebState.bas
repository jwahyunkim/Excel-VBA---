Attribute VB_Name = "modWebState"
Option Explicit
' 2026-10-27 김좌현 수정 : 입력한 행의 업무 유무·웹 설정만 캐시 갱신하고 구조 변경 시에만 전체 연결 검사
' 2026-10-27 김좌현 수정 : 미리보기·모두 새로고침 전 등록 기준 오류 행 확인과 유효 기준 캐시 보존
' 2026-10-27 김좌현 수정 : 미해결 혼합 기준의 이전 캐시와 캐시 없는 병합의 개별 웹 설정 보존
' 2026-10-27 김좌현 수정 : 빈 행 삽입 시 기존 업무 ID와 웹 설정을 비교해 등록 기준 변경 오탐 방지
' 2026-10-26 김좌현 수정 : 업무 ID와 보호된 웹 설정의 행 이동을 비교해 정상 행 삭제 구분
' 2026-10-23 김좌현 수정 : 웹 미리보기와 등록 전 하위 작업시간을 상위 합계에 반영
' 2026-10-22 김좌현 수정 : 요청번호 연결과 최근 시도를 분리하고 등록 단위 편집 및 구조 잠금 추가
' 2026-10-22 김좌현 수정 : 이력 삭제 후 새로고침 시 남은 웹 연결과 잠금 해제

Public Const WEB_STATE_SHEET_NAME As String = "웹등록_연결"
Private Const WEB_STATE_FIRST_ROW As Long = 2
Private mWebBasisCache As Object
Private mWebRowCache As Object

Public Function WebManagedFields() As Variant
    WebManagedFields = Array("GUBUN", "REQ_UID", "REQ_TIT", "REQ_RMK", "STS", "PGM_MD", "ACT_GUBUN", "ACT_UID", "PGM_NM", "PGM_ID", "ACT_DT_FR", "ACT_DT", "ACT_TIME", "ACT_RMK")
End Function

Public Function WebCurrentSite() As String
    On Error Resume Next
    WebCurrentSite = LCase$(Trim$(CStr(ThisWorkbook.Worksheets(WEB_CONFIG_SHEET_NAME).Range("B2").Value2)))
    On Error GoTo 0
    If Len(WebCurrentSite) > 0 Then
        If Right$(WebCurrentSite, 1) <> "/" Then WebCurrentSite = WebCurrentSite & "/"
    End If
End Function

Private Function WebStateSheet(Optional ByVal create As Boolean = False) As Worksheet
    Dim previous As Object, headers As Variant, c As Long
    On Error Resume Next
    Set WebStateSheet = ThisWorkbook.Worksheets(WEB_STATE_SHEET_NAME)
    On Error GoTo 0
    If Not WebStateSheet Is Nothing Or Not create Then Exit Function
    Set previous = ThisWorkbook.ActiveSheet
    Set WebStateSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    With WebStateSheet
        .Name = WEB_STATE_SHEET_NAME
        headers = Array("업무 ID", "사이트", "실행 계정", "확정 요청번호", "확인중 요청번호", "레벨1 그룹 ID", "등록 기준", "최근 작업", "최근 결과", "최근 시각", "마지막 확인 시각", "마지막 확인값 지문", "등록단위 업무 ID", "전송 예정값 지문", "확인된 요청자 ID")
        For c = 0 To UBound(headers)
            .Cells(1, c + 1).Value2 = headers(c)
        Next c
        .Columns("A:O").NumberFormat = "@"
        .Rows(1).Font.Bold = True
        previous.Activate
        .Visible = xlSheetVeryHidden
        .Protect UserInterfaceOnly:=True
    End With
End Function

Public Sub EnsureWebStateSheet()
    Dim ws As Worksheet
    Set ws = WebStateSheet(True)
    ws.Visible = xlSheetVeryHidden
End Sub

Public Sub MigrateLegacyWebJournal()
    Dim log As Worksheet, stateWs As Worksheet, ws As Worksheet, r As Long, target As Long, rowNum As Long, groupRow As Long
    Dim sourceId As String, outcome As String, requestNo As String, seen As Object, j As Long
    On Error Resume Next
    Set log = ThisWorkbook.Worksheets(WEB_LOG_SHEET_NAME)
    On Error GoTo 0
    If log Is Nothing Then Exit Sub
    Set stateWs = WebStateSheet(True)
    Set seen = CreateObject("Scripting.Dictionary")
    For r = log.Cells(log.Rows.Count, "A").End(xlUp).Row To 2 Step -1
        sourceId = CStr(log.Cells(r, "C").Value2)
        outcome = CStr(log.Cells(r, "E").Value2)
        requestNo = CStr(log.Cells(r, "D").Value2)
        If Len(sourceId) = 0 Then GoTo NextLegacy
        ' New journal rows already carry an explicit site and are represented by
        ' their site-scoped connection record. They must never be rebound to the
        ' currently selected site while migrating older workbooks.
        If Len(CStr(log.Cells(r, "L").Value2)) > 0 Then GoTo NextLegacy
        If seen.Exists(sourceId) Then GoTo NextLegacy
        seen(sourceId) = True
        If WebTaskHasStateAnySite(sourceId) Then GoTo NextLegacy
        target = WebStateRow(sourceId)
        If target > 0 Then GoTo NextLegacy
        For j = log.Cells(log.Rows.Count, "A").End(xlUp).Row To 2 Step -1
            If CStr(log.Cells(j, "C").Value2) = sourceId And CStr(log.Cells(j, "E").Value2) = "등록완료" And Len(CStr(log.Cells(j, "L").Value2)) = 0 Then
                outcome = "등록완료"
                requestNo = CStr(log.Cells(j, "D").Value2)
                Exit For
            End If
        Next j
        If outcome <> "등록완료" And outcome <> "등록 시작" And outcome <> "결과 미확인" Then GoTo NextLegacy
        For Each ws In ThisWorkbook.Worksheets
            If CStr(ws.Cells(HEADER_ROW, COL_REQUEST).Value2) = "요청 내용" Then
                rowNum = WebFindTaskRow(ws, sourceId)
                If rowNum > 0 Then Exit For
            End If
        Next ws
        If rowNum = 0 Then GoTo NextLegacy
        target = WebStateRow(sourceId, True)
        groupRow = WebGroupRootRow(ws, rowNum)
        stateWs.Unprotect
        stateWs.Cells(target, "C").Value2 = CStr(ThisWorkbook.Worksheets(WEB_CONFIG_SHEET_NAME).Range("B3").Value2)
        If outcome = "등록완료" Then stateWs.Cells(target, "D").Value2 = requestNo Else stateWs.Cells(target, "E").Value2 = requestNo
        If groupRow > 0 Then
            stateWs.Cells(target, "F").Value2 = GetWebTaskId(ws, groupRow)
            stateWs.Cells(target, "G").Value2 = CStr(ws.Cells(groupRow, COL_WEB_LEVEL).Value2)
        End If
        stateWs.Cells(target, "H").Value2 = "이전 이력"
        stateWs.Cells(target, "I").Value2 = "기존이력 확인필요"
        stateWs.Protect UserInterfaceOnly:=True
NextLegacy:
    Next r
End Sub

Private Function WebTaskHasStateAnySite(ByVal sourceId As String) As Boolean
    Dim ws As Worksheet, r As Long
    Set ws = WebStateSheet()
    If ws Is Nothing Then Exit Function
    For r = WEB_STATE_FIRST_ROW To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If CStr(ws.Cells(r, "A").Value2) = sourceId Then
            WebTaskHasStateAnySite = True
            Exit Function
        End If
    Next r
End Function

Private Function WebHistoryKey(ByVal sourceId As String, ByVal site As String, ByVal requestNo As String) As String
    site = LCase$(Trim$(site))
    If Len(site) > 0 Then
        If Right$(site, 1) <> "/" Then site = site & "/"
    End If
    WebHistoryKey = sourceId & vbNullChar & site & vbNullChar & requestNo
End Function

Public Function ReconcileDeletedWebHistory(ByVal ws As Worksheet) As Boolean
    Dim stateWs As Worksheet, log As Worksheet, history As Object, outcomes As Object, cleared As Object
    Dim entries As Variant, r As Long, lastRow As Long, taskLastRow As Long, owner As Long, sourceId As String, site As String
    Dim requestNo As String, pendingNo As String, outcome As String, hasHistory As Boolean
    Dim resultRange As Range, stateUnprotected As Boolean, errorNumber As Long, errorText As String
    Set stateWs = WebStateSheet()
    If stateWs Is Nothing Then Exit Function
    Set history = CreateObject("Scripting.Dictionary")
    Set outcomes = CreateObject("Scripting.Dictionary")
    Set cleared = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    Set log = ThisWorkbook.Worksheets(WEB_LOG_SHEET_NAME)
    On Error GoTo Failed
    If Not log Is Nothing Then
        lastRow = log.Cells(log.Rows.Count, "C").End(xlUp).Row
        If lastRow >= 2 Then
            entries = log.Range("C2:L" & lastRow).Value2
            For r = 1 To UBound(entries, 1)
                If Len(CStr(entries(r, 1))) > 0 And Len(CStr(entries(r, 3))) > 0 Then
                    history(WebHistoryKey(CStr(entries(r, 1)), CStr(entries(r, 10)), CStr(entries(r, 2)))) = True
                    outcomes(WebHistoryKey(CStr(entries(r, 1)), CStr(entries(r, 10)), CStr(entries(r, 3)))) = True
                End If
            Next r
        End If
    End If
    For r = WEB_STATE_FIRST_ROW To stateWs.Cells(stateWs.Rows.Count, "A").End(xlUp).Row
        sourceId = CStr(stateWs.Cells(r, "A").Value2)
        site = CStr(stateWs.Cells(r, "B").Value2)
        outcome = CStr(stateWs.Cells(r, "I").Value2)
        If Len(sourceId) = 0 Or Len(outcome) = 0 Then GoTo NextState
        If outcome = "이력 삭제" Then
            If site = WebCurrentSite() Then cleared(sourceId) = True
            GoTo NextState
        End If
        requestNo = CStr(stateWs.Cells(r, "D").Value2)
        pendingNo = CStr(stateWs.Cells(r, "E").Value2)
        If Len(requestNo) = 0 Then requestNo = pendingNo
        hasHistory = history.Exists(WebHistoryKey(sourceId, site, requestNo))
        If Len(requestNo) = 0 Then hasHistory = outcomes.Exists(WebHistoryKey(sourceId, site, outcome))
        If Len(pendingNo) > 0 Then hasHistory = hasHistory Or history.Exists(WebHistoryKey(sourceId, site, pendingNo))
        If CStr(stateWs.Cells(r, "H").Value2) = "이전 이력" Then _
            hasHistory = hasHistory Or history.Exists(WebHistoryKey(sourceId, vbNullString, requestNo))
        If Not hasHistory Then
            If Not stateUnprotected Then stateWs.Unprotect: stateUnprotected = True
            stateWs.Range("C" & r & ":O" & r).ClearContents
            stateWs.Cells(r, "H").Value2 = "이력 삭제"
            stateWs.Cells(r, "I").Value2 = "이력 삭제"
            stateWs.Cells(r, "J").Value2 = Format$(Now, "yyyy-mm-dd hh:nn:ss")
            If site = WebCurrentSite() Then cleared(sourceId) = True
            ReconcileDeletedWebHistory = True
        End If
NextState:
    Next r
    If stateUnprotected Then stateWs.Protect UserInterfaceOnly:=True
    If cleared.Count = 0 Then Exit Function
    taskLastRow = GetLastDataRow(ws)
    For r = DATA_START_ROW To taskLastRow
        If cleared.Exists(GetWebTaskId(ws, r)) Then
            owner = WebRegistrationRootRow(ws, r, taskLastRow)
            If owner = r Then
                Set resultRange = ws.Range(COL_WEB_RESULT & r & ":" & COL_WEB_RESULT & GetTaskSubtreeEndRow(ws, r, taskLastRow))
            ElseIf owner = 0 Then
                Set resultRange = ws.Cells(r, COL_WEB_RESULT)
            Else
                GoTo NextTask
            End If
            If Application.CountA(resultRange) > 0 Then
                resultRange.ClearContents
                ReconcileDeletedWebHistory = True
            End If
        End If
NextTask:
    Next r
    Exit Function
Failed:
    errorNumber = Err.Number: errorText = Err.Description
    On Error Resume Next
    If stateUnprotected Then stateWs.Protect UserInterfaceOnly:=True
    On Error GoTo 0
    Err.Raise errorNumber, "ReconcileDeletedWebHistory", errorText
End Function

Public Function WebBasisValueIsValid(ByVal raw As Variant) As Boolean
    On Error GoTo InvalidValue
    If IsError(raw) Or IsEmpty(raw) Or IsNull(raw) Then Exit Function
    If VarType(raw) = vbBoolean Then Exit Function
    If Not IsNumeric(raw) Then Exit Function
    If CDbl(raw) < 1 Or CDbl(raw) > 3 Then Exit Function
    If CDbl(raw) <> Fix(CDbl(raw)) Then Exit Function
    WebBasisValueIsValid = True
InvalidValue:
End Function

Public Function WebTaskBasisIssues(ByVal ws As Worksheet) As String
    Const MAX_DISPLAY_ERROR_COUNT As Long = 20
    Dim r As Long, lastRow As Long, groupRow As Long, groupBasis As Long, issueCount As Long
    Dim raw As Variant, defaultBasis As Variant, reason As String, issueText As String, newTask As Boolean
    Dim config As Worksheet
    If ws Is Nothing Then Exit Function
    On Error Resume Next
    Set config = ws.Parent.Worksheets(WEB_CONFIG_SHEET_NAME)
    On Error GoTo 0
    If Not config Is Nothing Then defaultBasis = config.Range("B6").Value2
    lastRow = GetLastDataRow(ws)
    For r = DATA_START_ROW To lastRow
        If HasTaskContent(ws, r) Then
            raw = ws.Cells(r, COL_WEB_LEVEL).Value2
            newTask = (Len(GetWebTaskId(ws, r)) = 0)
            If GetTaskLevel(ws, r) = 1 Then
                groupRow = r
                groupBasis = 0
                If WebBasisValueIsValid(raw) Then
                    groupBasis = CLng(raw)
                ElseIf Not IsError(raw) Then
                    If Len(Trim$(CStr(raw))) = 0 And newTask Then
                        If WebBasisValueIsValid(defaultBasis) Then groupBasis = CLng(defaultBasis)
                    End If
                End If
            End If
            reason = vbNullString
            If IsError(raw) Then
                reason = "등록 기준에 셀 오류가 있습니다. 1, 2, 3 중에서 선택하세요."
            ElseIf Len(Trim$(CStr(raw))) = 0 Then
                If Not newTask Then reason = "등록 기준이 비어 있습니다. 1, 2, 3 중에서 선택하세요."
            ElseIf Not WebBasisValueIsValid(raw) Then
                reason = "등록 기준은 1, 2, 3 중에서 선택하세요."
            ElseIf groupRow > 0 And groupBasis > 0 Then
                If CLng(raw) <> groupBasis Then
                    reason = "같은 레벨1 그룹의 " & COL_WEB_LEVEL & CStr(groupRow) & _
                             " 기준(" & CStr(groupBasis) & ")과 다릅니다."
                End If
            End If
            If Len(reason) > 0 Then
                issueCount = issueCount + 1
                If issueCount <= MAX_DISPLAY_ERROR_COUNT Then
                    If Len(issueText) > 0 Then issueText = issueText & vbCrLf
                    issueText = issueText & "- " & CStr(r) & "행 (" & COL_WEB_LEVEL & CStr(r) & "): " & reason
                End If
            End If
        End If
    Next r
    If issueCount > MAX_DISPLAY_ERROR_COUNT Then
        issueText = issueText & vbCrLf & "- 그 외 " & CStr(issueCount - MAX_DISPLAY_ERROR_COUNT) & "건"
    End If
    WebTaskBasisIssues = issueText
End Function

Public Sub AssertWebTaskBases(ByVal ws As Worksheet)
    Dim issues As String
    issues = WebTaskBasisIssues(ws)
    If Len(issues) > 0 Then
        Err.Raise vbObjectError + 2612, "AssertWebTaskBases", _
                  "웹 등록 기준에 문제가 있습니다. 해당 행을 수정한 뒤 다시 실행하세요." & vbCrLf & vbCrLf & issues
    End If
End Sub

Public Sub RememberWebGroupBases(ByVal ws As Worksheet)
    Dim r As Long, raw As Variant, key As String, lastRow As Long
    If mWebBasisCache Is Nothing Then Set mWebBasisCache = CreateObject("Scripting.Dictionary")
    If mWebRowCache Is Nothing Then Set mWebRowCache = CreateObject("Scripting.Dictionary")
    lastRow = GetLastDataRow(ws)
    If Len(WebTaskBasisIssues(ws)) = 0 Then
        For r = DATA_START_ROW To lastRow
            If HasTaskContent(ws, r) And GetTaskLevel(ws, r) = 1 Then
                raw = ws.Cells(r, COL_WEB_LEVEL).Value2
                If WebBasisValueIsValid(raw) Then
                    key = GetWebTaskId(ws, r)
                    If Len(key) > 0 Then mWebBasisCache(key) = CLng(raw)
                End If
            End If
        Next r
    End If
    mWebRowCache(ws.CodeName) = WebRowSettingsSnapshot(ws, lastRow)
End Sub

Private Function WebRowSettingsSnapshot(ByVal ws As Worksheet, ByVal lastRow As Long, _
                                        Optional ByVal firstRow As Long = DATA_START_ROW) As Variant
    Dim rowSettings() As String, values As Variant, content As Variant, r As Long, resultColumn As Long
    ReDim rowSettings(0 To Application.Max(0, lastRow - firstRow + 1))
    rowSettings(0) = CStr(lastRow)
    If lastRow >= firstRow Then
        values = ws.Range(COL_WEB_LEVEL & firstRow & ":" & COL_WEB_TASK_ID & lastRow).Value2
        content = ws.Range(COL_REQUEST & firstRow & ":" & COL_MODIFICATION & lastRow).Value2
        resultColumn = ws.Range(COL_WEB_RESULT & "1").Column - ws.Range(COL_WEB_LEVEL & "1").Column + 1
        For r = 1 To UBound(values, 1)
            rowSettings(r) = WebRowSettingSignature(values, r, resultColumn, WebCachedContentPresent(content(r, 1), content(r, 2)))
        Next r
    End If
    WebRowSettingsSnapshot = rowSettings
End Function

Private Function WebCachedContentPresent(ByVal requestValue As Variant, ByVal modificationValue As Variant) As Boolean
    If IsError(requestValue) Or IsError(modificationValue) Then
        WebCachedContentPresent = True
    Else
        WebCachedContentPresent = (Len(Trim$(CStr(requestValue))) > 0 Or Len(Trim$(CStr(modificationValue))) > 0)
    End If
End Function

Private Function WebRowSettingSignature(ByRef values As Variant, ByVal rowIndex As Long, _
                                        ByVal resultColumn As Long, ByVal hasContent As Boolean) As String
    Dim c As Long, raw As Variant, value As String
    If hasContent Then WebRowSettingSignature = "1|" Else WebRowSettingSignature = "0|"
    For c = 1 To UBound(values, 2)
        ' Uploads change Y/N and the result automatically; neither is a row identity setting.
        If c <> resultColumn Then
            raw = values(rowIndex, c)
            If IsError(raw) Then value = "#ERROR" Else value = CStr(raw)
            WebRowSettingSignature = WebRowSettingSignature & CStr(VarType(raw)) & ":" & CStr(Len(value)) & ":" & value
        End If
    Next c
End Function

Public Function WebCachedLastDataRow(ByVal ws As Worksheet) As Long
    Dim cached As Variant
    If mWebRowCache Is Nothing Then Exit Function
    If Not mWebRowCache.Exists(ws.CodeName) Then Exit Function
    cached = mWebRowCache(ws.CodeName)
    WebCachedLastDataRow = CLng(cached(0))
End Function

Public Function WebTaskContentStructureChanged(ByVal ws As Worksheet, ByVal target As Range) As Boolean
    Dim changed As Range, area As Range, beyond As Range, found As Range
    Dim cached As Variant, cachedLast As Long, r As Long, lastRow As Long, firstAddress As String
    Dim wasPresent As Boolean, isPresent As Boolean, signature As String
    If ws Is Nothing Or target Is Nothing Then Exit Function
    For Each area In target.Areas
        If area.Columns.Count = ws.Columns.Count And area.Row + area.Rows.Count - 1 >= DATA_START_ROW Then
            WebTaskContentStructureChanged = True
            Exit Function
        End If
    Next area
    Set changed = Intersect(target, Union(ws.Range(COL_LEVEL & DATA_START_ROW & ":" & COL_LEVEL & ws.Rows.Count), _
                                         ws.Range(COL_WEB_LEVEL & DATA_START_ROW & ":" & COL_WEB_LEVEL & ws.Rows.Count), _
                                         ws.Range(COL_WEB_TASK_ID & DATA_START_ROW & ":" & COL_WEB_TASK_ID & ws.Rows.Count)))
    If Not changed Is Nothing Then
        WebTaskContentStructureChanged = True
        Exit Function
    End If
    Set changed = Intersect(target, ws.Range(COL_REQUEST & DATA_START_ROW & ":" & COL_MODIFICATION & ws.Rows.Count))
    If changed Is Nothing Then Exit Function
    If mWebRowCache Is Nothing Then
        WebTaskContentStructureChanged = True
        Exit Function
    End If
    If Not mWebRowCache.Exists(ws.CodeName) Then
        WebTaskContentStructureChanged = True
        Exit Function
    End If
    cached = mWebRowCache(ws.CodeName)
    cachedLast = CLng(cached(0))
    For Each area In changed.Areas
        lastRow = Application.Min(cachedLast, area.Row + area.Rows.Count - 1)
        For r = area.Row To lastRow
            signature = Left$(CStr(cached(r - DATA_START_ROW + 1)), 2)
            If signature <> "0|" And signature <> "1|" Then
                WebTaskContentStructureChanged = True
                Exit Function
            End If
            wasPresent = (signature = "1|")
            isPresent = WebCachedContentPresent(ws.Cells(r, COL_REQUEST).Value2, ws.Cells(r, COL_MODIFICATION).Value2)
            If wasPresent <> isPresent Then
                WebTaskContentStructureChanged = True
                Exit Function
            End If
        Next r
        If area.Row + area.Rows.Count - 1 > cachedLast Then
            Set beyond = Intersect(area, ws.Rows(Application.Max(DATA_START_ROW, cachedLast + 1) & ":" & ws.Rows.Count))
            If Not beyond Is Nothing Then
                Set found = beyond.Find(What:="*", After:=beyond.Cells(beyond.Cells.CountLarge), LookIn:=xlValues, _
                                        LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False, SearchFormat:=False)
                If Not found Is Nothing Then
                    firstAddress = found.Address
                    Do
                        If WebCachedContentPresent(ws.Cells(found.Row, COL_REQUEST).Value2, ws.Cells(found.Row, COL_MODIFICATION).Value2) Then
                            WebTaskContentStructureChanged = True
                            Exit Function
                        End If
                        Set found = beyond.FindNext(found)
                        If found Is Nothing Then Exit Do
                    Loop While found.Address <> firstAddress
                End If
            End If
        End If
    Next area
End Function

Public Sub UpdateWebRowCacheForChange(ByVal ws As Worksheet, ByVal target As Range)
    Dim changed As Range, tailChanges As Range, area As Range, cached As Variant, partial As Variant
    Dim oldLast As Long, lastRow As Long, firstRow As Long, endRow As Long, r As Long, rowIndex As Long
    If ws Is Nothing Or target Is Nothing Then Exit Sub
    If mWebRowCache Is Nothing Then Exit Sub
    If Not mWebRowCache.Exists(ws.CodeName) Then Exit Sub
    If target.Areas.Count = 1 And target.Rows.Count = 1 And target.Row >= DATA_START_ROW And _
       target.Column >= ws.Columns(COL_REQUEST).Column And _
       target.Column + target.Columns.Count - 1 <= ws.Columns(COL_MODIFICATION).Column Then
        cached = mWebRowCache(ws.CodeName)
        oldLast = CLng(cached(0))
        If target.Row <= oldLast Then
            rowIndex = target.Row - DATA_START_ROW + 1
            If Len(CStr(cached(rowIndex))) >= 2 Then
                If WebCachedContentPresent(ws.Cells(target.Row, COL_REQUEST).Value2, _
                                           ws.Cells(target.Row, COL_MODIFICATION).Value2) Then
                    cached(rowIndex) = "1|" & Mid$(CStr(cached(rowIndex)), 3)
                Else
                    cached(rowIndex) = "0|" & Mid$(CStr(cached(rowIndex)), 3)
                End If
                mWebRowCache(ws.CodeName) = cached
                Exit Sub
            End If
        End If
    End If
    Set changed = Intersect(target, Union(ws.Range(COL_WEB_LEVEL & DATA_START_ROW & ":" & COL_WEB_PROGRAM_ID & ws.Rows.Count), _
                                         ws.Range(COL_WEB_TASK_ID & DATA_START_ROW & ":" & COL_MODIFICATION & ws.Rows.Count)))
    Set tailChanges = Intersect(target, Union(ws.Range(COL_LEVEL & DATA_START_ROW & ":" & COL_MINOR_CATEGORY & ws.Rows.Count), _
                                             ws.Range(COL_REQUEST & DATA_START_ROW & ":" & COL_MODIFICATION & ws.Rows.Count), _
                                             ws.Range(COL_NOTE & DATA_START_ROW & ":" & COL_ACTUAL_END & ws.Rows.Count), _
                                             ws.Range(COL_MANUAL_STATUS & DATA_START_ROW & ":" & COL_WEEKLY_REPORT & ws.Rows.Count)))
    If changed Is Nothing And tailChanges Is Nothing Then Exit Sub
    cached = mWebRowCache(ws.CodeName)
    oldLast = CLng(cached(0))
    lastRow = oldLast
    If Not tailChanges Is Nothing Then
        For Each area In tailChanges.Areas
            If area.Row + area.Rows.Count - 1 >= oldLast Then
                lastRow = GetLastDataRow(ws)
                Exit For
            End If
        Next area
    End If
    If lastRow <> oldLast Then
        ReDim Preserve cached(0 To Application.Max(0, lastRow - DATA_START_ROW + 1))
        cached(0) = CStr(lastRow)
        If lastRow > oldLast Then
            firstRow = Application.Max(DATA_START_ROW, oldLast + 1)
            partial = WebRowSettingsSnapshot(ws, lastRow, firstRow)
            For r = 1 To UBound(partial)
                cached(firstRow - DATA_START_ROW + r) = partial(r)
            Next r
        End If
    End If
    If Not changed Is Nothing And lastRow >= DATA_START_ROW Then
        Set changed = Intersect(changed, ws.Rows(DATA_START_ROW & ":" & lastRow))
        If Not changed Is Nothing Then
            For Each area In changed.Areas
                firstRow = area.Row
                endRow = firstRow + area.Rows.Count - 1
                partial = WebRowSettingsSnapshot(ws, endRow, firstRow)
                For r = 1 To UBound(partial)
                    rowIndex = firstRow - DATA_START_ROW + r
                    cached(rowIndex) = partial(r)
                Next r
            Next area
        End If
    End If
    mWebRowCache(ws.CodeName) = cached
End Sub

Public Function WebRowDeletionKeepsSettings(ByVal ws As Worksheet, ByVal target As Range) As Boolean
    Dim area As Range, previous As Variant, current As Variant, previousIndex As Long, lastRow As Long, r As Long
    If mWebRowCache Is Nothing Then Exit Function
    If Not mWebRowCache.Exists(ws.CodeName) Then Exit Function
    For Each area In target.Areas
        If area.Columns.Count <> ws.Columns.Count Then Exit Function
    Next area
    previous = mWebRowCache(ws.CodeName)
    lastRow = GetLastDataRow(ws)
    If lastRow >= CLng(previous(0)) Then Exit Function
    current = WebRowSettingsSnapshot(ws, lastRow)

    ' A deletion removes rows while every surviving identity and protected value
    ' keeps its order. Whole-row pastes that edit those values must use normal checks.
    previousIndex = 1
    For r = 1 To UBound(current)
        Do While previousIndex <= UBound(previous)
            If previous(previousIndex) = current(r) Then Exit Do
            previousIndex = previousIndex + 1
        Loop
        If previousIndex > UBound(previous) Then Exit Function
        previousIndex = previousIndex + 1
    Next r
    WebRowDeletionKeepsSettings = True
End Function

Public Function WebRowInsertionKeepsSettings(ByVal ws As Worksheet, ByVal target As Range) As Boolean
    Dim area As Range, previous As Variant, current As Variant, previousIndex As Long
    Dim lastRow As Long, insertedRows As Long, r As Long, rowNum As Long, endRow As Long
    If mWebRowCache Is Nothing Then Exit Function
    If Not mWebRowCache.Exists(ws.CodeName) Then Exit Function
    If target.Areas.Count <> 1 Then Exit Function
    Set area = target.Areas(1)
    If area.Columns.Count <> ws.Columns.Count Or area.Row < DATA_START_ROW Then Exit Function
    endRow = area.Row + area.Rows.Count - 1
    ' A native blank-row insertion has no task values or copied identity of its own.
    If Application.CountA(Intersect(area, ws.Range("A:" & COL_STATUS))) > 0 Then Exit Function
    previous = mWebRowCache(ws.CodeName)
    lastRow = GetLastDataRow(ws)
    If lastRow < CLng(previous(0)) Then Exit Function
    If area.Row <= lastRow Then insertedRows = Application.Min(area.Rows.Count, lastRow - area.Row + 1)
    If lastRow - CLng(previous(0)) <> insertedRows Then Exit Function
    current = WebRowSettingsSnapshot(ws, lastRow)

    ' Skip only the newly inserted blank rows. Every existing identity and protected
    ' web value must move by exactly that gap; row pastes still use normal edit checks.
    previousIndex = 1
    For r = 1 To UBound(current)
        rowNum = DATA_START_ROW + r - 1
        If rowNum < area.Row Or rowNum > endRow Then
            If previousIndex > UBound(previous) Then Exit Function
            If current(r) <> previous(previousIndex) Then Exit Function
            previousIndex = previousIndex + 1
        End If
    Next r
    If previousIndex <> UBound(previous) + 1 Then Exit Function
    WebRowInsertionKeepsSettings = True
End Function

Public Function WebBasisMergePlan(ByVal ws As Worksheet, ByVal groupRow As Long, ByVal newBasis As Long) As Object
    Dim result As Object, fields As Variant, oldBasis As Long, groupEnd As Long, r As Long, child As Long
    Dim field As Variant, newEnd As Long, consensus As String, hasValue As Boolean, key As String, includeSource As Boolean
    Set result = CreateObject("Scripting.Dictionary")
    fields = Array(COL_WEB_ENABLED, COL_WEB_REQUESTER, COL_WEB_ACTION, COL_WEB_STATUS, COL_WEB_MODULE, COL_WEB_HANDLER, COL_WEB_PROGRAM_ID)
    key = GetWebTaskId(ws, groupRow)
    If Not mWebBasisCache Is Nothing Then
        If mWebBasisCache.Exists(key) Then oldBasis = CLng(mWebBasisCache(key))
    End If
    groupEnd = GetTaskSubtreeEndRow(ws, groupRow, GetLastDataRow(ws))
    For r = groupRow To groupEnd
        If IsWebUploadRow(ws, r, newBasis, groupEnd) Then
            newEnd = GetTaskSubtreeEndRow(ws, r, groupEnd)
            For Each field In fields
                hasValue = False: consensus = vbNullString
                For child = r To newEnd
                    If oldBasis = 0 Then
                        includeSource = HasTaskContent(ws, child)
                    Else
                        includeSource = IsWebUploadRow(ws, child, oldBasis, groupEnd)
                    End If
                    If includeSource Then
                        If Not hasValue Then
                            consensus = CStr(ws.Cells(child, CStr(field)).Value2)
                            hasValue = True
                        ElseIf consensus <> CStr(ws.Cells(child, CStr(field)).Value2) Then
                            Err.Raise vbObjectError + 2610, , "등록 기준을 바꾸면 서로 다른 웹 설정이 한 건으로 합쳐집니다. 먼저 기존 등록 단위의 " & _
                                CStr(ws.Cells(HEADER_ROW, CStr(field)).Value2) & " 값을 통일하세요."
                        End If
                    End If
                Next child
                If hasValue Then result(CStr(r) & ":" & CStr(ws.Range(CStr(field) & "1").Column)) = consensus
            Next field
        End If
    Next r
    Set WebBasisMergePlan = result
End Function

Private Function WebStateRow(ByVal sourceId As String, Optional ByVal create As Boolean = False) As Long
    Dim ws As Worksheet, r As Long
    Set ws = WebStateSheet(create)
    If ws Is Nothing Then Exit Function
    For r = WEB_STATE_FIRST_ROW To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If CStr(ws.Cells(r, "A").Value2) = sourceId And CStr(ws.Cells(r, "B").Value2) = WebCurrentSite() Then
            WebStateRow = r
            Exit Function
        End If
    Next r
    If create Then
        WebStateRow = Application.Max(WEB_STATE_FIRST_ROW, ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1)
        ws.Unprotect
        ws.Cells(WebStateRow, "A").Value2 = sourceId
        ws.Cells(WebStateRow, "B").Value2 = WebCurrentSite()
        ws.Protect UserInterfaceOnly:=True
    End If
End Function

Public Function WebTaskState(ByVal sourceId As String) As Object
    Dim result As Object, ws As Worksheet, r As Long, fields As Variant, c As Long
    Set result = CreateObject("Scripting.Dictionary")
    fields = Array("SourceId", "Site", "Account", "RequestNo", "PendingNo", "GroupId", "Basis", "Operation", "Outcome", "AttemptedAt", "ConfirmedAt", "Baseline", "Members", "PendingSnapshot", "RequesterCode")
    Set ws = WebStateSheet()
    r = WebStateRow(sourceId)
    For c = 0 To UBound(fields)
        If r = 0 Then
            result.Add CStr(fields(c)), vbNullString
        Else
            result.Add CStr(fields(c)), CStr(ws.Cells(r, c + 1).Value2)
        End If
    Next c
    Set WebTaskState = result
End Function

' Two modular hashes plus length avoid storing long report bodies in a single cell.
' Each managed field is compared independently, including an explicit empty value.
Private Function WebValueFingerprint(ByVal value As String) As String
    Dim a As Double, b As Double, i As Long, code As Long
    value = Replace(Replace(value, vbCrLf, vbLf), vbCr, vbLf)
    a = 7: b = 11
    For i = 1 To Len(value)
        code = AscW(Mid$(value, i, 1))
        If code < 0 Then code = code + 65536
        a = a * 131# + code
        a = a - Fix(a / 2147483629#) * 2147483629#
        b = b * 137# + code
        b = b - Fix(b / 2147483587#) * 2147483587#
    Next i
    WebValueFingerprint = CStr(Len(value)) & ":" & Format$(a, "0") & ":" & Format$(b, "0")
End Function

Public Function WebValuesFingerprint(ByVal values As Object, Optional ByVal legacy As Boolean = False) As String
    Dim field As Variant, value As String
    For Each field In WebManagedFields()
        If legacy And field = "ACT_RMK" Then Exit For
        If Not values.Exists(CStr(field)) Then
            WebValuesFingerprint = WebValuesFingerprint & CStr(field) & "=?|"
        Else
            value = CStr(values(CStr(field)))
            WebValuesFingerprint = WebValuesFingerprint & CStr(field) & "=" & WebValueFingerprint(value) & "|"
        End If
    Next field
End Function

Public Function WebGroupRootRow(ByVal ws As Worksheet, ByVal rowNum As Long) As Long
    Dim r As Long
    For r = rowNum To DATA_START_ROW Step -1
        If HasTaskContent(ws, r) And GetTaskLevel(ws, r) = 1 Then
            WebGroupRootRow = r
            Exit Function
        End If
    Next r
End Function

Public Function WebRegistrationRootRow(ByVal ws As Worksheet, ByVal rowNum As Long, Optional ByVal lastDataRow As Long = 0) As Long
    Dim groupRow As Long, groupEnd As Long, basis As Long, r As Long, raw As Variant
    groupRow = WebGroupRootRow(ws, rowNum)
    If groupRow = 0 Then Exit Function
    raw = ws.Cells(groupRow, COL_WEB_LEVEL).Value2
    If IsError(raw) Then Exit Function
    If Not IsNumeric(raw) Then Exit Function
    If CDbl(raw) < 1 Or CDbl(raw) > 3 Or CDbl(raw) <> Fix(CDbl(raw)) Then Exit Function
    basis = CLng(raw)
    If lastDataRow = 0 Then lastDataRow = GetLastDataRow(ws)
    groupEnd = GetTaskSubtreeEndRow(ws, groupRow, lastDataRow)
    For r = rowNum To groupRow Step -1
        If IsWebUploadRow(ws, r, basis, groupEnd) Then
            If GetTaskSubtreeEndRow(ws, r, groupEnd) >= rowNum Then
                WebRegistrationRootRow = r
                Exit Function
            End If
        End If
    Next r
End Function

Public Function WebStateUnresolved(ByVal state As Object) As Boolean
    Select Case CStr(state("Outcome"))
        Case "등록 시작", "갱신 시작", "결과 미확인", "갱신 결과 미확인", "갱신 일부저장", "기존이력 확인필요", "삭제 확인 필요"
            WebStateUnresolved = True
    End Select
End Function

Private Function WebHasAnyConnection(ByVal sourceId As String) As Boolean
    Dim ws As Worksheet, r As Long, outcome As String
    Set ws = WebStateSheet()
    If ws Is Nothing Then Exit Function
    For r = WEB_STATE_FIRST_ROW To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If CStr(ws.Cells(r, "A").Value2) = sourceId Then
            outcome = CStr(ws.Cells(r, "I").Value2)
            If Len(CStr(ws.Cells(r, "D").Value2)) > 0 Or outcome = "등록 시작" Or outcome = "갱신 시작" Or _
               outcome = "결과 미확인" Or outcome = "갱신 결과 미확인" Or outcome = "갱신 일부저장" Or outcome = "기존이력 확인필요" Then
                WebHasAnyConnection = True
                Exit Function
            End If
        End If
    Next r
End Function

Public Function WebTaskHasOtherSiteConnection(ByVal sourceId As String) As Boolean
    Dim ws As Worksheet, r As Long
    Set ws = WebStateSheet()
    If ws Is Nothing Then Exit Function
    For r = WEB_STATE_FIRST_ROW To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If CStr(ws.Cells(r, "A").Value2) = sourceId And CStr(ws.Cells(r, "B").Value2) <> WebCurrentSite() Then
            If Len(CStr(ws.Cells(r, "D").Value2)) > 0 Or Len(CStr(ws.Cells(r, "E").Value2)) > 0 Then WebTaskHasOtherSiteConnection = True: Exit Function
        End If
    Next r
End Function

Public Function WebGroupIsLocked(ByVal ws As Worksheet, ByVal groupRow As Long) As Boolean
    Dim r As Long, groupEnd As Long
    groupEnd = GetTaskSubtreeEndRow(ws, groupRow, GetLastDataRow(ws))
    For r = groupRow To groupEnd
        If WebHasAnyConnection(GetWebTaskId(ws, r)) Then WebGroupIsLocked = True: Exit Function
    Next r
End Function

Public Sub ApplyWebTaskProtection(ByVal ws As Worksheet)
    Dim r As Long, root As Long, lastRow As Long, state As Object, lockedGroup As Boolean
    Dim stateWs As Worksheet, rows As Variant, i As Long, connections As Object, requesters As Object
    Dim sourceId As String, groupEnd As Long
    If ws Is Nothing Then Exit Sub
    If CStr(ws.Cells(HEADER_ROW, COL_REQUEST).Value2) <> "요청 내용" Then Exit Sub
    lastRow = GetLastDataRow(ws)
    ws.Columns(COL_WEB_TASK_ID).Locked = True
    ws.Range(COL_WEB_RESULT & DATA_START_ROW & ":" & COL_WEB_RESULT & ws.Rows.Count).Locked = True
    Set connections = CreateObject("Scripting.Dictionary")
    Set requesters = CreateObject("Scripting.Dictionary")
    Set stateWs = WebStateSheet()
    If Not stateWs Is Nothing Then
        If stateWs.Cells(stateWs.Rows.Count, "A").End(xlUp).Row >= WEB_STATE_FIRST_ROW Then
            rows = stateWs.Range("A2:I" & stateWs.Cells(stateWs.Rows.Count, "A").End(xlUp).Row).Value2
            For i = 1 To UBound(rows, 1)
                If Len(CStr(rows(i, 4))) > 0 Or CStr(rows(i, 9)) = "등록 시작" Or CStr(rows(i, 9)) = "갱신 시작" Or _
                   CStr(rows(i, 9)) = "결과 미확인" Or CStr(rows(i, 9)) = "갱신 결과 미확인" Or CStr(rows(i, 9)) = "갱신 일부저장" Or CStr(rows(i, 9)) = "기존이력 확인필요" Then
                    connections(CStr(rows(i, 1))) = True
                    If CStr(rows(i, 2)) = WebCurrentSite() Then requesters(CStr(rows(i, 1))) = True
                End If
            Next i
        End If
    End If
    For r = DATA_START_ROW To lastRow
        If HasTaskContent(ws, r) Then
            If GetTaskLevel(ws, r) = 1 Then
                lockedGroup = False
                groupEnd = GetTaskSubtreeEndRow(ws, r, lastRow)
                For i = r To groupEnd
                    If connections.Exists(GetWebTaskId(ws, i)) Then lockedGroup = True: Exit For
                Next i
            End If
            ws.Cells(r, COL_WEB_LEVEL).Locked = lockedGroup
            root = WebRegistrationRootRow(ws, r, lastRow)
            If root = 0 Then
                ws.Range(COL_WEB_ENABLED & r & ":" & COL_WEB_ENABLED & r).Locked = True
                ws.Range(COL_WEB_REQUESTER & r & ":" & COL_WEB_PROGRAM_ID & r).Locked = True
                Union(ws.Cells(r, COL_WEB_ENABLED), ws.Range(COL_WEB_REQUESTER & r & ":" & COL_WEB_PROGRAM_ID & r)).Font.Color = RGB(140, 140, 140)
            Else
                ws.Cells(r, COL_WEB_ENABLED).Locked = False
                ws.Range(COL_WEB_REQUESTER & r & ":" & COL_WEB_PROGRAM_ID & r).Locked = False
                Union(ws.Cells(r, COL_WEB_ENABLED), ws.Range(COL_WEB_REQUESTER & r & ":" & COL_WEB_PROGRAM_ID & r)).Font.Color = ws.Cells(r, COL_REQUEST).Font.Color
                If requesters.Exists(GetWebTaskId(ws, root)) Then
                    ws.Cells(r, COL_WEB_REQUESTER).Locked = True
                    ws.Cells(r, COL_WEB_REQUESTER).Font.Color = RGB(140, 140, 140)
                End If
            End If
        End If
    Next r
End Sub

Public Function WebUnitMembers(ByVal ws As Worksheet, ByVal rowNum As Long) As String
    Dim r As Long, lastRow As Long
    lastRow = GetTaskSubtreeEndRow(ws, rowNum, GetLastDataRow(ws))
    For r = rowNum To lastRow
        If HasTaskContent(ws, r) Then WebUnitMembers = WebUnitMembers & "|" & GetWebTaskId(ws, r)
    Next r
End Function

Public Sub WebRecordState(ByVal ws As Worksheet, ByVal item As Object, ByVal operation As String, _
                          ByVal outcome As String, ByVal requestNo As String, Optional ByVal confirmedValues As Object = Nothing)
    Dim stateWs As Worksheet, r As Long, groupRow As Long
    r = WebStateRow(CStr(item("SourceId")), True)
    Set stateWs = WebStateSheet()
    groupRow = CLng(item("GroupRow"))
    stateWs.Unprotect
    stateWs.Cells(r, "C").Value2 = CStr(ThisWorkbook.Worksheets(WEB_CONFIG_SHEET_NAME).Range("B3").Value2)
    If groupRow > 0 Then
        stateWs.Cells(r, "F").Value2 = GetWebTaskId(ws, groupRow)
        stateWs.Cells(r, "G").Value2 = CStr(ws.Cells(groupRow, COL_WEB_LEVEL).Value2)
    End If
    stateWs.Cells(r, "H").Value2 = operation
    stateWs.Cells(r, "I").Value2 = outcome
    stateWs.Cells(r, "J").Value2 = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    If operation = "등록" And Not confirmedValues Is Nothing Then
        stateWs.Cells(r, "N").Value2 = WebValuesFingerprint(confirmedValues)
    Else
        stateWs.Cells(r, "N").Value2 = WebValuesFingerprint(item("Values"))
    End If
    If Len(requestNo) > 0 Then stateWs.Cells(r, "E").Value2 = requestNo
    If outcome = "등록완료" Or outcome = "갱신완료" Or outcome = "연결완료" Then
        stateWs.Cells(r, "D").Value2 = requestNo
        stateWs.Cells(r, "E").ClearContents
        stateWs.Cells(r, "K").Value2 = Format$(Now, "yyyy-mm-dd hh:nn:ss")
        If confirmedValues Is Nothing Then Set confirmedValues = item("Values")
        stateWs.Cells(r, "L").Value2 = WebValuesFingerprint(confirmedValues)
        stateWs.Cells(r, "M").Value2 = WebUnitMembers(ws, CLng(item("Row")))
        If confirmedValues.Exists("REQ_UID") Then stateWs.Cells(r, "O").Value2 = CStr(confirmedValues("REQ_UID"))
    ElseIf outcome = "삭제완료" Then
        stateWs.Range("D" & r & ":G" & r).ClearContents
        stateWs.Range("K" & r & ":O" & r).ClearContents
    ElseIf outcome = "삭제 확인 필요" Then
        stateWs.Cells(r, "E").ClearContents
    ElseIf outcome = "등록실패" Or outcome = "갱신실패" Or outcome = "미등록 확인" Then
        stateWs.Cells(r, "E").ClearContents
    End If
    stateWs.Protect UserInterfaceOnly:=True
End Sub

Public Function WebRequestAlreadyLinked(ByVal sourceId As String, ByVal requestNo As String) As Boolean
    Dim ws As Worksheet, r As Long
    Set ws = WebStateSheet()
    If ws Is Nothing Then Exit Function
    For r = WEB_STATE_FIRST_ROW To ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
        If CStr(ws.Cells(r, "B").Value2) = WebCurrentSite() And CStr(ws.Cells(r, "A").Value2) <> sourceId Then
            If CStr(ws.Cells(r, "D").Value2) = requestNo Or CStr(ws.Cells(r, "E").Value2) = requestNo Then WebRequestAlreadyLinked = True: Exit Function
        End If
    Next r
End Function

' A previously registered representative must remain a representative of the same
' level-1 group and basis. In particular, adding a level-3 child to a level-2
' fallback cannot silently replace an existing web request with new requests.
Public Function WebTaskStructureIssue(ByVal ws As Worksheet) As String
    Dim stateWs As Worksheet, r As Long, taskRow As Long, groupRow As Long, sourceId As String
    Dim state As Object, taskWs As Worksheet, foundAnywhere As Boolean
    Dim rowMap As Object, entry As Object, member As Variant, memberId As String, owner As Long, memberWs As Worksheet
    Dim mapRow As Long, mapLast As Long, stateLast As Long, stateRows As Variant, outcome As String
    Dim connections As Object, hasCheckedConnection As Boolean
    Set stateWs = WebStateSheet()
    If stateWs Is Nothing Then Exit Function
    stateLast = stateWs.Cells(stateWs.Rows.Count, "A").End(xlUp).Row
    If stateLast < WEB_STATE_FIRST_ROW Then Exit Function
    stateRows = stateWs.Range("A" & WEB_STATE_FIRST_ROW & ":M" & stateLast).Value2
    Set connections = CreateObject("Scripting.Dictionary")
    For r = 1 To UBound(stateRows, 1)
        outcome = CStr(stateRows(r, 9))
        If Len(CStr(stateRows(r, 4))) > 0 Or outcome = "등록 시작" Or outcome = "갱신 시작" Or _
           outcome = "결과 미확인" Or outcome = "갱신 결과 미확인" Or outcome = "갱신 일부저장" Or outcome = "기존이력 확인필요" Then _
            connections(CStr(stateRows(r, 1))) = True
    Next r
    For r = 1 To UBound(stateRows, 1)
        If CStr(stateRows(r, 9)) <> "이력 삭제" Then
            If connections.Exists(CStr(stateRows(r, 1))) Then
                hasCheckedConnection = True
                Exit For
            End If
        End If
    Next r
    If Not hasCheckedConnection Then Exit Function
    Set rowMap = CreateObject("Scripting.Dictionary")
    For Each taskWs In ThisWorkbook.Worksheets
        If CStr(taskWs.Cells(HEADER_ROW, COL_REQUEST).Value2) = "요청 내용" Then
            mapLast = GetLastDataRow(taskWs)
            For mapRow = DATA_START_ROW To mapLast
                sourceId = GetWebTaskId(taskWs, mapRow)
                If Len(sourceId) > 0 And HasTaskContent(taskWs, mapRow) Then
                    Set entry = CreateObject("Scripting.Dictionary")
                    entry.Add "Sheet", taskWs
                    entry.Add "Row", mapRow
                    entry.Add "Owner", WebRegistrationRootRow(taskWs, mapRow, mapLast)
                    Set rowMap(sourceId) = entry
                End If
            Next mapRow
        End If
    Next taskWs
    For r = 1 To UBound(stateRows, 1)
        sourceId = CStr(stateRows(r, 1))
        If CStr(stateRows(r, 9)) = "이력 삭제" Or CStr(stateRows(r, 9)) = "삭제완료" Then GoTo NextState
        If Not connections.Exists(sourceId) Then GoTo NextState
        taskRow = 0: foundAnywhere = rowMap.Exists(sourceId)
        If foundAnywhere Then
            Set entry = rowMap(sourceId)
            Set taskWs = entry("Sheet")
            taskRow = CLng(entry("Row"))
        End If
        If Not foundAnywhere Then
            WebTaskStructureIssue = "등록 이력이 있는 업무 행이 삭제되었거나 식별값이 사라졌습니다. 요청번호 연결을 확인하세요."
            Exit Function
        End If
        If Not taskWs Is ws Then GoTo NextState
        groupRow = WebGroupRootRow(ws, taskRow)
        If groupRow = 0 Then
            WebTaskStructureIssue = "등록된 업무의 레벨1 그룹이 없습니다: " & CStr(taskRow) & "행"
        ElseIf GetWebTaskId(ws, groupRow) <> CStr(stateRows(r, 6)) Or _
               CStr(ws.Cells(groupRow, COL_WEB_LEVEL).Value2) <> CStr(stateRows(r, 7)) Or _
               WebRegistrationRootRow(ws, taskRow) <> taskRow Then
            WebTaskStructureIssue = "등록된 업무의 그룹·레벨·등록 단위가 바뀌었습니다: " & CStr(taskRow) & "행. 기존 구조를 복원한 뒤 갱신하세요."
        End If
        If Len(WebTaskStructureIssue) > 0 Then Exit Function
        For Each member In Split(CStr(stateRows(r, 13)), "|")
            memberId = CStr(member)
            If Len(memberId) > 0 And memberId <> sourceId And rowMap.Exists(memberId) Then
                Set entry = rowMap(memberId)
                Set memberWs = entry("Sheet")
                If Not memberWs Is taskWs Or CLng(entry("Owner")) <> taskRow Then
                    WebTaskStructureIssue = "등록된 업무의 하위 행이 다른 등록 단위로 이동했습니다. 기존 구조를 복원한 뒤 확인하세요."
                    Exit Function
                End If
            End If
        Next member
NextState:
    Next r
End Function

Public Function WebFindTaskRow(ByVal ws As Worksheet, ByVal sourceId As String) As Long
    Dim r As Long
    For r = DATA_START_ROW To GetLastDataRow(ws)
        If GetWebTaskId(ws, r) = sourceId Then WebFindTaskRow = r: Exit Function
    Next r
End Function

Public Sub RefreshWebTaskPeriods(ByVal ws As Worksheet)
    Dim r As Long, child As Long, lastRow As Long, subtreeEnd As Long, minStart As Date, maxEnd As Date
    Dim hasStart As Boolean, hasEnd As Boolean, allEnded As Boolean, raw As Variant
    lastRow = GetLastDataRow(ws)
    UpdateTaskWorkMinutes ws, lastRow
    For r = lastRow To DATA_START_ROW Step -1
        If HasTaskContent(ws, r) And HasChildTask(ws, r, lastRow) Then
            hasStart = False: hasEnd = False: allEnded = True
            subtreeEnd = GetTaskSubtreeEndRow(ws, r, lastRow)
            child = r + 1
            Do While child <= subtreeEnd
                If HasTaskContent(ws, child) Then
                    raw = ws.Cells(child, COL_ACTUAL_START).Value
                    If Not IsError(raw) Then
                        If IsDate(raw) Then
                            If Not hasStart Then minStart = CDate(raw): hasStart = True
                            If CDate(raw) < minStart Then minStart = CDate(raw)
                        End If
                    End If
                    raw = ws.Cells(child, COL_ACTUAL_END).Value
                    If Not IsError(raw) Then
                        If IsDate(raw) Then
                            If Not hasEnd Then maxEnd = CDate(raw): hasEnd = True
                            If CDate(raw) > maxEnd Then maxEnd = CDate(raw)
                        Else
                            allEnded = False
                        End If
                    Else
                        allEnded = False
                    End If
                    child = GetTaskSubtreeEndRow(ws, child, lastRow) + 1
                Else
                    child = child + 1
                End If
            Loop
            If hasStart Then ws.Cells(r, COL_ACTUAL_START).Value = minStart Else ws.Cells(r, COL_ACTUAL_START).ClearContents
            If allEnded And hasEnd Then ws.Cells(r, COL_ACTUAL_END).Value = maxEnd Else ws.Cells(r, COL_ACTUAL_END).ClearContents
        End If
    Next r
End Sub

Public Function WebBaselineMatches(ByVal server As Object, ByVal baseline As String, ByVal desired As Object) As Boolean
    If WebValuesFingerprint(server) = baseline Then
        WebBaselineMatches = True
    ElseIf WebValuesFingerprint(server, True) = baseline Then
        ' Older journals did not track the processing note. Do not assume ownership of a separate note.
        If Not server.Exists("ACT_RMK") Then Exit Function
        WebBaselineMatches = (WebValueFingerprint(CStr(server("ACT_RMK"))) = WebValueFingerprint(CStr(server("REQ_RMK"))) Or _
                              WebValueFingerprint(CStr(server("ACT_RMK"))) = WebValueFingerprint(CStr(desired("ACT_RMK"))))
    End If
End Function

' Only the request text is sourced from the web. The full snapshot is still
' compared again before posting, and deletion always checks the full baseline.
Public Function WebPreviewBaselineMatches(ByVal server As Object, ByVal baseline As String, ByVal desired As Object) As Boolean
    Dim first As Long, last As Long, adjusted As String
    first = InStr(1, baseline, "|REQ_RMK=", vbBinaryCompare)
    If first = 0 Then Exit Function
    last = InStr(first + 1, baseline, "|")
    If last = 0 Then Exit Function
    adjusted = Left$(baseline, first) & "REQ_RMK=" & WebValueFingerprint(CStr(server("REQ_RMK"))) & Mid$(baseline, last)
    WebPreviewBaselineMatches = WebBaselineMatches(server, adjusted, desired)
End Function
