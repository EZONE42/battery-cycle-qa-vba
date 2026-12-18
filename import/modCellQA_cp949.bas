Attribute VB_Name = "modCellQA"
'==============================================================================
' Cell Cycle QA Automation v2.1
' 2차전지 셀 사이클 수명시험 데이터 자동 취합 · 검증 · 판정 · 보고 (범용 입력 엔진)
'------------------------------------------------------------------------------
' 작성 : 이지원 (2026-12)
' 환경 : Windows Excel 2016 이상 / Microsoft 365
'        (Scripting.Dictionary · FileSystemObject · ADODB.Stream 사용 → Mac 미지원)
'
' v2.1 변경 사항
'   [가독성]  값 불일치 중복은 파일별 상세 5건 + 요약 1줄만 기록 (대량 혼입 시 DataCheck 폭주 방지)
'   [오류 방지] 파일별 값 불일치 비율이 기준 이상이면 '데이터 혼입 의심' 경고 (대시보드·결과창·메일·이력)
'             파일 처리 순서를 경로 기준 결정적 정렬로 고정 (PC 언어 설정과 무관)
'   [정확성]  대시보드 시간은 '분석 시간', 전체 시간(PDF·메일 포함)은 결과창·History에 기록
'
' v2.0 변경 사항
'   [범용성]  ColumnMap 시트의 열 별칭으로 장비별 헤더명을 코드 수정 없이 매핑
'             헤더 행 자동 탐지(상단 메타데이터 건너뜀), 구분자(, ; Tab) 자동 판별
'             인코딩(UTF-8/BOM/CP949) 자동 판별, 단위(Ah/mAh) 자동 환산, 소수점 쉼표 처리
'             Cell_ID·채널·장비가 열에 없으면 메타데이터 → 파일명 순으로 보완
'             하위 폴더 · 여러 확장자(*.csv;*.txt) 검색, 따옴표 CSV 지원
'   [오류 방지] 파일 단위 오류 격리(한 파일이 깨져도 나머지는 계속), 0바이트·잠금 파일 처리
'             누적 내보내기 중복은 1줄로 요약, 값이 다른 중복은 최신 파일 값으로 갱신 후 기록
'             온도 센서 이상값(-999 등) 걸러냄, 화성 구간을 피한 기준 cycle 설정
'   [메일]    기존 본문을 읽지 않음(Outlook 보안 경고 감소), 계정 없으면 건너뜀, 사용/끔 선택
'
' 사용 순서
'   1) .xlsm 저장 → Alt+F11 → 파일 > 파일 가져오기 → 이 .bas
'      (v1.x에서 올리는 경우: 기존 modCellQA 모듈을 제거한 뒤 가져오기)
'   2) Setup_Workbook 실행 (기존 Config 값은 보존, 새 항목과 ColumnMap 시트 추가)
'   3) input 폴더에 장비 파일 저장 → Dashboard의 [▶ 일일 QA 실행]
'==============================================================================
Option Explicit

'---- 시트 이름 ---------------------------------------------------------------
Private Const SH_DASH As String = "Dashboard"
Private Const SH_CFG  As String = "Config"
Private Const SH_MAP  As String = "ColumnMap"
Private Const SH_SUM  As String = "CellSummary"
Private Const SH_TRD  As String = "Trend"
Private Const SH_RAW  As String = "RawData"
Private Const SH_CHK  As String = "DataCheck"
Private Const SH_HIS  As String = "History"

'---- 입력 필드 번호 (ColumnMap 2~9행 순서와 동일) ------------------------------
Private Const F_CELL   As Long = 0
Private Const F_CH     As Long = 1
Private Const F_CYCLER As Long = 2
Private Const F_CYC    As Long = 3
Private Const F_CHG    As Long = 4
Private Const F_DCH    As Long = 5
Private Const F_TMP    As Long = 6
Private Const F_DATE   As Long = 7
Private Const N_FIELDS As Long = 8

'---- 배열 열 구조 -------------------------------------------------------------
' RawData : 1 Source_File | 2 Cycler | 3 Channel | 4 Cell_ID | 5 Cycle
'           6 Chg_mAh | 7 Dchg_mAh | 8 CE | 9 Temp_C | 10 Test_Date
Private Const RAW_COLS     As Long = 10
Private Const SUM_COLS     As Long = 14
Private Const MAX_TREND    As Long = 8       ' 차트에 그릴 조치 필요 셀 최대 수
Private Const TOP_LIST     As Long = 10      ' 대시보드 조치 목록 최대 행 수
Private Const MAX_HDR_SCAN As Long = 50      ' 헤더 행을 찾을 최대 줄 수
Private Const MAX_MIS_DETAIL As Long = 5     ' 파일별 값 불일치 상세 기록 최대 건수

'---- 실행 단위 상태 -----------------------------------------------------------
Private mFiles  As Long                      ' 검색된 입력 파일 수
Private mIssues As Collection                ' 검증 이슈: Array(파일, 행, 셀, 유형, 내용)
Private mAlias  As Object                    ' 정규화된 열 별칭 → 필드 번호
Private mFolder As String                    ' 입력 폴더 (상대 경로 표시용)
Private mMismatch As Long                    ' 값 불일치 중복 총 행 수
Private mMixFiles As Collection              ' 혼입 의심 파일 목록 ("파일 (비율)")
Private mMixRatio As Double                  ' 혼입 경고 기준 비율


'==============================================================================
' [1] 초기 설정 / 업그레이드 : 시트 · Config · ColumnMap · 버튼 · 폴더
'==============================================================================
Public Sub Setup_Workbook()
    If Len(ThisWorkbook.Path) = 0 Then
        MsgBox "먼저 이 통합 문서를 'Excel 매크로 사용 통합 문서(*.xlsm)'로 저장한 뒤 다시 실행하세요.", _
               vbExclamation, "초기 설정"
        Exit Sub
    End If

    On Error GoTo EH
    Application.ScreenUpdating = False

    Dim nm As Variant
    For Each nm In Array(SH_DASH, SH_CFG, SH_MAP, SH_SUM, SH_TRD, SH_RAW, SH_CHK, SH_HIS)
        EnsureSheet CStr(nm)
    Next nm

    BuildConfig
    BuildColumnMap
    InitHeaders
    BuildDashboardFrame

    MakeFolder CStr(Cfg("cfg_InputFolder"))
    MakeFolder CStr(Cfg("cfg_OutputFolder"))

    ThisWorkbook.Worksheets(SH_DASH).Activate
    Application.ScreenUpdating = True
    MsgBox "초기 설정이 끝났습니다 (v2.0)." & vbLf & vbLf & _
           "입력 폴더 : " & Cfg("cfg_InputFolder") & vbLf & _
           "출력 폴더 : " & Cfg("cfg_OutputFolder") & vbLf & vbLf & _
           "· 판정 기준과 메일 설정: Config 시트 노란 칸" & vbLf & _
           "· 새 장비의 열 이름: ColumnMap 시트에 별칭 추가", vbInformation, "초기 설정"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "초기 설정 오류: " & Err.Description, vbCritical, "초기 설정"
End Sub


'==============================================================================
' [2] 메인 : 버튼 1회로 전체 파이프라인 실행
'==============================================================================
Public Sub Run_DailyQA()
    Dim t0 As Double, prevCalc As Long, stage As String
    Dim raw As Variant, nRaw As Long, summ As Variant, nCell As Long, cellRows As Object
    Dim cP As Long, cW As Long, cF As Long, secs As Double
    Dim pdfPath As String, mailMsg As String, msg As String

    t0 = Timer
    On Error GoTo EH
    ThisWorkbook.Activate

    stage = "설정 확인": ValidateConfig
    SpeedOn prevCalc
    Set mIssues = New Collection
    Set mMixFiles = New Collection
    mFiles = 0: mMismatch = 0

    stage = "파일 취합·검증": Status stage
    raw = ImportFolder(CStr(Cfg("cfg_InputFolder")), nRaw)
    If mFiles = 0 Then
        Err.Raise vbObjectError + 1, , "입력 폴더에서 대상 파일을 찾지 못했습니다." & vbLf & _
            "찾은 위치: " & Cfg("cfg_InputFolder") & vbLf & _
            "파일 형식: " & Cfg("cfg_FilePattern") & " / 하위 폴더 포함: " & Cfg("cfg_SubFolders") & vbLf & _
            "→ 파일 위치와 Config의 입력 폴더 · 파일 형식을 확인하세요."
    End If
    If nRaw = 0 Then
        WriteIssues
        Err.Raise vbObjectError + 1, , "파일 " & mFiles & "개를 읽었지만 유효한 행이 0개입니다." & vbLf & _
            "→ DataCheck 시트에서 제외 사유를 확인하세요. (헤더 미검출이면 ColumnMap 별칭 추가)"
    End If

    stage = "원시 데이터 기록": Status stage
    WriteRaw raw, nRaw

    stage = "셀별 지표 계산·판정": Status stage
    summ = AnalyzeCells(raw, nRaw, nCell, cellRows)
    WriteSummary summ, nCell
    CountJudge summ, nCell, cP, cW, cF

    stage = "데이터 검증 리포트": Status stage
    WriteIssues

    stage = "대시보드·추세 차트": Status stage
    UpdateDashboard nRaw, nCell, cP, cW, cF, ElapsedSec(t0)
    BuildTrendChart raw, cellRows, nCell

    stage = "PDF 보고서": Status stage
    pdfPath = ExportPdf()

    stage = "메일 초안": Status stage
    mailMsg = CreateMailDraft(pdfPath, nCell, cP, cW, cF)

    secs = ElapsedSec(t0)
    AppendHistory nRaw, nCell, cP, cW, cF, secs, IIf(mMixFiles.Count > 0, "성공 (혼입 경고)", "성공"), pdfPath
    SpeedOff prevCalc
    ThisWorkbook.Worksheets(SH_DASH).Activate

    MsgBox "완료 (전체 " & Format(secs, "0.00") & "초, 분석 " & Format(ThisWorkbook.Worksheets(SH_DASH).Range("C17").Value, "0.00") & "초)" & vbLf & vbLf & _
           MixAlertText(vbLf) & _
           "파일 " & mFiles & "개 | 유효 " & Format(nRaw, "#,##0") & "행 | 검증 기록 " & mIssues.Count & "건" & vbLf & _
           "셀 " & nCell & "개 → Pass " & cP & " / Watch " & cW & " / Fail " & cF & vbLf & vbLf & _
           IIf(Len(pdfPath) > 0, "PDF: " & pdfPath, "PDF: 생성 실패 (프린터 설치·출력 폴더 확인)") & vbLf & mailMsg, _
           IIf(cF > 0 Or mMixFiles.Count > 0, vbExclamation, vbInformation), "일일 QA 결과"
    Exit Sub

EH:
    msg = "[" & stage & "] 단계 오류: " & Err.Description
    SpeedOff prevCalc
    On Error Resume Next
    AppendHistory nRaw, nCell, cP, cW, cF, ElapsedSec(t0), "실패: " & msg, ""
    MsgBox msg & vbLf & vbLf & "History 시트에 기록했습니다.", vbCritical, "일일 QA 오류"
End Sub


'==============================================================================
' [3] 취합 : 폴더(하위 포함) 검색 → 파일별 파싱 → 메모리 배열
'==============================================================================
Private Function ImportFolder(ByVal folder As String, ByRef nRaw As Long) As Variant
    Dim fso As Object, list As Collection, arr() As String, i As Long, j As Long, t As String
    Dim capMax As Double, tMin As Double, tMax As Double, bufSize As Long, buf() As Variant, seen As Object

    folder = EnsureSep(folder)
    mFolder = folder
    If Len(Dir(folder, vbDirectory)) = 0 Then Err.Raise vbObjectError + 2, , "입력 폴더가 없습니다: " & folder

    ' 1) 대상 파일 목록 (패턴 여러 개, 하위 폴더 선택, 엑셀 잠금 파일 제외)
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set list = New Collection
    CollectFiles fso, folder, Split(CStr(Cfg("cfg_FilePattern")), ";"), ToBool(Cfg("cfg_SubFolders")), list
    mFiles = list.Count
    If mFiles = 0 Then Exit Function

    ' 2) 경로 순 정렬 → 날짜가 붙은 누적 파일은 오래된 것부터 처리
    ReDim arr(1 To mFiles)
    For i = 1 To mFiles
        arr(i) = list(i)
    Next i
    For i = 2 To mFiles
        t = arr(i): j = i - 1
        Do While j >= 1
            If StrComp(SortKey(arr(j)), SortKey(t), vbBinaryCompare) <= 0 Then Exit Do
            arr(j + 1) = arr(j): j = j - 1
        Loop
        arr(j + 1) = t
    Next i

    ' 3) 파일별 파싱
    LoadAliases
    capMax = CDbl(Cfg("cfg_NominalCap")) * CDbl(Cfg("cfg_CapRangeMax"))
    tMin = CDbl(Cfg("cfg_TempValidMin"))
    tMax = CDbl(Cfg("cfg_TempValidMax"))
    mMixRatio = CDbl(Cfg("cfg_MixAlertRatio"))
    bufSize = 10000
    ReDim buf(1 To RAW_COLS, 1 To bufSize)          ' 행 확장을 위해 (열, 행) 전치 구조
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare

    For i = 1 To mFiles
        Status "파일 취합 " & i & "/" & mFiles & " (" & RelName(arr(i)) & ")"
        ParseFile arr(i), buf, bufSize, nRaw, seen, capMax, tMin, tMax
    Next i
    ImportFolder = buf
End Function

Private Sub CollectFiles(ByVal fso As Object, ByVal folderPath As String, ByVal pats As Variant, _
                         ByVal recurse As Boolean, ByRef list As Collection)
    Dim fo As Object, f As Object, sf As Object, p As Variant, nm As String
    Set fo = fso.GetFolder(folderPath)
    For Each f In fo.Files
        nm = LCase$(f.Name)
        If Left$(nm, 2) <> "~$" Then                    ' 엑셀·워드 임시 잠금 파일 제외
            For Each p In pats
                If Len(Trim$(p)) > 0 Then
                    If nm Like LCase$(Trim$(p)) Then
                        list.Add f.Path
                        Exit For
                    End If
                End If
            Next p
        End If
    Next f
    If recurse Then
        For Each sf In fo.SubFolders
            CollectFiles fso, sf.Path, pats, recurse, list
        Next sf
    End If
End Sub

'------------------------------------------------------------------------------
' 파일 1개 파싱 : 인코딩 → 헤더 탐지 → 메타데이터 → 행 검증 → 버퍼 적재
'------------------------------------------------------------------------------
Private Sub ParseFile(ByVal fullPath As String, ByRef buf() As Variant, ByRef bufSize As Long, ByRef nRaw As Long, _
                      ByVal seen As Object, ByVal capMax As Double, ByVal tMin As Double, ByVal tMax As Double)
    Dim disp As String, txt As String, sz As Long, lines() As String, v() As String, hv() As String
    Dim col(0 To 7) As Long, unitF(0 To 7) As Double, meta(0 To 7) As String
    Dim hdrLine As Long, delim As String, d As Variant, nHdr As Long, i As Long, k As Long
    Dim cycler As String, fixedCell As String, fixedCh As String, stem As String
    Dim cellId As String, key As String, j As Long, dupSame As Long
    Dim cyc As Double, chg As Double, dch As Double, tVal As Double, chgV As Variant, tV As Variant
    Dim tIssue As String, hasChg As Boolean, hasTmp As Boolean, nMis As Long, nDedup As Long

    disp = RelName(fullPath)
    On Error GoTo FileErr

    ' 1) 인코딩 자동 판별 후 텍스트로 읽기
    txt = ReadTextAuto(fullPath, sz)
    If sz = 0 Then
        AddIssue disp, 0, "", "빈 파일", "0바이트 파일(내보내기 실패 추정) → 파일 제외"
        Exit Sub
    End If
    lines = Split(Replace(txt, vbCr, ""), vbLf)

    ' 2) 헤더 행 탐지 : 상단 MAX_HDR_SCAN줄 × 구분자 3종 중 Cycle과 방전용량 열이 함께 있는 첫 줄
    hdrLine = -1
    For i = 0 To Application.Min(UBound(lines), MAX_HDR_SCAN - 1)
        For Each d In Array(",", vbTab, ";")
            hv = SplitLine(lines(i), CStr(d))
            If MapHeader(hv, col, unitF) Then
                hdrLine = i: delim = CStr(d)
                Exit For
            End If
        Next d
        If hdrLine >= 0 Then Exit For
    Next i
    If hdrLine < 0 Then
        AddIssue disp, 0, "", "헤더 미검출", "상단 " & MAX_HDR_SCAN & "줄에서 Cycle·방전용량 열을 찾지 못함 → 파일 제외 (데이터 파일이면 ColumnMap에 별칭 추가)"
        Exit Sub
    End If
    nHdr = UBound(SplitLine(lines(hdrLine), delim)) + 1
    hasChg = (col(F_CHG) >= 0)
    hasTmp = (col(F_TMP) >= 0)

    ' 3) 헤더 위 메타데이터 (Cell ID: xxx / Equipment,xxx 형식)
    For i = 0 To hdrLine - 1
        ParseMeta lines(i), delim, meta
    Next i

    stem = Mid$(fullPath, InStrRev(fullPath, Application.PathSeparator) + 1)
    If InStrRev(stem, ".") > 1 Then stem = Left$(stem, InStrRev(stem, ".") - 1)
    cycler = meta(F_CYCLER)
    If Len(cycler) = 0 Then
        cycler = stem
        If InStr(cycler, "_") > 0 Then cycler = Left$(cycler, InStr(cycler, "_") - 1)
    End If
    If col(F_CELL) < 0 Then
        fixedCell = meta(F_CELL)
        If Len(fixedCell) = 0 Then
            fixedCell = stem
            AddIssue disp, 0, fixedCell, "ID 대체", "Cell_ID 열·메타 정보 없음 → 파일명 '" & stem & "'을 Cell_ID로 사용 (바코드 확인 필요)"
        End If
    End If
    If col(F_CH) < 0 Then fixedCh = meta(F_CH)
    If Not hasChg Then AddIssue disp, 0, "", "열 누락", "충전용량 열 없음 → CE 계산·판정 제외"
    If Not hasTmp Then AddIssue disp, 0, "", "열 누락", "온도 열 없음 → 온도 판정 제외"

    ' 4) 데이터 행
    For i = hdrLine + 1 To UBound(lines)
        If Len(Trim$(lines(i))) = 0 Then GoTo NextLine
        v = SplitLine(lines(i), delim)
        If AllBlank(v) Then GoTo NextLine

        If UBound(v) + 1 < nHdr Then
            AddIssue disp, i + 1, "", "형식 오류", "열 개수 부족(" & UBound(v) + 1 & "/" & nHdr & ") → 행 제외"
            GoTo NextLine
        End If
        If IsHeaderOf(v(col(F_CYC)), F_CYC) Then GoTo NextLine          ' 채널 블록마다 반복되는 헤더

        If col(F_CELL) >= 0 Then cellId = v(col(F_CELL)) Else cellId = fixedCell
        If Len(cellId) = 0 Then
            AddIssue disp, i + 1, "", "ID 누락", "Cell_ID 비어 있음(바코드 미판독 추정) → 행 제외"
            GoTo NextLine
        End If

        If Not ParseNum(v(col(F_CYC)), delim, cyc) Or Not ParseNum(v(col(F_DCH)), delim, dch) Then
            AddIssue disp, i + 1, cellId, "수치 오류", "Cycle/방전용량 값이 숫자가 아님 → 행 제외"
            GoTo NextLine
        End If
        chgV = Empty
        If hasChg Then
            If Not ParseNum(v(col(F_CHG)), delim, chg) Then
                AddIssue disp, i + 1, cellId, "수치 오류", "충전용량 값이 숫자가 아님 → 행 제외"
                GoTo NextLine
            End If
            chg = chg * unitF(F_CHG)
            chgV = chg
        End If
        dch = dch * unitF(F_DCH)

        If cyc < 0 Or dch <= 0 Or dch > capMax Or (hasChg And chg <= 0) Then
            AddIssue disp, i + 1, cellId, "범위 이탈", "Cycle " & cyc & ", 방전 " & Format(dch, "0.0") & " mAh (유효 0~" & capMax & ") → 행 제외"
            GoTo NextLine
        End If

        ' 온도: 누락·센서 이상값은 행을 살리고 온도만 비움
        tV = Empty: tIssue = ""
        If hasTmp Then
            If Not ParseNum(v(col(F_TMP)), delim, tVal) Then
                tIssue = "온도 누락"
            ElseIf tVal < tMin Or tVal > tMax Then
                tIssue = "온도 이상값"
            Else
                tV = tVal
            End If
        End If

        ' 중복: 같은 값이면 조용히 건너뛰고(요약 1줄), 값이 다르면 최신 파일 값으로 갱신
        key = cellId & "|" & CLng(cyc)
        nDedup = nDedup + 1
        If seen.Exists(key) Then
            j = seen(key)
            If buf(7, j) = dch And buf(6, j) = chgV Then
                dupSame = dupSame + 1
                GoTo NextLine
            End If
            nMis = nMis + 1
            If nMis <= MAX_MIS_DETAIL Then
                AddIssue disp, i + 1, cellId, "중복(값 불일치)", "Cycle " & CLng(cyc) & ": 방전 " & Format(buf(7, j), "0.0") & _
                         " → " & Format(dch, "0.0") & " mAh (" & buf(1, j) & " 대신 최신 파일 값 적용)"
            End If
        Else
            nRaw = nRaw + 1
            If nRaw > bufSize Then
                bufSize = bufSize * 2
                ReDim Preserve buf(1 To RAW_COLS, 1 To bufSize)
            End If
            j = nRaw
            seen.Add key, j
        End If

        buf(1, j) = disp
        buf(2, j) = cycler
        If col(F_CH) >= 0 Then buf(3, j) = v(col(F_CH)) Else buf(3, j) = fixedCh
        buf(4, j) = cellId
        buf(5, j) = cyc
        buf(6, j) = chgV
        buf(7, j) = dch
        If hasChg Then buf(8, j) = dch / chg Else buf(8, j) = Empty   ' 쿨롱효율 CE
        buf(9, j) = tV
        If col(F_DATE) >= 0 Then buf(10, j) = v(col(F_DATE)) Else buf(10, j) = Empty

        If Len(tIssue) > 0 Then
            If tIssue = "온도 누락" Then
                AddIssue disp, i + 1, cellId, tIssue, "온도 값 없음 → 행 유지, 온도 판정에서만 제외"
            Else
                AddIssue disp, i + 1, cellId, tIssue, "온도 " & tVal & "℃ (유효 " & tMin & "~" & tMax & ") 센서 이상 추정 → 온도만 제외"
            End If
        End If
NextLine:
    Next i

    If dupSame > 0 Then
        AddIssue disp, 0, "", "동일 중복", dupSame & "행: 이미 읽은 cycle과 값이 같음(누적 내보내기) → 1행만 사용"
    End If
    If nMis > MAX_MIS_DETAIL Then
        AddIssue disp, 0, "", "중복(값 불일치)", "외 " & (nMis - MAX_MIS_DETAIL) & "행 더 불일치 (이 파일 총 " & nMis & "행) → 모두 최신 파일 값 적용"
    End If
    mMismatch = mMismatch + nMis
    If nDedup > 0 Then
        If nMis / nDedup >= mMixRatio Then mMixFiles.Add disp & " (" & Format(nMis / nDedup, "0%") & ")"
    End If
    Exit Sub

FileErr:
    AddIssue disp, 0, "", "파일 오류", Err.Description & " (다른 프로그램에서 열려 있는지 확인) → 파일 제외"
End Sub

'---- 헤더 매핑 : 별칭 사전으로 각 필드의 열 위치와 단위 배수 결정 --------------
Private Function MapHeader(fields() As String, col() As Long, unitF() As Double) As Boolean
    Dim f As Long, j As Long, k As String
    For f = 0 To N_FIELDS - 1
        col(f) = -1: unitF(f) = 1
    Next f
    For j = 0 To UBound(fields)
        k = NormKey(fields(j))
        If Len(k) > 0 Then
            If mAlias.Exists(k) Then
                f = mAlias(k)
                If col(f) < 0 Then
                    col(f) = j
                    unitF(f) = UnitFactor(fields(j))
                End If
            End If
        End If
    Next j
    MapHeader = (col(F_CYC) >= 0 And col(F_DCH) >= 0)
End Function

Private Function IsHeaderOf(ByVal s As String, ByVal f As Long) As Boolean
    Dim k As String
    k = NormKey(s)
    If Len(k) = 0 Then Exit Function
    If mAlias.Exists(k) Then IsHeaderOf = (mAlias(k) = f)
End Function

' 용량 단위: 헤더에 mAh가 있으면 ×1, (Ah)/[Ah]/_Ah 이면 ×1000
Private Function UnitFactor(ByVal header As String) As Double
    Dim h As String
    h = LCase$(header)
    UnitFactor = 1
    If InStr(h, "mah") > 0 Then Exit Function
    If InStr(h, "(ah)") > 0 Or InStr(h, "[ah]") > 0 Or Right$(h, 3) = "_ah" Or Right$(h, 3) = " ah" Then UnitFactor = 1000
End Function

Private Sub ParseMeta(ByVal s As String, ByVal d As String, meta() As String)
    Dim p As Long, parts() As String
    p = InStr(s, ":")
    If p > 1 Then
        If TryMeta(NormKey(Left$(s, p - 1)), CleanField(Mid$(s, p + 1)), meta) Then Exit Sub
    End If
    parts = SplitLine(s, d)
    If UBound(parts) >= 1 Then TryMeta NormKey(parts(0)), parts(1), meta
End Sub

Private Function TryMeta(ByVal k As String, ByVal v As String, meta() As String) As Boolean
    Dim f As Long
    If Len(k) = 0 Or Len(v) = 0 Then Exit Function
    If Not mAlias.Exists(k) Then Exit Function
    f = mAlias(k)
    If f = F_CELL Or f = F_CH Or f = F_CYCLER Then
        If Len(meta(f)) = 0 Then meta(f) = v
        TryMeta = True
    End If
End Function

'---- 인코딩 자동 판별 읽기 : BOM/UTF-8 검사 → ADODB 디코딩, 아니면 시스템 ANSI(CP949) --
Private Function ReadTextAuto(ByVal path As String, ByRef sz As Long) As String
    Dim ff As Integer, b() As Byte, st As Object, txt As String, en As Long, ed As String
    On Error GoTo EH
    ff = FreeFile
    Open path For Binary Access Read Shared As #ff
    sz = LOF(ff)
    If sz = 0 Then
        Close #ff
        Exit Function
    End If
    ReDim b(0 To sz - 1)
    Get #ff, , b
    Close #ff
    ff = 0

    If IsValidUtf8(b) Then
        Set st = CreateObject("ADODB.Stream")
        st.Type = 1: st.Open: st.Write b
        st.Position = 0: st.Type = 2: st.Charset = "utf-8"
        txt = st.ReadText
        st.Close
        If Len(txt) > 0 Then
            If AscW(Left$(txt, 1)) = -257 Then txt = Mid$(txt, 2)    ' U+FEFF(BOM) 제거
        End If
    Else
        txt = StrConv(b, vbUnicode)
    End If
    ReadTextAuto = txt
    Exit Function
EH:
    en = Err.Number: ed = Err.Description
    On Error Resume Next
    If ff > 0 Then Close #ff
    On Error GoTo 0
    Err.Raise en, "ReadTextAuto", ed
End Function

' UTF-8 규칙에 맞고 멀티바이트 문자가 1개 이상 있으면 True (BOM 포함 시 True)
Private Function IsValidUtf8(b() As Byte) As Boolean
    Dim i As Long, j As Long, n As Long, k As Long, c As Long, hasMulti As Boolean
    n = UBound(b)
    Do While i <= n
        c = b(i)
        If c < 128 Then
            k = 0
        ElseIf (c And 224) = 192 Then
            k = 1
        ElseIf (c And 240) = 224 Then
            k = 2
        ElseIf (c And 248) = 240 Then
            k = 3
        Else
            Exit Function
        End If
        If i + k > n Then Exit Function
        For j = 1 To k
            If (b(i + j) And 192) <> 128 Then Exit Function
        Next j
        If k > 0 Then hasMulti = True
        i = i + k + 1
    Loop
    IsValidUtf8 = hasMulti
End Function

'---- CSV 한 줄 분리 : 따옴표 안 구분자 · "" 이스케이프 처리, 앞뒤 공백 제거 --------
Private Function SplitLine(ByVal s As String, ByVal d As String) As String()
    Dim out() As String, n As Long, i As Long, ch As String, inQ As Boolean, cur As String, parts() As String
    If InStr(s, """") = 0 Then                           ' 빠른 경로
        parts = Split(s, d)
        For i = 0 To UBound(parts)
            parts(i) = Trim$(parts(i))
        Next i
        If UBound(parts) < 0 Then ReDim parts(0 To 0)
        SplitLine = parts
        Exit Function
    End If
    ReDim out(0 To 31)
    i = 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = """" Then
            If inQ And Mid$(s, i + 1, 1) = """" Then
                cur = cur & """"
                i = i + 1
            Else
                inQ = Not inQ
            End If
        ElseIf ch = d And Not inQ Then
            If n > UBound(out) Then ReDim Preserve out(0 To n * 2)
            out(n) = Trim$(cur): n = n + 1: cur = ""
        Else
            cur = cur & ch
        End If
        i = i + 1
    Loop
    If n > UBound(out) Then ReDim Preserve out(0 To n)
    out(n) = Trim$(cur)
    ReDim Preserve out(0 To n)
    SplitLine = out
End Function

' 숫자 변환 : 세미콜론·탭 파일은 소수점 쉼표(2,9893) 허용, Val로 지역 설정 영향 제거
Private Function ParseNum(ByVal s As String, ByVal d As String, ByRef x As Double) As Boolean
    s = Replace(Trim$(s), " ", "")
    If d <> "," Then s = Replace(s, ",", ".")
    If Len(s) = 0 Then Exit Function
    If Not IsNumeric(s) Then Exit Function
    If InStr(s, ",") > 0 Then Exit Function             ' 천 단위 쉼표 등 모호한 값 거부
    x = Val(s)
    ParseNum = True
End Function

Private Function AllBlank(v() As String) As Boolean
    Dim i As Long
    For i = 0 To UBound(v)
        If Len(v(i)) > 0 Then Exit Function
    Next i
    AllBlank = True
End Function

Private Function CleanField(ByVal s As String) As String
    s = Trim$(s)
    If Len(s) >= 2 Then
        If Left$(s, 1) = """" And Right$(s, 1) = """" Then s = Mid$(s, 2, Len(s) - 2)
    End If
    CleanField = Trim$(s)
End Function

' 별칭 비교용 정규화 : 영문 소문자 · 숫자 · 한글만 남김 ("DChg Capacity (Ah)" → "dchgcapacityah")
Private Function NormKey(ByVal s As String) As String
    Dim i As Long, w As Long, c As String, out As String
    s = LCase$(s)
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        w = AscW(c)
        If w < 0 Then w = w + 65536
        If (w >= 48 And w <= 57) Or (w >= 97 And w <= 122) Or (w >= 44032 And w <= 55203) Then out = out & c
    Next i
    NormKey = out
End Function

Private Sub LoadAliases()
    Dim ws As Worksheet, r As Long, f As Long, p As Variant, k As String
    Set mAlias = CreateObject("Scripting.Dictionary")
    Set ws = ThisWorkbook.Worksheets(SH_MAP)
    For r = 2 To 1 + N_FIELDS
        f = FieldIndex(CStr(ws.Cells(r, 1).Value))
        If f >= 0 Then
            For Each p In Split(CStr(ws.Cells(r, 3).Value), "|")
                k = NormKey(CStr(p))
                If Len(k) > 0 Then
                    If Not mAlias.Exists(k) Then mAlias.Add k, f
                End If
            Next p
        End If
    Next r
    If Not HasAliasFor(F_CYC) Or Not HasAliasFor(F_DCH) Then
        Err.Raise vbObjectError + 3, , "ColumnMap 시트에 Cycle 또는 Discharge_Cap 별칭이 없습니다. Setup_Workbook을 다시 실행하세요."
    End If
End Sub

Private Function HasAliasFor(ByVal f As Long) As Boolean
    Dim k As Variant
    For Each k In mAlias.Keys
        If mAlias(k) = f Then HasAliasFor = True: Exit Function
    Next k
End Function

Private Function FieldNames() As Variant
    FieldNames = Array("Cell_ID", "Channel", "Cycler", "Cycle", "Charge_Cap", "Discharge_Cap", "Temp", "Test_Date")
End Function

Private Function FieldIndex(ByVal nm As String) As Long
    Dim i As Long, a As Variant
    a = FieldNames()
    For i = 0 To UBound(a)
        If StrComp(Trim$(nm), a(i), vbTextCompare) = 0 Then FieldIndex = i: Exit Function
    Next i
    FieldIndex = -1
End Function

Private Sub WriteRaw(ByRef buf As Variant, ByVal n As Long)
    Dim ws As Worksheet, out() As Variant, r As Long, c As Long
    Set ws = ThisWorkbook.Worksheets(SH_RAW)
    ws.Cells.Clear
    WriteHeader SH_RAW, RawHeader()
    ReDim out(1 To n, 1 To RAW_COLS)
    For r = 1 To n
        For c = 1 To RAW_COLS
            out(r, c) = buf(c, r)
        Next c
    Next r
    ws.Columns("C:D").NumberFormat = "@"                  ' 채널 · Cell_ID 앞자리 0 보존
    ws.Range("A2").Resize(n, RAW_COLS).Value = out        ' 한 번에 쓰기
    ws.Columns("F:G").NumberFormat = "#,##0.0"
    ws.Columns("H").NumberFormat = "0.00%"
End Sub


'==============================================================================
' [4] 분석 · 판정 : 셀별 용량유지율 · 열화속도 · 예상 EOL · CE · 최고온도
'==============================================================================
Private Function AnalyzeCells(ByRef raw As Variant, ByVal nRaw As Long, _
                              ByRef nCell As Long, ByRef cellRows As Object) As Variant
    Dim sohFail As Double, ceWatch As Double, tMax As Double, target As Double, win As Long, refCyc As Double
    Dim r As Long, k As Long, j As Long, n As Long, w As Long, r0 As Long, s0 As Long, id As String, cellIds As Variant
    Dim idx() As Long, out() As Variant
    Dim refCap As Double, lastCap As Double, lastCyc As Double, ret As Double
    Dim sx As Double, sy As Double, sxx As Double, sxy As Double, den As Double, slope As Double
    Dim x As Double, y As Double, sumCE As Double, nCE As Long, avgCE As Double
    Dim maxT As Double, hasT As Boolean, eolNum As Double, eolOut As Variant
    Dim isFail As Boolean, isWatch As Boolean, judge As String, reason As String

    sohFail = CDbl(Cfg("cfg_SOH_Fail"))
    ceWatch = CDbl(Cfg("cfg_CE_Watch"))
    tMax = CDbl(Cfg("cfg_Temp_Max"))
    target = CDbl(Cfg("cfg_TargetCycle"))
    win = CLng(Cfg("cfg_Window"))
    refCyc = CDbl(Cfg("cfg_RefCycle"))

    ' 1) Cell_ID별 행 번호 그룹핑
    Set cellRows = CreateObject("Scripting.Dictionary")
    cellRows.CompareMode = vbTextCompare
    For r = 1 To nRaw
        id = CStr(raw(4, r))
        If Not cellRows.Exists(id) Then cellRows.Add id, New Collection
        cellRows(id).Add r
    Next r

    nCell = cellRows.Count
    ReDim out(1 To nCell, 1 To SUM_COLS)
    cellIds = cellRows.Keys

    For k = 0 To nCell - 1
        id = CStr(cellIds(k))
        idx = SortedRowsByCycle(raw, cellRows(id))
        n = UBound(idx)

        ' 2) 기준 용량: 화성(활성화) 구간을 피해 cycle >= 기준 cycle 인 첫 행
        r0 = RefRow(raw, idx, refCyc)
        If r0 = 0 Then
            r0 = 1
            AddIssue "(분석)", 0, id, "기준 cycle 부족", "cycle " & refCyc & " 이상 데이터 없음 → 첫 cycle을 기준으로 사용"
        End If
        refCap = raw(7, idx(r0))
        lastCap = raw(7, idx(n))
        lastCyc = raw(5, idx(n))
        ret = lastCap / refCap                             ' 용량유지율

        ' 3) 최근 N cycle 최소제곱 기울기(유지율/cycle) + 평균 CE (기준 cycle 이후만)
        s0 = n - win + 1
        If s0 < r0 Then s0 = r0
        w = n - s0 + 1
        sx = 0: sy = 0: sxx = 0: sxy = 0: sumCE = 0: nCE = 0
        For j = s0 To n
            x = raw(5, idx(j))
            y = raw(7, idx(j)) / refCap
            sx = sx + x: sy = sy + y
            sxx = sxx + x * x: sxy = sxy + x * y
            If Not IsEmpty(raw(8, idx(j))) Then sumCE = sumCE + raw(8, idx(j)): nCE = nCE + 1
        Next j
        den = w * sxx - sx * sx
        If w >= 3 And den <> 0 Then
            slope = (w * sxy - sx * sy) / den
        Else
            slope = 0
            AddIssue "(분석)", 0, id, "사이클 부족", "추세 계산 가능 cycle " & w & "개 → 예상 EOL 계산 제외"
        End If
        If nCE > 0 Then avgCE = sumCE / nCE

        ' 4) 최고 온도 (누락·이상값 제외)
        hasT = False: maxT = 0
        For j = 1 To n
            If Not IsEmpty(raw(9, idx(j))) Then
                If Not hasT Or raw(9, idx(j)) > maxT Then maxT = raw(9, idx(j)): hasT = True
            End If
        Next j

        ' 5) 예상 EOL: 현재 유지율에서 최근 기울기로 Fail 기준 도달 cycle 외삽
        eolNum = -1
        If ret < sohFail Then
            eolOut = "도달"
        ElseIf slope < 0 Then
            eolNum = Round(lastCyc + (ret - sohFail) / (-slope), 0)
            eolOut = eolNum
        Else
            eolOut = "열화 추세 없음"
        End If

        ' 6) 판정 (Fail > Watch > Pass), 근거는 모두 기록
        isFail = False: isWatch = False: reason = ""
        If ret < sohFail Then
            isFail = True
            reason = reason & "용량유지율 " & Format(ret, "0.0%") & " < " & Format(sohFail, "0%") & "; "
        End If
        If hasT Then
            If maxT > tMax Then
                isFail = True
                reason = reason & "최고온도 " & Format(maxT, "0.0") & "℃ > " & tMax & "℃; "
            End If
        End If
        If nCE > 0 Then
            If avgCE < ceWatch Then
                isWatch = True
                reason = reason & "최근 평균 CE " & Format(avgCE, "0.00%") & " < " & Format(ceWatch, "0.0%") & "; "
            End If
        End If
        If eolNum > 0 And eolNum < target Then
            isWatch = True
            reason = reason & "예상 EOL " & eolNum & " cycle < 목표 " & target & "; "
        End If

        If isFail Then
            judge = "Fail"
        ElseIf isWatch Then
            judge = "Watch"
        Else
            judge = "Pass"
        End If
        If Len(reason) = 0 Then reason = "전 항목 기준 충족" Else reason = Left$(reason, Len(reason) - 2)

        out(k + 1, 1) = id
        out(k + 1, 2) = raw(2, idx(n))
        out(k + 1, 3) = raw(3, idx(n))
        out(k + 1, 4) = lastCyc
        out(k + 1, 5) = Round(refCap, 1)
        out(k + 1, 6) = Round(lastCap, 1)
        out(k + 1, 7) = ret
        If nCE > 0 Then out(k + 1, 8) = avgCE Else out(k + 1, 8) = "N/A"
        out(k + 1, 9) = -slope * 100                        ' 100 cycle당 유지율 감소폭
        out(k + 1, 10) = eolOut
        If hasT Then out(k + 1, 11) = maxT Else out(k + 1, 11) = "N/A"
        out(k + 1, 12) = judge
        out(k + 1, 13) = reason
        out(k + 1, 14) = JudgeRank(judge)
    Next k
    AnalyzeCells = out
End Function

Private Function RefRow(ByRef raw As Variant, idx() As Long, ByVal refCyc As Double) As Long
    Dim j As Long
    For j = 1 To UBound(idx)
        If raw(5, idx(j)) >= refCyc Then RefRow = j: Exit Function
    Next j
End Function

Private Function SortedRowsByCycle(ByRef raw As Variant, ByVal rows As Collection) As Long()
    Dim a() As Long, i As Long, j As Long, t As Long, v As Variant
    ReDim a(1 To rows.Count)
    i = 0
    For Each v In rows
        i = i + 1: a(i) = v
    Next v
    ' 삽입 정렬: 대부분 이미 cycle 순이라 사실상 선형 시간
    For i = 2 To UBound(a)
        t = a(i): j = i - 1
        Do While j >= 1
            If raw(5, a(j)) <= raw(5, t) Then Exit Do
            a(j + 1) = a(j): j = j - 1
        Loop
        a(j + 1) = t
    Next i
    SortedRowsByCycle = a
End Function

Private Sub WriteSummary(ByVal summ As Variant, ByVal nCell As Long)
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets(SH_SUM)
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Cells.Clear
    WriteHeader SH_SUM, SumHeader()
    ws.Columns("A").NumberFormat = "@"
    ws.Columns("C").NumberFormat = "@"
    ws.Range("A2").Resize(nCell, SUM_COLS).Value = summ

    ' 위험 우선 정렬: 판정 등급 → 용량유지율 낮은 순
    With ws.Sort
        .SortFields.Clear
        .SortFields.Add Key:=ws.Range("N2").Resize(nCell), Order:=xlAscending
        .SortFields.Add Key:=ws.Range("G2").Resize(nCell), Order:=xlAscending
        .SetRange ws.Range("A1").Resize(nCell + 1, SUM_COLS)
        .Header = xlYes
        .Apply
    End With

    ws.Columns("E:F").NumberFormat = "#,##0.0"
    ws.Columns("G").NumberFormat = "0.0%"
    ws.Columns("H:I").NumberFormat = "0.00%"
    ws.Columns("K").NumberFormat = "0.0"
    For r = 2 To nCell + 1
        PaintJudge ws.Cells(r, 12), CStr(ws.Cells(r, 12).Value)
    Next r
    ws.Columns("N").Hidden = True
    ws.Range("A1").Resize(nCell + 1, SUM_COLS - 1).AutoFilter
    ws.Columns("A:L").AutoFit
    ws.Columns("M").ColumnWidth = 70
End Sub

Private Sub CountJudge(ByVal summ As Variant, ByVal nCell As Long, ByRef cP As Long, ByRef cW As Long, ByRef cF As Long)
    Dim r As Long
    For r = 1 To nCell
        Select Case summ(r, 12)
            Case "Pass": cP = cP + 1
            Case "Watch": cW = cW + 1
            Case "Fail": cF = cF + 1
        End Select
    Next r
End Sub

Private Sub WriteIssues()
    Dim ws As Worksheet, n As Long, out() As Variant, i As Long, c As Long, it As Variant
    Dim cnt As Object, kk As Variant
    Set ws = ThisWorkbook.Worksheets(SH_CHK)
    ws.Cells.Clear
    WriteHeader SH_CHK, Array("파일", "행", "Cell_ID", "유형", "내용 및 조치")

    n = mIssues.Count
    If n = 0 Then
        ws.Range("A2").Value = "검증 이슈 없음"
    Else
        ReDim out(1 To n, 1 To 5)
        For Each it In mIssues
            i = i + 1
            For c = 0 To 4
                out(i, c + 1) = it(c)
            Next c
        Next it
        ws.Columns("C").NumberFormat = "@"
        ws.Range("A2").Resize(n, 5).Value = out
    End If

    ' 유형별 집계 → 데이터 품질 추적
    Set cnt = CreateObject("Scripting.Dictionary")
    For Each it In mIssues
        cnt(it(3)) = cnt(it(3)) + 1
    Next it
    ws.Range("G1:H1").Value = Array("유형", "건수")
    StyleHeader ws.Range("G1:H1")
    i = 1
    For Each kk In cnt.Keys
        i = i + 1
        ws.Cells(i, 7).Value = kk
        ws.Cells(i, 8).Value = cnt(kk)
    Next kk
    ws.Columns("A:H").AutoFit
    If ws.Columns("E").ColumnWidth > 90 Then ws.Columns("E").ColumnWidth = 90
End Sub


'==============================================================================
' [5] 보고 : 대시보드 · 추세 차트 · PDF · Outlook 메일 초안 · 실행 이력
'==============================================================================
Private Sub UpdateDashboard(ByVal nRaw As Long, ByVal nCell As Long, ByVal cP As Long, _
                            ByVal cW As Long, ByVal cF As Long, ByVal secs As Double)
    Dim ws As Worksheet, wsS As Worksheet, r As Long, outR As Long
    Set ws = ThisWorkbook.Worksheets(SH_DASH)
    Set wsS = ThisWorkbook.Worksheets(SH_SUM)

    ws.Range("C9").Value = Now
    ws.Range("C9").NumberFormat = "yyyy-mm-dd hh:mm:ss"
    ws.Range("C10").Value = mFiles
    ws.Range("C11").Value = nRaw
    ws.Range("C11").NumberFormat = "#,##0"
    ws.Range("C12").Value = mIssues.Count
    ws.Range("C13").Value = nCell
    ws.Range("C14").Value = cP: PaintJudge ws.Range("C14"), "Pass"
    ws.Range("C15").Value = cW: PaintJudge ws.Range("C15"), "Watch"
    ws.Range("C16").Value = cF: PaintJudge ws.Range("C16"), "Fail"
    ws.Range("B17").Value = "분석 시간 (초, PDF·메일 제외)"
    ws.Range("C17").Value = Round(secs, 2)

    ' 데이터 혼입 경고 배너
    ws.Range("E5:I6").Clear
    If mMixFiles.Count > 0 Then
        ws.Range("E5").Value = "▲ 데이터 혼입 의심: 값 불일치 " & Format(mMismatch, "#,##0") & "행, 파일 " & mMixFiles.Count & _
                               "개 → DataCheck 확인 전까지 판정 결과 사용 보류"
        ws.Range("E6").Value = "대상: " & JoinTop(mMixFiles, 4)
        ws.Range("E5:I6").Interior.Color = RGB(255, 199, 206)
        ws.Range("E5:I6").Font.Color = RGB(156, 0, 6)
        ws.Range("E5").Font.Bold = True
    End If

    ' 조치 필요 셀 목록 (요약 시트가 위험 순 정렬이므로 위에서부터 읽음)
    ws.Range("E9:I19").Clear
    outR = 9
    For r = 2 To nCell + 1
        If wsS.Cells(r, 12).Value = "Pass" Or outR > 8 + TOP_LIST Then Exit For
        ws.Cells(outR, 5).Value = wsS.Cells(r, 1).Value
        ws.Cells(outR, 6).Value = wsS.Cells(r, 12).Value
        ws.Cells(outR, 7).Value = wsS.Cells(r, 7).Value
        ws.Cells(outR, 8).Value = wsS.Cells(r, 10).Value
        ws.Cells(outR, 9).Value = wsS.Cells(r, 13).Value
        PaintJudge ws.Cells(outR, 6), CStr(ws.Cells(outR, 6).Value)
        outR = outR + 1
    Next r
    If outR = 9 Then ws.Range("E9").Value = "조치 필요 셀 없음 (전 셀 Pass)"
    If cW + cF > TOP_LIST Then ws.Range("E19").Value = "외 " & (cW + cF - TOP_LIST) & "셀은 CellSummary 시트 참조"
    ws.Range("G9:G18").NumberFormat = "0.0%"
End Sub

Private Sub BuildTrendChart(ByRef raw As Variant, ByVal cellRows As Object, ByVal nCell As Long)
    Dim wsS As Worksheet, wsT As Worksheet, wsD As Worksheet
    Dim pick As Collection, pr As Variant, r As Long, i As Long, j As Long, n As Long, col As Long, r0 As Long
    Dim id As String, idx() As Long, refCap As Double, blk() As Variant, fl(1 To 2, 1 To 2) As Variant
    Dim maxCyc As Double, minRet As Double, sohFail As Double, refCyc As Double
    Dim co As ChartObject, s As Series, c As Long, nPts As Long

    Set wsS = ThisWorkbook.Worksheets(SH_SUM)
    Set wsT = ThisWorkbook.Worksheets(SH_TRD)
    Set wsD = ThisWorkbook.Worksheets(SH_DASH)
    sohFail = CDbl(Cfg("cfg_SOH_Fail"))
    refCyc = CDbl(Cfg("cfg_RefCycle"))
    minRet = 1
    wsT.Cells.Clear
    For i = wsD.ChartObjects.Count To 1 Step -1
        wsD.ChartObjects(i).Delete
    Next i

    ' 대상: Fail/Watch 상위 MAX_TREND개 + 최우수 Pass 1개(비교 기준)
    Set pick = New Collection
    For r = 2 To nCell + 1
        If wsS.Cells(r, 12).Value <> "Pass" And pick.Count < MAX_TREND Then pick.Add r
    Next r
    If wsS.Cells(nCell + 1, 12).Value = "Pass" Then pick.Add nCell + 1
    If pick.Count = 0 Then Exit Sub

    col = 1
    For Each pr In pick
        id = CStr(wsS.Cells(pr, 1).Value)
        idx = SortedRowsByCycle(raw, cellRows(id))
        n = UBound(idx)
        r0 = RefRow(raw, idx, refCyc)
        If r0 = 0 Then r0 = 1
        refCap = raw(7, idx(r0))
        ReDim blk(1 To n, 1 To 2)
        For j = 1 To n
            blk(j, 1) = raw(5, idx(j))
            blk(j, 2) = raw(7, idx(j)) / refCap
            If blk(j, 2) < minRet Then minRet = blk(j, 2)
        Next j
        If blk(n, 1) > maxCyc Then maxCyc = blk(n, 1)
        wsT.Cells(1, col).Value = id & " | " & wsS.Cells(pr, 12).Value
        wsT.Cells(1, col + 1).Value = "Retention"
        wsT.Cells(2, col).Resize(n, 2).Value = blk
        col = col + 2
    Next pr
    fl(1, 1) = 0: fl(1, 2) = sohFail: fl(2, 1) = maxCyc: fl(2, 2) = sohFail
    wsT.Cells(1, col).Value = "Fail 기준"
    wsT.Cells(2, col).Resize(2, 2).Value = fl

    Set co = wsD.ChartObjects.Add(wsD.Range("B20").Left, wsD.Range("B20").Top, 820, 330)
    With co.Chart
        .ChartType = xlXYScatterLinesNoMarkers
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        For c = 1 To col - 1 Step 2
            nPts = wsT.Cells(wsT.Rows.Count, c).End(xlUp).Row - 1
            Set s = .SeriesCollection.NewSeries
            s.Name = CStr(wsT.Cells(1, c).Value)
            s.XValues = wsT.Cells(2, c).Resize(nPts)
            s.Values = wsT.Cells(2, c + 1).Resize(nPts)
        Next c
        Set s = .SeriesCollection.NewSeries
        s.Name = "Fail 기준 " & Format(sohFail, "0%")
        s.XValues = wsT.Cells(2, col).Resize(2)
        s.Values = wsT.Cells(2, col + 1).Resize(2)
        s.Format.Line.ForeColor.RGB = RGB(192, 0, 0)
        s.Format.Line.DashStyle = 4                       ' msoLineDash

        .HasTitle = True
        .ChartTitle.Text = "용량유지율 추세 (" & Format(Date, "yyyy-mm-dd") & ", 기준 cycle " & refCyc & ")"
        With .Axes(xlValue)
            .MinimumScale = Int((Application.Min(minRet, sohFail) - 0.03) * 100) / 100
            .MaximumScale = 1.02
            .TickLabels.NumberFormat = "0%"
            .HasTitle = True
            .AxisTitle.Text = "용량유지율"
        End With
        With .Axes(xlCategory)
            .MinimumScale = 0
            .HasTitle = True
            .AxisTitle.Text = "Cycle"
        End With
        .HasLegend = True
        .Legend.Position = xlLegendPositionRight
    End With
    wsT.Columns.AutoFit
End Sub

Private Function ExportPdf() As String
    Dim folder As String, fp As String
    folder = EnsureSep(CStr(Cfg("cfg_OutputFolder")))
    MakeFolder folder
    fp = folder & "CellQA_Report_" & Format(Now, "yyyymmdd_hhnnss") & ".pdf"

    On Error GoTo EH
    SetupPrint ThisWorkbook.Worksheets(SH_DASH), "$A$1:$I$43"
    SetupPrint ThisWorkbook.Worksheets(SH_SUM), ""
    ThisWorkbook.Worksheets(Array(SH_DASH, SH_SUM)).Select      ' 두 시트를 한 PDF로
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fp, _
        Quality:=xlQualityStandard, IgnorePrintAreas:=False, OpenAfterPublish:=False
    ThisWorkbook.Worksheets(SH_DASH).Select
    ExportPdf = fp
    Exit Function
EH:
    ThisWorkbook.Worksheets(SH_DASH).Select
    ExportPdf = ""                                       ' PDF 실패해도 분석 결과는 유지
End Function

Private Sub SetupPrint(ByVal ws As Worksheet, ByVal area As String)
    On Error Resume Next                                 ' 프린터 미설치 환경 대비
    Application.PrintCommunication = False
    With ws.PageSetup
        .PrintArea = area
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .LeftFooter = "Cell Cycle QA | " & Format(Now, "yyyy-mm-dd hh:nn")
        .RightFooter = "&P / &N"
    End With
    Application.PrintCommunication = True
End Sub

'---- 메일 : Outlook 초안만 생성(발송은 사람이). 기존 본문을 읽지 않아 보안 경고를 줄임 --
Private Function CreateMailDraft(ByVal pdfPath As String, ByVal nCell As Long, _
                                 ByVal cP As Long, ByVal cW As Long, ByVal cF As Long) As String
    Dim mode As String, toAddr As String, ol As Object, m As Object
    mode = LCase$(Trim$(CStr(Cfg("cfg_MailMode"))))
    toAddr = Trim$(CStr(Cfg("cfg_MailTo")))
    If mode <> "outlook" Then
        CreateMailDraft = "메일: 사용 안 함 (Config 메일 방식 = " & Cfg("cfg_MailMode") & ")"
        Exit Function
    End If
    If Len(toAddr) = 0 Then
        CreateMailDraft = "메일: 수신자 미설정 → 생략"
        Exit Function
    End If

    On Error GoTo EH
    Set ol = CreateObject("Outlook.Application")          ' 늦은 바인딩: 참조 설정 불필요
    If ol.Session.Accounts.Count = 0 Then
        CreateMailDraft = "메일: Outlook에 메일 계정이 없음 → 생략"
        Exit Function
    End If
    Set m = ol.CreateItem(0)
    m.To = toAddr
    m.Subject = IIf(mMixFiles.Count > 0, "[혼입 경고] ", "") & "[셀 수명시험 일일 QA] " & Format(Date, "yyyy-mm-dd") & _
                " | Fail " & cF & " · Watch " & cW & " / " & nCell & "셀"
    m.HTMLBody = BuildMailHtml(nCell, cP, cW, cF)           ' 쓰기만 함 (읽기 없음)
    If Len(pdfPath) > 0 Then m.Attachments.Add pdfPath
    m.Display
    CreateMailDraft = "메일: Outlook 초안 생성 (검토 후 직접 발송)"
    Exit Function
EH:
    CreateMailDraft = "메일: Outlook 연결 실패 → 생략 (" & Err.Description & ")"
End Function

Private Function BuildMailHtml(ByVal nCell As Long, ByVal cP As Long, ByVal cW As Long, ByVal cF As Long) As String
    Const TD As String = "<td style='border:1px solid #999;padding:3px 6px;white-space:nowrap'>"
    Const TDW As String = "<td style='border:1px solid #999;padding:3px 6px'>"
    Const TH As String = "<th style='border:1px solid #999;padding:4px 6px;background:#1F4E79;color:#FFFFFF;white-space:nowrap'>"
    Dim wsS As Worksheet, h As String, r As Long, shown As Long
    Set wsS = ThisWorkbook.Worksheets(SH_SUM)
    h = "<html><body><div style='font-family:Malgun Gothic,sans-serif;font-size:10pt'>"
    h = h & "<p>안녕하세요. 금일 셀 사이클 수명시험 QA 결과를 공유드립니다.</p>"
    h = h & "<p><b>요약</b> : 평가 " & nCell & "셀 | Pass " & cP & _
            " · <b style='color:#9C6500'>Watch " & cW & "</b>" & _
            " · <b style='color:#9C0006'>Fail " & cF & "</b>" & _
            " | 데이터 검증 기록 " & mIssues.Count & "건</p>"
    If mMixFiles.Count > 0 Then
        h = h & "<p style='color:#9C0006'><b>" & HtmlEsc(MixAlertText("<br>")) & "</b></p>"
    End If
    h = Replace(h, HtmlEsc("<br>"), "<br>")
    h = h & "<table style='border-collapse:collapse;font-size:9pt'><tr>" & TH & "Cell_ID</th>" & TH & "판정</th>" & _
            TH & "용량유지율</th>" & TH & "예상 EOL</th>" & TH & "판정 사유</th></tr>"
    For r = 2 To nCell + 1
        If wsS.Cells(r, 12).Value = "Pass" Then Exit For
        h = h & "<tr>" & TD & HtmlEsc(wsS.Cells(r, 1).Value) & "</td>" & TD & wsS.Cells(r, 12).Value & "</td>" & _
                TD & Format(wsS.Cells(r, 7).Value, "0.0%") & "</td>" & TD & HtmlEsc(wsS.Cells(r, 10).Value) & "</td>" & _
                TDW & HtmlEsc(wsS.Cells(r, 13).Value) & "</td></tr>"
        shown = shown + 1
    Next r
    If shown = 0 Then h = h & "<tr>" & TDW & "조치 필요 셀 없음</td></tr>"
    h = h & "</table><p>상세 내역은 첨부 PDF와 QA 통합 문서를 참고해 주세요.</p></div></body></html>"
    BuildMailHtml = h
End Function

Private Sub AppendHistory(ByVal nRaw As Long, ByVal nCell As Long, ByVal cP As Long, ByVal cW As Long, _
                          ByVal cF As Long, ByVal secs As Double, ByVal result As String, ByVal pdfPath As String)
    Dim ws As Worksheet, r As Long, nIss As Long
    Set ws = ThisWorkbook.Worksheets(SH_HIS)
    If Not mIssues Is Nothing Then nIss = mIssues.Count
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(r, 1).Resize(1, 11).Value = Array(Now, mFiles, nRaw, nIss, nCell, cP, cW, cF, Round(secs, 2), result, pdfPath)
    ws.Cells(r, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
End Sub


'==============================================================================
' [6] 설정 · 검증
'==============================================================================
Private Sub BuildConfig()
    Dim ws As Worksheet, sep As String, items As Variant, i As Long, r As Long, lastR As Long
    Dim old As Object, key As String
    Set ws = EnsureSheet(SH_CFG)
    sep = Application.PathSeparator
    items = Array( _
        Array("cfg_InputFolder", "입력 파일 폴더", ThisWorkbook.Path & sep & "input", "@"), _
        Array("cfg_OutputFolder", "보고서(PDF) 출력 폴더", ThisWorkbook.Path & sep & "output", "@"), _
        Array("cfg_FilePattern", "파일 형식 (; 로 여러 개)", "*.csv;*.txt", "@"), _
        Array("cfg_SubFolders", "하위 폴더 포함 (TRUE/FALSE)", True, "General"), _
        Array("cfg_NominalCap", "공칭 용량 (mAh)", 3000, "#,##0"), _
        Array("cfg_RefCycle", "기준 cycle (화성 구간 제외, 이 cycle 이상 첫 값을 100%로)", 3, "0"), _
        Array("cfg_SOH_Fail", "용량유지율 Fail 기준 (미만이면 Fail)", 0.8, "0.0%"), _
        Array("cfg_CE_Watch", "최근 평균 CE Watch 기준 (미만이면 Watch)", 0.995, "0.00%"), _
        Array("cfg_Temp_Max", "최고 온도 한계 (℃, 초과하면 Fail)", 45, "0.0"), _
        Array("cfg_TempValidMin", "온도 센서 유효 하한 (℃, 미만은 센서 이상)", -40, "0.0"), _
        Array("cfg_TempValidMax", "온도 센서 유효 상한 (℃, 초과는 센서 이상)", 100, "0.0"), _
        Array("cfg_TargetCycle", "목표 수명 cycle (예상 EOL이 미만이면 Watch)", 500, "#,##0"), _
        Array("cfg_Window", "추세 계산 구간 (최근 N cycle, 3 이상)", 20, "0"), _
        Array("cfg_CapRangeMax", "방전용량 유효 상한 (공칭 대비 배수)", 1.2, "0.00"), _
        Array("cfg_MixAlertRatio", "데이터 혼입 경고 기준 (파일별 값 불일치 비율, 이상이면 경고)", 0.05, "0%"), _
        Array("cfg_MailMode", "메일 방식 (Outlook / 끔)", "Outlook", "@"), _
        Array("cfg_MailTo", "보고 메일 수신자 (; 로 여러 명)", "", "@"))

    ' 기존 값은 Key 기준으로 보존 → 버전 업그레이드 시에도 사용자 설정 유지
    Set old = CreateObject("Scripting.Dictionary")
    lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastR
        key = CStr(ws.Cells(r, 1).Value)
        If Left$(key, 4) = "cfg_" Then old(key) = ws.Cells(r, 3).Value
    Next r
    ws.Range("A1:D" & Application.Max(lastR, UBound(items) + 2)).Clear

    ws.Range("A1:D1").Value = Array("Key", "항목", "값", "비고")
    StyleHeader ws.Range("A1:D1")
    For i = 0 To UBound(items)
        r = i + 2
        key = CStr(items(i)(0))
        ws.Cells(r, 1).Value = key
        ws.Cells(r, 2).Value = items(i)(1)
        ws.Cells(r, 3).NumberFormat = items(i)(3)
        If old.Exists(key) Then
            ws.Cells(r, 3).Value = old(key)
        Else
            ws.Cells(r, 3).Value = items(i)(2)
        End If
        ws.Cells(r, 3).Interior.Color = RGB(255, 242, 204)
        ThisWorkbook.Names.Add Name:=key, RefersTo:="='" & SH_CFG & "'!$C$" & r
    Next i

    With ThisWorkbook.Names("cfg_MailMode").RefersToRange.Validation   ' 오타 방지 목록
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="Outlook,끔"
    End With
    With ThisWorkbook.Names("cfg_SubFolders").RefersToRange.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="TRUE,FALSE"
    End With
    ws.Range("D2").Value = "노란 칸만 수정하세요. 다음 실행부터 바로 반영됩니다."
    ws.Columns("A:D").AutoFit
End Sub

' 장비별 열 이름 별칭 표 : 새 장비는 이 시트에 별칭만 추가하면 코드 수정 없이 인식
Private Sub BuildColumnMap()
    Dim ws As Worksheet, rows As Variant, i As Long
    Set ws = EnsureSheet(SH_MAP)
    If Len(CStr(ws.Range("A2").Value)) > 0 Then Exit Sub     ' 사용자가 추가한 별칭 보존
    rows = Array( _
        Array("Cell_ID", "셀 식별자 (열 또는 상단 메타데이터)", "Cell_ID|Cell ID|CellID|Barcode|Cell Barcode|Serial|Serial No|셀ID|셀 ID|셀번호|바코드"), _
        Array("Channel", "채널 번호 (열 또는 메타데이터)", "Channel|CH|Chan|Channel No|Channel_No|채널|채널번호"), _
        Array("Cycler", "장비 ID (메타데이터, 없으면 파일명 앞부분)", "Cycler|Equipment|Equipment ID|Tester|Machine|장비|장비ID|장비명"), _
        Array("Cycle", "사이클 번호 [필수]", "Cycle|Cycle_Index|Cycle Index|CycleNo|Cycle No|Cycle_No|사이클|사이클번호"), _
        Array("Charge_Cap", "충전 용량 (mAh 또는 Ah 자동 환산)", "Charge_mAh|Charge Capacity(mAh)|Charge_Capacity(mAh)|Chg Capacity (mAh)|Charge Capacity(Ah)|Charge_Capacity(Ah)|Chg Capacity (Ah)|충전용량(mAh)|충전용량(Ah)"), _
        Array("Discharge_Cap", "방전 용량 [필수] (mAh 또는 Ah 자동 환산)", "Discharge_mAh|Discharge Capacity(mAh)|Discharge_Capacity(mAh)|DChg Capacity (mAh)|Discharge Capacity(Ah)|Discharge_Capacity(Ah)|DChg Capacity (Ah)|방전용량(mAh)|방전용량(Ah)"), _
        Array("Temp", "온도 (℃)", "Temp_C|Temp|Temperature|Temperature (degC)|Max Temp(C)|Max_Temperature(C)|Cell Temp|온도|최고온도|셀온도"), _
        Array("Test_Date", "시험 일시 (표시용)", "Test_Date|Date|DateTime|Date Time|End Time|Timestamp|시험일시|일시|종료시간"))

    ws.Range("A1:C1").Value = Array("Field", "설명", "별칭 ( | 로 구분, 대소문자·공백·괄호 무시)")
    StyleHeader ws.Range("A1:C1")
    For i = 0 To UBound(rows)
        ws.Cells(i + 2, 1).Value = rows(i)(0)
        ws.Cells(i + 2, 2).Value = rows(i)(1)
        ws.Cells(i + 2, 3).Value = rows(i)(2)
        ws.Cells(i + 2, 3).Interior.Color = RGB(255, 242, 204)
    Next i
    ws.Range("A11").Value = "※ A열 Field 이름은 바꾸지 마세요. 단위는 헤더의 (Ah)/(mAh) 표기로 자동 판단합니다."
    ws.Columns("A:B").AutoFit
    ws.Columns("C").ColumnWidth = 110
End Sub

Private Function Cfg(ByVal key As String) As Variant
    On Error GoTo EH
    Cfg = ThisWorkbook.Names(key).RefersToRange.Value
    Exit Function
EH:
    Err.Raise vbObjectError + 100, "Cfg", "설정값 '" & key & "'을(를) 찾을 수 없습니다. Setup_Workbook을 다시 실행하세요."
End Function

Private Sub ValidateConfig()
    Dim msg As String, mm As String
    If LCase$(Left$(CStr(Cfg("cfg_InputFolder")), 4)) = "http" Or LCase$(Left$(CStr(Cfg("cfg_OutputFolder")), 4)) = "http" Then
        msg = msg & "- 폴더가 웹 경로(OneDrive/SharePoint)입니다. 로컬 경로(C:\...)로 지정하세요." & vbLf
    End If
    If Len(Trim$(CStr(Cfg("cfg_FilePattern")))) = 0 Then msg = msg & "- 파일 형식이 비어 있습니다 (예: *.csv;*.txt)." & vbLf
    If Not IsBoolLike(Cfg("cfg_SubFolders")) Then msg = msg & "- 하위 폴더 포함은 TRUE 또는 FALSE여야 합니다." & vbLf
    If Not IsPositive(Cfg("cfg_NominalCap")) Then msg = msg & "- 공칭 용량은 0보다 커야 합니다." & vbLf
    If Not IsPositive(Cfg("cfg_RefCycle")) Then msg = msg & "- 기준 cycle은 1 이상이어야 합니다." & vbLf
    If Not InUnit(Cfg("cfg_SOH_Fail")) Then msg = msg & "- 용량유지율 Fail 기준은 0~1 사이(예: 0.8)여야 합니다." & vbLf
    If Not InUnit(Cfg("cfg_CE_Watch")) Then msg = msg & "- CE Watch 기준은 0~1 사이(예: 0.995)여야 합니다." & vbLf
    If Not IsPositive(Cfg("cfg_Temp_Max")) Then msg = msg & "- 최고 온도 한계는 0보다 큰 숫자여야 합니다." & vbLf
    If Not (IsNumber(Cfg("cfg_TempValidMin")) And IsNumber(Cfg("cfg_TempValidMax"))) Then
        msg = msg & "- 온도 센서 유효 범위는 숫자여야 합니다." & vbLf
    ElseIf CDbl(Cfg("cfg_TempValidMin")) >= CDbl(Cfg("cfg_TempValidMax")) Then
        msg = msg & "- 온도 센서 유효 하한이 상한보다 작아야 합니다." & vbLf
    End If
    If Not IsPositive(Cfg("cfg_TargetCycle")) Then msg = msg & "- 목표 수명 cycle은 0보다 커야 합니다." & vbLf
    If Not IsPositive(Cfg("cfg_Window")) Then
        msg = msg & "- 추세 계산 구간은 숫자여야 합니다." & vbLf
    ElseIf CDbl(Cfg("cfg_Window")) < 3 Then
        msg = msg & "- 추세 계산 구간은 3 이상이어야 합니다." & vbLf
    End If
    If Not IsPositive(Cfg("cfg_CapRangeMax")) Then
        msg = msg & "- 방전용량 유효 상한은 숫자여야 합니다." & vbLf
    ElseIf CDbl(Cfg("cfg_CapRangeMax")) <= 1 Then
        msg = msg & "- 방전용량 유효 상한은 1보다 커야 합니다 (예: 1.2)." & vbLf
    End If
    If Not InUnit(Cfg("cfg_MixAlertRatio")) Then msg = msg & "- 데이터 혼입 경고 기준은 0~1 사이(예: 0.05)여야 합니다." & vbLf
    mm = LCase$(Trim$(CStr(Cfg("cfg_MailMode"))))
    If mm <> "outlook" And mm <> "끔" Then msg = msg & "- 메일 방식은 Outlook 또는 끔 중 하나여야 합니다." & vbLf
    If Len(msg) > 0 Then Err.Raise vbObjectError + 10, "ValidateConfig", "Config 시트 값을 확인하세요." & vbLf & msg
End Sub

Private Function IsNumber(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then Exit Function
    IsNumber = IsNumeric(v)
End Function

Private Function IsPositive(ByVal v As Variant) As Boolean
    If IsNumber(v) Then IsPositive = (CDbl(v) > 0)
End Function

Private Function InUnit(ByVal v As Variant) As Boolean
    If IsNumber(v) Then InUnit = (CDbl(v) > 0 And CDbl(v) <= 1)
End Function

Private Function IsBoolLike(ByVal v As Variant) As Boolean
    If VarType(v) = vbBoolean Then IsBoolLike = True: Exit Function
    Select Case UCase$(Trim$(CStr(v)))
        Case "TRUE", "FALSE", "Y", "N", "YES", "NO", "1", "0", "예", "아니오": IsBoolLike = True
    End Select
End Function

Private Function ToBool(ByVal v As Variant) As Boolean
    If VarType(v) = vbBoolean Then ToBool = v: Exit Function
    Select Case UCase$(Trim$(CStr(v)))
        Case "TRUE", "Y", "YES", "1", "예": ToBool = True
    End Select
End Function


'==============================================================================
' [7] 화면 구성 · 공통 유틸
'==============================================================================
Private Sub BuildDashboardFrame()
    Dim ws As Worksheet, i As Long, btn As Object
    Set ws = EnsureSheet(SH_DASH)
    ws.Cells.Clear
    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i
    ws.Activate
    ActiveWindow.DisplayGridlines = False

    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 26
    ws.Columns("C").ColumnWidth = 20
    ws.Columns("D").ColumnWidth = 3
    ws.Columns("E").ColumnWidth = 18
    ws.Columns("F").ColumnWidth = 9
    ws.Columns("G").ColumnWidth = 12
    ws.Columns("H").ColumnWidth = 15
    ws.Columns("I").ColumnWidth = 62

    With ws.Range("B2")
        .Value = "셀 사이클 수명시험 일일 QA 대시보드"
        .Font.Size = 18
        .Font.Bold = True
        .Font.Color = RGB(31, 78, 121)
    End With
    ws.Range("B3").Value = "버튼 1회 → 장비 파일 취합 · 데이터 검증 · 지표 계산 · 자동 판정 · 추세 차트 · PDF/메일 보고"
    ws.Range("B3").Font.Color = RGB(89, 89, 89)

    Set btn = ws.Buttons.Add(ws.Range("B5").Left, ws.Range("B5").Top, 170, 28)
    btn.Caption = "▶ 일일 QA 실행"
    btn.OnAction = "Run_DailyQA"
    btn.Font.Bold = True
    btn.Font.Size = 12

    ws.Range("B8:C8").Value = Array("KPI", "값")
    StyleHeader ws.Range("B8:C8")
    ws.Range("B9:B17").Value = Application.Transpose(Array("실행 일시", "처리 파일 수", "유효 데이터 행", _
        "검증 기록 건수 (DataCheck)", "평가 셀 수", "Pass", "Watch", "Fail", "분석 시간 (초, PDF·메일 제외)"))
    With ws.Range("B9:C17")
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(217, 217, 217)
    End With
    ws.Range("C9:C17").HorizontalAlignment = xlRight

    ws.Range("E8:I8").Value = Array("조치 필요 셀", "판정", "용량유지율", "예상 EOL(cycle)", "판정 사유")
    StyleHeader ws.Range("E8:I8")
    ws.Range("B19").Value = "용량유지율 추세 (조치 필요 셀 + 최우수 Pass 기준 셀)"
    ws.Range("B19").Font.Bold = True
End Sub

Private Sub InitHeaders()
    Dim nm As Variant
    WriteHeader SH_RAW, RawHeader()
    WriteHeader SH_SUM, SumHeader()
    WriteHeader SH_CHK, Array("파일", "행", "Cell_ID", "유형", "내용 및 조치")
    If Len(ThisWorkbook.Worksheets(SH_HIS).Range("A1").Value) = 0 Then
        WriteHeader SH_HIS, Array("실행일시", "파일 수", "유효 행", "검증 기록", "셀 수", _
                                  "Pass", "Watch", "Fail", "처리시간(s)", "결과", "PDF 경로")
    End If
    For Each nm In Array(SH_SUM, SH_RAW, SH_CHK, SH_HIS)
        FreezeTop ThisWorkbook.Worksheets(CStr(nm))
    Next nm
End Sub

Private Function RawHeader() As Variant
    RawHeader = Array("Source_File", "Cycler", "Channel", "Cell_ID", "Cycle", _
                      "Chg_mAh", "Dchg_mAh", "CE", "Temp_C", "Test_Date")
End Function

Private Function SumHeader() As Variant
    SumHeader = Array("Cell_ID", "Cycler", "Channel", "최종 Cycle", "기준 방전용량(mAh)", "현재 방전용량(mAh)", _
                      "용량유지율", "최근 평균 CE", "열화속도(/100cyc)", "예상 EOL(cycle)", "최고온도(℃)", _
                      "판정", "판정 사유", "SortKey")
End Function

Private Sub WriteHeader(ByVal shName As String, ByVal hdr As Variant)
    Dim rng As Range
    Set rng = ThisWorkbook.Worksheets(shName).Range("A1").Resize(1, UBound(hdr) - LBound(hdr) + 1)
    rng.Value = hdr
    StyleHeader rng
End Sub

Private Sub StyleHeader(ByVal rng As Range)
    With rng
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With
End Sub

Private Sub PaintJudge(ByVal rng As Range, ByVal judge As String)
    Select Case judge
        Case "Fail":  rng.Interior.Color = RGB(255, 199, 206): rng.Font.Color = RGB(156, 0, 6)
        Case "Watch": rng.Interior.Color = RGB(255, 235, 156): rng.Font.Color = RGB(156, 101, 0)
        Case "Pass":  rng.Interior.Color = RGB(198, 239, 206): rng.Font.Color = RGB(0, 97, 0)
    End Select
    rng.Font.Bold = True
End Sub

Private Function JudgeRank(ByVal judge As String) As Long
    Select Case judge
        Case "Fail":  JudgeRank = 1
        Case "Watch": JudgeRank = 2
        Case Else:    JudgeRank = 3
    End Select
End Function

Private Sub AddIssue(ByVal fileName As String, ByVal lineNo As Long, ByVal cellId As String, _
                     ByVal kind As String, ByVal detail As String)
    mIssues.Add Array(fileName, lineNo, cellId, kind, detail)
End Sub

' 경로 정렬 키: 소문자 + 폴더 구분자를 가장 앞 문자로 → PC 언어 설정과 무관하게 같은 순서
Private Function SortKey(ByVal p As String) As String
    SortKey = Replace(LCase$(p), Application.PathSeparator, Chr$(1))
End Function

Private Function MixAlertText(ByVal nl As String) As String
    If mMixFiles Is Nothing Then Exit Function
    If mMixFiles.Count = 0 Then Exit Function
    MixAlertText = "▲ 데이터 혼입 의심: 값 불일치 " & Format(mMismatch, "#,##0") & "행 (파일 " & mMixFiles.Count & "개)" & nl & _
                   "대상: " & JoinTop(mMixFiles, 4) & nl & "→ DataCheck 확인 전까지 판정 결과 사용 보류" & nl & nl
End Function

Private Function JoinTop(ByVal c As Collection, ByVal n As Long) As String
    Dim i As Long, s As String
    For i = 1 To c.Count
        If i > n Then
            s = s & " 외 " & (c.Count - n) & "개"
            Exit For
        End If
        If i > 1 Then s = s & ", "
        s = s & c(i)
    Next i
    JoinTop = s
End Function

Private Function RelName(ByVal fullPath As String) As String
    If Len(mFolder) > 0 And StrComp(Left$(fullPath, Len(mFolder)), mFolder, vbTextCompare) = 0 Then
        RelName = Mid$(fullPath, Len(mFolder) + 1)
    Else
        RelName = Mid$(fullPath, InStrRev(fullPath, Application.PathSeparator) + 1)
    End If
End Function

Private Function EnsureSheet(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nm
    End If
    Set EnsureSheet = ws
End Function

Private Sub FreezeTop(ByVal ws As Worksheet)
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub

Private Function EnsureSep(ByVal path As String) As String
    If Right$(path, 1) <> Application.PathSeparator Then path = path & Application.PathSeparator
    EnsureSep = path
End Function

Private Sub MakeFolder(ByVal path As String)
    If Right$(path, 1) = Application.PathSeparator Then path = Left$(path, Len(path) - 1)
    If Len(Dir(path, vbDirectory)) = 0 Then MkDir path
End Sub

Private Function HtmlEsc(ByVal v As Variant) As String
    HtmlEsc = Replace(Replace(Replace(CStr(v), "&", "&amp;"), "<", "&lt;"), ">", "&gt;")
End Function

Private Sub SpeedOn(ByRef prevCalc As Long)
    prevCalc = Application.Calculation
    With Application
        .ScreenUpdating = False
        .EnableEvents = False
        .DisplayAlerts = False
        .Calculation = xlCalculationManual
    End With
End Sub

Private Sub SpeedOff(ByVal prevCalc As Long)
    If prevCalc = 0 Then prevCalc = xlCalculationAutomatic
    With Application
        .Calculation = prevCalc
        .DisplayAlerts = True
        .EnableEvents = True
        .ScreenUpdating = True
        .StatusBar = False
    End With
End Sub

Private Sub Status(ByVal msg As String)
    Application.StatusBar = "셀 QA 실행 중: " & msg & "..."
End Sub

Private Function ElapsedSec(ByVal t0 As Double) As Double
    Dim d As Double
    d = Timer - t0
    If d < 0 Then d = d + 86400                                  ' 자정 넘김 보정
    ElapsedSec = d
End Function
