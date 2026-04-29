' ============================================================
' 模組名稱：生成處理單
'
' 【流程說明】
'   1. 執行 SubmitForm（Alt+F8 → SubmitForm）
'   2. 跳出檔案選擇視窗，選取一個或多個已填好的問題單 xlsx
'   3. VBA 自動產生處理單號（年+月+日+流水號2碼）
'   4. 將資料追加到指定 xlsm 活頁簿的指定頁簽（總表）
'
' 【使用前提】
'   將此模組匯入您的 .xlsm 活頁簿，再修改下方路徑設定區。
' ============================================================

Option Explicit

' ╔══════════════════════════════════════════════════════════╗
' ║          ★★★ 路徑設定區 ─ 請在這裡填寫路徑 ★★★           ║
' ╚══════════════════════════════════════════════════════════╝

' ── 目標 xlsm 活頁簿完整路徑 ────────────────────────────────
' 若總表就在「執行此巨集的同一個活頁簿」，請填 ""（留空）
' 範例：C:\Users\王小明\Desktop\問題單總表.xlsm
Const TARGET_WB_PATH As String = ""

' ── 總表所在的頁簽名稱 ──────────────────────────────────────
' 範例：問題單總表
Const TARGET_SHEET_NAME As String = "請填入頁簽名稱"

' ── 問題單 xlsx 內要讀取的頁簽名稱 ─────────────────────────
' 範例：填寫單、問題單、Sheet1
' 留空 "" 則自動讀取第一個頁簽
Const FORM_SHEET_NAME As String = ""

' ── 開啟檔案選擇視窗時的預設資料夾 ─────────────────────────
' 範例：C:\Users\王小明\Desktop\問題單\
' 留空 "" 則記憶上次開啟的位置
Const DEFAULT_FOLDER As String = ""

' ╔══════════════════════════════════════════════════════════╗
' ║                  ★★★ 其他設定區 ★★★                      ║
' ╚══════════════════════════════════════════════════════════╝

' ── 巨集所在活頁簿中的「流水號紀錄」頁簽名稱 ────────────────
Const LOG_SHEET_NAME As String = "_已處理紀錄"

' ── 紀錄頁簽顏色（RGB）─────────────────────────────────────
Const LOG_TAB_R As Integer = 255
Const LOG_TAB_G As Integer = 192
Const LOG_TAB_B As Integer = 0

' ── 總表標題列顏色（RGB）────────────────────────────────────
Const HDR_BG_R As Integer = 68
Const HDR_BG_G As Integer = 114
Const HDR_BG_B As Integer = 196

' ════════════════════════════════════════════════════════════
' ★ 設定區結束，以下請勿隨意修改
' ════════════════════════════════════════════════════════════

' 總表欄位順序（與 test form.csv 的項目對應）
Private Const MASTER_COLUMNS As String = _
    "處理單號,年,月,日,轉傳人,報告人,處理人,狀況發生日期,狀況陳述," & _
    "進度燈號,簡訊索引,短網址,保戶身分證字號(ID),發生問題的管道," & _
    "裝置品牌及型號,裝置系統及版本,保戶所使用的瀏覽器," & _
    "報表代號,保單號碼,初判結果,處理紀錄,備註"

' ============================================================
' 主程式
' ============================================================
Sub SubmitForm()

    ' --- 驗證頁簽設定 ---
    If InStr(TARGET_SHEET_NAME, "請填入") > 0 Or TARGET_SHEET_NAME = "" Then
        MsgBox "請先在 VBA 設定區填寫「總表頁簽名稱」(TARGET_SHEET_NAME)。", vbCritical
        Exit Sub
    End If

    ' --- 取得目標活頁簿與工作表 ---
    Dim targetWB As Workbook
    Dim targetWS As Worksheet
    Dim needClose As Boolean   ' 是否需要最後關閉（開啟的外部檔）

    If Not OpenTargetWorkbook(targetWB, needClose) Then Exit Sub
    If Not GetTargetSheet(targetWB, targetWS) Then
        If needClose Then targetWB.Close SaveChanges:=False
        Exit Sub
    End If

    ' --- 跳出多選檔案對話框 ---
    Dim selected As Variant
    selected = PickFormFiles()

    If IsEmpty(selected) Then
        MsgBox "未選擇任何檔案，作業取消。", vbInformation
        If needClose Then targetWB.Close SaveChanges:=False
        Exit Sub
    End If

    ' 統一轉為字串陣列
    Dim filePaths() As String
    filePaths = ToStringArray(selected)

    ' --- 讀取總表現有欄位標題 & 已存在的處理單號 ---
    Dim colMap     As Object
    Dim existingIDs As Object
    Set colMap      = CreateObject("Scripting.Dictionary")
    Set existingIDs = CreateObject("Scripting.Dictionary")

    ReadSheetHeaders targetWS, colMap
    ReadExistingIDs  targetWS, colMap, existingIDs

    ' --- 逐份表單處理 ---
    Dim successCount As Long
    Dim skipCount    As Long
    Dim errorList    As String
    successCount = 0
    skipCount    = 0
    errorList    = ""

    Dim i As Long
    For i = 0 To UBound(filePaths)
        Dim fPath As String
        fPath = Trim(filePaths(i))
        If fPath = "" Then GoTo NextFile
        If Dir(fPath) = "" Then
            errorList = errorList & Chr(10) & "  ・找不到檔案：" & fPath
            GoTo NextFile
        End If

        ' 解析表單（xlsx）
        Dim formData As Object
        Set formData = ParseFormXlsx(fPath)
        If formData Is Nothing Then
            errorList = errorList & Chr(10) & "  ・無法解析（請確認頁簽名稱是否正確）：" & fPath
            GoTo NextFile
        End If

        ' 確認必填欄位
        Dim yr As String, mo As String, dy As String
        yr = FormVal(formData, "年")
        mo = FormVal(formData, "月")
        dy = FormVal(formData, "日")
        If yr = "" Or mo = "" Or dy = "" Then
            errorList = errorList & Chr(10) & "  ・缺少年/月/日，略過：" & fPath
            skipCount = skipCount + 1
            GoTo NextFile
        End If

        ' 取得或自動產生處理單號
        Dim orderID As String
        orderID = FormVal(formData, "處理單號")
        If orderID = "" Then
            Dim datePfx As String
            datePfx = yr & Format(CLng(mo), "00") & Format(CLng(dy), "00")
            Dim nextSeq As Long
            nextSeq = GetNextSequence(datePfx, existingIDs)
            If nextSeq > 99 Then
                errorList = errorList & Chr(10) & "  ・" & datePfx & " 流水號已達上限，略過：" & fPath
                skipCount = skipCount + 1
                GoTo NextFile
            End If
            orderID = datePfx & Format(nextSeq, "00")
        End If

        ' 防重複
        If existingIDs.Exists(orderID) Then
            errorList = errorList & Chr(10) & "  ・處理單號「" & orderID & "」已存在，略過：" & fPath
            skipCount = skipCount + 1
            GoTo NextFile
        End If

        ' 將資料列寫入總表工作表
        AppendRowToSheet targetWS, colMap, formData, orderID

        ' 更新紀錄
        existingIDs(orderID) = True
        UpdateLogSheet orderID, fPath
        successCount = successCount + 1

NextFile:
    Next i

    ' --- 儲存目標活頁簿 ---
    targetWB.Save
    If needClose Then targetWB.Close SaveChanges:=False

    ' --- 顯示結果 ---
    Dim msg As String
    msg = "處理完成！" & Chr(10) & Chr(10) & _
          "  成功匯入：" & successCount & " 筆" & Chr(10) & _
          "  略過：" & skipCount & " 筆" & Chr(10) & Chr(10) & _
          "已儲存到：[" & targetWB.Name & "] 頁簽「" & TARGET_SHEET_NAME & "」"

    If errorList <> "" Then
        msg = msg & Chr(10) & Chr(10) & "【注意事項】" & errorList
    End If
    MsgBox msg, vbInformation

End Sub

' ============================================================
' 開啟目標活頁簿（若 TARGET_WB_PATH 為空則用 ThisWorkbook）
' ============================================================
Private Function OpenTargetWorkbook(ByRef wb As Workbook, ByRef needClose As Boolean) As Boolean
    OpenTargetWorkbook = True
    needClose = False

    ' 留空 → 使用執行巨集的活頁簿本身
    If Trim(TARGET_WB_PATH) = "" Then
        Set wb = ThisWorkbook
        Exit Function
    End If

    If InStr(TARGET_WB_PATH, "請填入") > 0 Then
        MsgBox "請在設定區填寫「目標 xlsm 路徑」(TARGET_WB_PATH)，" & Chr(10) & _
               "或留空 """" 以使用執行巨集的活頁簿。", vbCritical
        OpenTargetWorkbook = False
        Exit Function
    End If

    If Dir(TARGET_WB_PATH) = "" Then
        MsgBox "找不到目標活頁簿：" & Chr(10) & TARGET_WB_PATH, vbCritical
        OpenTargetWorkbook = False
        Exit Function
    End If

    ' 檢查是否已開啟
    Dim w As Workbook
    For Each w In Workbooks
        If LCase(w.FullName) = LCase(TARGET_WB_PATH) Then
            Set wb = w
            Exit Function
        End If
    Next w

    ' 尚未開啟則開啟之
    Set wb = Workbooks.Open(TARGET_WB_PATH)
    needClose = False   ' 開啟後不自動關閉（讓使用者手動關）
End Function

' ============================================================
' 取得目標工作表；若不存在則新建並建立標題列
' ============================================================
Private Function GetTargetSheet(wb As Workbook, ByRef ws As Worksheet) As Boolean
    GetTargetSheet = True

    On Error Resume Next
    Set ws = wb.Sheets(TARGET_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        ' 詢問是否建立新頁簽
        Dim ans As Integer
        ans = MsgBox("活頁簿「" & wb.Name & "」中找不到頁簽「" & TARGET_SHEET_NAME & "」。" & Chr(10) & _
                     "是否自動建立此頁簽（含欄位標題）？", vbYesNo + vbQuestion)
        If ans = vbNo Then
            GetTargetSheet = False
            Exit Function
        End If
        Set ws = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        ws.Name = TARGET_SHEET_NAME
        CreateSheetHeaders ws
    End If
End Function

' ============================================================
' 在工作表第 1 列建立欄位標題（若標題列已存在則跳過）
' ============================================================
Private Sub CreateSheetHeaders(ws As Worksheet)
    If Trim(CStr(ws.Cells(1, 1).Value)) <> "" Then Exit Sub

    Dim cols() As String
    cols = Split(MASTER_COLUMNS, ",")
    Dim c As Long
    For c = 0 To UBound(cols)
        ws.Cells(1, c + 1).Value = Trim(cols(c))
    Next c

    With ws.Range(ws.Cells(1, 1), ws.Cells(1, UBound(cols) + 1))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(HDR_BG_R, HDR_BG_G, HDR_BG_B)
    End With
    ws.Rows(1).RowHeight = 22
End Sub

' ============================================================
' 讀取工作表標題列，建立「欄位名稱 → 欄號(1-based)」字典
' ============================================================
Private Sub ReadSheetHeaders(ws As Worksheet, colMap As Object)
    Dim lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Dim c As Long
    For c = 1 To lastCol
        Dim hdr As String
        hdr = Trim(CStr(ws.Cells(1, c).Value))
        If hdr <> "" Then colMap(hdr) = c
    Next c

    ' 若標題列完全空白 → 自動建立
    If colMap.Count = 0 Then
        CreateSheetHeaders ws
        ReadSheetHeaders ws, colMap
    End If
End Sub

' ============================================================
' 讀取工作表中已存在的處理單號（防重複）
' ============================================================
Private Sub ReadExistingIDs(ws As Worksheet, colMap As Object, existingIDs As Object)
    If Not colMap.Exists("處理單號") Then Exit Sub

    Dim idCol   As Long
    Dim lastRow As Long
    idCol   = colMap("處理單號")
    lastRow = ws.Cells(ws.Rows.Count, idCol).End(xlUp).Row

    Dim r As Long
    For r = 2 To lastRow
        Dim v As String
        v = Trim(CStr(ws.Cells(r, idCol).Value))
        If v <> "" Then existingIDs(v) = True
    Next r
End Sub

' ============================================================
' 將一筆表單資料寫入工作表的下一列空白列
' ============================================================
Private Sub AppendRowToSheet(ws As Worksheet, colMap As Object, _
                              formData As Object, orderID As String)
    ' 找下一列
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ' 依總表欄位順序寫入
    Dim cols() As String
    cols = Split(MASTER_COLUMNS, ",")
    Dim c As Long
    For c = 0 To UBound(cols)
        Dim colName As String
        colName = Trim(cols(c))

        Dim colIdx As Long
        If colMap.Exists(colName) Then
            colIdx = colMap(colName)
        Else
            colIdx = c + 1   ' fallback：依序排列
        End If

        If colName = "處理單號" Then
            ws.Cells(lastRow, colIdx).Value = orderID
        Else
            ws.Cells(lastRow, colIdx).Value = FormVal(formData, colName)
        End If
    Next c
End Sub

' ============================================================
' 跳出多選檔案對話框（xlsx）
' ============================================================
Private Function PickFormFiles() As Variant
    If DEFAULT_FOLDER <> "" And Dir(DEFAULT_FOLDER, vbDirectory) <> "" Then
        On Error Resume Next
        ChDrive Left(DEFAULT_FOLDER, 2)
        ChDir DEFAULT_FOLDER
        On Error GoTo 0
    End If

    Dim result As Variant
    result = Application.GetOpenFilename( _
        FileFilter:="Excel 活頁簿 (*.xlsx),*.xlsx,所有檔案 (*.*),*.*", _
        Title:="請選擇要匯入的問題單 xlsx（可多選）", _
        MultiSelect:=True)

    If VarType(result) = vbBoolean Then
        PickFormFiles = Empty
    Else
        PickFormFiles = result
    End If
End Function

' ============================================================
' 將 GetOpenFilename 的回傳值統一轉為字串陣列
' ============================================================
Private Function ToStringArray(selected As Variant) As String()
    Dim arr() As String
    If VarType(selected) = vbString Then
        ReDim arr(0)
        arr(0) = CStr(selected)
    Else
        Dim cnt As Long
        cnt = UBound(selected) - LBound(selected)
        ReDim arr(cnt)
        Dim i As Long
        For i = 0 To cnt
            arr(i) = CStr(selected(LBound(selected) + i))
        Next i
    End If
    ToStringArray = arr
End Function

' ============================================================
' 解析問題單 xlsx，回傳「項目名稱 → 內容」字典
'
' 問題單 xlsx 欄位結構（與 test form.csv 相同）：
'   A欄：編號　B欄：項目　C欄：內容（使用者填寫）　D欄：說明及範例
'   第 1 列為標題，第 2 列起為資料
' ============================================================
Private Function ParseFormXlsx(filePath As String) As Object
    Dim wb      As Workbook
    Dim ws      As Worksheet
    Dim dict    As Object
    Dim lastRow As Long
    Dim r       As Long

    Set dict = Nothing

    ' 以唯讀方式開啟，避免干擾使用者
    On Error Resume Next
    Application.ScreenUpdating = False
    Set wb = Workbooks.Open(Filename:=filePath, ReadOnly:=True, _
                            UpdateLinks:=False, AddToMru:=False)
    Application.ScreenUpdating = True
    On Error GoTo 0

    If wb Is Nothing Then
        Set ParseFormXlsx = Nothing
        Exit Function
    End If

    ' 取得指定頁簽（或第一個頁簽）
    On Error Resume Next
    If Trim(FORM_SHEET_NAME) <> "" Then
        Set ws = wb.Sheets(FORM_SHEET_NAME)
    Else
        Set ws = wb.Sheets(1)
    End If
    On Error GoTo 0

    If ws Is Nothing Then
        wb.Close SaveChanges:=False
        Set ParseFormXlsx = Nothing
        Exit Function
    End If

    ' 讀取項目 → 內容對應
    Set dict = CreateObject("Scripting.Dictionary")
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row   ' B 欄最後一列

    For r = 2 To lastRow   ' 從第 2 列開始（跳過標題）
        Dim itemName As String
        Dim itemVal  As String
        itemName = Trim(CStr(ws.Cells(r, 2).Value))   ' B欄：項目
        itemVal  = Trim(CStr(ws.Cells(r, 3).Value))   ' C欄：內容
        If itemName <> "" Then
            dict(itemName) = itemVal
        End If
    Next r

    wb.Close SaveChanges:=False
    Set ParseFormXlsx = dict
End Function

' ============================================================
' 取得指定日期前綴的下一個可用流水號
' ============================================================
Private Function GetNextSequence(datePfx As String, existingIDs As Object) As Long
    Dim maxSeq As Long
    maxSeq = 0
    Dim key As Variant
    For Each key In existingIDs.Keys
        Dim k As String
        k = CStr(key)
        If Len(k) >= 10 And Left(k, 8) = datePfx Then
            Dim s As Long
            s = CLng(Right(k, 2))
            If s > maxSeq Then maxSeq = s
        End If
    Next key
    GetNextSequence = maxSeq + 1
End Function

' ============================================================
' 更新 _已處理紀錄 工作表
' ============================================================
Private Sub UpdateLogSheet(orderID As String, sourceFile As String)
    Dim wsLog   As Worksheet
    Dim nextRow As Long
    Set wsLog = GetOrCreateLogSheet()
    nextRow = wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row + 1
    wsLog.Cells(nextRow, 1).Value = orderID
    wsLog.Cells(nextRow, 2).Value = Now()
    wsLog.Cells(nextRow, 3).Value = sourceFile
End Sub

' ============================================================
' 取得或建立 _已處理紀錄 工作表
' ============================================================
Private Function GetOrCreateLogSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(LOG_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(Before:=ThisWorkbook.Sheets(1))
        ws.Name = LOG_SHEET_NAME
        ws.Cells(1, 1).Value = "處理單號"
        ws.Cells(1, 2).Value = "匯入時間"
        ws.Cells(1, 3).Value = "來源檔案"
        ws.Rows(1).Font.Bold = True
        ws.Columns("A").ColumnWidth = 16
        ws.Columns("B").ColumnWidth = 20
        ws.Columns("C").ColumnWidth = 55
        ws.Tab.Color = RGB(LOG_TAB_R, LOG_TAB_G, LOG_TAB_B)
    End If

    Set GetOrCreateLogSheet = ws
End Function

' ============================================================
' 從 formData 字典取值
' ============================================================
Private Function FormVal(formData As Object, key As String) As String
    If formData.Exists(key) Then
        FormVal = Trim(formData(key))
    Else
        FormVal = ""
    End If
End Function

' ============================================================
' 讀取 CSV（含 UTF-8 BOM 處理）
' ============================================================
Private Function ReadCSV(filePath As String) As String()
    Dim fileNum   As Integer
    Dim lines()   As String
    Dim lineCount As Long
    Dim oneLine   As String

    fileNum = FreeFile()
    Open filePath For Input As #fileNum
    lineCount = 0
    ReDim lines(0)

    Do While Not EOF(fileNum)
        Line Input #fileNum, oneLine
        If lineCount = 0 And Left(oneLine, 1) = Chr(239) Then
            oneLine = Mid(oneLine, 4)
        End If
        ReDim Preserve lines(lineCount)
        lines(lineCount) = oneLine
        lineCount = lineCount + 1
    Loop

    Close #fileNum
    ReadCSV = lines
End Function

' ============================================================
' 解析單行 CSV（Tab / 逗號，支援雙引號）
' ============================================================
Private Function SplitCSVLine(line As String) As String()
    Dim result()  As String
    Dim count     As Long
    Dim i         As Long
    Dim c         As String
    Dim inQuote   As Boolean
    Dim field     As String

    count = 0
    ReDim result(0)
    inQuote = False
    field = ""

    For i = 1 To Len(line)
        c = Mid(line, i, 1)
        If (c = Chr(9) Or c = ",") And Not inQuote Then
            result(count) = Trim(field)
            count = count + 1
            ReDim Preserve result(count)
            field = ""
        ElseIf c = """" Then
            inQuote = Not inQuote
        Else
            field = field & c
        End If
    Next i

    result(count) = Trim(field)
    SplitCSVLine = result
End Function

' ============================================================
' 安全取陣列元素
' ============================================================
Private Function SafeGet(arr() As String, idx As Long) As String
    If idx <= UBound(arr) Then
        SafeGet = arr(idx)
    Else
        SafeGet = ""
    End If
End Function
