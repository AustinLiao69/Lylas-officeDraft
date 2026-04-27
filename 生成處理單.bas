' ============================================================
' 模組名稱：生成處理單
'
' 【流程說明】
'   1. 執行 SubmitForm（Alt+F8 → SubmitForm）
'   2. 跳出檔案選擇視窗，選取一個或多個已填好的問題單 CSV
'   3. VBA 自動產生處理單號（年+月+日+流水號2碼）
'   4. 將每份表單的資料謄寫為一筆新資料，追加到總表 CSV
'
' 【使用前提】
'   將此模組匯入您的 .xlsm 活頁簿，再修改下方路徑設定區。
' ============================================================

Option Explicit

' ╔══════════════════════════════════════════════════════════╗
' ║          ★★★ 路徑設定區 ─ 請在這裡填寫路徑 ★★★           ║
' ╚══════════════════════════════════════════════════════════╝

' ── 總表 CSV 完整路徑（所有表單資料彙整到此檔案）────────────
' 範例：C:\Users\王小明\Desktop\test.csv
Const MASTER_CSV_PATH As String = "C:\請填入\總表CSV的完整路徑\test.csv"

' ── 開啟檔案選擇視窗時的預設資料夾 ─────────────────────────
' 範例：C:\Users\王小明\Desktop\問題單\
' 留空("")則使用上次開啟的位置
Const DEFAULT_FOLDER As String = ""

' ╔══════════════════════════════════════════════════════════╗
' ║                  ★★★ 其他設定區 ★★★                      ║
' ╚══════════════════════════════════════════════════════════╝

' ── 主活頁簿中紀錄工作表的頁簽名稱 ─────────────────────────
Const LOG_SHEET_NAME As String = "_已處理紀錄"

' ── 紀錄工作表頁簽顏色（RGB）───────────────────────────────
Const LOG_TAB_R As Integer = 255
Const LOG_TAB_G As Integer = 192
Const LOG_TAB_B As Integer = 0

' ════════════════════════════════════════════════════════════
' ★ 設定區結束，以下請勿隨意修改
' ════════════════════════════════════════════════════════════

' ============================================================
' 主程式：跳出選擇視窗 → 逐份表單謄入總表
' ============================================================
Sub SubmitForm()

    ' --- 驗證總表路徑設定 ---
    If InStr(MASTER_CSV_PATH, "請填入") > 0 Or MASTER_CSV_PATH = "" Then
        MsgBox "請先在 VBA 設定區填寫「總表 CSV 路徑」(MASTER_CSV_PATH)。", vbCritical
        Exit Sub
    End If

    ' --- 跳出多選檔案對話框 ---
    Dim selected As Variant
    selected = PickFormFiles()

    ' 使用者按取消
    If IsEmpty(selected) Then
        MsgBox "未選擇任何檔案，作業取消。", vbInformation
        Exit Sub
    End If

    ' 若只選一個檔案，GetOpenFilename 回傳字串而非陣列，統一轉成陣列
    Dim filePaths() As String
    If VarType(selected) = vbString Then
        ReDim filePaths(0)
        filePaths(0) = CStr(selected)
    Else
        Dim cnt As Long
        cnt = UBound(selected) - LBound(selected)
        ReDim filePaths(cnt)
        Dim fi As Long
        For fi = 0 To cnt
            filePaths(fi) = CStr(selected(LBound(selected) + fi))
        Next fi
    End If

    ' --- 確保總表存在 ---
    EnsureMasterCSVExists

    ' --- 讀取總表欄位標題與現有資料 ---
    Dim masterRows() As String
    masterRows = ReadCSV(MASTER_CSV_PATH)

    Dim masterHeaders() As String
    masterHeaders = SplitCSVLine(masterRows(0))

    Dim colMap As Object
    Set colMap = CreateObject("Scripting.Dictionary")
    Dim h As Long
    For h = 0 To UBound(masterHeaders)
        colMap(Trim(masterHeaders(h))) = h
    Next h

    ' --- 收集總表中已存在的處理單號（防重複）---
    Dim existingIDs As Object
    Set existingIDs = CreateObject("Scripting.Dictionary")
    Dim er As Long
    For er = 1 To UBound(masterRows)
        If Trim(masterRows(er)) <> "" Then
            Dim exCols() As String
            exCols = SplitCSVLine(masterRows(er))
            Dim exID As String
            exID = GetCol(exCols, colMap, "處理單號")
            If exID <> "" Then existingIDs(exID) = True
        End If
    Next er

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

        ' 讀取並解析表單
        Dim formRows() As String
        formRows = ReadCSV(fPath)

        Dim formData As Object
        Set formData = ParseFormCSV(formRows)

        If formData Is Nothing Then
            errorList = errorList & Chr(10) & "  ・無法解析：" & fPath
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

        ' 組合新資料列
        Dim newRow() As String
        ReDim newRow(UBound(masterHeaders))
        For h = 0 To UBound(masterHeaders)
            Dim colName As String
            colName = Trim(masterHeaders(h))
            If colName = "處理單號" Then
                newRow(h) = orderID
            Else
                newRow(h) = FormVal(formData, colName)
            End If
        Next h

        ' 追加到總表
        AppendRowToCSV MASTER_CSV_PATH, newRow

        ' 更新紀錄
        existingIDs(orderID) = True
        UpdateLogSheet orderID, fPath
        successCount = successCount + 1

NextFile:
    Next i

    ' --- 顯示結果 ---
    Dim msg As String
    msg = "處理完成！" & Chr(10) & Chr(10) & _
          "  成功匯入：" & successCount & " 筆" & Chr(10) & _
          "  略過不處理：" & skipCount & " 筆" & Chr(10) & Chr(10) & _
          "總表路徑：" & MASTER_CSV_PATH

    If errorList <> "" Then
        msg = msg & Chr(10) & Chr(10) & "【注意事項】" & errorList
    End If

    MsgBox msg, vbInformation

End Sub

' ============================================================
' 跳出多選檔案對話框，回傳選取的路徑（Variant，可能是字串或陣列）
' ============================================================
Private Function PickFormFiles() As Variant
    Dim initDir As String

    ' 設定預設開啟資料夾
    If DEFAULT_FOLDER <> "" And Dir(DEFAULT_FOLDER, vbDirectory) <> "" Then
        initDir = DEFAULT_FOLDER
    Else
        initDir = ""
    End If

    ' 切換到預設資料夾（讓對話框從該位置開啟）
    If initDir <> "" Then
        On Error Resume Next
        ChDrive Left(initDir, 2)
        ChDir initDir
        On Error GoTo 0
    End If

    Dim result As Variant
    result = Application.GetOpenFilename( _
        FileFilter:="CSV 檔案 (*.csv),*.csv,所有檔案 (*.*),*.*", _
        Title:="請選擇要匯入的問題單 CSV（可多選）", _
        MultiSelect:=True)

    ' 使用者按取消時回傳 False
    If VarType(result) = vbBoolean Then
        PickFormFiles = Empty
    Else
        PickFormFiles = result
    End If
End Function

' ============================================================
' 解析表單 CSV，回傳「項目名稱 → 內容」字典
' ============================================================
Private Function ParseFormCSV(formRows() As String) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim r As Long
    For r = 1 To UBound(formRows)
        If Trim(formRows(r)) = "" Then GoTo NextRow
        Dim fCols() As String
        fCols = SplitCSVLine(formRows(r))
        Dim itemName As String
        Dim itemVal  As String
        itemName = Trim(SafeGet(fCols, 1))   ' 第 2 欄：項目
        itemVal  = Trim(SafeGet(fCols, 2))   ' 第 3 欄：內容
        If itemName <> "" Then
            dict(itemName) = itemVal
        End If
NextRow:
    Next r

    Set ParseFormCSV = dict
End Function

' ============================================================
' 取得指定日期前綴的下一個可用流水號
' 同時檢查 _已處理紀錄 與本次已處理的 existingIDs
' ============================================================
Private Function GetNextSequence(datePfx As String, existingIDs As Object) As Long
    Dim maxSeq As Long
    maxSeq = 0

    ' 掃描 existingIDs（包含總表既有的 + 本次已處理的）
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
' 確保總表 CSV 存在；若不存在，建立含欄位標題的新檔
' ============================================================
Private Sub EnsureMasterCSVExists()
    If Dir(MASTER_CSV_PATH) <> "" Then Exit Sub

    Dim headers As String
    headers = "處理單號" & Chr(9) & "年" & Chr(9) & "月" & Chr(9) & "日" & Chr(9) & _
              "轉傳人" & Chr(9) & "報告人" & Chr(9) & "處理人" & Chr(9) & _
              "狀況發生日期" & Chr(9) & "狀況陳述" & Chr(9) & "進度燈號" & Chr(9) & _
              "簡訊索引" & Chr(9) & "短網址" & Chr(9) & "保戶身分證字號(ID)" & Chr(9) & _
              "發生問題的管道" & Chr(9) & "裝置品牌及型號" & Chr(9) & "裝置系統及版本" & Chr(9) & _
              "保戶所使用的瀏覽器" & Chr(9) & "報表代號" & Chr(9) & "保單號碼" & Chr(9) & _
              "初判結果" & Chr(9) & "處理紀錄" & Chr(9) & "備註"

    Dim fileNum As Integer
    fileNum = FreeFile()
    Open MASTER_CSV_PATH For Output As #fileNum
    Print #fileNum, headers
    Close #fileNum
End Sub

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
' 追加一列到 CSV 檔案末尾
' ============================================================
Private Sub AppendRowToCSV(filePath As String, rowData() As String)
    Dim fileNum As Integer
    fileNum = FreeFile()
    Open filePath For Append As #fileNum
    Print #fileNum, JoinCSVLine(rowData)
    Close #fileNum
End Sub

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
' 讀取 CSV，回傳每列字串陣列（含 UTF-8 BOM 處理）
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
' 覆寫 CSV 檔案
' ============================================================
Private Sub WriteCSV(filePath As String, dataRows() As String)
    Dim fileNum As Integer
    Dim i       As Long
    fileNum = FreeFile()
    Open filePath For Output As #fileNum
    For i = 0 To UBound(dataRows)
        Print #fileNum, dataRows(i)
    Next i
    Close #fileNum
End Sub

' ============================================================
' 解析單行 CSV（Tab / 逗號分隔，支援雙引號）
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
' 將欄位陣列組合為 Tab 分隔的 CSV 行
' ============================================================
Private Function JoinCSVLine(cols() As String) As String
    Dim result As String
    Dim i      As Long
    Dim cell   As String

    result = ""
    For i = 0 To UBound(cols)
        cell = cols(i)
        If InStr(cell, Chr(9)) > 0 Or InStr(cell, Chr(10)) > 0 Or InStr(cell, """") > 0 Then
            cell = """" & Replace(cell, """", """""") & """"
        End If
        result = result & IIf(i = 0, "", Chr(9)) & cell
    Next i

    JoinCSVLine = result
End Function

' ============================================================
' 依欄位名稱從 cols 陣列取值
' ============================================================
Private Function GetCol(cols() As String, colMap As Object, colName As String) As String
    If colMap.Exists(colName) Then
        Dim idx As Long
        idx = colMap(colName)
        If idx <= UBound(cols) Then
            GetCol = Trim(cols(idx))
            Exit Function
        End If
    End If
    GetCol = ""
End Function

' ============================================================
' 安全取陣列元素（避免超出索引）
' ============================================================
Private Function SafeGet(arr() As String, idx As Long) As String
    If idx <= UBound(arr) Then
        SafeGet = arr(idx)
    Else
        SafeGet = ""
    End If
End Function
