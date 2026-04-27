' ============================================================
' 模組名稱：生成處理單
'
' 【流程說明】
'   1. 使用者在「test form.csv」的「內容」欄填入資料
'   2. 執行此 VBA（Alt+F8 → 執行 SubmitForm）
'   3. VBA 自動產生處理單號（年+月+日+流水號2碼）
'   4. 將表單內容謄寫為一筆新資料，追加到「test.csv」總表
'   5. 清空 test form.csv 的「內容」欄，供下次使用
'
' 【使用前提】
'   將此模組匯入您的 .xlsm 活頁簿，再修改下方路徑設定區。
' ============================================================

Option Explicit

' ╔══════════════════════════════════════════════════════════╗
' ║          ★★★ 路徑設定區 ─ 請在這裡填寫路徑 ★★★           ║
' ╚══════════════════════════════════════════════════════════╝

' ── 使用者填寫的表單 CSV 完整路徑 ───────────────────────────
' 範例：C:\Users\王小明\Desktop\test form.csv
Const FORM_CSV_PATH As String = "C:\請填入\表單CSV的完整路徑\test form.csv"

' ── 總表 CSV 完整路徑（謄寫目標）───────────────────────────
' 範例：C:\Users\王小明\Desktop\test.csv
Const MASTER_CSV_PATH As String = "C:\請填入\總表CSV的完整路徑\test.csv"

' ╔══════════════════════════════════════════════════════════╗
' ║                  ★★★ 其他設定區 ★★★                      ║
' ╚══════════════════════════════════════════════════════════╝

' ── 謄寫完成後是否自動清空表單的「內容」欄 ──────────────────
' True = 自動清空（推薦），False = 保留內容不清空
Const AUTO_CLEAR_FORM As Boolean = True

' ── 主活頁簿中紀錄工作表的頁簽名稱 ─────────────────────────
' 用來追蹤各日期的流水號，避免重複
Const LOG_SHEET_NAME As String = "_已處理紀錄"

' ── 紀錄工作表頁簽顏色（RGB）───────────────────────────────
Const LOG_TAB_R As Integer = 255
Const LOG_TAB_G As Integer = 192
Const LOG_TAB_B As Integer = 0

' ════════════════════════════════════════════════════════════
' ★ 設定區結束，以下請勿隨意修改
' ════════════════════════════════════════════════════════════

' ============================================================
' 主程式：讀取表單 → 產生單號 → 謄入總表
' ============================================================
Sub SubmitForm()

    ' --- 驗證路徑 ---
    If Not ValidatePaths() Then Exit Sub

    ' --- 讀取表單 CSV ---
    Dim formRows() As String
    formRows = ReadCSV(FORM_CSV_PATH)
    If UBound(formRows) < 1 Then
        MsgBox "表單 CSV 沒有內容，請確認檔案。", vbExclamation
        Exit Sub
    End If

    ' --- 解析表單：建立「項目名稱 → 內容」字典 ---
    '     test form.csv 欄位順序：編號(0) 項目(1) 內容(2) 說明及範例(3)
    Dim formData As Object
    Set formData = CreateObject("Scripting.Dictionary")

    Dim r As Long
    For r = 1 To UBound(formRows)           ' 從第 2 列開始（跳過標題）
        If Trim(formRows(r)) = "" Then GoTo NextFormRow
        Dim fCols() As String
        fCols = SplitCSVLine(formRows(r))
        Dim itemName As String
        Dim itemVal  As String
        itemName = Trim(SafeGet(fCols, 1))   ' 第 2 欄：項目
        itemVal  = Trim(SafeGet(fCols, 2))   ' 第 3 欄：內容（使用者填的）
        If itemName <> "" Then
            formData(itemName) = itemVal
        End If
NextFormRow:
    Next r

    ' --- 確認必填欄位（年、月、日）---
    Dim yr As String, mo As String, dy As String
    yr = FormVal(formData, "年")
    mo = FormVal(formData, "月")
    dy = FormVal(formData, "日")

    If yr = "" Or mo = "" Or dy = "" Then
        MsgBox "表單的「年」「月」「日」為必填欄位，請確認已填寫後再執行。", vbExclamation
        Exit Sub
    End If

    ' --- 產生處理單號 ---
    Dim orderID As String
    orderID = FormVal(formData, "處理單號")

    If orderID = "" Then
        ' 自動產生：年 + 月(補零) + 日(補零) + 流水號(2碼)
        Dim datePfx As String
        datePfx = yr & Format(CLng(mo), "00") & Format(CLng(dy), "00")

        Dim nextSeq As Long
        nextSeq = GetNextSequence(datePfx)

        If nextSeq > 99 Then
            MsgBox "日期 " & datePfx & " 的流水號已達上限（99）。", vbExclamation
            Exit Sub
        End If

        orderID = datePfx & Format(nextSeq, "00")
    End If

    ' --- 確認總表 CSV 存在（若不存在則建立含標題的新檔）---
    EnsureMasterCSVExists

    ' --- 讀取總表確認是否已有相同單號 ---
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

    Dim existRow As Long
    For existRow = 1 To UBound(masterRows)
        If Trim(masterRows(existRow)) = "" Then GoTo NextMasterRow
        Dim exCols() As String
        exCols = SplitCSVLine(masterRows(existRow))
        If GetCol(exCols, colMap, "處理單號") = orderID Then
            MsgBox "處理單號「" & orderID & "」已存在於總表中，請勿重複提交。", vbExclamation
            Exit Sub
        End If
NextMasterRow:
    Next existRow

    ' --- 依總表欄位順序組合新資料列 ---
    '     總表欄位：處理單號,年,月,日,轉傳人,報告人,處理人,狀況發生日期,
    '               狀況陳述,進度燈號,簡訊索引,短網址,保戶身分證字號(ID),
    '               發生問題的管道,裝置品牌及型號,裝置系統及版本,保戶所使用的瀏覽器,
    '               報表代號,保單號碼,初判結果,處理紀錄,備註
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

    ' --- 追加新資料列到總表 CSV ---
    AppendRowToCSV MASTER_CSV_PATH, newRow

    ' --- 更新流水號紀錄（只對自動產生的單號） ---
    If Left(orderID, 8) = Left(orderID, 8) Then   ' 一律更新紀錄
        UpdateLogSheet orderID
    End If

    ' --- 清空表單 內容 欄（供下次使用）---
    If AUTO_CLEAR_FORM Then
        ClearFormContent formRows
        WriteCSV FORM_CSV_PATH, formRows
    End If

    MsgBox "完成！處理單號「" & orderID & "」已謄入總表。" & Chr(10) & _
           "總表路徑：" & MASTER_CSV_PATH, vbInformation

End Sub

' ============================================================
' 確保總表 CSV 存在；若不存在，建立含欄位標題的新檔
' ============================================================
Private Sub EnsureMasterCSVExists()
    If Dir(MASTER_CSV_PATH) <> "" Then Exit Sub

    ' 建立標題列（欄位順序與 test.csv 一致）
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
' 從 formData 字典取值（找不到則回傳空字串）
' ============================================================
Private Function FormVal(formData As Object, key As String) As String
    If formData.Exists(key) Then
        FormVal = Trim(formData(key))
    Else
        FormVal = ""
    End If
End Function

' ============================================================
' 取得指定日期前綴（YYYYMMDD）的下一個流水號
' 從 _已處理紀錄 工作表讀取最大已用序號
' ============================================================
Private Function GetNextSequence(datePfx As String) As Long
    Dim wsLog   As Worksheet
    Dim maxSeq  As Long
    Dim logRow  As Long
    Dim logID   As String

    Set wsLog = GetOrCreateLogSheet()
    maxSeq = 0

    For logRow = 2 To wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row
        logID = Trim(CStr(wsLog.Cells(logRow, 1).Value))
        If Len(logID) >= 10 And Left(logID, 8) = datePfx Then
            Dim seq As Long
            seq = CLng(Right(logID, 2))
            If seq > maxSeq Then maxSeq = seq
        End If
    Next logRow

    GetNextSequence = maxSeq + 1
End Function

' ============================================================
' 更新 _已處理紀錄 工作表（新增一筆單號紀錄）
' ============================================================
Private Sub UpdateLogSheet(orderID As String)
    Dim wsLog   As Worksheet
    Dim nextRow As Long

    Set wsLog = GetOrCreateLogSheet()
    nextRow = wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row + 1
    wsLog.Cells(nextRow, 1).Value = orderID
    wsLog.Cells(nextRow, 2).Value = Now()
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
        ws.Cells(1, 2).Value = "提交時間"
        ws.Rows(1).Font.Bold = True
        ws.Columns("A").ColumnWidth = 16
        ws.Columns("B").ColumnWidth = 20
        ws.Tab.Color = RGB(LOG_TAB_R, LOG_TAB_G, LOG_TAB_B)
    End If

    Set GetOrCreateLogSheet = ws
End Function

' ============================================================
' 清空 test form.csv 的「內容」欄（第 3 欄，索引 2）
' 保留標題列與說明欄，只清空使用者填的值
' ============================================================
Private Sub ClearFormContent(formRows() As String)
    Dim i As Long
    For i = 1 To UBound(formRows)
        If Trim(formRows(i)) = "" Then GoTo NextClear
        Dim fCols() As String
        fCols = SplitCSVLine(formRows(i))
        ' 將「內容」欄（索引 2）清空
        If UBound(fCols) >= 2 Then
            fCols(2) = ""
        End If
        formRows(i) = JoinCSVLine(fCols)
NextClear:
    Next i
End Sub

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
' 驗證路徑設定
' ============================================================
Private Function ValidatePaths() As Boolean
    ValidatePaths = True

    If InStr(FORM_CSV_PATH, "請填入") > 0 Or FORM_CSV_PATH = "" Then
        MsgBox "請先在 VBA 設定區填寫「表單 CSV 路徑」(FORM_CSV_PATH)。", vbCritical
        ValidatePaths = False : Exit Function
    End If
    If InStr(MASTER_CSV_PATH, "請填入") > 0 Or MASTER_CSV_PATH = "" Then
        MsgBox "請先在 VBA 設定區填寫「總表 CSV 路徑」(MASTER_CSV_PATH)。", vbCritical
        ValidatePaths = False : Exit Function
    End If
    If Dir(FORM_CSV_PATH) = "" Then
        MsgBox "找不到表單 CSV 檔案：" & Chr(10) & FORM_CSV_PATH, vbCritical
        ValidatePaths = False : Exit Function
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
            oneLine = Mid(oneLine, 4)   ' 移除 UTF-8 BOM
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
