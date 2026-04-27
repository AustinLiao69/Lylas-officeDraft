' ============================================================
' 模組名稱：生成處理單
' 功能：讀取 test.csv 的每筆資料，依照 test form.csv 格式
'       在目前活頁簿中生成一張獨立的工作表（處理單）
'       若資料列無處理單號，依 年+月+日+流水號2碼 自動產生
' 使用方式：在 Excel 按 Alt+F8，執行 GenerateForms
'
' ★ 使用前提：
'   將此模組存在您的 .xlsm 活頁簿中，
'   並將 test.csv 和 test form.csv 放在與 .xlsm 同一個資料夾。
' ============================================================

Option Explicit

' ============================================================
' ★★★ 可自訂設定區（依需求修改這裡）★★★
' ============================================================

' --- CSV 檔案名稱（放在與 .xlsm 同一資料夾即可，不需填完整路徑）---
Const DATA_CSV_NAME As String = "test.csv"
Const FORM_CSV_NAME As String = "test form.csv"

' --- 頁簽名稱設定 ---
Const LOG_SHEET_NAME As String = "_已處理紀錄"  ' 紀錄已產生單號的頁簽名稱
Const SHEET_PREFIX   As String = ""             ' 處理單頁簽前綴，例如填 "單-" 則頁簽為「單-2025012201」
Const SHEET_SUFFIX   As String = ""             ' 處理單頁簽後綴，例如填 "-完成" 則頁簽為「2025012201-完成」

' --- 頁簽顏色設定（RGB 格式）---
'     處理單頁簽顏色（預設：淡藍）
Const TAB_R     As Integer = 173
Const TAB_G     As Integer = 216
Const TAB_B     As Integer = 230
'     紀錄頁簽顏色（預設：金黃）
Const LOG_TAB_R As Integer = 255
Const LOG_TAB_G As Integer = 192
Const LOG_TAB_B As Integer = 0

' --- 標題列顏色（深藍底、白字）---
Const TITLE_BG_R  As Integer = 68
Const TITLE_BG_G  As Integer = 114
Const TITLE_BG_B  As Integer = 196

' --- 表頭列顏色（淡藍底）---
Const HEADER_BG_R As Integer = 189
Const HEADER_BG_G As Integer = 215
Const HEADER_BG_B As Integer = 238

' ============================================================
' ★★★ 設定區結束，以下請勿隨意修改 ★★★
' ============================================================

' ============================================================
' 主程式
' ============================================================
Sub GenerateForms()

    Dim wsLog        As Worksheet
    Dim dataRows()   As String
    Dim formRows()   As String
    Dim i            As Long
    Dim processedIDs As Object   ' 已處理的處理單號 Dictionary
    Dim dateSeqMap   As Object   ' 各日期已使用的最大流水號 Dictionary（格式 key=YYYYMMDD, val=最大序號）
    Dim basePath     As String
    Dim dataPath     As String
    Dim formPath     As String
    Dim csvModified  As Boolean  ' 是否有回寫 CSV 的需要

    basePath = ThisWorkbook.Path & Application.PathSeparator
    dataPath = basePath & DATA_CSV_NAME
    formPath = basePath & FORM_CSV_NAME

    ' --- 確認 CSV 存在 ---
    If Dir(dataPath) = "" Then
        MsgBox "找不到資料檔：" & dataPath & Chr(10) & _
               "請確認檔案與 .xlsm 放在同一資料夾。", vbCritical
        Exit Sub
    End If
    If Dir(formPath) = "" Then
        MsgBox "找不到表單格式檔：" & formPath & Chr(10) & _
               "請確認檔案與 .xlsm 放在同一資料夾。", vbCritical
        Exit Sub
    End If

    ' --- 初始化紀錄工作表 ---
    Set wsLog = GetOrCreateLogSheet()

    ' --- 從紀錄工作表載入：已處理單號 & 各日期最大流水號 ---
    Set processedIDs = CreateObject("Scripting.Dictionary")
    Set dateSeqMap   = CreateObject("Scripting.Dictionary")

    Dim logRow As Long
    For logRow = 2 To wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row
        Dim existingID As String
        existingID = Trim(CStr(wsLog.Cells(logRow, 1).Value))
        If Len(existingID) >= 10 Then
            processedIDs(existingID) = True
            ' 從單號前 8 碼取得日期前綴（YYYYMMDD），後 2 碼為流水號
            Dim dateKey As String
            Dim seqNum  As Long
            dateKey = Left(existingID, 8)
            seqNum  = CLng(Right(existingID, 2))
            If dateSeqMap.Exists(dateKey) Then
                If seqNum > dateSeqMap(dateKey) Then
                    dateSeqMap(dateKey) = seqNum
                End If
            Else
                dateSeqMap(dateKey) = seqNum
            End If
        End If
    Next logRow

    ' --- 讀取 test.csv ---
    dataRows = ReadCSV(dataPath)
    If UBound(dataRows) < 1 Then
        MsgBox DATA_CSV_NAME & " 沒有資料列，請確認檔案內容。", vbExclamation
        Exit Sub
    End If

    ' --- 讀取 test form.csv ---
    formRows = ReadCSV(formPath)

    ' --- 解析欄位標題（第 1 列，索引 0）---
    Dim headers() As String
    headers = SplitCSVLine(dataRows(0))

    Dim colMap As Object
    Set colMap = CreateObject("Scripting.Dictionary")
    Dim h As Long
    For h = 0 To UBound(headers)
        colMap(Trim(headers(h))) = h
    Next h

    ' 取得「處理單號」所在欄位的索引（供回寫 CSV 用）
    Dim orderIDColIdx As Long
    orderIDColIdx = -1
    If colMap.Exists("處理單號") Then
        orderIDColIdx = colMap("處理單號")
    End If

    ' --- 逐筆處理資料 ---
    Dim newCount    As Long
    Dim csvChanged  As Boolean
    newCount   = 0
    csvChanged = False

    For i = 1 To UBound(dataRows)
        If Trim(dataRows(i)) = "" Then GoTo NextRow

        Dim cols() As String
        cols = SplitCSVLine(dataRows(i))

        ' 取得或自動產生處理單號
        Dim orderID As String
        orderID = GetCol(cols, colMap, "處理單號")

        If orderID = "" Then
            ' ── 自動產生單號 ──────────────────────────────
            Dim yr  As String
            Dim mo  As String
            Dim dy  As String
            yr = GetCol(cols, colMap, "年")
            mo = GetCol(cols, colMap, "月")
            dy = GetCol(cols, colMap, "日")

            If yr = "" Or mo = "" Or dy = "" Then GoTo NextRow

            ' 補零至 2 位（月、日）
            Dim datePfx As String
            datePfx = yr & Format(CLng(mo), "00") & Format(CLng(dy), "00")

            ' 計算下一個流水號
            Dim nextSeq As Long
            If dateSeqMap.Exists(datePfx) Then
                nextSeq = dateSeqMap(datePfx) + 1
            Else
                nextSeq = 1
            End If

            If nextSeq > 99 Then
                MsgBox "日期 " & datePfx & " 的流水號已達上限（99），請改用其他方式編號。", vbExclamation
                GoTo NextRow
            End If

            orderID = datePfx & Format(nextSeq, "00")
            dateSeqMap(datePfx) = nextSeq

            ' 把產生的單號回寫到 dataRows（之後一併存回 CSV）
            If orderIDColIdx >= 0 Then
                cols = SetCol(cols, orderIDColIdx, orderID)
                dataRows(i) = JoinCSVLine(cols)
                csvChanged = True
            End If
            ' ────────────────────────────────────────────
        End If

        ' 若已處理過，跳過
        If processedIDs.Exists(orderID) Then GoTo NextRow

        ' --- 建立新工作表 ---
        Dim wsNew As Worksheet
        Set wsNew = CreateFormSheet(orderID, cols, colMap, formRows)

        ' --- 記錄已處理 ---
        Dim nextLogRow As Long
        nextLogRow = wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row + 1
        wsLog.Cells(nextLogRow, 1).Value = orderID
        wsLog.Cells(nextLogRow, 2).Value = Now()
        processedIDs(orderID) = True
        newCount = newCount + 1

NextRow:
    Next i

    ' --- 若有自動產生的單號，回寫 CSV ---
    If csvChanged Then
        WriteCSV dataPath, dataRows
    End If

    If newCount = 0 Then
        MsgBox "沒有新的資料需要處理。", vbInformation
    Else
        MsgBox "完成！共新增了 " & newCount & " 張處理單。" & _
               IIf(csvChanged, Chr(10) & "（已自動產生的處理單號寫回 " & DATA_CSV_NAME & "）", ""), _
               vbInformation
    End If

End Sub

' ============================================================
' 建立一張處理單工作表
' ============================================================
Private Function CreateFormSheet(orderID As String, cols() As String, _
                                  colMap As Object, formRows() As String) As Worksheet

    Dim ws     As Worksheet
    Dim shName As String

    shName = CleanSheetName(SHEET_PREFIX & orderID & SHEET_SUFFIX)

    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets(shName).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.Name = shName
    ws.Tab.Color = RGB(TAB_R, TAB_G, TAB_B)

    ' --- 標題列 ---
    With ws.Range("A1:D1")
        .Merge
        .Value = "處理單 - " & orderID
        .Font.Bold = True
        .Font.Size = 14
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(TITLE_BG_R, TITLE_BG_G, TITLE_BG_B)
        .Font.Color = RGB(255, 255, 255)
    End With
    ws.Rows(1).RowHeight = 30

    ' --- 表頭（第 2 列）---
    ws.Cells(2, 1).Value = "編號"
    ws.Cells(2, 2).Value = "項目"
    ws.Cells(2, 3).Value = "內容"
    ws.Cells(2, 4).Value = "說明及範例"
    With ws.Range("A2:D2")
        .Font.Bold = True
        .Interior.Color = RGB(HEADER_BG_R, HEADER_BG_G, HEADER_BG_B)
        .Borders.LineStyle = xlContinuous
    End With

    ' --- 欄位對應表 ---
    Dim fieldMap As Object
    Set fieldMap = CreateObject("Scripting.Dictionary")
    fieldMap("年")               = "年"
    fieldMap("月")               = "月"
    fieldMap("日")               = "日"
    fieldMap("轉傳人")            = "轉傳人"
    fieldMap("報告人")            = "報告人"
    fieldMap("保戶身分證字號(ID)") = "保戶身分證字號(ID)"
    fieldMap("保單號碼")           = "保單號碼"
    fieldMap("狀況發生日期")       = "狀況發生日期"
    fieldMap("狀況陳述")           = "狀況陳述"
    fieldMap("發生問題的管道")      = "發生問題的管道"
    fieldMap("裝置品牌及型號")      = "裝置品牌及型號"
    fieldMap("裝置系統及版本")      = "裝置系統及版本"
    fieldMap("保戶所使用的瀏覽器")  = "保戶所使用的瀏覽器"
    fieldMap("處理單號")           = "處理單號"
    fieldMap("處理人")             = "處理人"
    fieldMap("進度燈號")           = "進度燈號"
    fieldMap("簡訊索引")           = "簡訊索引"
    fieldMap("短網址")             = "短網址"
    fieldMap("報表代號")           = "報表代號"
    fieldMap("初判結果")           = "初判結果"
    fieldMap("處理紀錄")           = "處理紀錄"
    fieldMap("備註")              = "備註"

    ' --- 逐列填入表單 ---
    Dim r      As Long
    Dim rowIdx As Long
    rowIdx = 3

    For r = 1 To UBound(formRows)
        If Trim(formRows(r)) = "" Then GoTo NextFormRow

        Dim fCols() As String
        fCols = SplitCSVLine(formRows(r))

        Dim fNo   As String
        Dim fItem As String
        Dim fDesc As String
        fNo   = SafeGet(fCols, 0)
        fItem = Trim(SafeGet(fCols, 1))
        fDesc = SafeGet(fCols, 3)

        Dim cellValue As String
        cellValue = ""
        If fieldMap.Exists(fItem) Then
            cellValue = GetCol(cols, colMap, fieldMap(fItem))
        End If

        ws.Cells(rowIdx, 1).Value = fNo
        ws.Cells(rowIdx, 2).Value = fItem
        ws.Cells(rowIdx, 3).Value = cellValue
        ws.Cells(rowIdx, 4).Value = fDesc

        If (rowIdx Mod 2) = 1 Then
            ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4)).Interior.Color = RGB(242, 242, 242)
        End If
        ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4)).Borders.LineStyle = xlContinuous

        If fItem = "狀況陳述" Or fItem = "處理紀錄" Or fItem = "備註" Then
            ws.Rows(rowIdx).RowHeight = 60
            ws.Cells(rowIdx, 3).WrapText = True
        End If

        rowIdx = rowIdx + 1
NextFormRow:
    Next r

    ws.Columns("A").ColumnWidth = 6
    ws.Columns("B").ColumnWidth = 22
    ws.Columns("C").ColumnWidth = 35
    ws.Columns("D").ColumnWidth = 45

    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A3").Select
    ActiveWindow.FreezePanes = True

    Set CreateFormSheet = ws

End Function

' ============================================================
' 取得或建立紀錄工作表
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
        ws.Cells(1, 2).Value = "產生時間"
        ws.Rows(1).Font.Bold = True
        ws.Tab.Color = RGB(LOG_TAB_R, LOG_TAB_G, LOG_TAB_B)
    End If

    Set GetOrCreateLogSheet = ws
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
' 回寫 CSV（將修改後的 dataRows 存回檔案）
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
' 解析單行 CSV（支援 Tab / 逗號分隔、雙引號內含分隔符）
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
' 將欄位陣列重新組合成 CSV 行（Tab 分隔，有空格則加引號）
' ============================================================
Private Function JoinCSVLine(cols() As String) As String
    Dim result As String
    Dim i      As Long
    Dim cell   As String

    result = ""
    For i = 0 To UBound(cols)
        cell = cols(i)
        If InStr(cell, Chr(9)) > 0 Or InStr(cell, ",") > 0 Or InStr(cell, """") > 0 Then
            cell = """" & Replace(cell, """", """""") & """"
        End If
        If i = 0 Then
            result = cell
        Else
            result = result & Chr(9) & cell
        End If
    Next i

    JoinCSVLine = result
End Function

' ============================================================
' 設定欄位陣列中指定索引的值，回傳更新後的陣列
' ============================================================
Private Function SetCol(cols() As String, idx As Long, val As String) As String()
    If idx <= UBound(cols) Then
        cols(idx) = val
    End If
    SetCol = cols
End Function

' ============================================================
' 從 cols 陣列中依欄位名稱取值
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

' ============================================================
' 清除工作表名稱中的非法字元，並限制 31 字元
' ============================================================
Private Function CleanSheetName(name As String) As String
    Dim illegal As String
    Dim result  As String
    Dim ch      As String
    Dim i       As Long
    illegal = "\/[]?*:"
    result = ""
    For i = 1 To Len(name)
        ch = Mid(name, i, 1)
        If InStr(illegal, ch) = 0 Then
            result = result & ch
        End If
    Next i
    If Len(result) > 31 Then result = Left(result, 31)
    CleanSheetName = result
End Function
