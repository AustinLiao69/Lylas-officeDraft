' ============================================================
' 模組名稱：生成處理單
' 功能：讀取資料 CSV，依表單格式 CSV 為每筆新資料
'       產生一張獨立的 Excel 檔案（.xlsx），儲存到指定資料夾
'       若資料列無處理單號，依 年+月+日+流水號2碼 自動產生
' 使用方式：在 Excel 按 Alt+F8，執行 GenerateForms
' ============================================================

Option Explicit

' ╔══════════════════════════════════════════════════════════╗
' ║          ★★★ 路徑設定區 ─ 請在這裡填寫路徑 ★★★           ║
' ╚══════════════════════════════════════════════════════════╝

' ── 資料來源 CSV 完整路徑 ────────────────────────────────────
' 範例：C:\Users\王小明\Desktop\data\test.csv
Const DATA_CSV_PATH As String = "C:\請填入\資料CSV的完整路徑\test.csv"

' ── 表單格式 CSV 完整路徑 ────────────────────────────────────
' 範例：C:\Users\王小明\Desktop\data\test form.csv
Const FORM_CSV_PATH As String = "C:\請填入\表單格式CSV的完整路徑\test form.csv"

' ── 處理單 Excel 輸出資料夾 ─────────────────────────────────
' 每張處理單會存成獨立的 .xlsx 檔案到此資料夾
' 範例：C:\Users\王小明\Desktop\處理單輸出\
' ★ 路徑結尾請加上反斜線 \
Const OUTPUT_FOLDER As String = "C:\請填入\處理單要儲存的資料夾路徑\"

' ╔══════════════════════════════════════════════════════════╗
' ║              ★★★ 頁簽與外觀設定區 ★★★                    ║
' ╚══════════════════════════════════════════════════════════╝

' ── 主活頁簿中「紀錄工作表」的頁簽名稱 ─────────────────────
Const LOG_SHEET_NAME As String = "_已處理紀錄"

' ── 輸出 Excel 工作表頁簽名稱 ───────────────────────────────
' 每個輸出 Excel 裡唯一的工作表名稱
Const FORM_SHEET_TAB As String = "處理單"

' ── 處理單頁簽前綴 / 後綴（同時也是輸出檔案名稱的前後綴）────
' 例如 PREFIX="單-" SUFFIX="" → 檔名為「單-2025012201.xlsx」
Const SHEET_PREFIX As String = ""
Const SHEET_SUFFIX As String = ""

' ── 頁簽顏色（處理單工作表）RGB ────────────────────────────
Const TAB_R As Integer = 173
Const TAB_G As Integer = 216
Const TAB_B As Integer = 230

' ── 紀錄工作表頁簽顏色 RGB ─────────────────────────────────
Const LOG_TAB_R As Integer = 255
Const LOG_TAB_G As Integer = 192
Const LOG_TAB_B As Integer = 0

' ── 標題列顏色（深藍底、白字）─────────────────────────────
Const TITLE_BG_R As Integer = 68
Const TITLE_BG_G As Integer = 114
Const TITLE_BG_B As Integer = 196

' ── 表頭列顏色（淡藍底）────────────────────────────────────
Const HEADER_BG_R As Integer = 189
Const HEADER_BG_G As Integer = 215
Const HEADER_BG_B As Integer = 238

' ════════════════════════════════════════════════════════════
' ★ 設定區結束，以下請勿隨意修改
' ════════════════════════════════════════════════════════════

' ============================================================
' 主程式
' ============================================================
Sub GenerateForms()

    Dim wsLog        As Worksheet
    Dim dataRows()   As String
    Dim formRows()   As String
    Dim i            As Long
    Dim processedIDs As Object
    Dim dateSeqMap   As Object
    Dim csvChanged   As Boolean
    Dim newCount     As Long

    ' --- 驗證路徑設定 ---
    If Not ValidatePaths() Then Exit Sub

    ' --- 確認輸出資料夾存在，若不存在則建立 ---
    If Dir(OUTPUT_FOLDER, vbDirectory) = "" Then
        On Error Resume Next
        MkDir OUTPUT_FOLDER
        On Error GoTo 0
        If Dir(OUTPUT_FOLDER, vbDirectory) = "" Then
            MsgBox "無法建立輸出資料夾：" & OUTPUT_FOLDER & Chr(10) & _
                   "請確認路徑正確且有寫入權限。", vbCritical
            Exit Sub
        End If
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
            Dim dateKey As String
            Dim seqNum  As Long
            dateKey = Left(existingID, 8)
            seqNum  = CLng(Right(existingID, 2))
            If dateSeqMap.Exists(dateKey) Then
                If seqNum > dateSeqMap(dateKey) Then dateSeqMap(dateKey) = seqNum
            Else
                dateSeqMap(dateKey) = seqNum
            End If
        End If
    Next logRow

    ' --- 讀取 CSV ---
    dataRows = ReadCSV(DATA_CSV_PATH)
    If UBound(dataRows) < 1 Then
        MsgBox "資料 CSV 沒有資料列，請確認檔案內容。", vbExclamation
        Exit Sub
    End If
    formRows = ReadCSV(FORM_CSV_PATH)

    ' --- 解析欄位標題 ---
    Dim headers() As String
    headers = SplitCSVLine(dataRows(0))

    Dim colMap As Object
    Set colMap = CreateObject("Scripting.Dictionary")
    Dim h As Long
    For h = 0 To UBound(headers)
        colMap(Trim(headers(h))) = h
    Next h

    Dim orderIDColIdx As Long
    orderIDColIdx = -1
    If colMap.Exists("處理單號") Then orderIDColIdx = colMap("處理單號")

    ' --- 逐筆處理 ---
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
            Dim yr As String, mo As String, dy As String
            yr = GetCol(cols, colMap, "年")
            mo = GetCol(cols, colMap, "月")
            dy = GetCol(cols, colMap, "日")
            If yr = "" Or mo = "" Or dy = "" Then GoTo NextRow

            Dim datePfx As String
            datePfx = yr & Format(CLng(mo), "00") & Format(CLng(dy), "00")

            Dim nextSeq As Long
            If dateSeqMap.Exists(datePfx) Then
                nextSeq = dateSeqMap(datePfx) + 1
            Else
                nextSeq = 1
            End If

            If nextSeq > 99 Then
                MsgBox "日期 " & datePfx & " 的流水號已達上限（99）。", vbExclamation
                GoTo NextRow
            End If

            orderID = datePfx & Format(nextSeq, "00")
            dateSeqMap(datePfx) = nextSeq

            If orderIDColIdx >= 0 Then
                cols = SetCol(cols, orderIDColIdx, orderID)
                dataRows(i) = JoinCSVLine(cols)
                csvChanged = True
            End If
        End If

        If processedIDs.Exists(orderID) Then GoTo NextRow

        ' --- 產生 Excel 檔案 ---
        Dim outPath As String
        outPath = OUTPUT_FOLDER & SHEET_PREFIX & orderID & SHEET_SUFFIX & ".xlsx"
        SaveFormAsExcel orderID, cols, colMap, formRows, outPath

        ' --- 紀錄 ---
        Dim nextLogRow As Long
        nextLogRow = wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row + 1
        wsLog.Cells(nextLogRow, 1).Value = orderID
        wsLog.Cells(nextLogRow, 2).Value = Now()
        wsLog.Cells(nextLogRow, 3).Value = outPath
        processedIDs(orderID) = True
        newCount = newCount + 1

NextRow:
    Next i

    If csvChanged Then WriteCSV DATA_CSV_PATH, dataRows

    If newCount = 0 Then
        MsgBox "沒有新的資料需要處理。", vbInformation
    Else
        Dim msg As String
        msg = "完成！共新增了 " & newCount & " 張處理單。" & Chr(10) & _
              "儲存位置：" & OUTPUT_FOLDER
        If csvChanged Then
            msg = msg & Chr(10) & "（已自動產生的處理單號寫回資料 CSV）"
        End If
        MsgBox msg, vbInformation
    End If

End Sub

' ============================================================
' 產生處理單並另存為獨立的 .xlsx 檔案
' ============================================================
Private Sub SaveFormAsExcel(orderID As String, cols() As String, _
                             colMap As Object, formRows() As String, _
                             outPath As String)

    Dim wb As Workbook
    Dim ws As Worksheet

    ' 新增一個全新的活頁簿
    Set wb = Workbooks.Add
    ' 刪除多餘的預設工作表，只保留一張
    Application.DisplayAlerts = False
    Do While wb.Sheets.Count > 1
        wb.Sheets(wb.Sheets.Count).Delete
    Loop
    Application.DisplayAlerts = True

    Set ws = wb.Sheets(1)
    ws.Name = FORM_SHEET_TAB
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

    ' --- 另存為 .xlsx 並關閉 ---
    Application.DisplayAlerts = False
    wb.SaveAs Filename:=outPath, FileFormat:=xlOpenXMLWorkbook
    wb.Close SaveChanges:=False
    Application.DisplayAlerts = True

End Sub

' ============================================================
' 驗證路徑設定是否已填寫
' ============================================================
Private Function ValidatePaths() As Boolean
    ValidatePaths = True

    If InStr(DATA_CSV_PATH, "請填入") > 0 Or DATA_CSV_PATH = "" Then
        MsgBox "請先在 VBA 設定區填寫「資料 CSV 路徑」(DATA_CSV_PATH)。", vbCritical
        ValidatePaths = False : Exit Function
    End If
    If InStr(FORM_CSV_PATH, "請填入") > 0 Or FORM_CSV_PATH = "" Then
        MsgBox "請先在 VBA 設定區填寫「表單格式 CSV 路徑」(FORM_CSV_PATH)。", vbCritical
        ValidatePaths = False : Exit Function
    End If
    If InStr(OUTPUT_FOLDER, "請填入") > 0 Or OUTPUT_FOLDER = "" Then
        MsgBox "請先在 VBA 設定區填寫「處理單輸出資料夾」(OUTPUT_FOLDER)。", vbCritical
        ValidatePaths = False : Exit Function
    End If
    If Dir(DATA_CSV_PATH) = "" Then
        MsgBox "找不到資料 CSV 檔案：" & Chr(10) & DATA_CSV_PATH, vbCritical
        ValidatePaths = False : Exit Function
    End If
    If Dir(FORM_CSV_PATH) = "" Then
        MsgBox "找不到表單格式 CSV 檔案：" & Chr(10) & FORM_CSV_PATH, vbCritical
        ValidatePaths = False : Exit Function
    End If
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
        ws.Cells(1, 3).Value = "輸出檔案路徑"
        ws.Rows(1).Font.Bold = True
        ws.Columns("C").ColumnWidth = 60
        ws.Tab.Color = RGB(LOG_TAB_R, LOG_TAB_G, LOG_TAB_B)
    End If

    Set GetOrCreateLogSheet = ws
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
' 回寫 CSV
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
' 將欄位陣列重組為 CSV 行（Tab 分隔）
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
        result = result & IIf(i = 0, "", Chr(9)) & cell
    Next i

    JoinCSVLine = result
End Function

' ============================================================
' 設定欄位陣列中指定索引的值
' ============================================================
Private Function SetCol(cols() As String, idx As Long, val As String) As String()
    If idx <= UBound(cols) Then cols(idx) = val
    SetCol = cols
End Function

' ============================================================
' 依欄位名稱取值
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
' 安全取陣列元素
' ============================================================
Private Function SafeGet(arr() As String, idx As Long) As String
    If idx <= UBound(arr) Then
        SafeGet = arr(idx)
    Else
        SafeGet = ""
    End If
End Function

' ============================================================
' 清除工作表名稱中的非法字元，限制 31 字元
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
        If InStr(illegal, ch) = 0 Then result = result & ch
    Next i
    If Len(result) > 31 Then result = Left(result, 31)
    CleanSheetName = result
End Function
