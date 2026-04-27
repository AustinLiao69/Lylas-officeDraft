' ============================================================
' 模組名稱：生成處理單
' 功能：讀取 test.csv 的每筆資料，依照 test form.csv 格式
'       在目前活頁簿中生成一張獨立的工作表（處理單）
' 使用方式：在 Excel 按 Alt+F8，執行 GenerateForms
' ============================================================

Option Explicit

' ------ 請依實際路徑修改以下兩個常數 ------
Const DATA_CSV   As String = "C:\Users\YourName\Desktop\test.csv"
Const FORM_CSV   As String = "C:\Users\YourName\Desktop\test form.csv"
' -------------------------------------------

' 已處理紀錄工作表名稱（用來追蹤哪些單號已產生，避免重複）
Const LOG_SHEET  As String = "_已處理紀錄"

' ============================================================
' 主程式：掃描 test.csv，對每筆新資料產生一張處理單工作表
' ============================================================
Sub GenerateForms()

    Dim wsLog       As Worksheet
    Dim dataRows()  As String
    Dim formRows()  As String
    Dim i           As Long
    Dim processedIDs As Object          ' Dictionary：已處理的處理單號

    ' --- 初始化記錄工作表 ---
    Set wsLog = GetOrCreateLogSheet()

    ' --- 讀入已處理的單號 ---
    Set processedIDs = CreateObject("Scripting.Dictionary")
    Dim logRow As Long
    For logRow = 2 To wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row
        Dim existingID As String
        existingID = Trim(wsLog.Cells(logRow, 1).Value)
        If existingID <> "" Then
            processedIDs(existingID) = True
        End If
    Next logRow

    ' --- 讀取 test.csv ---
    dataRows = ReadCSV(DATA_CSV)
    If UBound(dataRows) < 1 Then
        MsgBox "test.csv 沒有資料列，請確認檔案內容。", vbExclamation
        Exit Sub
    End If

    ' --- 讀取 test form.csv（取得表單格式） ---
    formRows = ReadCSV(FORM_CSV)

    ' --- 解析 test.csv 欄位標題（第 1 列） ---
    Dim headers() As String
    headers = SplitCSVLine(dataRows(0))

    ' --- 建立欄位名稱 → 索引 的對應 ---
    Dim colMap As Object
    Set colMap = CreateObject("Scripting.Dictionary")
    Dim h As Long
    For h = 0 To UBound(headers)
        colMap(Trim(headers(h))) = h
    Next h

    ' --- 逐筆處理資料（從第 2 列開始，索引 1） ---
    Dim newCount As Long
    newCount = 0

    For i = 1 To UBound(dataRows)
        If Trim(dataRows(i)) = "" Then GoTo NextRow

        Dim cols() As String
        cols = SplitCSVLine(dataRows(i))

        ' 取得處理單號
        Dim orderID As String
        orderID = GetCol(cols, colMap, "處理單號")

        If orderID = "" Then GoTo NextRow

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

    If newCount = 0 Then
        MsgBox "沒有新的資料需要處理。", vbInformation
    Else
        MsgBox "完成！共新增了 " & newCount & " 張處理單。", vbInformation
    End If

End Sub

' ============================================================
' 建立一張處理單工作表，填入表單格式並對應資料
' ============================================================
Private Function CreateFormSheet(orderID As String, cols() As String, _
                                  colMap As Object, formRows() As String) As Worksheet

    Dim ws      As Worksheet
    Dim shName  As String

    ' 工作表名稱最多 31 字元，去除非法字元
    shName = CleanSheetName(orderID)

    ' 若已有同名工作表則先刪除（理論上不會走到這，因為已用 processedIDs 擋掉）
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets(shName).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    ' 新增工作表並命名
    Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.Name = shName

    ' --- 標題列 ---
    With ws.Range("A1:D1")
        .Merge
        .Value = "處理單 - " & orderID
        .Font.Bold = True
        .Font.Size = 14
        .HorizontalAlignment = xlCenter
        .Interior.Color = RGB(68, 114, 196)
        .Font.Color = RGB(255, 255, 255)
    End With
    ws.Rows(1).RowHeight = 30

    ' --- 表頭（第 2 列） ---
    ws.Cells(2, 1).Value = "編號"
    ws.Cells(2, 2).Value = "項目"
    ws.Cells(2, 3).Value = "內容"
    ws.Cells(2, 4).Value = "說明及範例"

    With ws.Range("A2:D2")
        .Font.Bold = True
        .Interior.Color = RGB(189, 215, 238)
        .Borders.LineStyle = xlContinuous
    End With

    ' --- 欄位對應表：form 的「項目」名稱 → test.csv 的欄位名稱 ---
    '     key = test form.csv 的項目欄位值（去空白）
    '     val = test.csv 的對應欄位名稱
    Dim fieldMap As Object
    Set fieldMap = CreateObject("Scripting.Dictionary")
    fieldMap("年")                = "年"
    fieldMap("月")                = "月"
    fieldMap("日")                = "日"
    fieldMap("轉傳人")             = "轉傳人"
    fieldMap("報告人")             = "報告人"
    fieldMap("保戶身分證字號(ID)")  = "保戶身分證字號(ID)"
    fieldMap("保單號碼")            = "保單號碼"
    fieldMap("狀況發生日期")        = "狀況發生日期"
    fieldMap("狀況陳述")            = "狀況陳述"
    fieldMap("發生問題的管道")       = "發生問題的管道"
    fieldMap("裝置品牌及型號")       = "裝置品牌及型號"
    fieldMap("裝置系統及版本")       = "裝置系統及版本"
    fieldMap("保戶所使用的瀏覽器")   = "保戶所使用的瀏覽器"
    fieldMap("處理單號")            = "處理單號"
    fieldMap("處理人")              = "處理人"
    fieldMap("進度燈號")            = "進度燈號"
    fieldMap("簡訊索引")            = "簡訊索引"
    fieldMap("短網址")              = "短網址"
    fieldMap("報表代號")            = "報表代號"
    fieldMap("初判結果")            = "初判結果"
    fieldMap("處理紀錄")            = "處理紀錄"
    fieldMap("備註")               = "備註"

    ' --- 依照 test form.csv 逐列寫入表單 ---
    Dim r       As Long
    Dim rowIdx  As Long
    rowIdx = 3   ' Excel 從第 3 列開始填資料

    For r = 1 To UBound(formRows)   ' 跳過第 0 列（標題）
        If Trim(formRows(r)) = "" Then GoTo NextFormRow

        Dim fCols()  As String
        fCols = SplitCSVLine(formRows(r))

        Dim fNo     As String
        Dim fItem   As String
        Dim fDesc   As String
        fNo   = SafeGet(fCols, 0)
        fItem = Trim(SafeGet(fCols, 1))
        fDesc = SafeGet(fCols, 3)

        ' 從資料中取得對應內容
        Dim cellValue As String
        cellValue = ""
        If fieldMap.Exists(fItem) Then
            cellValue = GetCol(cols, colMap, fieldMap(fItem))
        End If

        ' 寫入工作表
        ws.Cells(rowIdx, 1).Value = fNo
        ws.Cells(rowIdx, 2).Value = fItem
        ws.Cells(rowIdx, 3).Value = cellValue
        ws.Cells(rowIdx, 4).Value = fDesc

        ' 樣式：奇偶列底色交替
        If (rowIdx Mod 2) = 1 Then
            ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4)).Interior.Color = RGB(242, 242, 242)
        End If

        ' 加上外框線
        ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 4)).Borders.LineStyle = xlContinuous

        ' 狀況陳述 / 處理紀錄 / 備註 列高加高
        If fItem = "狀況陳述" Or fItem = "處理紀錄" Or fItem = "備註" Then
            ws.Rows(rowIdx).RowHeight = 60
            ws.Cells(rowIdx, 3).WrapText = True
        End If

        rowIdx = rowIdx + 1
NextFormRow:
    Next r

    ' --- 欄寬自動調整 ---
    ws.Columns("A").ColumnWidth = 6
    ws.Columns("B").ColumnWidth = 22
    ws.Columns("C").ColumnWidth = 35
    ws.Columns("D").ColumnWidth = 45

    ' --- 凍結前兩列 ---
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A3").Select
    ActiveWindow.FreezePanes = True

    Set CreateFormSheet = ws

End Function

' ============================================================
' 取得或建立「_已處理紀錄」工作表
' ============================================================
Private Function GetOrCreateLogSheet() As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(LOG_SHEET)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(Before:=ThisWorkbook.Sheets(1))
        ws.Name = LOG_SHEET
        ws.Cells(1, 1).Value = "處理單號"
        ws.Cells(1, 2).Value = "產生時間"
        ws.Rows(1).Font.Bold = True
        ws.Tab.Color = RGB(255, 192, 0)
    End If

    Set GetOrCreateLogSheet = ws
End Function

' ============================================================
' 讀取 CSV 檔案，回傳每列字串陣列（含 UTF-8 BOM 處理）
' ============================================================
Private Function ReadCSV(filePath As String) As String()
    Dim fileNum As Integer
    Dim lines() As String
    Dim lineCount As Long
    Dim oneLine As String

    fileNum = FreeFile()
    Open filePath For Input As #fileNum

    lineCount = 0
    ReDim lines(0)

    Do While Not EOF(fileNum)
        Line Input #fileNum, oneLine
        ' 移除 UTF-8 BOM（EF BB BF）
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
' 解析單行 CSV（支援雙引號內含逗號）
' ============================================================
Private Function SplitCSVLine(line As String) As String()
    Dim result()    As String
    Dim count       As Long
    Dim i           As Long
    Dim c           As String
    Dim inQuote     As Boolean
    Dim field       As String

    count = 0
    ReDim result(0)
    inQuote = False
    field = ""

    For i = 1 To Len(line)
        c = Mid(line, i, 1)
        If c = Chr(9) And Not inQuote Then   ' Tab 分隔（CSV 可能以 Tab 分隔）
            result(count) = Trim(field)
            count = count + 1
            ReDim Preserve result(count)
            field = ""
        ElseIf c = "," And Not inQuote Then  ' 逗號分隔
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
' 從 cols 陣列中依欄位名稱取值（colMap 為名稱→索引字典）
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
