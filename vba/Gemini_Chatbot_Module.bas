Attribute VB_Name = "Gemini_Chatbot_Module"
Option Explicit
'==========================================================
' Gemini chatbot for the Global E-Commerce Sales Dashboard
' Sheets used : Cleaned_Data (data), AI_Chatbot (screen), Chat_Log (history)
' Works on Windows Excel (uses MSXML2.ServerXMLHTTP)
' Run SetupChatbot ONCE after importing this module.
'==========================================================
Private Const API_URL As String = "https://generativelanguage.googleapis.com/v1beta/models/"
Private Const DATA_SHEET As String = "Cleaned_Data"

'---------- 1) Run ONCE: builds AI_Chatbot + Chat_Log sheets and the buttons ----------
Public Sub SetupChatbot()
    Dim ws As Worksheet, lg As Worksheet, dsh As Worksheet
    Dim samples As Variant, i As Long, c As Variant

    Set ws = GetOrCreateSheet("AI_Chatbot")
    Set lg = GetOrCreateSheet("Chat_Log")

    ' ----- AI_Chatbot layout -----
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Columns("A").ColumnWidth = 18
    ws.Columns("B").ColumnWidth = 95
    ws.Columns("C").ColumnWidth = 3
    ws.Columns("D").ColumnWidth = 55
    ws.Cells.Font.Name = "Arial"

    ws.Range("A1:B1").Merge
    ws.Range("A1").Value = "AI SALES ASSISTANT (Gemini)"
    With ws.Range("A1:B1")
        .Font.Bold = True
        .Font.Size = 18
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 58, 95)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 36

    ws.Range("A3").Value = "API Key"
    ws.Range("A4").Value = "Model"
    ws.Range("A6").Value = "Your Question"
    ws.Range("A7").Value = "Buttons"
    ws.Range("A9").Value = "Gemini Answer"
    For Each c In Array("A3", "A4", "A6", "A7", "A9")
        With ws.Range(CStr(c))
            .Font.Bold = True
            .Interior.Color = RGB(221, 235, 247)
            .VerticalAlignment = xlTop
            .Borders.LineStyle = xlContinuous
        End With
    Next c

    If Trim$(CStr(ws.Range("B4").Value)) = "" Then ws.Range("B4").Value = "gemini-2.5-flash"
    For Each c In Array("B3", "B4", "B6")
        With ws.Range(CStr(c))
            .Interior.Color = RGB(255, 242, 204)
            .Borders.LineStyle = xlContinuous
            .WrapText = True
            .VerticalAlignment = xlTop
        End With
    Next c
    ws.Rows(6).RowHeight = 50
    ws.Rows(7).RowHeight = 32
    With ws.Range("B9")
        .WrapText = True
        .VerticalAlignment = xlTop
        .Borders.LineStyle = xlContinuous
        .Font.Size = 11
    End With
    ws.Rows(9).RowHeight = 260

    ' ----- sample questions + drop-down on B6 -----
    ws.Range("D2").Value = "Sample questions (pick from the B6 drop-down)"
    ws.Range("D2").Font.Bold = True
    samples = Array("Which region has the highest total sales?", _
                    "Which product category has the lowest profit margin?", _
                    "Which month had the highest sales?", _
                    "Compare total sales in 2024 and 2025.", _
                    "Which payment method is used most often?", _
                    "Who are the top 3 countries by sales?", _
                    "Which customer segment has the best profit margin?", _
                    "Why is the average sale higher than the median sale?")
    For i = 0 To UBound(samples)
        ws.Cells(3 + i, 4).Value = samples(i)
    Next i
    With ws.Range("B6").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:="=$D$3:$D$10"
        .ShowError = False
        .InCellDropdown = True
    End With

    ' ----- buttons on AI_Chatbot -----
    MakeButton ws, "btnAsk", "Ask Gemini", ws.Range("B7").Left + 2, ws.Range("B7").Top + 2, 150, 28, "AskGemini", RGB(31, 78, 121)
    MakeButton ws, "btnClear", "Clear", ws.Range("B7").Left + 162, ws.Range("B7").Top + 2, 110, 28, "ClearChat", RGB(120, 120, 120)
    MakeButton ws, "btnBack", "Back to Dashboard", ws.Range("B7").Left + 282, ws.Range("B7").Top + 2, 160, 28, "GoToDashboard", RGB(42, 157, 143)

    ' ----- Chat_Log layout -----
    lg.Range("A1").Value = "Time"
    lg.Range("B1").Value = "Question"
    lg.Range("C1").Value = "Answer"
    With lg.Range("A1:C1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 58, 95)
    End With
    lg.Columns("A").ColumnWidth = 20
    lg.Columns("B").ColumnWidth = 55
    lg.Columns("C").ColumnWidth = 110
    lg.Columns("A").NumberFormat = "dd-mmm-yyyy hh:mm"
    lg.Range("B:C").WrapText = True
    lg.Range("A:C").VerticalAlignment = xlTop

    ' ----- button on the Dashboard (drag it wherever you like) -----
    On Error Resume Next
    Set dsh = ThisWorkbook.Worksheets("Dashboard")
    On Error GoTo 0
    If Not dsh Is Nothing Then
        MakeButton dsh, "btnOpenChat", "Ask AI Assistant", dsh.Range("N3").Left, dsh.Range("N3").Top, 150, 28, "GoToChatbot", RGB(42, 157, 143)
    End If

    ws.Activate
    ws.Range("B3").Select
    MsgBox "Chatbot screen created." & vbNewLine & _
           "1) Paste your Gemini API key in B3." & vbNewLine & _
           "2) Type or pick a question in B6, then click Ask Gemini." & vbNewLine & _
           "A button 'Ask AI Assistant' was added on the Dashboard - drag it where you want.", vbInformation
End Sub

'---------- 2) Main macro: send question + data summary to Gemini ----------
Public Sub AskGemini()
    Dim ws As Worksheet
    Dim apiKey As String, modelName As String, question As String
    Dim prompt As String, body As String, answer As String, ctx As String
    Dim http As Object

    Set ws = ThisWorkbook.Worksheets("AI_Chatbot")
    apiKey = Trim$(CStr(ws.Range("B3").Value))
    modelName = Trim$(CStr(ws.Range("B4").Value))
    question = Trim$(CStr(ws.Range("B6").Value))

    If apiKey = "" Then
        MsgBox "Please paste your Gemini API key in cell B3.", vbExclamation
        Exit Sub
    End If
    If modelName = "" Then modelName = "gemini-2.5-flash"
    If question = "" Then
        MsgBox "Please type a question in cell B6.", vbExclamation
        Exit Sub
    End If

    ctx = BuildContext()
    If Left$(ctx, 6) = "ERROR:" Then
        ws.Range("B9").Value = ctx
        Exit Sub
    End If

    On Error GoTo ErrHandler
    ws.Range("B9").Value = "Thinking... please wait."
    Application.Cursor = xlWait
    DoEvents

    prompt = "You are a friendly sales analyst for a global e-commerce sales dashboard." & vbLf & _
             "Answer ONLY from the data below. If the answer is not in the data, say so." & vbLf & _
             "Amounts are in US dollars. Reply in plain text (no markdown, no asterisks), maximum 150 words." & vbLf & vbLf & _
             ctx & vbLf & "Question: " & question

    body = "{""contents"":[{""parts"":[{""text"":""" & JsonEscape(prompt) & """}]}]}"

    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.Open "POST", API_URL & modelName & ":generateContent", False
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "x-goog-api-key", apiKey
    http.setTimeouts 10000, 10000, 30000, 60000
    http.send body

    If http.Status = 200 Then
        answer = GetJsonString(http.responseText, "text")
        If answer = "" Then answer = "Gemini returned no answer. Try rephrasing the question."
        answer = Replace(answer, "**", "")
    Else
        answer = "Error " & http.Status & ": " & GetJsonString(http.responseText, "message")
    End If

    ws.Range("B9").Value = answer
    LogChat question, answer
    Application.Cursor = xlDefault
    Exit Sub

ErrHandler:
    Application.Cursor = xlDefault
    ws.Range("B9").Value = "Could not connect: " & Err.Description & vbLf & "Check your internet connection and API key."
End Sub

'---------- 3) Clear question and answer ----------
Public Sub ClearChat()
    With ThisWorkbook.Worksheets("AI_Chatbot")
        .Range("B6").ClearContents
        .Range("B9").ClearContents
    End With
End Sub

'---------- 4) Navigation buttons ----------
Public Sub GoToChatbot()
    ThisWorkbook.Worksheets("AI_Chatbot").Activate
End Sub

Public Sub GoToDashboard()
    ThisWorkbook.Worksheets("Dashboard").Activate
End Sub

'---------- Helper: turn Cleaned_Data into a compact text summary ----------
Private Function BuildContext() As String
    Dim ws As Worksheet
    Dim data As Variant
    Dim lastRow As Long, lastCol As Long, r As Long, i As Long
    Dim cSales As Long, cProfit As Long, cQty As Long
    Dim heads As Variant, labels As Variant, topN As Variant
    Dim colIdx(0 To 7) As Long
    Dim dS(0 To 7) As Object, dP(0 To 7) As Object, dOrd(0 To 7) As Object
    Dim s As Double, p As Double, q As Double
    Dim totSales As Double, totProfit As Double, totUnits As Double
    Dim k As String, txt As String
    Dim rngS As Range
    Dim mean As Double, med As Double, sd As Double, mx As Double, mn As Double, mg As Double

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(DATA_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        BuildContext = "ERROR: sheet '" & DATA_SHEET & "' not found."
        Exit Function
    End If

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastRow < 2 Then
        BuildContext = "ERROR: no data found in " & DATA_SHEET & "."
        Exit Function
    End If
    data = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value

    cSales = FindCol(data, lastCol, "Total_Sales")
    cProfit = FindCol(data, lastCol, "Profit")
    cQty = FindCol(data, lastCol, "Quantity")
    If cSales = 0 Then
        BuildContext = "ERROR: column Total_Sales not found in row 1 of " & DATA_SHEET & "."
        Exit Function
    End If

    heads = Array("Region", "Product_Category", "Customer_Segment", "Payment_Method", "Order_Year", "Country", "Product_Name", "Order_Date")
    labels = Array("Sales by region", "Sales by product category", "Sales by customer segment", "Sales by payment method", _
                   "Sales by order year", "Countries by sales", "Products by sales", "Monthly sales (year-month)")
    topN = Array(0, 0, 0, 0, 0, 10, 10, 0)

    For i = 0 To 7
        colIdx(i) = FindCol(data, lastCol, CStr(heads(i)))
        Set dS(i) = CreateObject("Scripting.Dictionary")
        Set dP(i) = CreateObject("Scripting.Dictionary")
        Set dOrd(i) = CreateObject("Scripting.Dictionary")
    Next i

    For r = 2 To lastRow
        s = ToNum(data(r, cSales))
        p = 0: q = 0
        If cProfit > 0 Then p = ToNum(data(r, cProfit))
        If cQty > 0 Then q = ToNum(data(r, cQty))
        totSales = totSales + s
        totProfit = totProfit + p
        totUnits = totUnits + q
        For i = 0 To 7
            If colIdx(i) > 0 Then
                If i = 7 Then
                    If IsDate(data(r, colIdx(i))) Then
                        k = Format(data(r, colIdx(i)), "yyyy-mm")
                    Else
                        k = "no date"
                    End If
                Else
                    k = Trim$(CStr(data(r, colIdx(i))))
                    If k = "" Then k = "(blank)"
                End If
                Acc dS(i), dP(i), dOrd(i), k, s, p
            End If
        Next i
    Next r

    Set rngS = ws.Range(ws.Cells(2, cSales), ws.Cells(lastRow, cSales))
    With Application.WorksheetFunction
        mean = .Average(rngS)
        med = .Median(rngS)
        sd = .StDev_S(rngS)
        mx = .Max(rngS)
        mn = .Min(rngS)
    End With
    If totSales <> 0 Then mg = totProfit / totSales

    txt = "E-COMMERCE SALES SUMMARY (amounts in USD, source: " & DATA_SHEET & " sheet)." & vbLf & _
          "Notes: some Profit and Shipping values may be estimates. Orders without a date appear as 'no date'. " & _
          "'Unknown' means the value was missing in the source." & vbLf & _
          "TOTALS: orders = " & (lastRow - 1) & ", total sales = " & Format(totSales, "#,##0") & _
          ", total profit = " & Format(totProfit, "#,##0") & ", profit margin = " & Format(mg, "0.0%") & _
          ", units sold = " & Format(totUnits, "#,##0") & _
          ", average order value = " & Format(totSales / (lastRow - 1), "#,##0.00") & vbLf & _
          "ORDER SALES STATISTICS: mean = " & Format(mean, "#,##0.00") & ", median = " & Format(med, "#,##0.00") & _
          ", standard deviation = " & Format(sd, "#,##0.00") & ", min = " & Format(mn, "#,##0.00") & _
          ", max = " & Format(mx, "#,##0.00") & vbLf & vbLf

    For i = 0 To 7
        If colIdx(i) > 0 Then
            txt = txt & DimText(CStr(labels(i)), dS(i), dP(i), dOrd(i), CLng(topN(i)), (i = 7)) & vbLf
        End If
    Next i
    BuildContext = txt
End Function

Private Function FindCol(data As Variant, ByVal n As Long, ByVal nm As String) As Long
    Dim c As Long
    For c = 1 To n
        If UCase$(Trim$(CStr(data(1, c)))) = UCase$(nm) Then
            FindCol = c
            Exit Function
        End If
    Next c
    FindCol = 0
End Function

Private Function ToNum(v As Variant) As Double
    If IsEmpty(v) Then
        ToNum = 0
    ElseIf IsNumeric(v) Then
        ToNum = CDbl(v)
    Else
        ToNum = 0
    End If
End Function

Private Sub Acc(dS As Object, dP As Object, dOrd As Object, k As String, s As Double, p As Double)
    If dS.Exists(k) Then
        dS(k) = dS(k) + s
        dP(k) = dP(k) + p
        dOrd(k) = dOrd(k) + 1
    Else
        dS.Add k, s
        dP.Add k, p
        dOrd.Add k, 1
    End If
End Sub

Private Function DimText(title As String, dS As Object, dP As Object, dOrd As Object, topN As Long, chrono As Boolean) As String
    Dim keys As Variant, tmp As Variant
    Dim n As Long, i As Long, j As Long, lim As Long
    Dim doSwap As Boolean
    Dim out As String

    n = dS.Count
    If n = 0 Then Exit Function
    keys = dS.keys

    For i = 0 To n - 2
        For j = i + 1 To n - 1
            If chrono Then
                doSwap = (CStr(keys(j)) < CStr(keys(i)))
            Else
                doSwap = (dS(keys(j)) > dS(keys(i)))
            End If
            If doSwap Then
                tmp = keys(i)
                keys(i) = keys(j)
                keys(j) = tmp
            End If
        Next j
    Next i

    lim = n
    If topN > 0 And topN < n Then lim = topN
    If lim < n Then out = title & " (top " & lim & "):" & vbLf Else out = title & ":" & vbLf

    For i = 0 To lim - 1
        out = out & "  " & keys(i) & ": sales = " & Format(dS(keys(i)), "#,##0") & _
              ", profit = " & Format(dP(keys(i)), "#,##0") & _
              ", orders = " & dOrd(keys(i)) & vbLf
    Next i
    DimText = out
End Function

'---------- Helper: save every Q&A in Chat_Log ----------
Private Sub LogChat(q As String, a As String)
    Dim lg As Worksheet, r As Long
    Set lg = ThisWorkbook.Worksheets("Chat_Log")
    r = lg.Cells(lg.Rows.Count, 1).End(xlUp).Row + 1
    lg.Cells(r, 1).Value = Now
    lg.Cells(r, 2).Value = q
    lg.Cells(r, 3).Value = a
End Sub

'---------- Helper: find or create a worksheet ----------
Private Function GetOrCreateSheet(ByVal nm As String) As Worksheet
    Dim sh As Worksheet
    For Each sh In ThisWorkbook.Worksheets
        If sh.Name = nm Then
            Set GetOrCreateSheet = sh
            Exit Function
        End If
    Next sh
    Set sh = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    sh.Name = nm
    Set GetOrCreateSheet = sh
End Function

'---------- Helper: draw one button ----------
Private Sub MakeButton(ws As Worksheet, ByVal nm As String, ByVal txt As String, _
                       ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
                       ByVal macroName As String, ByVal clr As Long)
    Dim shp As Shape
    On Error Resume Next
    ws.Shapes(nm).Delete
    On Error GoTo 0
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
    shp.Name = nm
    shp.Fill.ForeColor.RGB = clr
    shp.Line.Visible = msoFalse
    With shp.TextFrame2.TextRange
        .Text = txt
        .Font.Bold = msoTrue
        .Font.Size = 11
        .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    End With
    shp.OnAction = macroName
End Sub

'---------- Helper: make text safe to place inside JSON ----------
Private Function JsonEscape(ByVal s As String) As String
    Dim i As Long, ch As String, code As Long, out As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbTab, "\t")
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        If code > 127 Then
            out = out & "\u" & Right$("0000" & Hex$(code), 4)
        Else
            out = out & ch
        End If
    Next i
    JsonEscape = out
End Function

'---------- Helper: read the first "key": "value" from a JSON reply ----------
Private Function GetJsonString(ByVal json As String, ByVal key As String) As String
    Dim p As Long, i As Long, ch As String, out As String
    p = InStr(json, """" & key & """")
    If p = 0 Then Exit Function
    p = InStr(p + Len(key) + 2, json, """")
    If p = 0 Then Exit Function
    i = p + 1
    Do While i <= Len(json)
        ch = Mid$(json, i, 1)
        If ch = """" Then Exit Do
        If ch = "\" Then
            i = i + 1
            ch = Mid$(json, i, 1)
            Select Case ch
                Case "n": out = out & vbLf
                Case "t": out = out & vbTab
                Case "r":
                Case "u"
                    out = out & ChrW(CLng("&H" & Mid$(json, i + 1, 4)))
                    i = i + 4
                Case Else: out = out & ch
            End Select
        Else
            out = out & ch
        End If
        i = i + 1
    Loop
    GetJsonString = out
End Function
