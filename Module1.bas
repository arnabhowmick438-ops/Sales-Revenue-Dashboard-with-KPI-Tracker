Attribute VB_Name = "Module1"

Option Explicit

'====================================================
' AI SALES ASSISTANT - EXCEL + GOOGLE GEMINI
' Sales Data headers are in Row 1
' Config!B2 = API Key
' Config!B3 = Gemini Model
'====================================================

Private Const CONFIG_SHEET As String = "Config"
Private Const DATA_SHEET As String = "Sales Data"
Private Const AI_SHEET As String = "AI Assistant"

Private Const API_URL As String = _
"https://generativelanguage.googleapis.com/v1beta/interactions"


'====================================================
' 1. CREATE CHATBOT INTERFACE
'====================================================

Sub SetupAIChatbot()

    On Error GoTo ErrorHandler

    Dim ws As Worksheet
    Dim btn As Shape

    Set ws = GetOrCreateSheet(AI_SHEET)

    Application.ScreenUpdating = False

    'Remove old merges
    ws.Range("A1:H1").UnMerge
    ws.Range("B3:H4").UnMerge
    ws.Range("A6:H18").UnMerge

    'Remove previous button
    On Error Resume Next
    ws.Shapes("btnAskGemini").Delete
    On Error GoTo ErrorHandler

    'Clear old interface
    ws.Cells.ClearContents

    'Column widths
    ws.Columns("A").ColumnWidth = 17
    ws.Columns("B:H").ColumnWidth = 13
    ws.Columns("I").ColumnWidth = 5
    ws.Columns("J").ColumnWidth = 16

    'Main title
    With ws.Range("A1:H1")
        .Merge
        .value = "AI SALES ASSISTANT"
        .Font.Bold = True
        .Font.Size = 20
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
    End With

    ws.Rows(1).RowHeight = 40

    'Subtitle
    ws.Range("A2").value = "Powered by Google Gemini"
    ws.Range("A2").Font.Italic = True

    'Question label
    ws.Range("A3").value = "Ask your question:"
    ws.Range("A3").Font.Bold = True

    'Question input
    With ws.Range("B3:H4")
        .Merge
        .value = ""
        .Interior.Color = RGB(242, 246, 250)
        .WrapText = True
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .Borders.LineStyle = xlContinuous
    End With

    ws.Rows("3:4").RowHeight = 27

    'Response heading
    ws.Range("A5:H5").Merge
    ws.Range("A5").value = "GEMINI RESPONSE"
    ws.Range("A5").Font.Bold = True
    ws.Range("A5").Font.Size = 14

    'Response area
    With ws.Range("A6:H18")
        .Merge
        .value = "Your AI answer will appear here."
        .WrapText = True
        .VerticalAlignment = xlTop
        .HorizontalAlignment = xlLeft
        .Interior.Color = RGB(242, 246, 250)
        .Borders.LineStyle = xlContinuous
    End With

    'Create Send button
    Set btn = ws.Shapes.AddShape( _
        5, _
        ws.Range("J3").Left, _
        ws.Range("J3").Top, _
        110, 48)

    With btn
        .Name = "btnAskGemini"
        .TextFrame.Characters.Text = "ASK GEMINI"
        .TextFrame.Characters.Font.Bold = True
        .TextFrame.Characters.Font.Color = RGB(255, 255, 255)
        .Fill.ForeColor.RGB = RGB(31, 120, 80)
        .Line.Visible = False
        .OnAction = "AskGeminiSalesQuestion"
    End With

    ws.Activate
    ws.Range("B3").Select

    Application.ScreenUpdating = True

    MsgBox "AI Assistant interface created successfully!", _
           vbInformation

    Exit Sub

ErrorHandler:

    Application.ScreenUpdating = True

    MsgBox "Setup error: " & Err.Description, vbCritical

End Sub


'====================================================
' 2. MAIN CHATBOT FUNCTION
'====================================================

Sub AskGeminiSalesQuestion()

    On Error GoTo ErrorHandler

    Dim wsConfig As Worksheet
    Dim wsData As Worksheet
    Dim wsAI As Worksheet

    Dim http As Object

    Dim apiKey As String
    Dim model As String
    Dim question As String
    Dim context As String
    Dim fullPrompt As String

    Dim requestBody As String
    Dim responseText As String
    Dim answer As String

    Set wsConfig = ThisWorkbook.Worksheets(CONFIG_SHEET)
    Set wsData = ThisWorkbook.Worksheets(DATA_SHEET)
    Set wsAI = ThisWorkbook.Worksheets(AI_SHEET)

    'Read API settings
    apiKey = Trim(CStr(wsConfig.Range("B2").value))
    model = Trim(CStr(wsConfig.Range("B3").value))

    'Read question
    question = Trim(CStr(wsAI.Range("B3").value))

    If apiKey = "" Then
        MsgBox "Enter your API key in Config!B2", vbExclamation
        Exit Sub
    End If

    If model = "" Then
        MsgBox "Enter your model in Config!B3", vbExclamation
        Exit Sub
    End If

    If question = "" Then
        MsgBox "Please enter a question first.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    wsAI.Range("A6").value = "Analyzing your sales data..."

    'Build sales information
    context = BuildSalesContext(wsData)

    'Prepare complete AI prompt
    fullPrompt = _
        "You are an expert Sales Data Analyst." & vbLf & _
        "You are analyzing the user's actual Excel sales dataset." & vbLf & _
        "Use ONLY the supplied sales data summary for numerical facts." & vbLf & _
        "Never invent sales figures or claim to have examined rows not supplied." & vbLf & _
        "If the summary does not contain enough information, say so." & vbLf & _
        "Explain calculations clearly and give practical business insights." & vbLf & _
        "Format your answer with headings and bullet points where useful." & vbLf & vbLf & _
        "SALES DATA SUMMARY:" & vbLf & context & vbLf & vbLf & _
        "USER QUESTION:" & vbLf & question

    'Prepare Gemini Interactions API request
    requestBody = _
        "{""model"":""" & JsonEscape(model) & """," & _
        """input"":""" & JsonEscape(fullPrompt) & """}"

    'Send API request
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")

    http.setTimeouts 10000, 10000, 30000, 60000

    http.Open "POST", API_URL, False

    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "x-goog-api-key", apiKey

    http.send requestBody

    responseText = http.responseText

    If http.Status <> 200 Then

        wsAI.Range("A6").value = _
            "Gemini API Error " & http.Status & vbLf & responseText

        wsAI.Range("A6").WrapText = True

        Application.ScreenUpdating = True

        MsgBox "Gemini API Error: " & http.Status & _
               vbCrLf & responseText, vbCritical

        Exit Sub

    End If

    'Extract readable answer from JSON
    answer = ExtractGeminiAnswer(responseText)

    If answer = "" Then
        answer = "Gemini responded, but the answer could not be extracted." & _
                 vbLf & responseText
    End If

    'Display answer
    With wsAI.Range("A6")
        .value = answer
        .WrapText = True
        .VerticalAlignment = xlTop
        .HorizontalAlignment = xlLeft
    End With

    wsAI.Rows("6:18").RowHeight = 30

    Application.ScreenUpdating = True

    Set http = Nothing

    MsgBox "Gemini has answered your question!", vbInformation

    Exit Sub

ErrorHandler:

    Application.ScreenUpdating = True

    MsgBox "Error: " & Err.Description, vbCritical

    Set http = Nothing

End Sub


'====================================================
' 3. BUILD SALES DATA SUMMARY
'====================================================

Function BuildSalesContext(ws As Worksheet) As String

    On Error GoTo ErrorHandler

    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long

    Dim colSales As Long
    Dim colProfit As Long
    Dim colQuantity As Long
    Dim colCity As Long
    Dim colRegion As Long
    Dim colCategory As Long
    Dim colSubCategory As Long
    Dim colProduct As Long
    Dim colSegment As Long
    Dim colYear As Long
    Dim colMonth As Long
    Dim colDiscount As Long
    Dim colOrderID As Long

    Dim totalSales As Double
    Dim totalProfit As Double
    Dim totalQuantity As Double
    Dim totalDiscount As Double
    Dim orderCount As Long
    Dim rowCount As Long

    Dim sales As Double
    Dim profit As Double
    Dim quantity As Double
    Dim discount As Double

    Dim cityDict As Object
    Dim regionDict As Object
    Dim categoryDict As Object
    Dim subCategoryDict As Object
    Dim productDict As Object
    Dim segmentDict As Object
    Dim monthDict As Object

    Dim summary As String

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then
        BuildSalesContext = "No sales records found."
        Exit Function
    End If

    'Find columns by exact header names
    colSales = FindHeader(ws, "Sales", lastCol)
    colProfit = FindHeader(ws, "Profit", lastCol)
    colQuantity = FindHeader(ws, "Quantity", lastCol)
    colCity = FindHeader(ws, "City", lastCol)
    colRegion = FindHeader(ws, "Region", lastCol)
    colCategory = FindHeader(ws, "Category", lastCol)
    colSubCategory = FindHeader(ws, "Sub-Category", lastCol)
    colProduct = FindHeader(ws, "Product Name", lastCol)
    colSegment = FindHeader(ws, "Segment", lastCol)
    colYear = FindHeader(ws, "Year", lastCol)
    colMonth = FindHeader(ws, "Month", lastCol)
    colDiscount = FindHeader(ws, "Discount", lastCol)
    colOrderID = FindHeader(ws, "Order ID", lastCol)

    If colSales = 0 Or colProfit = 0 Then
        BuildSalesContext = _
            "Required headers Sales or Profit were not found in Row 1."
        Exit Function
    End If

    'Create grouping dictionaries
    Set cityDict = CreateObject("Scripting.Dictionary")
    Set regionDict = CreateObject("Scripting.Dictionary")
    Set categoryDict = CreateObject("Scripting.Dictionary")
    Set subCategoryDict = CreateObject("Scripting.Dictionary")
    Set productDict = CreateObject("Scripting.Dictionary")
    Set segmentDict = CreateObject("Scripting.Dictionary")
    Set monthDict = CreateObject("Scripting.Dictionary")

    'Read every data row
    For r = 2 To lastRow

        sales = GetNumber(ws.Cells(r, colSales).value)
        profit = GetNumber(ws.Cells(r, colProfit).value)
        quantity = GetNumber(ws.Cells(r, colQuantity).value)
        discount = GetNumber(ws.Cells(r, colDiscount).value)

        If colSales > 0 And IsNumeric(ws.Cells(r, colSales).value) Then

            totalSales = totalSales + sales
            totalProfit = totalProfit + profit
            totalQuantity = totalQuantity + quantity
            totalDiscount = totalDiscount + discount

            rowCount = rowCount + 1

            If colOrderID > 0 Then
                If Trim(CStr(ws.Cells(r, colOrderID).value)) <> "" Then
                    orderCount = orderCount + 1
                End If
            End If

            'City
            If colCity > 0 Then
                AddGroup cityDict, ws.Cells(r, colCity).value, _
                         sales, profit, quantity
            End If

            'Region
            If colRegion > 0 Then
                AddGroup regionDict, ws.Cells(r, colRegion).value, _
                         sales, profit, quantity
            End If

            'Category
            If colCategory > 0 Then
                AddGroup categoryDict, ws.Cells(r, colCategory).value, _
                         sales, profit, quantity
            End If

            'Sub-category
            If colSubCategory > 0 Then
                AddGroup subCategoryDict, ws.Cells(r, colSubCategory).value, _
                         sales, profit, quantity
            End If

            'Product
            If colProduct > 0 Then
                AddGroup productDict, ws.Cells(r, colProduct).value, _
                         sales, profit, quantity
            End If

            'Customer segment
            If colSegment > 0 Then
                AddGroup segmentDict, ws.Cells(r, colSegment).value, _
                         sales, profit, quantity
            End If

            'Monthly summary
            If colYear > 0 And colMonth > 0 Then

                AddGroup monthDict, _
                    CStr(ws.Cells(r, colYear).value) & " - " & _
                    CStr(ws.Cells(r, colMonth).value), _
                    sales, profit, quantity

            End If

        End If

    Next r

    'Build overall summary
    summary = "OVERALL SALES PERFORMANCE" & vbLf

    summary = summary & "Data rows: " & rowCount & vbLf
    summary = summary & "Orders counted: " & orderCount & vbLf

    summary = summary & "Total Sales: " & _
              Format(totalSales, "#,##0.00") & vbLf

    summary = summary & "Total Profit: " & _
              Format(totalProfit, "#,##0.00") & vbLf

    summary = summary & "Total Quantity: " & _
              Format(totalQuantity, "#,##0.00") & vbLf

    If totalSales <> 0 Then
        summary = summary & "Profit Margin: " & _
                  Format(totalProfit / totalSales, "0.00%") & vbLf
    End If

    summary = summary & vbLf

    'Group summaries
    summary = summary & BuildTopSummary(cityDict, "CITY")
    summary = summary & BuildTopSummary(regionDict, "REGION")
    summary = summary & BuildTopSummary(categoryDict, "CATEGORY")
    summary = summary & BuildTopSummary(subCategoryDict, "SUB-CATEGORY")
    summary = summary & BuildTopSummary(productDict, "PRODUCT")
    summary = summary & BuildTopSummary(segmentDict, "CUSTOMER SEGMENT")
    summary = summary & BuildTopSummary(monthDict, "YEAR AND MONTH")

    BuildSalesContext = summary

    Exit Function

ErrorHandler:

    BuildSalesContext = _
        "Could not prepare sales summary: " & Err.Description

End Function


'====================================================
' 4. FIND HEADER COLUMN
'====================================================

Function FindHeader(ws As Worksheet, _
                    headerName As String, _
                    lastCol As Long) As Long

    Dim c As Long
    Dim currentHeader As String

    For c = 1 To lastCol

        currentHeader = Trim(CStr(ws.Cells(1, c).value))

        If StrComp(currentHeader, headerName, vbTextCompare) = 0 Then

            FindHeader = c
            Exit Function

        End If

    Next c

    FindHeader = 0

End Function


'====================================================
' 5. SAFE NUMBER CONVERSION
'====================================================

Function GetNumber(value As Variant) As Double

    If IsNumeric(value) And Not IsEmpty(value) Then
        GetNumber = CDbl(value)
    Else
        GetNumber = 0
    End If

End Function


'====================================================
' 6. GROUP SALES, PROFIT AND QUANTITY
'====================================================

Sub AddGroup(dict As Object, _
             groupName As Variant, _
             sales As Double, _
             profit As Double, _
             quantity As Double)

    Dim key As String
    Dim values As Variant

    key = Trim(CStr(groupName))

    If key = "" Then key = "(Blank)"

    If dict.Exists(key) Then

        values = dict(key)

    Else

        values = Array(0#, 0#, 0#)

    End If

    values(0) = CDbl(values(0)) + sales
    values(1) = CDbl(values(1)) + profit
    values(2) = CDbl(values(2)) + quantity

    dict(key) = values

End Sub


'====================================================
' 7. CREATE TOP 5 GROUP SUMMARY
'====================================================

Function BuildTopSummary(dict As Object, _
                         title As String) As String

    Dim keys As Variant
    Dim values() As Double

    Dim i As Long
    Dim j As Long
    Dim n As Long

    Dim tempKey As Variant
    Dim tempValue As Double
    Dim itemValues As Variant

    Dim output As String

    If dict Is Nothing Then Exit Function
    If dict.Count = 0 Then Exit Function

    keys = dict.keys

    n = dict.Count

    ReDim values(0 To n - 1)

    For i = 0 To n - 1

        itemValues = dict(keys(i))
        values(i) = CDbl(itemValues(0))

    Next i

    'Sort by sales descending
    For i = 0 To n - 2

        For j = i + 1 To n - 1

            If values(j) > values(i) Then

                tempValue = values(i)
                values(i) = values(j)
                values(j) = tempValue

                tempKey = keys(i)
                keys(i) = keys(j)
                keys(j) = tempKey

            End If

        Next j

    Next i

    output = "TOP " & title & " BY SALES" & vbLf

    For i = 0 To WorksheetFunction.Min(4, n - 1)

        itemValues = dict(keys(i))

        output = output & _
            CStr(i + 1) & ". " & CStr(keys(i)) & _
            " | Sales: " & Format(itemValues(0), "#,##0.00") & _
            " | Profit: " & Format(itemValues(1), "#,##0.00") & _
            " | Quantity: " & Format(itemValues(2), "#,##0.00") & _
            vbLf

    Next i

    BuildTopSummary = output & vbLf

End Function


'====================================================
' 8. EXTRACT TEXT FROM GEMINI JSON RESPONSE
'====================================================


Function ExtractGeminiAnswer(ByVal jsonText As String) As String

    Dim stepsPosition As Long
    Dim textPosition As Long
    Dim colonPosition As Long
    Dim quotePosition As Long

    'Find the steps section
    stepsPosition = InStr(1, jsonText, """steps""", vbTextCompare)

    If stepsPosition = 0 Then Exit Function

    'Find the first text field inside steps
    textPosition = InStr(stepsPosition, jsonText, """text""", vbTextCompare)

    If textPosition = 0 Then Exit Function

    'Find colon after text
    colonPosition = InStr(textPosition, jsonText, ":")

    If colonPosition = 0 Then Exit Function

    'Find opening quotation mark
    quotePosition = InStr(colonPosition + 1, jsonText, """")

    If quotePosition = 0 Then Exit Function

    'Extract and decode Gemini response
    ExtractGeminiAnswer = ReadJSONString(jsonText, quotePosition)

End Function
Sub OpenAIChatbot()

    ThisWorkbook.Worksheets("AI Assistant").Activate

    ThisWorkbook.Worksheets("AI Assistant").Range("B3").Select

End Sub

Sub ResetDashboard()

    Dim sc As SlicerCache

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False

    'Clear all slicer selections
    For Each sc In ThisWorkbook.SlicerCaches
        sc.ClearManualFilter
    Next sc

    Application.CalculateFull

    Application.ScreenUpdating = True

    MsgBox "All Slicer Filters Reset Successfully!", vbInformation

    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description, vbExclamation

End Sub
'====================================================
' 9. READ AND DECODE JSON STRING
'====================================================

Function ReadJSONString(ByVal source As String, _
                        ByVal startPosition As Long) As String

    Dim i As Long
    Dim ch As String
    Dim nextChar As String
    Dim result As String
    Dim hexCode As String

    i = startPosition + 1

    Do While i <= Len(source)

        ch = Mid(source, i, 1)

        If ch = """" Then
            Exit Do
        End If

        If ch = Chr(92) Then

            i = i + 1

            If i > Len(source) Then Exit Do

            nextChar = Mid(source, i, 1)

            Select Case nextChar

                Case """"
                    result = result & """"

                Case Chr(92)
                    result = result & Chr(92)

                Case "/"
                    result = result & "/"

                Case "n"
                    result = result & vbLf

                Case "r"
                    result = result & vbCr

                Case "t"
                    result = result & vbTab

                Case "b"
                    result = result & Chr(8)

                Case "f"
                    result = result & Chr(12)

                Case "u"

                    If i + 4 <= Len(source) Then

                        hexCode = Mid(source, i + 1, 4)

                        On Error Resume Next
                        result = result & ChrW(CLng("&H" & hexCode))
                        On Error GoTo 0

                        i = i + 4

                    End If

                Case Else
                    result = result & nextChar

            End Select

        Else

            result = result & ch

        End If

        i = i + 1

    Loop

    ReadJSONString = result

End Function


'====================================================
' 10. JSON ESCAPE
'====================================================

Function JsonEscape(ByVal inputText As String) As String

    Dim slash As String

    slash = Chr(92)

    inputText = Replace(inputText, slash, slash & slash)
    inputText = Replace(inputText, """", slash & """")
    inputText = Replace(inputText, vbCrLf, slash & "n")
    inputText = Replace(inputText, vbCr, slash & "n")
    inputText = Replace(inputText, vbLf, slash & "n")
    inputText = Replace(inputText, vbTab, slash & "t")

    JsonEscape = inputText

End Function


'====================================================
' 11. CREATE OR FIND WORKSHEET
'====================================================

Function GetOrCreateSheet(ByVal sheetName As String) As Worksheet

    On Error Resume Next

    Set GetOrCreateSheet = _
        ThisWorkbook.Worksheets(sheetName)

    On Error GoTo 0

    If GetOrCreateSheet Is Nothing Then

        Set GetOrCreateSheet = _
            ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets( _
            ThisWorkbook.Worksheets.Count))

        GetOrCreateSheet.Name = sheetName

    End If

End Function


'====================================================
' 12. TEST VBA
'====================================================

Sub TestVBA()

    MsgBox "Excel VBA is working successfully!", _
           vbInformation

End Sub



Sub FullScreenDashboard()

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("Dashboard")

    Application.ScreenUpdating = False

    ws.Activate

    ' Hide Excel interface
    Application.DisplayFullScreen = True
    Application.DisplayFormulaBar = False
    Application.DisplayStatusBar = False

    ' Hide row/column headings and gridlines
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.DisplayGridlines = False

    ' Set controlled zoom (prevents excessive zooming)
    ActiveWindow.Zoom = 100

    ' Select dashboard starting position
    Application.Goto ws.Range("A1"), True

    Application.ScreenUpdating = True

End Sub

