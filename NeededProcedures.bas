Attribute VB_Name = "NeededProcedures"
Public Sub wkAutoClosePull() ' Uses the items filled on the Mapping page to pull in the correct values for previous month Autoclose
    Dim thisWb As Workbook
    Set thisWb = Application.Workbooks("PreClose Recoveries PB.xlsm")
    Dim mirrorCount As Long
    mirrorCount = thisWb.Worksheets("Mapping").Cells(Rows.Count, 2).End(xlUp).Row
    For Each cel In thisWb.Worksheets("Mapping").Range("A2:A" & mirrorCount)
        Call PullWbRecoveries(thisWb, cel.Value, cel.Offset(0, 1).Value) 'cel.Value contains the facility abbreviation on the macro book Mapping tab column B
        Call PullWbNew(thisWb, cel.Offset(0, 2).Value, cel.Offset(0, 3).Value) 'cel.Value contains the facility abbreviation on the macro book Mapping tab column B
        Next cel
    'For Each cel In thisWb.Worksheets("Mapping").Range("E2:E" & mirrorCount)
    '    Call PullWbNew(thisWb, cel.Value, cel.Offset(0, 1).Value) 'cel.Value contains the facility abbreviation on the macro book Mapping tab column B
    '    Next cel
    
End Sub

Public Sub PullWbRecoveries(macroBook As Workbook, facStr As String, rowIndex As Integer)

    Dim src As Workbook, wkMain As Worksheet
    Dim rootPath As String
    rootPath = "K:\DADS\RCA Project PB\Month End Reports\"

    Set src = Workbooks.Open(rootPath & Format(DateAdd("m", -1, Date), "yyyy") & "\" & Format(DateAdd("m", -1, Date), "mm_yyyy") & "\" & facStr & " Autoclose " & Format(DateAdd("m", -1, Date), "yyyy_mm") & ".xlsx", True, True) ' True, True marks this workbook as read only

    Set wkMain = macroBook.Sheets("MAIN")
    wkMain.Range("D" & rowIndex).Value = src.Worksheets("1 - Executive Summary").Range("D7").Value
    src.Close SaveChanges:=False
End Sub
Public Sub PullWbNew(macroBook As Workbook, facStr As String, rowIndex As Integer)

    Dim src As Workbook, wkMain As Worksheet
    Dim rootPath As String
    rootPath = "K:\DADS\RCA Project PB\Month End Reports\"

    Set src = Workbooks.Open(rootPath & Format(DateAdd("m", -1, Date), "yyyy") & "\" & Format(DateAdd("m", -1, Date), "mm_yyyy") & "\" & facStr & " Autoclose " & Format(DateAdd("m", -1, Date), "yyyy_mm") & ".xlsx", True, True) ' True, True marks this workbook as read only

    Set wkMain = macroBook.Sheets("MAIN")
    wkMain.Range("C" & rowIndex).Value = src.Worksheets("1 - Executive Summary").Range("D7").Value
    src.Close SaveChanges:=False
End Sub

Public Sub CopyMain()
    Dim thisWb As Workbook
    Dim NewSheet As Worksheet
    Dim Month As String, Year As String, newSheetName As String, PrevMonth As String, PrevMonthYear As String
    Set thisWb = Application.Workbooks("PreClose Recoveries PB.xlsm")
    
    Set wkMain = thisWb.Sheets("MAIN")
    Month = UCase(Format(Date, "MMM")): PrevMonth = UCase(Format(DateAdd("m", -1, Date), "MMM"))
    Year = Format(Date, "YY"): PrevYear = Format(DateAdd("m", -1, Date), "YY")
    
    
    wkMain.Copy After:=thisWb.Sheets(thisWb.Sheets.Count)
    Set NewSheet = thisWb.Sheets(thisWb.Sheets.Count)
    newSheetName = Month & "'" & Year
    NewSheet.Cells(2, 4) = PrevMonth & "-" & PrevYear
    NewSheet.Name = newSheetName
End Sub
Public Sub CopyValuesOnly()
    Dim thisWb As Workbook
    Dim NewFacCell As Range
    Set thisWb = Application.Workbooks("PreClose Recoveries PB.xlsm")
    Dim mirrorCount As Long: Dim NewFac As Long
    mirrorCount = thisWb.Worksheets("MAIN").Cells(Rows.Count, 2).End(xlUp).Row
    
    
' Find the cell in column D with the text "New Facilities"
Set NewFacCell = thisWb.Worksheets("MAIN").Columns("A").Find( _
                    What:="New Facilities", _
                    LookIn:=xlValues, _
                    LookAt:=xlWhole, _
                    MatchCase:=False)
    NewFac = NewFacCell.Row + 1
'Will need to update as we get more facilities
    Dim sourceCell As Range
    Dim targetCell As Range
    
    
 '12.18.25 - VL: Created the Range for PB.
For Each cel In thisWb.Worksheets("MAIN").Range("D" & NewFac & ":D" & mirrorCount)
    Set sourceCell = cel
    Set targetCell = cel.Offset(0, 1)
    targetCell.Value = sourceCell.Value
Next cel
    ' Copy the value only
    
End Sub

Sub InspectCell()
    Dim thisWb As Workbook
    Dim ws As Worksheet
    Dim txt As String
    Dim r As Range

    Set thisWb = Application.Workbooks("PreClose Recoveries PB.xlsm")
    Set ws = thisWb.Worksheets("MAIN")

    ' <<< CHANGE THIS TO THE ROW YOU THINK CONTAINS "New Facilities"
    Set r = ws.Range("A8")   ' e.g., A15

    txt = r.Value

       Debug.Print "Value: [" & txt & "]"
    Debug.Print "Length: "; Len(txt)
End Sub
Public Sub ShowOnlyRecent6Months()

    Const MONTHS_TO_SHOW As Long = 6
    
    Dim ws As Worksheet
    Dim MonthSheets() As String
    Dim MonthDates() As Date
    Dim MonthCount As Long
    Dim SheetDate As Date
    
    Dim i As Long
    Dim j As Long
    
    Dim TempDate As Date
    Dim TempName As String
    
    '-----------------------------------------
    ' Find all worksheet names representing
    ' monthly tabs
    '-----------------------------------------
    For Each ws In ThisWorkbook.Worksheets
        
        If TryGetMonthFromSheetName(ws.Name, SheetDate) Then
            
            MonthCount = MonthCount + 1
            
            ReDim Preserve MonthSheets(1 To MonthCount)
            ReDim Preserve MonthDates(1 To MonthCount)
            
            MonthSheets(MonthCount) = ws.Name
            MonthDates(MonthCount) = SheetDate
            
        End If
        
    Next ws
    
    
    '-----------------------------------------
    ' Sort month tabs newest to oldest
    '-----------------------------------------
    For i = 1 To MonthCount - 1
        
        For j = i + 1 To MonthCount
            
            If MonthDates(j) > MonthDates(i) Then
                
                TempDate = MonthDates(i)
                MonthDates(i) = MonthDates(j)
                MonthDates(j) = TempDate
                
                TempName = MonthSheets(i)
                MonthSheets(i) = MonthSheets(j)
                MonthSheets(j) = TempName
                
            End If
            
        Next j
        
    Next i
    
    
    '-----------------------------------------
    ' Set visibility
    '-----------------------------------------
    For Each ws In ThisWorkbook.Worksheets
        
        Select Case UCase$(Trim$(ws.Name))
            
            Case "MAIN", "MAPPING"
                
                'These should ALWAYS show
                ws.Visible = xlSheetVisible
                
            Case Else
                
                If TryGetMonthFromSheetName(ws.Name, SheetDate) Then
                    
                    ws.Visible = xlSheetHidden
                    
                End If
                
        End Select
        
    Next ws
    
    
    '-----------------------------------------
    ' Show the newest 6 monthly tabs
    '-----------------------------------------
    For i = 1 To WorksheetFunction.Min(MONTHS_TO_SHOW, MonthCount)
        
        ThisWorkbook.Worksheets(MonthSheets(i)).Visible = xlSheetVisible
        
    Next i

End Sub


Private Function TryGetMonthFromSheetName( _
    ByVal SheetName As String, _
    ByRef MonthDate As Date) As Boolean

    Dim CleanName As String
    Dim MonthText As String
    Dim YearText As String
    Dim MonthNum As Long
    Dim YearNum As Long
    Dim p As Long
    
    TryGetMonthFromSheetName = False
    
    CleanName = UCase$(Trim$(SheetName))
    
    'Handle a name such as:
    'MAR'26 - Original
    p = InStr(CleanName, " - ")
    
    If p > 0 Then
        CleanName = Left$(CleanName, p - 1)
    End If
    
    'Expected basic format:
    'JAN'26
    If Len(CleanName) < 6 Then Exit Function
    
    MonthText = Left$(CleanName, 3)
    
    If Mid$(CleanName, 4, 1) <> "'" Then Exit Function
    
    YearText = Mid$(CleanName, 5, 2)
    
    If Not IsNumeric(YearText) Then Exit Function
    
    Select Case MonthText
        
        Case "JAN": MonthNum = 1
        Case "FEB": MonthNum = 2
        Case "MAR": MonthNum = 3
        Case "APR": MonthNum = 4
        Case "MAY": MonthNum = 5
        Case "JUN": MonthNum = 6
        Case "JUL": MonthNum = 7
        Case "AUG": MonthNum = 8
        Case "SEP": MonthNum = 9
        Case "OCT": MonthNum = 10
        Case "NOV": MonthNum = 11
        Case "DEC": MonthNum = 12
        Case Else: Exit Function
        
    End Select
    
    YearNum = 2000 + CLng(YearText)
    
    MonthDate = DateSerial(YearNum, MonthNum, 1)
    
    TryGetMonthFromSheetName = True

End Function

