Attribute VB_Name = "NeededProcedures"
Public Sub wkAutoClosePull()
    'Uses the items filled on the Mapping page to pull in
    'the correct values for previous month Autoclose.
    '
    'Mapping worksheet:
    'Column A = Mimicked facility workbook abbreviation
    'Column B = Mimicked facility row on MAIN
    'Column C = New facility workbook abbreviation
    'Column D = New facility row on MAIN
    'Column E = Optional manual recovery percentage override

    Dim thisWb As Workbook
    Dim wsMapping As Worksheet
    Dim cel As Range

    Dim mirrorCount As Long
    Dim mappingRow As Long
    Dim mimickedMainRow As Long
    Dim newFacilityMainRow As Long

    Set thisWb = Application.Workbooks("PreClose Recoveries PB.xlsm")
    Set wsMapping = thisWb.Worksheets("Mapping")

    mirrorCount = wsMapping.Cells(wsMapping.Rows.Count, 2).End(xlUp).Row

    For Each cel In wsMapping.Range("A2:A" & mirrorCount)

        mappingRow = cel.Row
        mimickedMainRow = CLng(cel.Offset(0, 1).Value)
        newFacilityMainRow = CLng(cel.Offset(0, 3).Value)

        'Pull Previous Month AR for the mimicked facility.
        Call PullWbRecoveries( _
            thisWb, _
            CStr(cel.Value), _
            mimickedMainRow)

        'Pull Previous Month AR for the new facility.
        Call PullWbNew( _
            thisWb, _
            CStr(cel.Offset(0, 2).Value), _
            newFacilityMainRow)

        'Set the new facility recovery formula.
        '
        'If Mapping column E contains a percentage,
        'the manual percentage is used.
        '
        'If Mapping column E is blank,
        'the percentage from the matching mimicked
        'facility on MAIN is used.
        Call SetNewFacilityRecoveryFormula( _
            thisWb, _
            mappingRow, _
            mimickedMainRow, _
            newFacilityMainRow)

    Next cel
End Sub

Private Sub SetNewFacilityRecoveryFormula( _
    ByVal macroBook As Workbook, _
    ByVal mappingRow As Long, _
    ByVal mimickedMainRow As Long, _
    ByVal newFacilityMainRow As Long)

    Dim wkMain As Worksheet
    Dim wsMapping As Worksheet
    Dim formulaText As String

    Set wkMain = macroBook.Worksheets("MAIN")
    Set wsMapping = macroBook.Worksheets("Mapping")

    'New facility layout on MAIN:
    'Column C = Previous Month AR
    'Column D = This Month Recovery
    '
    'Mimicked facility layout on MAIN:
    'Column E = Calculated recovery percentage
    '
    'Mapping column E:
    'Optional manual percentage override

    formulaText = "=C" & newFacilityMainRow & _
                  "*IF(Mapping!E" & mappingRow & "=""""," & _
                  "E" & mimickedMainRow & "," & _
                  "Mapping!E" & mappingRow & ")"

    wkMain.Range("D" & newFacilityMainRow).Formula = formulaText
End Sub

Public Sub PullWbRecoveries(macroBook As Workbook, facStr As String, rowIndex As Long)

    Dim src As Workbook, wkMain As Worksheet
    Dim rootPath As String
    rootPath = "K:\DADS\RCA Project PB\Month End Reports\"

    Set src = Workbooks.Open(rootPath & Format(DateAdd("m", -1, Date), "yyyy") & "\" & Format(DateAdd("m", -1, Date), "mm_yyyy") & "\" & facStr & " Autoclose " & Format(DateAdd("m", -1, Date), "yyyy_mm") & ".xlsx", True, True) ' True, True marks this workbook as read only

    Set wkMain = macroBook.Sheets("MAIN")
    wkMain.Range("D" & rowIndex).Value = src.Worksheets("1 - Executive Summary").Range("D7").Value
    src.Close SaveChanges:=False
End Sub
Public Sub PullWbNew(macroBook As Workbook, facStr As String, rowIndex As Long)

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
    Dim wkMain As Worksheet
    Dim NewFacCell As Range
    Dim mirrorCount As Long
    Dim NewFac As Long
    Dim cel As Range

    Set thisWb = Application.Workbooks("PreClose Recoveries PB.xlsm")
    Set wkMain = thisWb.Worksheets("MAIN")

    'Find the last New Facility row using column A
    mirrorCount = wkMain.Cells(wkMain.Rows.Count, "A").End(xlUp).Row

    'Find the "New Facilities" heading
    Set NewFacCell = wkMain.Columns("A").Find( _
        What:="New Facilities", _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        MatchCase:=False)

    If NewFacCell Is Nothing Then
        MsgBox """New Facilities"" could not be found on the MAIN worksheet.", _
               vbExclamation, "Copy Recoveries"
        Exit Sub
    End If

    NewFac = NewFacCell.Row + 1

    'Make sure all recovery formulas have recalculated
    wkMain.Calculate

    'Copy the final recovery amount from D to E as a VALUE.
    'This includes recoveries calculated using a manual override.
    For Each cel In wkMain.Range("D" & NewFac & ":D" & mirrorCount)

        wkMain.Cells(cel.Row, "E").Value = cel.Value

    Next cel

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

