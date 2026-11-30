Attribute VB_Name = "GetClosedBook"
Sub GetDataClosedBook()
Dim src As Workbook, wkMain As Worksheet

Set src = Workbooks.Open("K:\DADS\RCA Project HB\Recoveries\Recoveries.xlsx", True, True) ' True, True marks this workbook as read only

ThisWorkbook.Activate
Set wkMain = Sheets("MAIN")
wkMain.Range("F3:F100").Value = src.Worksheets("6_ExportFile").Range("C2:C100").Value

End Sub
