Attribute VB_Name = "MAIN"
Sub PreCloseRecoveries()

    'Pull in the information from the Correct Previous Month Autoclose
    wkAutoClosePull
    'Copy the Values for easy copy into RCA
    CopyValuesOnly
    'Copies the Main Sheet after the new calculations and creates a TAB for that particular month
    CopyMain
    'Shows only the most recent 6 months and the MAIN and Mapping tabs
    ShowOnlyRecent6Months
End Sub
