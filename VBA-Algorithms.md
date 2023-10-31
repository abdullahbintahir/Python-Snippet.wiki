'Copy pasting data from another workbook
```
Sub Automation()

Application.DisplayAlerts = False
Application.ScreenUpdating = False

MAcro_Workbook = ActiveWorkbook.Name
Input_Workbook_Path = Application.GetOpenFilename(, , "Select MSP Opportunity Pricing Tracker")

'Putting a filter on "Date of Last Update" field with the date parameter
    Dte = ActiveSheet.Range("F3")
    Sheets("Deal Summary").Cells.Clear
    Workbooks.Open Input_Workbook_Path
    Input_Workbook = ActiveWorkbook.Name
    Range("A4", Range("A4").End(xlToRight)).Select
    Rng = Range(Selection, Selection.End(xlDown)).Address
    Rows(4).AutoFilter
    ActiveSheet.Range(Rng).AutoFilter Field:=Rows(4).Find("Date of Last Update").Column, Criteria1:=">=" & Dte, Operator:=xlAnd

'Copying results to Macro File
    Range("A4", Range("A4").End(xlToRight)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy
    Workbooks(MAcro_Workbook).Sheets("Deal Summary").Activate
    Range("B1").PasteSpecial
    Workbooks(Input_Workbook).Close
    
'Removing columns other than Green
    
    Rows(1).Find("Pricing Backup").EntireColumn.Delete
    Rows(1).Find("Proposal Type").EntireColumn.Delete
    Rows(1).Find("Current Status").EntireColumn.Delete
    Rows(1).Find("Pricing Start date").EntireColumn.Delete
    Rows(1).Find("Aging (Days)").EntireColumn.Delete
    Rows(1).Find("Last Update - FY (calculated)").EntireColumn.Delete
    Rows(1).Find("Effort in Hours").EntireColumn.Delete
    Rows(1).Find("Pricing Model Version").EntireColumn.Delete
    Rows(1).Find("Link to Pricing Model").EntireColumn.Delete
    Rows(1).Find("[a]").EntireColumn.Delete
    Rows(1).Find("Subsidiary Client").EntireColumn.Delete
    Rows(1).Find("Opportunity Description").EntireColumn.Delete
    Rows(1).Find("MO").EntireColumn.Delete
    Rows(1).Find(What:="SCC #", LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False, SearchDirection:=xlPrevious).EntireColumn.Delete
    Rows(1).Find("Pursuit Leader").EntireColumn.Delete
    Rows(1).Find("Engagement Industry Sector").EntireColumn.Delete
    Rows(1).Find("Expected Date of Close/Date of Close ").EntireColumn.Delete
    Rows(1).Find("Probability of Success").EntireColumn.Delete
    Rows(1).Find("Opportunity Value").EntireColumn.Delete
    Rows(1).Find("Project End Date").EntireColumn.Delete
    Rows(1).Find("Last Stage Change Date").EntireColumn.Delete
    Rows(1).Find("Stage Duration").EntireColumn.Delete
    Rows(1).Find("Client").EntireColumn.Delete
      
'Adding Index Column
   For Each cell In Range("B2:B10000").Cells
    If Not IsEmpty(cell.Value) Then
        i = i + 1
        cell.Offset(, -1).Value = i
    End If
    Next cell
        
'Formatting sheet
    Cells.WrapText = False
    Rows(1).Font.ThemeColor = xlThemeColorLight1
    Cells.EntireColumn.AutoFit
    Range("A1").Select
    
Application.DisplayAlerts = True
Application.ScreenUpdating = True

End Sub
```