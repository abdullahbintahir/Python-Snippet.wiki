'Copy pasting data from another workbook
```
Sub Automation()

Application.DisplayAlerts = False
Application.ScreenUpdating = False

MAcro_Workbook = ActiveWorkbook.Name
Input_Workbook_Path = Application.GetOpenFilename(, , "Select MSP Opportunity Pricing Tracker")

'Opening Input file

    Sheets("Deal Summary").Cells.Clear
    Workbooks.Open Input_Workbook_Path
    Input_Workbook = ActiveWorkbook.Name

'Copying results to Macro File
    Range("A4", Range("A4").End(xlToRight)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy
    Workbooks(MAcro_Workbook).Sheets("Deal Summary").Activate
    Range("B1").PasteSpecial
    Workbooks(Input_Workbook).Close
        
'Formatting sheet
    Cells.WrapText = False
    Rows(1).Font.ThemeColor = xlThemeColorLight1
    Cells.EntireColumn.AutoFit
    Range("A1").Select
    
Application.DisplayAlerts = True
Application.ScreenUpdating = True

End Sub
```