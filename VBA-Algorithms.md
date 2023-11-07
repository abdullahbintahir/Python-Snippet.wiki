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

Attaching excel file with email and writing that email
```
    Dim OlApp As Outlook.Application
    Dim ObjMail As Outlook.MailItem

    Set OlApp = Outlook.Application
    Set ObjMail = OlApp.CreateItem(olMailItem)

    With ObjMail
        .Display
        .To = "Email1;Email2,Email3,Email4"
        .CC = "Email5;Email6"
        .Subject = "DetectIT " & Format(Date, "MMMM DD YYYY")
        .HTMLBody = "<div style='font:14 Verdana'>" _
                    & "Hello" & "<br>" & "<br>" _
                    & "I hope this email finds you well" & "<br>" _
                    & "Regards" "<br>" & .HTMLBody
        .Attachments.Add ActiveWorkbook.FullName

    End With

    Set OlApp = Nothing
    Set ObjMail = Nothing
```
Insert objects in Bulk and put them in the cell with the object name
```
Sub Insert_Objects_In_Bulk()

FilePaths = Application.GetOpenFilename(, , , , True)

On Error Resume Next
For Each FilePath In FilePaths
    'Getting file name/label from file path
    Downloads_Path_Len = Len(Environ("USERPROFILE") & "\Downloads\")
    Fixed_Elements_Length = Downloads_Path_Len + 4
    Variable_Elements_Length = Len(FilePath) - Fixed_Elements_Length
    Label = Mid(FilePath, Downloads_Path_Len + 1, Variable_Elements_Length)

    'Selecting cell where the object would be inserted and adding it
    For Each Cell In Range("K1:K1000").Cells
        If Cell.Value Like Label Then
        Cell.Select
        ActiveSheet.OLEObjects.Add(Filename:=FilePath, Link:=False, DisplayAsIcon:=True, IconFileName:="C:\Program Files (x86)\Adobe\Acrobat DC\Acrobat\Acrobat.exe", IconIndex:=0, IconLabel:=Label).Select
        'Formatting Object
        Selection.Height = 10.08
        Selection.Width = 10.08
    End If
    Next Cell
Next FilePath

End Sub
```
Convert xls files to xlsx in bulk
```
Sub xlsToXlsx()

Application.DisplayAlerts = False
Fls = Application.GetOpenFilename(, , "Select xls files to convert", , True)


For Each i In Fls
    Set wb = Workbooks.Open(i)
    Nme = Left(ActiveWorkbook.Name, Len(ActiveWorkbook.Name) - 4)
    wb.SaveAs Nme & ".xlsx"
    wb.Close
    Kill i
Next i

Application.DisplayAlerts = True
MsgBox ("Process Complete")

End Sub
```
Merge different Excel files
```
Sub Merge_Data()

    Application.ScreenUpdating = False
    
    MainFile = ActiveWorkbook.Name
    Fls = Application.GetOpenFilename(, , , , True)
    
    For Each i In Fls
        Range("A1").End(xlDown).Offset(1, 0).Select
        Workbooks.Open i
        TempFile = ActiveWorkbook.Name
        Range("A1").CurrentRegion.Copy
        Workbooks(MainFile).Activate
        ActiveCell.PasteSpecial xlPasteAll
        ActiveCell.EntireRow.Delete
        Workbooks(TempFile).Close
    Next i
       
    Application.ScreenUpdating = True

End Sub
```
Renaming Excel files in bulk
```
Sub Renaming()

Application.DisplayAlerts = False
Fls = Application.GetOpenFilename(, , , , True)

For Each i In Fls
    Workbooks.Open (i)
    Nme = ActiveWorkbook.Name
    Mth = Left(Nme, 2)
    Yr = Mid(Nme, 7, 4)
    ActiveWorkbook.SaveAs Mth & "-" & Yr & ".xlsx"
    ActiveWorkbook.Close
    Kill i
Next i

Application.DisplayAlerts = True

End Sub
```
Clearing data from a range of sheets
```
For Each sht In ActiveWorkbook.Sheets(Array("Deal Summary", "Upcoming Activities", "Pricing Models - Strategy", "Admin - Issues", "PTO"))
        sht.Cells.Clear
Next sht
```
Copying multiple sheets from another file
```
Workbooks(Input_Workbook).Sheets(Array("Sht1", "Sht2", "Sht3", "Sht4")).Copy After:=Workbooks(MAcro_Workbook).Sheets(4)
```
Creating a log
```
    Sheets("Deal Summary").Range("A1").CurrentRegion.Offset(1).Copy
    Sheets("Log").Activate
    Range("A1048576").End(xlUp).Offset(1).PasteSpecial
    
    Starting_Row = Range("Z1048576").End(xlUp).Offset(1).Row
    No_Of_Rows = Range("A1").End(xlDown).Row
    Range("Z1048576").End(xlUp).Offset(1).Select
    Selection.Value = Now
    Selection.AutoFill Destination:=Range("Z" & Starting_Row, "Z" & No_Of_Rows), Type:=xlFillCopy
```
Putting Progress Bar at the main sheet
```
    Range("C8").Font.Color = -16776961
    Range("C8").Font.Bold = True
    Range("C8").Font.Size = 20
    Range("C8").Value = "Processing........."
    Range("C9:F9").Borders(xlEdgeTop).LineStyle = xlContinuous
    Range("C9:F9").Borders(xlEdgeBottom).LineStyle = xlContinuous
    Range("C9").Borders(xlEdgeLeft).LineStyle = xlContinuous
    Range("F9").Borders(xlEdgeRight).LineStyle = xlContinuous
    Range("C9").Interior.Color = RGB(146, 208, 80)
    Application.Wait Now + TimeValue("00:00:01")
    Application.ScreenUpdating = False

Updating status at various intervals
    Application.ScreenUpdating = True
    Sheets("Macro").Activate
    Range("D9").Interior.Color = RGB(146, 208, 80)
    Application.Wait Now + TimeValue("00:00:01")
    Application.ScreenUpdating = False
```