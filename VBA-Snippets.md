'Disable alerts
```
Application.DisplayAlerts = False
```
'Sorting amounts highest to lowest
```
Range(" ").Sort Key1:=_CellInTheSortingColumn_, Order1:=xlDescending, Header:=xlYes
```
'Filtering in by single criteria
```
Range().AutoFilter Field:=_ColumnNumber_, Criteria1:="_Text/value_"
```
'Filtering in based on array
```
Range().AutoFilter Field:=_ColumnNumber_, Criteria1:=Array("Text1","Text2","Text3"), Operator:= xlFilterValues
```
'Deleting visible cells only except header
```
Range("A1").CurrentRegion..Offset(1, 0).SpecialCells(xlCellTypeVisible).EntireRow.Delete
```
'For each loop including breaking the loop
```
For each i in Range()
  _Operation_
  Break For
Next i
```
'If/ else condition
```
If _condition_ then
 _Operation_
Else
End if
```
'Removing duplicates from a range
```
Range().RemoveDuplicates Columns:=_n_, Header:=xlNo
```
'Msgbox with yes/no buttons
```
Var_name = MsgBox("_QuestionText_", vbQuestion + vbYesNo + vbDefaultButton1, "_WindowName_")
```
'Get file path/directories
```
Var_name = Application.GetOpenFilename(, , "_WindowName_",,True)
```
'Copy Paste the range
```
Range().copy
Range().PasteSpecial xlPasteValues
Application.CutCopyMode = False
```
'Open an existing workbook
``` 
Workbooks.open _Path_
``` 
'Close a workbook
``` 
Workbooks(_name_).close
```
'Address of range or cell
```
Range().address
Activecell.address
```
'Column number or row number
``` 
Range().column
Range().row
```
'offsetting
```
Range().offset(_NumberOfRows_,_NumberOfColumns_)
```
'Inset a formula
``` 
ActiveCell.Formula = "=_Formula_"
Note: Text within the formula needs to have 2 double quotes i.e. ""Amount""
```
'Autofill/ Drag down
```
Range().AutoFill Destination:=Range()
```
'Toggle autofilter on/off
```
Cells.autofilter
```
'clear filtering
``` 
cells.showalldata
```
'Inserting a column or row
``` 
Selection.Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
```
'deleting a column or row
``` 
Selection.Delete Shift:=xlToLeft
```
'Input box
``` 
Var_Name = InputBox("_QuestionText_", "_WindowName_")
```
'Merging cells
``` 
Range().merge
```
'Formatting numbers as comma seperated
``` 
Selection.Style = "Comma"
```
'Alignment of text
``` 
Range().HorizontalAlignment = xlCenter
```
'putting borders
``` 
Range().Borders.LineStyle = xlContinuous
```
'Hiding gridlines
``` 
ActiveWindow.DisplayGridlines = False
```
'Advanced filter
```
Range().AdvancedFilter Action:=xlFilterInPlace, CriteriaRange:=Range(), Unique:=False
```
'Font size
```
Range().Font.Size = 16
```
'Autofit a column
``` 
Columns().EntireColumn.AutoFit
```
'Adding a hyperlink
``` 
ActiveSheet.Hyperlinks.Add Anchor:=_Selection_, Address:="_https_", TextToDisplay:="_Text_"
```
'Format specific words in a text
``` 
ActiveCell.Characters(Start:=23, Length:=28).Font.Underline = xlUnderlineStyleSingle
```
'Dynamic file path
``` 
ActiveWorkbook.SaveAs Environ("USERPROFILE") & "\Downloads\DTIT " & Format(Date, "MMMM DD YYYY") & ".xlsx"
```
'Hiding a worksheet
``` 
activesheet.visible=False
```
'Hide a column
``` 
 Columns(1).hidden=True
```
'Attaching excel file with email and writing that email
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
'Insert objects in Bulk and put them in the cell with the object name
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

'Convert xls files to xlsx in bulk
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

'Merge differnet Excel files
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

'Renaming Excel files in bulk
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
Creating a table
```
ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1").CurrentRegion, , xlYes).Name = "Table1"
```
Selecting whole table
```
Range("Table1[#All]").Select
```
Selecting a specific column
```
Range("Table1[ColumnName]").Select
```
Selecting only the table's header
```
Range("Table1[[#Headers],[ColumnName]]").Select
```
Filtering a certain column in table
```
Range("Table1[#All]").AutoFilter Field:=n, Criteria1:= "whatever"
```
Removing banded rows from the table
```
ActiveSheet.ListObjects("Table1").ShowTableStyleRowStripes = False
```
Finding values with different requirements
```
Rows(1).Find(What:="_TextORValue_", LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False, SearchDirection:=xlPrevious)
```
Removing columns based on color
```
    Workbooks(MAcro_Workbook).Sheets("Deal Summary").Activate
    For Each cell In Rows(1).Cells
        If cell.Interior.Color <> RGB(146, 208, 80) Then
            cell.EntireColumn.Delete
        End If
    Next cell
```
Adding Index Column
```
   For Each cell In Range("B2:B10000").Cells
    If Not IsEmpty(cell.Value) Then
        i = i + 1
        cell.Offset(, -1).Value = i
    End If
    Next cell
```
Unwrap text
```
    Cells.WrapText = False
```
Making Font color black
```
    Rows(1).Font.ThemeColor = xlThemeColorLight1
```
Autofit columns
```
    Cells.EntireColumn.AutoFit
```