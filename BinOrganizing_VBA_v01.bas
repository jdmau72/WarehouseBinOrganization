Attribute VB_Name = "Module1"
Sub OrganizeBins()
Attribute OrganizeBins.VB_Description = "testing macros"
Attribute OrganizeBins.VB_ProcData.VB_Invoke_Func = "j\n14"
'
' OrganizeBins Macro
' OrganizeBins macros
'
' Keyboard Shortcut: Ctrl+j
'

    ' first try to get the actual number of product lines
    numProductLines = Sheets("ItemLists").UsedRange.Columns.Count
    
    Sheets("ItemLists").Select
    
    Dim productLine As String
    Dim numProductsInLine As Integer
    
    'initialize the rack sheet if it doesn't already exist
    ' Check if worksheet already exists
        On Error Resume Next
        mySheetNameTest = Worksheets("Racks").name
        If Err.Number = 0 Then
            ' IT DOES EXIST
        Else
            Err.Clear
            ' IT DOESNT EXIST, can create it!
            Worksheets.Add.name = "Racks"
            MsgBox "Initializing rack sheet..."
        End If
    
    

    ' for each product line, create/update it's individual sheet
    For i = 1 To numProductLines
        ' gets the product line "name"/prefix, which is used for the sheet name as well
        productLine = Cells(1, i).Value
        
        ' Check if worksheet already exists
        On Error Resume Next
        mySheetNameTest = Worksheets(productLine).name
        If Err.Number = 0 Then
            ' IT DOES EXIST
        Else
            Err.Clear
            ' IT DOESNT EXIST, can create it!
            Worksheets.Add.name = productLine
        End If
        
        ' now for each product line, accesses that sheet, formatting it and updating the function
        ' first unlock the sheet
        Sheets(productLine).Unprotect Password = "JDM"
        
        ' formats the rack sheet for that product line
        FormatRackSheet (productLine)

        ' get the number of items in the product line
        numProductsInLine = Sheets("ItemLists_Formatted").Cells(Rows.Count, i).End(xlUp).Row
        
        ' builds a string of the column range
        productColumnString = GetColumnLetter(i) & "2:" & GetColumnLetter(i) & numProductsInLine
        
        ' selects the starting cell of product line's sheet and adds the formula to populate the rest
        Sheets(productLine).Range("A1").Formula2 = "=LET(" & Chr(10) & "   orig, WRAPROWS(ItemLists_Formatted!" & productColumnString & ",5,"""")," & Chr(10) & "   onr, ROWS(orig)," & Chr(10) & "   onc, COLUMNS(orig)," & Chr(10) & "   resr, 12," & Chr(10) & "   resc,onc*ROUNDUP(onr/resr,0)," & Chr(10) & "   MAKEARRAY(" & Chr(10) & "     resr,resc," & Chr(10) & "     LAMBDA(r,c," & Chr(10) & "       IF(" & Chr(10) & "         r+resr*INT((c-1)/onc)<=onr," & Chr(10) & "         INDEX(orig,r+resr*INT((c-1)/onc),1+MOD(c-1,onc))," & Chr(10) & "         """"" & Chr(10) & "       )" & Chr(10) & "     )" & Chr(10) & "   )" & Chr(10) & " )"
           
        ' relocks the sheet so user's can't make direct changes
        Sheets(productLine).Protect Password = "JDM"
        
        
        
        ' now update the AllRacks sheet with that product line ---------------------
        Sheets("Racks").Unprotect Password = "JDM"
        FormatRackSheet ("Racks")
        Sheets("Racks").Range("A" & CStr(((i - 1) * 12) + 1)).Formula2 = "=LET(" & Chr(10) & "   orig, WRAPROWS(ItemLists_Formatted!" & productColumnString & ",5,"""")," & Chr(10) & "   onr, ROWS(orig)," & Chr(10) & "   onc, COLUMNS(orig)," & Chr(10) & "   resr, 12," & Chr(10) & "   resc,onc*ROUNDUP(onr/resr,0)," & Chr(10) & "   MAKEARRAY(" & Chr(10) & "     resr,resc," & Chr(10) & "     LAMBDA(r,c," & Chr(10) & "       IF(" & Chr(10) & "         r+resr*INT((c-1)/onc)<=onr," & Chr(10) & "         INDEX(orig,r+resr*INT((c-1)/onc),1+MOD(c-1,onc))," & Chr(10) & "         """"" & Chr(10) & "       )" & Chr(10) & "     )" & Chr(10) & "   )" & Chr(10) & " )"
        Sheets("Racks").Protect Password = "JDM"
        
        
        Sheets("ItemLists").Select  ' has to reselect the ItemLists sheet
        
    Next i
    
End Sub

Function GetColumnLetter(colIndex) As String
    GetColumnLetter = Split(Cells(1, colIndex).Address, "$")(1)
End Function

Function GetLengthOfColumn(col, sheetName As String) As Integer
    GetLengthOfColumn = Sheets(sheetName).Cells(Rows.Count, col).End(xlUp).Row
End Function


Sub FormatRackSheet(productLine As String)
'
' FormatRackSheet Macro
'
' Keyboard Shortcut: Ctrl+k
'
    Sheets(productLine).Select
    Cells.Select
    
    ' set the column width and heights
    Selection.ColumnWidth = 21
    Selection.RowHeight = 40
    
    With Sheets(productLine).Cells
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    
    ' change the window's view to page view
    
    
    ' setup the page properly
    With Sheets(productLine).PageSetup
        .Orientation = xlLandscape
        .Order = xlOverThenDown
    End With
    
    Rows(1).Interior.Color = RGB(99, 99, 99)
    
    
End Sub


' called whenever an item in the item list is updated
' need to change to just update the item changed instead of ALL of them
'Sub UpdateFormattedItemLists()
'    numProductLines = Sheets("ItemLists").UsedRange.Columns.Count
'    Set ItemListsWS = Sheets("ItemLists")
'    Dim productLine As String
'    Dim numProductsInLine As Integer
'    For i = 1 To numProductLines
'        ' get the product line name
'        productLine = ItemListsWS.Cells(1, i).Value
'        ' get the number of items in the product line
'        numProductsInLine = GetLengthOfColumn(i, "ItemLists")
'
'        ' selects the starting cell of product line's sheet
'        productColumnString = GetColumnLetter(i) & "2:" & GetColumnLetter(i) & numProductsInLine
'        'MsgBox productColumnString
'
'        formulaString = "=REDUCE(" & Chr(34) & productLine & Chr(34) & ", ItemLists!" & productColumnString & ", LAMBDA(a,b, IF( OR(ROW(b)-1=1, MOD(ROW(b)-1, 10)=1), VSTACK(a,"""","""","""","""","""",b), VSTACK(a,b))))"
'        'MsgBox formulaString
'
'        temp = GetColumnLetter(i) & "1"
'        'Sheets("ItemLists").Range("A2").Formula2 = "=0"
'        Sheets("ItemLists_Formatted").Range(temp).Formula2 = formulaString
'
'        'MsgBox productLine & "length updated!"
'    Next i
'
'End Sub

Sub UpdateFormattedItemLists(col)
    
    Dim productLine As String
    Dim numProductsInLine As Integer
    
    Set ItemListsWS = Sheets("ItemLists")

    ' get the product line name
    'productLine = ItemListsWS.Cells(1, col).Value
    productLine = Sheets("ItemLists_Formatted").Cells(1, col).Value
    
    
    ' first check if the product line doesn't yet exist
    ' if not, create product sheet
    ' Check if worksheet already exists
    On Error Resume Next
    mySheetNameTest = Worksheets(productLine).name
    If Err.Number = 0 Then
        ' IT DOES EXIST
    Else
        Err.Clear
        ' IT DOESNT EXIST, can create it!
        Worksheets.Add.name = productLine
    End If
    
    
    
    
    
    
    

    ' get the number of items in the product line
    numProductsInLine = GetLengthOfColumn(col, "ItemLists")
    
    ' selects the starting cell of product line's sheet
    productColumnString = col & "2:" & col & numProductsInLine
    
    ' unlock the ItemLists_Formatted, product line, and Racks sheet
    Sheets("ItemLists_Formatted").Unprotect Password = "JDM"
    Sheets(productLine).Unprotect Password = "JDM"
    Sheets("Racks").Unprotect Password = "JDM"
    
    ' updates the formula with the new range
    formulaString = "=REDUCE(" & Chr(34) & productLine & Chr(34) & ", ItemLists!" & productColumnString & ", LAMBDA(a,b, IF( OR(ROW(b)-1=1, MOD(ROW(b)-1, 10)=1), VSTACK(a,"""","""","""","""","""",b), VSTACK(a,b))))"
    Sheets("ItemLists_Formatted").Range(col & "1").Formula2 = formulaString
    
    
    ' update the rack sheet ----------------------------------------------
    ' get the number of items in the product line
    colLength = GetLengthOfColumn(col, "ItemLists_Formatted")
    productColumnString = col & "2:" & col & colLength
    
    ' update the product line rack sheet
    Sheets(productLine).Range("A1").Formula2 = "=LET(" & Chr(10) & "   orig, WRAPROWS(ItemLists_Formatted!" & productColumnString & ",5,"""")," & Chr(10) & "   onr, ROWS(orig)," & Chr(10) & "   onc, COLUMNS(orig)," & Chr(10) & "   resr, 12," & Chr(10) & "   resc,onc*ROUNDUP(onr/resr,0)," & Chr(10) & "   MAKEARRAY(" & Chr(10) & "     resr,resc," & Chr(10) & "     LAMBDA(r,c," & Chr(10) & "       IF(" & Chr(10) & "         r+resr*INT((c-1)/onc)<=onr," & Chr(10) & "         INDEX(orig,r+resr*INT((c-1)/onc),1+MOD(c-1,onc))," & Chr(10) & "         """"" & Chr(10) & "       )" & Chr(10) & "     )" & Chr(10) & "   )" & Chr(10) & " )"
    
    
    ' updates the general racks sheet --------------------------------------
    
    'MsgBox productLine & " updated!"

    ' relocks all those sheets
    'Sheets("ItemLists_Formatted").Protect Password = "JDM"
    'Sheets(productLine).Protect Password = "JDM"
    'Sheets("Racks").Protect Password = "JDM"


End Sub

Sub AddProductLine(productLine As String, col)

    ' first get the name of the product line from the user
    newProductLine = InputBox("Enter the new product line:", "Product Line")
    
    ' create the sheet if it doesn't exist already
    CreateNamedSheet (newProductLine)
    
    ' update sheet format
    FormatRackSheet (newProductLine)

    ' add the blank column to the formatted sheet in the same location
    ' if col currently has a product line, add new column
    If Not IsEmpty(Sheets("ItemLists_Formatted").Cells(1, col).Value) Then
        Sheets("ItemLists_Formatted").Columns(col).Insert Shift:=xlToRight
    End If

    ' change the header in ItemLists, which will call the update product line function
    Sheets("ItemLists").Cells(1, col).Value = newProductLine
    
    ' set the formula in the formatted sheet
    ' WILL BE REDUNDANT ONCE UPDATE PRODUCT LINE IS DONE
    productColumnString = col & "2:" & col & "2"
    formulaString = "=REDUCE(" & Chr(34) & newProductLine & Chr(34) & ", ItemLists!" & productColumnString & ", LAMBDA(a,b, IF( OR(ROW(b)-1=1, MOD(ROW(b)-1, 10)=1), VSTACK(a,"""","""","""","""","""",b), VSTACK(a,b))))"
    Sheets("ItemLists_Formatted").Range(col & "1").Formula2 = formulaString

End Sub



' TODO ---------------------------------
Sub UpdateProductLine()



End Sub



' generic function for creating a new sheet and checking if it already exists
' if it already exists, this won't do anything
Sub CreateNamedSheet(name As String)

    ' Check if worksheet already exists
    On Error Resume Next
    mySheetNameTest = Worksheets(name).name
    If Err.Number = 0 Then
        ' IT DOES EXIST
    Else
        Err.Clear
        ' IT DOESNT EXIST, can create it!
        Worksheets.Add.name = name
    End If
    
End Sub
