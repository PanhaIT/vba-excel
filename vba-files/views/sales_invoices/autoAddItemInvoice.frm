VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} autoAddItemInvoice 
   Caption         =   "Add Items Invoice Automatically"
   ClientHeight    =   12015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   23115
   OleObjectBlob   =   "autoAddItemInvoice.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "autoAddItemInvoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private WithEvents m_modernListbox As clsModernListbox
Private WithEvents m_brandModernListbox As clsModernListbox

Private m_displayData As Boolean
Private m_brandDisplayData As Boolean

Private Sub iconCancel_Click()
    resetField
    Hide
End Sub

Private Sub Cancel_Click()
    resetField
    Hide
End Sub

Private Sub reset_Click()
   resetField
End Sub

Private Sub iconReset_Click()
   resetField
End Sub

Private Sub iconSave_Click()
    saveAutoInvoice
End Sub

Private Sub save_Click()
    saveAutoInvoice
End Sub

Private Sub resetField()
    total_amount.Value = ""
    invoice_date.Value = ""
    invoice_price_type.Value = ""
    branch.Value = ""
    warehouse.Value = ""
    location.Value = ""
End Sub

' LISTBOX EVENT
' Event when item select in the clsModernListbox
Private Sub m_modernListBox_ItemSelected(dataRow As Long)
    ' m_displayData = True
    ' If m_displayData = False Then Exit Sub
    
    ' Dim form As New formEdit
    ' Dim arr As Variant

    ' arr = m_modernListbox.GetRow(dataRow)
    ' Dim pgroupId As Integer
    ' pgroupId = CInt(MID(arrayRowToString(arr, 1), 1, 3))
    
    ' Call form.Fill(arr)
    ' form.show
End Sub

Private Sub m_brandModernListbox_ItemSelected(dataRow As Long)
    ' m_brandDisplayData = True
    ' If m_brandDisplayData = False Then Exit Sub
    
    ' Dim form As New formEdit
    ' Dim arr As Variant
    ' arr = m_brandModernListbox.GetRow(dataRow)
    ' Dim brandId As Integer
    ' brandId = CInt(MID(arrayRowToString(arr, 1), 1, 3))
    ' MsgBox "dataRow=" & dataRow & "=>arrayRowToString= " & arrayRowToString(arr, 1) & ",brandId = " & brandId
    ' Call form.Fill(arr)
    ' form.show
End Sub

Private Sub UserForm_Activate()

End Sub

Private Sub UserForm_Initialize()
    TxtColor forecolor:="#43545F", _
        EnterColor:="#005ea2", _
        TitleColor:="#ababab", _
        AlertColor:="#f72111", _
        SuccessColor:="#22ab2b"
  ' tbox.clasBox Me, "Border"
    cBtn.classButton Me

    'Define workbook, worksheet variable
    Dim activeWorkbook As Workbook
    Dim ws_lg, ws_setting, ws_loc, ws_branch, ws_pgroup, ws_brand, ws_add_invoice As Worksheet
    Dim rngPgroupProduct As Range

    'Define range variables
    Dim rngPriceTypeList, rngPriceTypeOption, rngBranch, rngLocationGroup, rngLocation, rngPGroup, rngBrand As Range

    'Define loop variable
    Dim i As Integer
 
    Set activeWorkbook = Workbooks("index.xlsm")
    Set ws_loc = activeWorkbook.Sheets("Location")
    Set ws_lg = activeWorkbook.Sheets("LocationGroup")
    Set ws_branch = activeWorkbook.Sheets("Branch")
    Set ws_setting = activeWorkbook.Sheets("Setting")
    Set ws_pgroup = activeWorkbook.Sheets("ProductGroup")
    Set ws_brand = activeWorkbook.Sheets("Brand")
    Set ws_add_invoice = activeWorkbook.Sheets("AddInvoice")

    Me.invoice_date = ws_add_invoice.Range("invoice_date").Value
    Me.total_amount.SetFocus

    Set rngPgroupProduct = ws_pgroup.Range("M8:M" & ws_pgroup.Cells(Rows.Count, "M").end(xlUp).row - 1)

    'Add Dropdown Invoice Price Type
    Me.invoice_price_type.Clear
    Set rngPriceTypeOption = ws_setting.Range("price_type_option") ' Adjust the range as needed
    For i = 1 To rngPriceTypeOption.Rows.Count
        If rngPriceTypeOption.Cells(i) <> "" Then
            Me.invoice_price_type.AddItem rngPriceTypeOption(i)
        End If
    Next i
    Me.invoice_price_type = rngPriceTypeOption.Cells(2) ' Add the first item again at the end

    'Add Dropdown Branch
    Me.branch.Clear
    Set rngBranch = ws_branch.Range("AG7:AG" & ws_branch.Cells(Rows.Count, "C").end(xlUp).row)
    For i = 1 To rngBranch.Rows.Count
        If rngBranch.Cells(i) <> "" Then
            Me.branch.AddItem rngBranch(i)
        End If
    Next i
    Me.branch = rngBranch.Cells(1) ' Add the first item again at the end

    'Add Dropdown Warehouse
    Me.warehouse.Clear
    Set rngLocationGroup = ws_lg.Range("L8:L" & ws_lg.Cells(Rows.Count, "C").end(xlUp).row)
    For i = 1 To rngLocationGroup.Rows.Count
        If rngLocationGroup.Cells(i) <> "" Then
            Me.warehouse.AddItem rngLocationGroup(i)
        End If
    Next i
    Me.warehouse = rngLocationGroup.Cells(1) ' Add the first item again at the end

    'Add Dropdown Location
    Me.location.Clear
    Set rngLocation = ws_loc.Range("O8:O" & ws_loc.Cells(Rows.Count, "C").end(xlUp).row)
    For i = 1 To rngLocation.Rows.Count
        If rngLocation.Cells(i) <> "" Then
            Me.location.AddItem rngLocation(i)
        End If
    Next i
    Me.location = rngLocation.Cells(1) ' Add the first item again at the end

    'product brand
    Set rngBrand = ws_brand.Range("J8:J" & ws_brand.Cells(Rows.Count, "C").end(xlUp).row)

    ' OptionMulti.Value = True
    ' CheckBoxHover.Value = True
    ' checkboxScrollbars.Value = False
    ' checkboxSelectOn.Value = True
    pgroupBoxRecords.Value = 12
    brandBoxRecords.Value = 12
    ' checkboxAutoHeight.Value = True
    ' CheckBoxAutoWidth.Value = True

    Set m_modernListbox = Instantiate_clsModernListbox
    Set m_modernListbox.parentFrame = pgroupListboxFrame

    With m_modernListbox
        .HoverOn = True 'CheckBoxHover.Value
        .multiSelect = fmMultiSelectExtended 'IIf(OptionSingle, fmMultiSelectSingle, fmMultiSelectExtended)
        ' .columnWidths = "150;150;90;100;90;90;100"
        .columnWidths = "300"
        .ScrollBars = fmScrollBarsNone 'IIf(checkboxScrollbars.Value = True, fmScrollBarsBoth, fmScrollBarsNone)
        .recordsPerPage = pgroupBoxRecords.Value
        ' .AutomaticHeight = checkboxAutoHeight.Value
        ' .AutomaticWidth = CheckBoxAutoWidth.Value
        ' .HeaderFieldsFromString = Sheets("Movies").Range("A1").Value & ";" & Sheets("Movies").Range("B1").Value & ";" & Sheets("Movies").Range("C1").Value & ";" & Sheets("Movies").Range("D1").Value & ";" & Sheets("Movies").Range("E1").Value & ";" & Sheets("Movies").Range("F1").Value & ";" & Sheets("Movies").Range("G1").Value & ";" & Sheets("Movies").Range("H1").Value
        .HeaderFieldsFromString = ws_pgroup.Range("M7").Value
        .List = rngPgroupProduct.Value
    End With

    Set m_brandModernListbox = Instantiate_clsModernListbox
    Set m_brandModernListbox.parentFrame = brandListboxFrame

    With m_brandModernListbox
        .HoverOn = True 'CheckBoxHover.Value
        .multiSelect = fmMultiSelectExtended 'IIf(OptionSingle, fmMultiSelectSingle, fmMultiSelectExtended)
        ' .columnWidths = "150;150;90;100;90;90;100"
        .columnWidths = "300"
        .ScrollBars = fmScrollBarsNone 'IIf(checkboxScrollbars.Value = True, fmScrollBarsBoth, fmScrollBarsNone)
        .recordsPerPage = brandBoxRecords.Value
        ' .AutomaticHeight = checkboxAutoHeight.Value
        ' .AutomaticWidth = CheckBoxAutoWidth.Value
        ' .HeaderFieldsFromString = Sheets("Movies").Range("A1").Value & ";" & Sheets("Movies").Range("B1").Value & ";" & Sheets("Movies").Range("C1").Value & ";" & Sheets("Movies").Range("D1").Value & ";" & Sheets("Movies").Range("E1").Value & ";" & Sheets("Movies").Range("F1").Value & ";" & Sheets("Movies").Range("G1").Value & ";" & Sheets("Movies").Range("H1").Value
         .HeaderFieldsFromString = ws_brand.Range("J7").Value
        Dim rgBrand As Range: Set rgBrand = rngBrand
        .List = rgBrand.Value
    End With
End Sub

' set the number of records displayed on a page
Private Sub pgroupBoxRecords_Change()
    ' MsgBox "pgroupBoxRecords =" & pgroupBoxRecords.Value
    ' If Len(Trim(pgroupBoxRecords.Value)) = 0 Then Exit Sub
    ' m_modernListbox.recordsPerPage = Trim(pgroupBoxRecords.Value)
End Sub

Private Sub brandBoxRecords_Change()
    ' If Len(Trim(brandBoxRecords.Value)) = 0 Then Exit Sub
    ' m_brandModernListbox.recordsPerPage = Trim(brandBoxRecords.Value)
End Sub

Private Sub Frame1_Exit(ByVal cancel As MSForms.ReturnBoolean)
    If Not m_modernListbox Is Nothing Then
        Call m_modernListbox.ClearHover
    End If
End Sub

Private Sub Frame1_MouseMove(ByVal button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_modernListbox Is Nothing Then
        Call m_modernListbox.ClearHover
    End If
End Sub

Private Sub Frame2_Exit(ByVal cancel As MSForms.ReturnBoolean)
    If Not m_brandModernListbox Is Nothing Then
        Call m_brandModernListbox.ClearHover
    End If
End Sub

Private Sub Frame2_MouseMove(ByVal button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not m_brandModernListbox Is Nothing Then
        Call m_brandModernListbox.ClearHover
    End If
End Sub

' PROPERTIES OF THE USERFORM
' Returns the
Public Function getSelectedItems() As Variant
    getSelectedItems = m_modernListbox.selectedItems  'get selected rows data, then copy to output sheet, it run when close userform
End Function

Public Function getSelectedItem() As Variant
    getSelectedItem = m_modernListbox.SelectedItem
End Function

Public Function getSelectedItemsBrands() As Variant
    getSelectedItemsBrands = m_brandModernListbox.selectedItems
End Function

Public Function getSelectedItemBrand() As Variant
    getSelectedItemBrand = m_brandModernListbox.SelectedItem
End Function

' Prevents the UserForm from being unloaded when X is clicked.
' This is so we can access the selections after
Private Sub UserForm_QueryClose(cancel As Integer, CloseMode As Integer)

    ' Prevent the form being unloaded
    If CloseMode = vbFormControlMenu Then cancel = True
    ' Hide the Userform and set cancelled to true
    Hide

End Sub

Private Sub saveAutoInvoice()
    Dim activeWorkbook As Workbook
    Dim ws_invoice As Worksheet
    Dim targetAmount As Variant ' Must be Variant to hold a Decimal subtype
    Dim priceType, location, locationGroup, branch, invoiceNote As String
    Dim selectedPgroup As Variant
    Dim invoiceDate As Date

    Set activeWorkbook = Workbooks("index.xlsm")

    If IsNumeric(Me.total_amount.Value) Then
        targetAmount = CDec(Me.total_amount.Value)
    Else
        MsgBox "Please enter a valid number.", vbExclamation
    End If

    With Me 'Me=autoAddItemInvoice
        priceType       = .invoice_price_type
        invoiceDate     = .invoice_date
        branch          = .branch
        location        = .location
        locationGroup   = .warehouse
        invoiceNote     = .invoice_note
    End With

    ' debug.print "targetAmount=" & targetAmount & ", priceType=" & priceType & ", invoiceDate=" & invoiceDate & ", invoiceNote=" & invoiceNote & ", branch=" & branch & ", location=" & location & ", locationGroup=" & locationGroup

    ' activeWorkbook.Sheets("Output").Range("A1").CurrentRegion.Offset(1).ClearContents 'Reset data list box selected before to empty
    selectedPgroup = Me.getSelectedItems() 'get selected product group
    ' If IsEmpty(selectedPgroup) <> True Then Call ArrayToRange(selectedPgroup, activeWorkbook.Sheets("Output").Range("A2")) 'Retrieve the array of selected items, then write selected items to the worksheet
    Call addItemsInvoice(targetAmount, CStr(priceType), CStr(branch), selectedPgroup, CStr(location), CStr(locationGroup), activeWorkbook)

    resetField
    Hide
End Sub
    
' 1.id
' 2.Photo
' 3.Photo Path
' 4.SKU
' 5.Barcode
' 6.Product Name
' 7.Product Name Other
' 8.Unit
' 9.Product Group
' 10.Brand
' 11.Spec
' 12.Description
' 13.Reorder Level
' 14.Unit Cost
' 15.Unit Price
' 16.Small Qty
' 17.UoM ID
' 18.Small Unit Value
' 19.Ending Stock
' 20.Is Lots Number
' 21.Is Expired Date
' 22.Is Warranty
' 23.type
' 24.Status
' 25.Product Option

Function GetColNumByHeader(headerName As String, Optional ws As Worksheet) As Long
    Dim foundCell As Range
    
    If ws Is Nothing Then Set ws = ActiveSheet
    
    Set foundCell = ws.Rows(1).Find(What:=headerName, LookIn:=xlValues, LookAt:=xlWhole)
    
    If Not foundCell Is Nothing Then
        GetColNumByHeader = foundCell.Column
    Else
        GetColNumByHeader = 0 ' Returns 0 if header is not found
    End If
End Function

Private Function addItemsInvoice(targetAmount As Variant, _
                                    priceType AS String, _
                                    branch As String, _
                                    selectedPgroup As Variant, _
                                    location AS String, _
                                    locationGroup As String, _
                                    activeWorkbook As Workbook)

    Dim wsInv As Worksheet, wsProd As Worksheet
    Dim remainAmount As Variant
    Dim priceTypeId As Long,branchId As Long,LocationId As Long,locationGroupId As Long,arrPgroupCount As Long
    Dim lastProdRow As Long, i As Long, invRow As Long,j As Long
    Dim existItem As Collection
    Dim arrPgroupName As Collection
    Dim itemData As Variant, item As Variant
    Dim rngProduct As Range

    Set wsInv    = activeWorkbook.Sheets("AddInvoice")
    Set wsProd   = activeWorkbook.Sheets("ProductList")

    lastProdRow = wsProd.Cells(wsProd.Rows.Count, "C").End(xlUp).Row

    Set rngProduct = wsProd.Range("C8:AA" & lastProdRow)
    
    ' 1. Read Inputs from Invoice Sheet
    priceTypeId     = CLng(MID(priceType,1,2))
    arrPgroupCount  = UBound(selectedPgroup, 1) - LBound(selectedPgroup, 1) + 1

    If targetAmount <= 0 Or arrPgroupCount <= 0 Then
        MsgBox "Please enter a valid Target Amount and Product Group(s).", vbExclamation
        Exit Function
    End If
    
    ' 2. Filter Matching Products into a Collection
    Set existItem = New Collection
    Set arrPgroupName = New Collection
  
    For j = 1 To arrPgroupCount
        arrPgroupName.Add selectedPgroup(j, 2)
    Next j

    For i = 8 To lastProdRow
        If (rngProduct.Cells(i, 25).Value <> "") Then
            Dim pgroupProd As String, productName As String,productId As String, productSku As String,productUom As String,productOption As String
            Dim unitPrice As Double

            
            productId   = rngProduct.Cells(i, 1).Value
            productSku  = rngProduct.Cells(i, 4).Value
            productName = rngProduct.Cells(i, 6).Value
            productUom  = rngProduct.Cells(i, 8).Value
            pgroupProd  = rngProduct.Cells(i, 9).Value
            unitPrice   = rngProduct.Cells(i, 15).Value
            productOption = rngProduct.Cells(i, 25).Value
            
            If targetAmount > 0 And IsInArray(pgroupProd, arrPgroupName) Then
                ' Store: Array(Product Id, Product Sku, Product Name, UOM, Unit Price)
                ' debug.print "productId=" & productId & ", productSku=" & productSku & ", productName=" & productName & ", productUom=" & productUom & ", unitPrice=" & unitPrice & ", productOption=" & productOption & ", pgroupProd=" & pgroupProd

                existItem.Add Array(productId,productSku,productName,productUom,unitPrice,productOption)
            End If
        End If
    Next i
    
    If existItem.Count = 0 Then
        MsgBox "No products found matching the selected groups and price type.", vbExclamation
        Exit Function
    Else 
        debug.print "existItem.Count=" & existItem.Count
    End If
    
'    Dim arrRowItem As Variant
'    Dim arrColItemCount As Long

'     For i = 1 To existItem.Count 'loop row product list that match the selected groups and price type
'         arrRowItem      = existItem(i)
'         arrColItemCount = UBound(arrRowItem) - LBound(arrRowItem) + 1

'         For j = LBound(arrRowItem) To UBound(arrRowItem) 'loop through columns in the row
'             Debug.Print arrRowItem(i)
'         Next j
'     Next i


    ' 3. Clear Previous Invoice Rows (Row 8 to 100)
    ' wsInv.Range("A8:E100").ClearContents
    
    ' 4. Randomly Populate Rows up to Target Amount


    Dim columnNum As Long
    Dim foundCell As Range
    Set foundCell =  wsInv.Rows(6).Find(What:="BD", LookIn:=xlValues, LookAt:=xlWhole)
    If Not foundCell Is Nothing Then columnNum = foundCell.Column

    ' BD.No.
    ' BE.Barcode
    ' BF.Item Description/Service
    ' BG.Qty
    ' BH.Uom
    ' BI.Unit Price
    ' BJ.Total Price

    Randomize
    remainAmount = targetAmount
    invRow = 8 'BD8
    Dim attempts As Integer: attempts = 0

    For i = 1 To existItem.Count
        attempts = attempts + 1
        For j = LBound(existItem(i)) To UBound(existItem(i))
            Debug.Print existItem(i)(j)
            wsInv.Cells(invRow, j + columnNum).Value = attempts    ' NO
            wsInv.Cells(invRow, j + columnNum).Value = existItem(i)(1)  ' Barcode
            wsInv.Cells(invRow, j + columnNum).Value = existItem(i)(2) ' Product Name
            wsInv.Cells(invRow, j + columnNum).Value = existItem(i)(3)   ' Qty
            wsInv.Cells(invRow, j + columnNum).Value = existItem(i)(4)   ' Uom
            wsInv.Cells(invRow, j + columnNum).Value = existItem(i)(5)   ' Unit Price
            wsInv.Cells(invRow, j + columnNum).Value = existItem(i)(6)   ' product option
        Next j
        Debug.Print "**************************"
    Next i

    ' Do While remainAmount > 0 And attempts <= 13 And existItem.Count > 0
    '     attempts = attempts + 1
        
    '     ' Pick a random valid product
    '     Dim randIdx As Long
    '     randIdx = Int((existItem.Count * Rnd) + 1)
    '     itemData = existItem(randIdx)
        
    '     Dim itemPrice As Double: itemPrice = itemData(2)
        
    '     ' Check if at least 1 unit fits in the remaining budget
    '     If itemPrice <= remainAmount Then
    '         Dim maxQty As Long, chosenQty As Long, lineTotal As Double
    '         maxQty = Int(remainAmount / itemPrice)
            
    '         ' Pick a random quantity (capped at 5 for variety, or maxQty if smaller)
    '         If maxQty > 5 Then
    '             chosenQty = Int((5 * Rnd) + 1)
    '         Else
    '             chosenQty = Int((maxQty * Rnd) + 1)
    '         End If
            
    '         lineTotal = chosenQty * itemPrice
            
    '         ' Write to Invoice Row
    '         wsInv.Cells(invRow, "BD").Value = attempts    ' NO
    '         wsInv.Cells(invRow, "BE").Value =    ' Barcode
    '         wsInv.Cells(invRow, "BF").Value = itemData(1) ' Product Name
    '         wsInv.Cells(invRow, "BG").Value = chosenQty   ' Qty
    '         wsInv.Cells(invRow, "BH").Value = ""   ' Uom
    '         wsInv.Cells(invRow, "BI").Value = itemPrice   ' Unit Price
    '         wsInv.Cells(invRow, "BJ").Value = lineTotal   ' Total Price
            
    '         remainAmount = Round(remainAmount - lineTotal, 2)
    '         invRow = invRow + 1
            
    '         ' Remove item from pool so the same product isn't duplicated on separate rows
    '         existItem.Remove randIdx
    '     End If
    ' Loop
    
    ' MsgBox "Invoice populated! Remaining unallocated amount: " & Format(remainAmount, "0.00"), vbInformation
End Function
