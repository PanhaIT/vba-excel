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
    ' Me.branch.Clear
    ' Set rngBranch = ws_branch.Range("AG7:AG" & ws_branch.Cells(Rows.Count, "C").end(xlUp).row)
    ' For i = 1 To rngBranch.Rows.Count
    '     If rngBranch.Cells(i) <> "" Then
    '         Me.branch.AddItem rngBranch(i)
    '     End If
    ' Next i
    ' Me.branch = rngBranch.Cells(1) ' Add the first item again at the end

    'Add Dropdown Warehouse
    ' Me.warehouse.Clear
    ' Set rngLocationGroup = ws_lg.Range("L8:L" & ws_lg.Cells(Rows.Count, "C").end(xlUp).row)
    ' For i = 1 To rngLocationGroup.Rows.Count
    '     If rngLocationGroup.Cells(i) <> "" Then
    '         Me.warehouse.AddItem rngLocationGroup(i)
    '     End If
    ' Next i
    ' Me.warehouse = rngLocationGroup.Cells(1) ' Add the first item again at the end

    'Add Dropdown Location
    ' Me.location.Clear
    ' Set rngLocation = ws_loc.Range("O8:O" & ws_loc.Cells(Rows.Count, "C").end(xlUp).row)
    ' For i = 1 To rngLocation.Rows.Count
    '     If rngLocation.Cells(i) <> "" Then
    '         Me.location.AddItem rngLocation(i)
    '     End If
    ' Next i
    ' Me.location = rngLocation.Cells(1) ' Add the first item again at the end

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
        ' invoiceDate     = .invoice_date
        ' branch          = .branch
        ' location        = .location
        ' locationGroup   = .warehouse
        invoiceNote     = .invoice_note
    End With

    ' debug.print "targetAmount=" & targetAmount & ", priceType=" & priceType & ", invoiceDate=" & invoiceDate & ", invoiceNote=" & invoiceNote & ", branch=" & branch & ", location=" & location & ", locationGroup=" & locationGroup

    ' activeWorkbook.Sheets("Output").Range("A1").CurrentRegion.Offset(1).ClearContents 'Reset data list box selected before to empty
    selectedPgroup = Me.getSelectedItems() 'get selected product group
    ' If IsEmpty(selectedPgroup) <> True Then Call ArrayToRange(selectedPgroup, activeWorkbook.Sheets("Output").Range("A2")) 'Retrieve the array of selected items, then write selected items to the worksheet
    Call addItemsInvoice(targetAmount, CStr(priceType), selectedPgroup, activeWorkbook)

    resetField
    Hide
End Sub
    
' 1.id,2.Photo,3.Photo Path,4.SKU,5.Barcode,6.Product Name,7.Product Name Other,8.Unit,9.Product Group,10.Brand,11.Spec,12.Description,13.Reorder Level,14.Unit Cost,15.Unit Price,16.Small Qty,17.UoM ID,18.Small Unit Value,19.Ending Stock,20.Is Lots Number,21.Is Expired Date,22.Is Warranty,23.type,24.Status,25.Product Option
Private Function addItemsInvoice(targetAmount As Variant,priceType AS String,selectedPgroup As Variant,activeWorkbook As Workbook)
    Dim wsInv As Worksheet, wsProd As Worksheet
    Dim remainAmount As Variant
    Dim priceTypeId As Long,arrPgroupCount As Long
    Dim i As Long, invRow As Long,j As Long,randIdx As Long
    Dim existItem As Collection
    Dim arrPgroupName As Collection
    Dim rngProduct As Range
    Dim pgroupProd As String

    Set wsInv       = activeWorkbook.Sheets("AddInvoice")
    Set wsProd      = activeWorkbook.Sheets("ProductList")
    Set rngProduct  = wsProd.Range("C8:AA" & wsProd.Cells(wsProd.Rows.Count, "C").End(xlUp).Row)
    
    ' 1. Read Inputs from Invoice Sheet
    priceTypeId     = CLng(MID(priceType,1,2))
    arrPgroupCount  = UBound(selectedPgroup, 1) - LBound(selectedPgroup, 1) + 1

    If targetAmount <= 0 Or arrPgroupCount <= 0 Then
        MsgBox "Please enter a valid Target Amount and Product Group(s).", vbExclamation
        Exit Function
    End If
    
    ' 2. Filter Matching Products into a Collection
    Set existItem       = New Collection
    Set arrPgroupName   = New Collection
  
    For j = 1 To arrPgroupCount
        arrPgroupName.Add selectedPgroup(j, 2)
    Next j

    ' Dim productName As String,productId As String, productSku As String,productUom As String,productOption As String, unitPrice As Double
    ' productId       = rngProduct.Cells(i, 1).Value
    ' productSku      = rngProduct.Cells(i, 4).Value
    ' productName     = rngProduct.Cells(i, 6).Value
    ' productUom      = rngProduct.Cells(i, 8).Value
    ' pgroupProd      = rngProduct.Cells(i, 9).Value
    ' unitPrice       = rngProduct.Cells(i, 15).Value
    ' productOption   = rngProduct.Cells(i, 25).Value
    For i = 8 To wsProd.Cells(wsProd.Rows.Count, "C").End(xlUp).Row
        If (rngProduct.Cells(i, 25).Value <> "") Then
            If targetAmount > 0 And IsInArray(rngProduct.Cells(i, 9).Value, arrPgroupName) Then
                existItem.Add Array(rngProduct.Cells(i, 1).Value,rngProduct.Cells(i, 4).Value,rngProduct.Cells(i, 6).Value,rngProduct.Cells(i, 8).Value,rngProduct.Cells(i, 15).Value,rngProduct.Cells(i, 25).Value)
            End If
        End If
    Next i
    
    If existItem.Count = 0 Then
        MsgBox "No products found matching the selected groups and price type.", vbExclamation
        Exit Function
    Else
        debug.print "existItem.Count=" & existItem.Count
    End If

    Randomize
    Dim rngWsInv As Range
    Dim columnIndex As Long
    Set rngWsInv = wsInv.Range("BD8:BI8")
    Dim itemPrice As Double:itemPrice=0
    Dim itemData As Variant
    Dim maxQty As Long, chosenQty As Long, totalPrice As Double
    Dim attempts As Integer:attempts = 1

    remainAmount = targetAmount
    invRow       = 1

    Do While remainAmount > 0 And remainAmount > itemPrice And invRow <= existItem.Count And existItem.Count > 0 And attempts <= 14
        attempts = attempts + 1

        randIdx = Int((existItem.Count * Rnd) + 1)
        ' itemData = existItem(randIdx)
        itemData  = existItem(invRow)
        itemPrice = itemData(4) ' Unit Price

        If (itemPrice > 0 And itemPrice <= remainAmount) Then
            maxQty = Int(remainAmount / itemPrice)
            ' ' Pick a random quantity (capped at 5 for variety, or maxQty if smaller)
            chosenQty = IIF(maxQty > 5, Int((5 * Rnd) + 1), Int((maxQty * Rnd) + 1))
            totalPrice = Format(chosenQty * itemPrice, "#,##0.00")

            rngWsInv.Cells(invRow, 1).Value = itemData(1)  ' Barcode
            rngWsInv.Cells(invRow, 2).Value = itemData(2)  ' Product Name
            rngWsInv.Cells(invRow, 3).Value = chosenQty  ' Qty
            rngWsInv.Cells(invRow, 4).Value = itemData(3)  ' Uom
            rngWsInv.Cells(invRow, 5).Value = Format(itemData(4), "#,##0.00")  ' Unit Price
            rngWsInv.Cells(invRow, 6).Value = itemData(5)  ' Product Option
            rngWsInv.Cells(invRow, 7).Value = totalPrice  ' Total Price

            debug.print "invRow=" & invRow & ",maxQty=" & maxQty & ",chosenQty=" & chosenQty & ",totalPrice=" & totalPrice & ",itemPrice=" & itemPrice & ", remainAmount=" & remainAmount
            
            remainAmount = Format(Round(remainAmount - totalPrice, 2), "#,##0.00")
            existItem.Remove invRow

            debug.print "remainAmount=" & remainAmount & vbNewLine
            invRow = invRow + 1
        End If
        If existItem.Count = 0 Then Exit Do
    Loop
End Function

' Sub GenerateInvoiceItems()
'     Dim wsInv As Worksheet, wsProd As Worksheet
'     Dim targetAmt As Double, currentTotal As Double, remainingAmt As Double
'     Dim priceType As String, groupInput As String
'     Dim groupArr() As String
'     Dim lastProdRow As Long, invRow As Long
'     Dim prodList As New Collection
'     Dim i As Long, randIdx As Long, qty As Long
'     Dim itemData As Variant, unitPrice As Double, lineTotal As Double
'     Dim priceCol As Integer
'     Dim isValidGroup As Boolean, g As Variant
    
'     ' Set worksheet references
'     Set wsInv = ThisWorkbook.Sheets("Invoice")
'     Set wsProd = ThisWorkbook.Sheets("Products")
    
'     ' Read inputs from Invoice sheet
'     targetAmt = Val(wsInv.Range("B2").Value)
'     priceType = Trim(LCase(wsInv.Range("B3").Value))
'     groupInput = Trim(LCase(wsInv.Range("B4").Value))
    
'     ' Validate inputs
'     If targetAmt <= 0 Then
'         MsgBox "Please enter a valid Target Amount in B2.", vbExclamation
'         Exit Sub
'     End If
    
'     ' Determine price column based on Price Type
'     If priceType = "wholesale" Then
'         priceCol = 5 ' Column E
'     Else
'         priceCol = 4 ' Column D (Default to Retail)
'     End If
    
'     ' Split multiple product groups into an array
'     groupArr = Split(groupInput, ",")
    
'     ' Clear previous invoice rows (from row 7 downwards)
'     wsInv.Range("A7:E1000").ClearContents
    
'     ' Filter matching products from the Products sheet
'     lastProdRow = wsProd.Cells(wsProd.Rows.Count, "A").End(xlUp).Row
    
'     For i = 2 To lastProdRow
'         isValidGroup = False
'         For Each g In groupArr
'             If Trim(LCase(wsProd.Cells(i, 2).Value)) = Trim(g) Then
'                 isValidGroup = True
'                 Exit For
'             End If
'         Next g
        
'         ' Add matching product to collection if price > 0 and <= targetAmt
'         unitPrice = Val(wsProd.Cells(i, priceCol).Value)
'         If isValidGroup And unitPrice > 0 And unitPrice <= targetAmt Then
'             ' Store: Name, UOM, UnitPrice
'             prodList.Add Array(wsProd.Cells(i, 1).Value, wsProd.Cells(i, 3).Value, unitPrice)
'         End If
'     Next i
    
'     If prodList.Count = 0 Then
'         MsgBox "No matching products found within the target amount.", vbInformation
'         Exit Sub
'     End If
    
'     ' Randomly pick items and quantities until target amount is met
'     Randomize
'     invRow = 7
'     currentTotal = 0
'     Dim attempts As Integer
'     attempts = 0
    
'     Do While currentTotal < targetAmt And attempts < 500
'         attempts = attempts + 1
'         remainingAmt = targetAmt - currentTotal
        
'         ' Pick a random product from the filtered list
'         randIdx = Int((prodList.Count * Rnd) + 1)
'         itemData = prodList(randIdx)
'         unitPrice = itemData(2)
        
'         If unitPrice <= remainingAmt Then
'             ' Calculate max possible qty without exceeding remaining amount
'             Dim maxQty As Long
'             maxQty = Int(remainingAmt / unitPrice)
            
'             ' Pick a random quantity between 1 and maxQty (capped at 5 for variety)
'             If maxQty > 5 Then maxQty = 5
'             qty = Int((maxQty * Rnd) + 1)
'             lineTotal = qty * unitPrice
            
'             ' Write to Invoice sheet
'             wsInv.Cells(invRow, 1).Value = itemData(0) ' Product Name
'             wsInv.Cells(invRow, 2).Value = qty         ' Qty
'             wsInv.Cells(invRow, 3).Value = itemData(1) ' UOM
'             wsInv.Cells(invRow, 4).Value = unitPrice   ' Unit Price
'             wsInv.Cells(invRow, 5).Value = lineTotal   ' Total Price
            
'             currentTotal = currentTotal + lineTotal
'             invRow = invRow + 1
            
'             ' Remove item from pool so it isn't duplicated on a separate row
'             prodList.Remove randIdx
'             If prodList.Count = 0 Then Exit Do
'         End If
'     Loop
    
'     ' Add Grand Total row at the bottom
'     wsInv.Cells(invRow, 4).Value = "Grand Total:"
'     wsInv.Cells(invRow, 4).Font.Bold = True
'     wsInv.Cells(invRow, 5).Formula = "=SUM(E7:E" & invRow - 1 & ")"
'     wsInv.Cells(invRow, 5).Font.Bold = True
    
'     MsgBox "Invoice generated! Total: " & Format(currentTotal, "#,##0.00"), vbInformation
' End Sub
