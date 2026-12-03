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
    saveFormAutoInvoice
End Sub

Private Sub save_Click()
    saveFormAutoInvoice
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

Private Sub saveFormAutoInvoice()
    Dim activeWorkbook As Workbook
    Dim ws_invoice As Worksheet
    Dim targetAmount As Variant ' Must be Variant to hold a Decimal subtype
    Dim priceTypeId As Long, locationId As Long, locationGroupId As Long, branchId As Long
    Dim selectedPgroup As Variant
    Dim invoiceDate As Date

    Set activeWorkbook = Workbooks("index.xlsm")
    If IsNumeric(Me.total_amount.Value) Then targetAmount = CDec(Me.total_amount.Value) Else MsgBox "Please enter a valid number.", vbExclamation

    With Me
        priceTypeId       = CLng(Mid(.invoice_price_type, 1, 2))
        invoiceDate       = Format(.invoice_date,"dd/mm/yy")
        branchId          = CLng(Mid(.branch, 1, 2))
        locationGroupId   = CLng(Mid(.warehouse, 1, 3))
        locationId        = CLng(Mid(.location, 1, 3))
        activeWorkbook.Sheets("AddInvoice").Range("invoice_price_type").Value   = .invoice_price_type
        activeWorkbook.Sheets("AddInvoice").Range("invoice_note").Value         = .invoice_note
    End With

    selectedPgroup = Me.getSelectedItems() 'get selected product group
    Call generateAutoItemsInvoice(targetAmount,branchId,locationGroupId,locationId,invoiceDate,priceTypeId,selectedPgroup,activeWorkbook)

    resetField
    Hide
End Sub

Public Function generateAutoItemsInvoice(targetAmount As Variant, _
                                        branchId As Long, _
                                        locationGroupId As Long, _
                                        locationId As Long, _
                                        invoiceDate As Date, _
                                        priceTypeId As Long, _
                                        selectedPgroup As Variant, _
                                        activeWorkbook As Workbook)
    Dim wsInv As Worksheet, wsProd As Worksheet
    Dim remainAmount As Variant
    Dim arrPgroupCount As Long,i As Long,j As Long
    Dim existItem As Collection,arrPgroupName As Collection
    Dim rngProduct As Range
    Dim pgroupProd As String

    Set wsInv       = activeWorkbook.Sheets("AddInvoice")
    Set wsProd      = activeWorkbook.Sheets("ProductList")
    Set rngProduct  = wsProd.Range("C8:AA" & wsProd.Cells(wsProd.Rows.Count, "C").End(xlUp).Row)
    
    ' 1. Read Inputs from Invoice Sheet
    priceTypeId     = CLng(MID(priceTypeId,1,2))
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

    Dim productName As String,productId As Long, productSku As String,productUom As String,productOption As String
    Dim unitPrice As Double:unitPrice=0
    Dim smallValUom As long, smallQty As long, mainUomId As Long
    Dim ws_uom,ws_uom_con As Worksheet
    Dim rng_uom_list As Range
    Dim strUom As String:strUom=""

    Set ws_uom          = activeWorkbook.Sheets("UoM")
    Set rng_uom_list    = ws_uom.Range("C8:I" & ws_uom.Cells(Rows.Count,"C").End(xlUp).row)

    For i = 8 To wsProd.Cells(wsProd.Rows.Count, "C").End(xlUp).Row
        If (rngProduct.Cells(i, 25).Value <> "") Then
            If targetAmount > 0 And IsInArray(rngProduct.Cells(i, 9).Value, arrPgroupName) Then
                '1.id,2.Photo,3.Photo Path,4.SKU,5.Barcode,6.Product Name,7.Product Name Other,8.Unit,9.Product Group,
                '10.Brand,11.Spec,12.Description,13.Reorder Level,14.Unit Cost,15.Unit Price,16.Small Qty,17.UoM ID,18.Small Unit Value,
                '19.Ending Stock,20.Is Lots Number,21.Is Expired Date,22.Is Warranty,23.type,24.Status,25.Product Option
                productId       = rngProduct.Cells(i, 1).Value
                productSku      = rngProduct.Cells(i, 4).Value
                productName     = rngProduct.Cells(i, 6).Value
                productUom      = rngProduct.Cells(i, 8).Value
                ' pgroupProd      = rngProduct.Cells(i, 9).Value
                unitPrice       = rngProduct.Cells(i, 15).Value
                smallQty        = rngProduct.Cells(i, 16).Value
                smallValUom     = rngProduct.Cells(i, 18).Value
                productOption   = rngProduct.Cells(i, 25).Value
                mainUomId       = CLng(MID(productUom, 1, 3))
                Dim uomCount As Long:uomCount = 1

                strUom = productUom & "#" & smallValUom
                If (smallValUom > 1) Then
                    Dim totalConversion, smallMainUomId, middleMainUomId, middleValUom, countMiddleUom, countSmallUom, index ,index1 As Integer
                    Dim criteriaRange, criteriaRange1, criteriaRange2, criteriaRange3,criteriaRange4 As Range
                    Dim smallUomName,middleUomName As String
                    Dim bigQty, decimalQty,qtyNegativeAndPositive As Double
                    Dim integerQty As Long
                    
                    index   = 5 'value uom
                    index1  = 2 'to uom id
                    Set ws_uom_con     = activeWorkbook.Sheets("UomConversion")
                    Set criteriaRange  = ws_uom_con.Range("D8:J500") 'table uom conversion range
                    Set criteriaRange1 = ws_uom_con.Range("D8:D500") 'from uom id
                    Set criteriaRange2 = ws_uom_con.Range("E8:E500") 'to uom id
                    Set criteriaRange3 = ws_uom_con.Range("I8:I500") 'is small uom , 0=big uom, 1:small uom
                    Set criteriaRange4 = ws_uom_con.Range("J8:J500") 'is_active

                    '******product have 2 uoms => totalConversion = 1
                    countSmallUom = Application.COUNTIFS(criteriaRange1, mainUomId, criteriaRange3, 1, criteriaRange4, 1) 'Check small uom 
                    If (countSmallUom > 0) Then 
                        smallMainUomId  = Slookup(mainUomId * 1, ws_uom_con.Range("D8:J500"), CInt(index1), ws_uom_con.Range("I8:I500"), 1, ws_uom_con.Range("J8:J500"), 1)
                        smallUomName    = Application.VLOOKUP(smallMainUomId,rng_uom_list,5,FALSE)
                        strUom = strUom & ";" & PadStr(smallMainUomId, 3, "0", xlHAlignRight) & "." & smallUomName & "#" & smallValUom
                        uomCount        = uomCount + 1
                    End If

                    totalConversion = Application.COUNTIFS(criteriaRange1, mainUomId, criteriaRange4, 1) 'Count uom conversion base on main uom id
                    If (totalConversion > 1) Then  '******product have 3 uoms => totalConversion = 2
                        countMiddleUom = Application.COUNTIFS(criteriaRange1, mainUomId, criteriaRange3, 0, criteriaRange4, 1) 'Check middle uom
                        If (countMiddleUom > 0) Then 
                            middleMainUomId  = Slookup(mainUomId * 1, ws_uom_con.Range("D8:J500"), CInt(index1), ws_uom_con.Range("I8:I500"), 0, ws_uom_con.Range("J8:J500"), 1)
                            middleValUom     = Slookup(mainUomId * 1, ws_uom_con.Range("D8:J500"), CInt(index), ws_uom_con.Range("I8:I500"), 0, ws_uom_con.Range("J8:J500"), 1)
                            middleUomName    = Application.VLOOKUP(middleMainUomId,rng_uom_list,5,FALSE)
                            strUom  = strUom & ";" & PadStr(middleMainUomId, 3, "0", xlHAlignRight) & "." & middleUomName & "#" & middleValUom
                            uomCount         = uomCount + 1
                        End If
                    End If
                End If
                existItem.Add Array(productId,productSku,productName,strUom,smallValUom,unitPrice,productOption,uomCount,priceTypeId,branchId,locationId,locationGroupId) 'add array product to collection
            End If
        End If
    Next i

    ' debug.print "existItem.Count=" & existItem.Count

    If existItem.Count = 0 Then
        MsgBox "No products found matching the selected groups and price type.", vbExclamation
        Exit Function
    End If

    Randomize
    remainAmount = targetAmount
    Dim rngWsInv As Range
    Dim columnIndex As Long
    
    Dim arrItemData As Variant,uomData As Variant,uomConData As Variant
    Dim maxQty As Long, chosenQty As Long,totalUomItem As Long,uomId As Long,conversion As long:conversion=1
    Dim totalPrice As Double
    Dim itemProductPrice As Double:itemProductPrice=0
    Dim attempts As Integer:attempts = 1
    Dim invRow As Long:invRow =1

    ' Set rngWsInv = wsInv.Range("BD8:BI8")
    ' wsInv.Range("BD8:BI80").Value = ""
    Set rngWsInv = wsInv.Range("M8:P87")
    wsInv.Range("M8:P87").Value = ""

    Do While remainAmount > 0 And unitPrice < remainAmount And invRow <= existItem.Count And existItem.Count > 0 And attempts <= 79
        arrItemData     = existItem(invRow)
        productId       = arrItemData(0) 'Product Id
        productSku      = arrItemData(1) 'Product Sku
        productName     = arrItemData(2) 'Product Name
        uomConData      = Split(arrItemData(3),";") 'multi uom name
        smallValUom     = arrItemData(4) 'Small Value Uom
        unitPrice       = arrItemData(5) 'Unit Price
        productOption   = arrItemData(6) 'Product Option
        uomCount        = arrItemData(7) 'Uom Count
        priceTypeId     = arrItemData(8) 'Price Type Id
        branchId        = arrItemData(9) 'Branch Id
        locationId      = arrItemData(10) 'Location Id
        locationGroupId = arrItemData(11) 'Location Group Id

        If (unitPrice > 0 And unitPrice <= remainAmount) Then
            maxQty = Int(remainAmount / unitPrice)
            chosenQty = IIF(maxQty > 5, Int((5 * Rnd) + 1), Int((maxQty * Rnd) + 1))
            totalPrice = chosenQty * unitPrice

            If (uomCount = 1) Then
                uomData     = Split(uomConData(0), "#")(0)
                conversion  = 1
            ElseIf (uomCount = 2) Then
                Dim searchStr As String: searchStr = "unit"
                If InStr(1, LCase(uomConData(0)), searchStr, vbBinaryCompare) > 0 Then
                    uomData     = Split(uomConData(0), "#")(0)
                    conversion  = 1
                Else
                    uomData     = Split(uomConData(1), "#")(0)
                    conversion  = Split(uomConData(1), "#")(1)
                End If  
            ElseIf (uomCount = 3) Then
                uomData     = Split(uomConData(2), "#")(0)
                conversion  = Split(uomConData(2), "#")(1)
            End If

            uomId            = CLng(MID(uomData, 1, 3))
            itemProductPrice = getProductPriceByUom(productId,branchId,priceTypeId,uomId,locationId,locationGroupId,activeWorkbook)

            If (itemProductPrice > 0) Then 
                unitPrice = itemProductPrice
            Else
                unitPrice = Application.WorksheetFunction.Round(unitPrice / conversion, 2)
            End If

            ' rngWsInv.Cells(invRow, 1).Value = productSku   ' Barcode
            ' rngWsInv.Cells(invRow, 2).Value = productOption 'productName  ' Product Name
            ' rngWsInv.Cells(invRow, 3).Value = chosenQty    ' Qty
            ' rngWsInv.Cells(invRow, 4).Value = uomData      ' Uom
            ' rngWsInv.Cells(invRow, 5).Value = unitPrice ' Unit Price
            ' rngWsInv.Cells(invRow, 6).Value = productOption  ' Product Option

            rngWsInv.Cells(invRow, 1).Value = productOption 'productName  ' Product Name
            rngWsInv.Cells(invRow, 2).Value = chosenQty    ' Qty
            rngWsInv.Cells(invRow, 4).Value = uomData      ' Uom

            remainAmount = Application.WorksheetFunction.Round(remainAmount - totalPrice, 2)
            existItem.Remove invRow
            invRow = invRow + 1
        End If
        attempts = attempts + 1
        If existItem.Count = 0 Then Exit Do
    Loop
End Function

Public Function getProductPriceByUom(productId AS Long, _
                                    branchId AS Long, _
                                    priceTypeId AS Long, _
                                    uomId AS Long, _
                                    locationId AS Long, _
                                    locationGroupId AS Long, _
                                    activeWorkbook AS Workbook) As double

    Dim ws_pro_price As Worksheet
    Dim unitPrice As Double:unitPrice=0
    Dim lastRowProPrice As Long

    Set ws_pro_price = activeWorkbook.Sheets("ProductPrice")
    lastRowProPrice  = ws_pro_price.Cells(ws_pro_price.Rows.Count, "C").End(xlUp).Row

    unitPrice = Application.WorksheetFunction.SumIfs(ws_pro_price.Range("N28:N" & lastRowProPrice), _
                                                    ws_pro_price.Range("D28:D" & lastRowProPrice), productId, _
                                                    ws_pro_price.Range("G28:G" & lastRowProPrice), branchId, _
                                                    ws_pro_price.Range("H28:H" & lastRowProPrice), priceTypeId, _
                                                    ws_pro_price.Range("I28:I" & lastRowProPrice), uomId, _
                                                    ws_pro_price.Range("Q28:Q" & lastRowProPrice), 1, _
                                                    ws_pro_price.Range("T28:T" & lastRowProPrice), 1)
    getProductPriceByUom = unitPrice
End Function