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
    If IsNumeric(Me.total_amount.Value) Then targetAmount = CDec(Me.total_amount.Value) Else MsgBox "Please enter a valid target amount.", vbExclamation:Exit Sub

    With Me
        priceTypeId       = CLng(Mid(.invoice_price_type, 1, 2))
        invoiceDate       = Format(.invoice_date,"dd/mm/yyyy")
        branchId          = CLng(Mid(.branch, 1, 2))
        locationGroupId   = CLng(Mid(.warehouse, 1, 3))
        locationId        = CLng(Mid(.location, 1, 3))
        activeWorkbook.Sheets("AddInvoice").Range("invoice_price_type").Value   = .invoice_price_type
        activeWorkbook.Sheets("AddInvoice").Range("invoice_note").Value         = .invoice_note
    End With

    selectedPgroup = Me.getSelectedItems() 'get selected product group
    If (targetAmount > 0 And Not IsEmpty(selectedPgroup)) Then
        ' resetField
        Hide
        Call generateAutoItemsInvoice(targetAmount,branchId,locationGroupId,locationId,invoiceDate,priceTypeId,selectedPgroup,activeWorkbook) 'call function from sales_invoices/auto_add_invoice.bas
    Else
        MsgBoxW "Please check target amount and product group again."
        Exit Sub
    End If
End Sub
