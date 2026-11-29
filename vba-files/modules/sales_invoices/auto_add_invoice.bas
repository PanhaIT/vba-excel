Attribute VB_Name = "auto_add_invoice"
Option Explicit

' Run this to see the Listbox demo
Public  Sub listBoxAutoAddItemInvoice()
    'Define workbook, worksheet variable
    Dim activeWorkbook As Workbook

    Set activeWorkbook = Workbooks("index.xlsm")

    Dim frm As New autoAddItemInvoice
    frm.Show 'turn on autoAddItemInvoice form
    
    ' 'Reset data list box selected before to empty
    ' activeWorkbook.Sheets("Output").Range("A1").CurrentRegion.Offset(1).ClearContents

    ' '*****************Retrieve the array of selected items, then write selected items to the worksheet'*****************
    ' 'get selected product group
    ' Dim selectedData As Variant
    ' selectedData = frm.getSelectedItems()
    ' If IsEmpty(selectedData) <> True Then Call ArrayToRange(selectedData, activeWorkbook.Sheets("Output").Range("A2"))

    'get selected product brand
    ' Dim slectedDataBrands As Variant
    ' slectedDataBrands = frm.getSelectedItemsBrands()
    ' If IsEmpty(slectedDataBrands) <> True Then Call ArrayToRange(slectedDataBrands, activeWorkbook.Sheets("Output").Range("C2"))
End Sub