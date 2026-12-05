Attribute VB_Name = "auto_add_invoice"
Option Explicit

' Run this to see the Listbox demo
Public Sub listBoxAutoAddItemInvoice()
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
    Dim lastRowInv AS Long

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
    Set existItem     = New Collection
    Set arrPgroupName = New Collection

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

                ' debug.print i & "=>productId=" & productId & ",productSku=" & productSku & ",productName=" & productName & ",productUom=" & productUom & ",unitPrice=" & unitPrice & ",smallQty=" & smallQty & ",smallValUom=" & smallValUom & ",mainUomId=" & mainUomId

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
                existItem.Add Array(productId,productSku,productName,strUom,smallValUom,unitPrice,productOption,uomCount,priceTypeId,branchId,locationId,locationGroupId,smallQty) 'add array product to collection
            End If
        End If
    Next i

    If existItem.Count = 0 Then
        MsgBox "No products found matching the selected groups and price type.", vbExclamation
        Exit Function
    End If

    Randomize
    remainAmount = targetAmount
    Dim rngWsInv As Range
    Dim arrItemData As Variant,uomData As Variant,uomConData As Variant,arrProduct As Variant
    Dim maxQty As Long, chosenQty As Long,totalUomItem As Long,uomId As Long,qtyByUom As Long,valUom As Long
    Dim totalPrice As Double:totalPrice=0
    Dim itemProductPrice As Double:itemProductPrice=0
    Dim attempts As Integer:attempts = 1
    Dim invRow As Long:invRow = 1
    Dim rndIndex As Long:rndIndex=1
    Dim conversion As long:conversion=1
    Dim dicRowAdded As Object:Set dicRowAdded = CreateObject("Scripting.Dictionary")

    ' Set rngWsInvTest = wsInv.Range("BD8:BJ8")
    ' rngWsInvTest.Range("BD8:BJ80").Value = ""
    Set rngWsInv  = wsInv.Range("M8:P87")
    arrProduct    = Array("DKS0305")
    wsInv.Range("M8:P87").Value = ""

    Do While remainAmount > 0 And attempts <= existItem.Count And existItem.Count > 0 'And attempts <= 79
        rndIndex        = Int((existItem.Count* Rnd) + 1)
        arrItemData     = existItem(rndIndex)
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
        smallQty        = arrItemData(12) 'Small Quantity

        If (uomCount = 1) Then
            uomData     = Split(uomConData(0), "#")(0)
            conversion  = 1
            valUom      = conversion
        ElseIf (uomCount = 2) Then
            Dim searchStr As String: searchStr = "unit"
            If InStr(1, LCase(uomConData(0)), searchStr, vbBinaryCompare) > 0 or checkItemCodeExists(productSku, arrProduct) = True Then
                uomData     = Split(uomConData(0), "#")(0)
                conversion  = 1:valUom = 1 'Split(uomConData(0), "#")(1)
            Else
                uomData     = Split(uomConData(1), "#")(0)
                conversion  = Split(uomConData(1), "#")(1)
                valUom      = conversion
            End If
        ElseIf (uomCount = 3) Then
            uomData     = Split(uomConData(2), "#")(0)
            conversion  = Split(uomConData(2), "#")(1)
            valUom      = conversion
        End If

        qtyByUom         = IIF(smallQty > 0, Int(smallQty / (smallValUom / valUom)),1)
        uomId            = CLng(MID(uomData, 1, 3))
        itemProductPrice = getProductPriceByUom(productId,branchId,priceTypeId,uomId,activeWorkbook)

        If (itemProductPrice > 0) Then
            unitPrice = itemProductPrice
        Else
            unitPrice = Application.WorksheetFunction.Round(unitPrice / conversion, 2)
        End If

        maxQty      = IIF(qtyByUom > 0,Int(5 * qtyByUom / 100),1)
        chosenQty   = IIF(maxQty > 0,maxQty,1)
        totalPrice  = chosenQty * unitPrice

        If (unitPrice <= remainAmount And dicRowAdded.Exists(productId) = False) Then
            ' rngWsInv.Cells(invRow, 1).Value = productSku   ' Barcode
            ' rngWsInv.Cells(invRow, 2).Value = productOption 'productName  ' Product Name
            ' rngWsInv.Cells(invRow, 3).Value = chosenQty    ' Qty
            ' rngWsInv.Cells(invRow, 4).Value = uomData      ' Uom
            ' rngWsInv.Cells(invRow, 5).Value = unitPrice ' Unit Price
            ' rngWsInv.Cells(invRow, 6).Value = maxQty  ' Product Option
            ' rngWsInv.Cells(invRow, 7).Value = qtyByUom  ' Product Option

            rngWsInv.Cells(invRow, 1).Value = productOption 'productName  ' Product Name
            rngWsInv.Cells(invRow, 2).Value = chosenQty    ' Qty
            rngWsInv.Cells(invRow, 4).Value = uomData      ' Uom

            remainAmount = Application.WorksheetFunction.Round(remainAmount - totalPrice, 2)
            dicRowAdded.Add productId, productSku
            invRow = invRow + 1
        End If

        If (dicRowAdded.Count = 14) Then  exit Do
        existItem.Remove rndIndex
        attempts = attempts + 1
    Loop
End Function

Public Function checkItemCodeExists(ByVal searchCode As String, ByVal codeArray As Variant) As Boolean
    Dim item As Variant
    For Each item In codeArray
        If StrComp(item, searchCode, vbTextCompare) = 0 Then checkItemCodeExists = True Exit Function
    Next item
    checkItemCodeExists = False
End Function

Public Function getProductPriceByUom(productId AS Long, _
                                    branchId AS Long, _
                                    priceTypeId AS Long, _
                                    uomId AS Long, _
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