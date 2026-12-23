Attribute VB_Name = "import_product_price"
Option Explicit

    '****************Import Product Price***********************
    ' 1 - No
    ' 2 - Photo
    ' 3 - Photo Path
    ' 4 - SKU
    ' 5 - Barcode
    ' 6 - Product Name
    ' 7 - Product Name Other
    ' 8 - Product Group
    ' 9 - Brand
    ' 10 - Spec
    ' 11 - Description
    ' 12 - Reorder Level
    ' 13 - Unit Cost
    ' 14 - Unit Price
    ' 15 - Stock Ending
    ' 16 - Small Val UoM
    ' 17 - Is Not For Sale
    ' 18 - Is Lots Number
    ' 19 - Is Expired Date
    ' 20 - Is Warranty
    ' 21 - type
    ' 22 - UoM
    ' 23 - Convertion 2
    ' 24 - Conversion 3
    ' 25 - Total Uom
    ' 26 - Array Uom Id
    ' 27 - Total Price Type
    ' 28 - តម្លៃលក់ដុំ ទូទៅ
    ' 29 - តម្លៃលក់រាយ ទូទៅ

Private Sub importProductPriceByUom()
    OnStart

    Dim activeWorkbook As Workbook
    Dim ws_import_pro, ws_price_his, ws_product,ws_uom_con,ws_pro_price As Worksheet
    Dim i,j,k,m,n,p,q, productId, productUomId, branchId, priceTypeId, ImportProductPriceId, totalRowProductImport,setType,checkExist,productReorder As Integer
    Dim productCode,productBarcode, productName, messageBox, priceTypeLatinName,priceTypeName AS String
    Dim productNameOther, productGroup,productBrand,productSpec,productDescription As String
    Dim unitCost, unitPrice, lastSellingPrice, newAmount, oldUnitCost,oldAmountBefore, oldAmount As Double
    Dim ImportProductPriceData,rngProPriceHis,rngProductList,rngPriceType, productPriceData As Range
    Dim createdDate As Date
    Dim uomConversionId, checkExistPrice, uomName, arrPriceType, arrUomId As Variant
    Dim alertMsgBox As VbMsgBoxResult
    Dim isActive, totalRowProductPrice, productPriceId, mainUomId, lastColumn, lastProductRow, checkProductId,checkBranchId,checkPriceTypeId,checkUomId,checkSetType,checkIsActive As Integer

    Dim endingStock As Long
    Dim smallValueUom,isNotForSales,isLotsNumber,isExpiredDate,isWarranty,itemType As Integer
    Dim productUom As String
    Dim totalUomConversion, totalPriceType As Integer

    Set activeWorkbook   = Workbooks("index.xlsm")
    Set ws_import_pro    = activeWorkbook.Sheets("ImportProductPrice")
    Set ws_pro_price     = activeWorkbook.Sheets("ProductPrice")
    Set ws_product       = activeWorkbook.Sheets("ProductList")
    Set ws_price_his     = activeWorkbook.Sheets("ProductPriceHistory")
    Set ws_uom_con       = activeWorkbook.Sheets("UomConversion")

    Set ImportProductPriceData = ws_import_pro.Range("C19:AG19") 'price AC19:AS19
    Set rngProPriceHis   = ws_price_his.Range("C8:P8")
    Set rngProductList   = ws_product.Range("C8:Z8")
    Set productPriceData = ws_pro_price.Range("C28:T28")
    Set rngPriceType     = activeWorkbook.Sheets("Setting").Range("price_type_list")

    arrPriceType         = Split(ws_import_pro.Range("import_pro_price_type_arr").Value,",")
    alertMsgBox          = MsgBoxW("Are you want to save these product prices", vbYesNoCancel  +  vbQuestion + vbDefaultButton1, "Add Product Price")

    totalRowProductImport = ws_import_pro.Cells(Rows.Count, "C").End(xlUp).Row - 19
    totalRowProductPrice  = ws_pro_price.Cells(Rows.Count, "C").End(xlUp).Row - 27
    productPriceId        = ws_pro_price.Cells(Rows.Count, "C").End(xlUp).Row - 26
    branchId              = ActiveSheet.Range("import_pro_branch_id").Value
    createdDate           = Format(Now(), "yyyy/mm/dd hh:mm:ss")

    If ActiveSheet.Range("F2").Value = "" Then MsgBox "Please select branch name.":Exit Sub

    If (alertMsgBox = vbYes) Then
        'totalRowProductImport = 1
        lastColumn = 27 ' total colum from product no. to Total Price Type
        'loop import product, in each row there are multiple uom and product price type
        For i = 1 To totalRowProductImport
            productId            = ImportProductPriceData.Cells(i+1, 1)
            productCode          = ImportProductPriceData.Cells(i+1, 4)
            productBarcode       = ImportProductPriceData.Cells(i+1, 4)
            productName          = ImportProductPriceData.Cells(i+1, 6)
            productNameOther     = ImportProductPriceData.Cells(i+1, 7)
            productGroup         = ImportProductPriceData.Cells(i+1, 8)

            productBrand         = ImportProductPriceData.Cells(i+1, 9)
            productSpec          = ImportProductPriceData.Cells(i+1, 10)
            productDescription   = ImportProductPriceData.Cells(i+1, 11)
            productReorder       = ImportProductPriceData.Cells(i+1, 12)
            unitCost             = ImportProductPriceData.Cells(i+1, 13)
            unitPrice            = ImportProductPriceData.Cells(i+1, 14)

            endingStock          = ImportProductPriceData.Cells(i+1, 15)
            smallValueUom        = ImportProductPriceData.Cells(i+1, 16)
            isNotForSales        = ImportProductPriceData.Cells(i+1, 17)
            isLotsNumber         = ImportProductPriceData.Cells(i+1, 18)
            isExpiredDate        = ImportProductPriceData.Cells(i+1, 19)
            isWarranty           = ImportProductPriceData.Cells(i+1, 20)

            itemType             = ImportProductPriceData.Cells(i+1, 21)
            productUom           = ImportProductPriceData.Cells(i+1, 22)
            mainUomId            = CInt(MID(ImportProductPriceData.Cells(i+1, 22),1,3))
            totalUomConversion   = ImportProductPriceData.Cells(i+1, 25)
            arrUomId             = ImportProductPriceData.Cells(i+1, 26)
            productUomId         = CInt(MID(ImportProductPriceData.Cells(i+1, 22),1,3))
            totalPriceType       = ImportProductPriceData.Cells(i+1, 27)
            setType              = 1
            isActive             = 1
            m = 1 '176-179

            'loop product price type retail or wholdsale price...
            For j = 0 To totalPriceType - 1
                'loop uom, in one product/item has multi uom
                For k = 0 To totalUomConversion - 1 'totalUomConversion = number uom for one product/item. Ex: (1,2,3...)
                    priceTypeId    = CInt(arrPriceType(j))
                    priceTypeName  = Application.VLookup(priceTypeId, rngPriceType, 3, False) 'MID(ImportProductPriceData.Cells(i, 3),4,100)

                    If (ImportProductPriceData.Cells(1, lastColumn + m) = priceTypeId) Then
                        If (totalUomConversion = 1) Then
                           productUomId   = CInt(MID(ImportProductPriceData.Cells(i+1, 22),1,3))
                        ElseIf (totalUomConversion > 1) Then
                            productUomId  = Split(ImportProductPriceData.Cells(i+1, 26),",")(k)
                        End If
                        
                        'define variables uom conversion
                        Dim smallUomId, conversion, countMiddleUom,countSmallUom, index,index1 As Integer
                        Dim criteriaRange, criteriaRange1, criteriaRange2, criteriaRange3,criteriaRange4 As Range
                        Dim middleValUom,middleUomId, priceByUom, priceBigUom As Double

                        index   = 5 'Small value uom
                        index1  = 2 'to uom id
                        Set criteriaRange  = ws_uom_con.Range("D8:J500") 'table uom conversion range
                        Set criteriaRange1 = ws_uom_con.Range("D8:D500") 'from uom id
                        Set criteriaRange2 = ws_uom_con.Range("E8:E500") 'to uom id
                        Set criteriaRange3 = ws_uom_con.Range("I8:I500") 'is small uom , 0=big uom, 1:small uom
                        Set criteriaRange4 = ws_uom_con.Range("J8:J500") 'is_active

                        'Check main uom
                        If (productUomId = CInt(Split(ImportProductPriceData.Cells(i+1, 26),",")(k))) Then
                            conversion = 1
                        End If

                        'Check middle uom
                        countMiddleUom = Application.COUNTIFS(criteriaRange1, mainUomId, criteriaRange3, 0, criteriaRange4, 1)
                        If (countMiddleUom > 0) Then 
                            middleUomId    = Slookup(mainUomId * 1, ws_uom_con.Range("D8:J500"), CInt(index1), ws_uom_con.Range("I8:I500"), 0, ws_uom_con.Range("J8:J500"), 1)
                            middleValUom   = Slookup(mainUomId * 1, ws_uom_con.Range("D8:J500"), CInt(index), ws_uom_con.Range("I8:I500"), 0, ws_uom_con.Range("J8:J500"), 1)
                            If (CInt(middleUomId) = CInt(productUomId)) Then
                                conversion = middleValUom
                            End If
                        End If

                        'Check small uom
                        countSmallUom = Application.COUNTIFS(criteriaRange1, mainUomId, criteriaRange3, 1, criteriaRange4, 1)
                        If (countSmallUom > 0) Then 
                            smallUomId    = Slookup(mainUomId * 1, ws_uom_con.Range("D8:J500"), CInt(index1), ws_uom_con.Range("I8:I500"), 1, ws_uom_con.Range("J8:J500"), 1)
                            If (CInt(smallUomId) = CInt(productUomId)) Then
                                conversion = smallValueUom
                            End If
                        End If

                        'Ex:1ton=20be=1000kg, 1box=12pcs
                        If (totalUomConversion = 1) Then
                            priceByUom = IIF(ImportProductPriceData.Cells(i+1, lastColumn + m) > 0,ImportProductPriceData.Cells(i+1, lastColumn + m),unitPrice)
                        ElseIf (totalUomConversion > 1) Then
                            If (conversion = 1) Then
                                priceByUom = IIF(unitPrice > 0,unitPrice,ImportProductPriceData.Cells(i+1, lastColumn + m) * (smallValueUom / conversion))
                            Else
                                priceByUom = IIF(ImportProductPriceData.Cells(i+1, lastColumn + m) > 0,ImportProductPriceData.Cells(i+1, lastColumn + m) * (smallValueUom / conversion),unitPrice / conversion)
                            End If
                        End If
                        unitCost = unitCost / conversion

                        If (priceByUom >= 0) Then
                            checkExist = checkAmountInProductPrice(CInt(productId),CInt(branchId),CInt(priceTypeId),CInt(productUomId),CInt(setType),CInt(isActive))
                            If (checkExist=1) Then 'checkExist = checkExistPrice(k)
                                'backup price here
                            ElseIf (checkExist=0) Then 'checkExist = checkExistPrice(k)
                                productPriceData.Cells(productPriceId, 1)  = productPriceId 'id
                                productPriceData.Cells(productPriceId, 2)  = productId 'product id
                                productPriceData.Cells(productPriceId, 3)  = productCode 'product code
                                productPriceData.Cells(productPriceId, 4)  = productName 'product name
                                productPriceData.Cells(productPriceId, 5)  = branchId 'branch id
                                productPriceData.Cells(productPriceId, 6)  = CInt(priceTypeId) 'price type id
                                productPriceData.Cells(productPriceId, 7)  = productUomId 'uom id
                                productPriceData.Cells(productPriceId, 8)  = "" 'Uom Name
                                productPriceData.Cells(productPriceId, 9)  = priceTypeName 'Price Type Name
                                productPriceData.Cells(productPriceId, 10) = unitCost 'old unit cost
                                productPriceData.Cells(productPriceId, 11) = priceByUom 'amount before
                                productPriceData.Cells(productPriceId, 12) = priceByUom 'amount
                                productPriceData.Cells(productPriceId, 13) = 0 'percent
                                productPriceData.Cells(productPriceId, 14) = 0 'add on
                                productPriceData.Cells(productPriceId, 15) = 1 'set type
                                productPriceData.Cells(productPriceId, 16) = createdDate 'created
                                productPriceData.Cells(productPriceId, 17) = 1 'created by
                                productPriceData.Cells(productPriceId, 18) = 1 'is active
                                productPriceId = productPriceId + 1
                                messageBox = "New product price saved successful."
                            End If
                        End If
                    End If
                Next k
                m = m + 1
            Next j
            ' debug.Print "**********************************************************"
        Next i

        OnEnd
        MsgBox messageBox
    Else
        Exit Sub
    End If
End Sub

Private  Function checkAmountInProductPrice(productId As Integer,branchId As Integer, priceTypeId As Integer, uomId As Integer, setType As integer, isActive As Integer) As Integer
    Dim ws_import_pro As Worksheet
    Dim i,j,k,ImportProductPriceId,checkProductId,checkBranchId,checkPriceTypeId As Integer
    Dim checkExistTmp,checkUomId,checkSetType,checkIsActive As Integer
    Dim ImportProductPriceData As Range

    Set ws_import_pro          = Sheets("ImportProductPrice")
    Set ImportProductPriceData = Sheets("ImportProductPrice").Range("C28:T28")
    ImportProductPriceId       = ws_import_pro.Cells(Rows.Count, "C").End(xlUp).Row - 27

    If (productId > 0  And priceTypeId > 0 And uomId > 0) Then
        For i = 1 To ImportProductPriceId
            checkProductId      = val(ImportProductPriceData.Cells(i, 2))
            checkBranchId       = val(ImportProductPriceData.Cells(i, 5))
            checkPriceTypeId    = val(ImportProductPriceData.Cells(i, 6))
            checkUomId          = val(ImportProductPriceData.Cells(i, 7))
            checkSetType        = val(ImportProductPriceData.Cells(i, 15))
            checkIsActive       = val(ImportProductPriceData.Cells(i, 18))
        
            If (productId = checkProductId AND branchId = checkBranchId And priceTypeId = checkPriceTypeId And uomId=checkUomId And setType = checkSetType And isActive = checkIsActive) Then
                checkExistTmp = 1:Exit For
            Else
                checkExistTmp = 0
            End If
        Next i
    Else
        checkExistTmp = 0
    End If
    checkAmountInProductPrice = checkExistTmp
End Function