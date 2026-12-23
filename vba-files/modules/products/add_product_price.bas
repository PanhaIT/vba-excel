' This is the main subroutine to process product prices and update them in the database
Sub ProcessProductPrices()
Option Explicit

Private Sub AddProductPriceByUom()
    OnStart
    'Workbook, worksheet variables
    Dim activeWorkbook As Workbook
    Dim ws_pro_price As Worksheet, ws_price_his As Worksheet, ws_product As Worksheet, ws_uom_con As Worksheet

    'loop variables
    Dim i As Long, j As Long, k As Long, m As Long, n As Long, p As Long, q As Long

    'product variables
    Dim productSmallValUom As Integer, lastProductRow As Integer, productId As Integer, productUomId As Integer,  priceTypeId As Integer
    Dim isActive As Integer, productPriceId As Integer, totalRowProductPrice As Integer, checkExist As Integer, totalUomConversion As Integer
    Dim productCode As String, productName As String
    Dim rngProPriceInput As Range, productPriceData As Range, CountaRange As Range, rngProPriceHis As Range,rngProductList As Range
    Dim uomConversionId As Variant, priceByUom As Variant, checkExistPrice As Variant, uomName As Variant
    Dim checkProductId As Integer, checkBranchId As Integer, checkPriceTypeId As Integer, checkUomId As Integer, checkSetType As Integer, checkIsActive As Integer

    'setting variables
    Dim setType As Integer, branchId As Integer, CountaResultCell As Integer
    Dim priceTypeName As String, priceTypeLatinName As String
    Dim rngPriceType As Range
    
    'data variables
    Dim createdDate As Date

    'amount variables
    Dim unitCost As Double, lastSellingPrice As Double, newAmount As Double, oldUnitCost As Double,oldAmountBefore As Double, oldAmount As Double

    'vba variables
    Dim alertMsgBox As VbMsgBoxResult
    Dim messageBox As String

    Set activeWorkbook   = Workbooks("index.xlsm")
    Set ws_pro_price     = activeWorkbook.Sheets("ProductPrice")
    Set ws_product       = activeWorkbook.Sheets("ProductList")
    Set ws_price_his     = activeWorkbook.Sheets("ProductPriceHistory")
    Set ws_uom_con       = activeWorkbook.Sheets("UomConversion")
    Set rngProPriceInput = ws_pro_price.Range("product_price_input_by_uom_list") 'product_price_input_by_uom_list=B10:W21
    Set CountaRange      = Range("B10:B21")
    Set productPriceData = ws_pro_price.Range("C28:T28")
    Set rngProPriceHis   = ws_price_his.Range("C8:P8")
    Set rngProductList   = ws_product.Range("C8:Z8")
    Set rngPriceType     = activeWorkbook.Sheets("Setting").Range("price_type_list")

    alertMsgBox          = MsgBoxW("Are you want to save this product price", vbYesNoCancel  +  vbQuestion + vbDefaultButton1, "Add Product Price")

    totalRowProductPrice = ws_pro_price.Cells(Rows.Count, "C").End(xlUp).Row - 27
    productPriceId       = ws_pro_price.Cells(Rows.Count, "C").End(xlUp).Row - 26
    CountaResultCell     = Application.WorksheetFunction.Count(CountaRange)

    productId            = ActiveSheet.Range("product_price_pid").Value
    productCode          = ActiveSheet.Range("product_price_pcode").Value 'Split(ActiveSheet.Range("product_price_name").Value, "#")(1)
    productName          = ActiveSheet.Range("product_price_pname").Value 'MID(Split(ActiveSheet.Range("product_price_name").Value, "#")(0), 7, 100)
    productUomId         = ActiveSheet.Range("product_price_uom_id").Value
    productSmallValUom   = ActiveSheet.Range("product_price_small_val_uom").Value
    branchId             = ActiveSheet.Range("product_price_branch_id").Value
    createdDate          = Format(Now(), "yyyy/mm/dd hh:mm:ss")

    'message box alert to confirm save or cancel add product price
    If (alertMsgBox = vbYes) Then
        'Loop through product price types, each price type has multiple UOMs and an amount per UOM.
        For i = 1 To CountaResultCell
            If (rngProPriceInput.Cells(i, 3) <> "") Then 'Check if price type empty
                priceTypeId          = CInt(rngProPriceInput.Cells(i, 1))
                priceTypeName        = MID(rngProPriceInput.Cells(i, 3),4,100)
                unitCost             = rngProPriceInput.Cells(i, 5)
                lastSellingPrice     = rngProPriceInput.Cells(i, 6) 'last selling price
                totalUomConversion   = rngProPriceInput.Cells(i, 14)
                setType              = IIF(rngProPriceInput.Cells(i, 18) <> "",CInt(MID(rngProPriceInput.Cells(i, 18), 1, 1)),1)
                uomConversionId      = Split(rngProPriceInput.Cells(i, 15),";")
                uomName              = Split(rngProPriceInput.Cells(i, 16),";")
                priceByUom           = Split(rngProPriceInput.Cells(i, 17),";")
                checkExistPrice      = Split(rngProPriceInput.Cells(i, 22),";") '1:exist, 0:not exist
                newAmount            = 0
                isActive             = 1

                'Insert/update price by each uom
                k = 0
                'loop uom in order to set amount according to each uom
                For j = 1 To totalUomConversion
                    If (Val(uomConversionId(k))  > 0) Then
                        'checkExistPrice=" & checkExistPrice(k)
                        If Val(priceByUom(k)) > 0 Then 'Insert only price bigger than zero
                            checkExist = checkAmountInProductPrice(CInt(productId),CInt(branchId),CInt(priceTypeId),Val(uomConversionId(k)),CInt(setType),CInt(isActive))

                            If (checkExist=1) Then 'checkExist = checkExistPrice(k)
                                '1= exist price => update price
                                'loop through product price history to backup price before update to new price
                                For m = 1 To totalRowProductPrice
                                    If (productId = productPriceData.Cells(m, 2) AND branchId = productPriceData.Cells(m, 5) And priceTypeId = productPriceData.Cells(m, 6) And Val(uomConversionId(k)) =  productPriceData.Cells(m, 7) And productPriceData.Cells(m, 15) = setType And productPriceData.Cells(m, 18) = 1) Then
                                        If (productPriceData.Cells(m, 12) > 0) Then
                                            'Insert unit cost history
                                            n = ws_price_his.Cells(Rows.Count, "C").End(xlUp).Row - 6
                                            rngProPriceHis.Cells(n, 1)      = n 'id
                                            rngProPriceHis.Cells(n, 2)      = productPriceData.Cells(m, 2) 'product id
                                            rngProPriceHis.Cells(n, 3)      = productPriceData.Cells(m, 3) 'product code
                                            rngProPriceHis.Cells(n, 4)      = productPriceData.Cells(m, 4) 'product name
                                            rngProPriceHis.Cells(n, 5)      = productPriceData.Cells(m, 5) 'branch id
                                            rngProPriceHis.Cells(n, 6)      = productPriceData.Cells(m, 6) 'price type id
                                            rngProPriceHis.Cells(n, 7)      = productPriceData.Cells(m, 7) 'uom id
                                            rngProPriceHis.Cells(n, 8)      = productPriceData.Cells(m, 8) 'Uom Name
                                            rngProPriceHis.Cells(n, 9)      = productPriceData.Cells(m, 9) 'Price Type Name
                                            rngProPriceHis.Cells(n, 10)     = productPriceData.Cells(m, 10) 'old unit cost
                                            rngProPriceHis.Cells(n, 11)     = productPriceData.Cells(m, 11) 'amount before
                                            rngProPriceHis.Cells(n, 12)     = productPriceData.Cells(m, 12) 'amount
                                            rngProPriceHis.Cells(n, 13)     = productPriceData.Cells(m, 13) 'percent
                                            rngProPriceHis.Cells(n, 14)     = productPriceData.Cells(m, 14) 'add on
                                            rngProPriceHis.Cells(n, 15)     = productPriceData.Cells(m, 15) 'set type
                                            rngProPriceHis.Cells(n, 16)     = productPriceData.Cells(m, 16) 'created
                                            rngProPriceHis.Cells(n, 17)     = productPriceData.Cells(m, 17) 'created by
                                            rngProPriceHis.Cells(n, 18)     = productPriceData.Cells(m, 18) 'is active
                                            productPriceData.Cells(m, 12)   = Val(priceByUom(k)) 'Update exist price in product price list
                                        End If
                                    End If
                                    messageBox = "Product price is ready updated."
                                Next m
                            ElseIf (checkExist=0) Then 'checkExist = checkExistPrice(k)
                                ' 0= not exist price => insert new price in product price list

                                Dim smallUomId As Integer, conversion As Integer, countMiddleUom As Integer,countSmallUom As Integer, index As Integer, index1 As Integer
                                Dim criteriaRange As Range, criteriaRange1 As Range, criteriaRange2 As Range, criteriaRange3 As Range, criteriaRange4 As Range
                                Dim middleValUom As Double, middleUomId As Double

                                index   = 5 'Small value uom
                                index1  = 2 'to uom id
                                Set criteriaRange  = ws_uom_con.Range("D8:J500") 'table uom conversion range
                                Set criteriaRange1 = ws_uom_con.Range("D8:D500") 'from uom id
                                Set criteriaRange2 = ws_uom_con.Range("E8:E500") 'to uom id
                                Set criteriaRange3 = ws_uom_con.Range("I8:I500") 'is small uom , 0=big uom, 1:small uom
                                Set criteriaRange4 = ws_uom_con.Range("J8:J500") 'is_active
                                
                                'check main uom
                                conversion = 1
                                If Val(uomConversionId(k)) = Val(productUomId) Then conversion = 1

                                'Check middle uom
                                countMiddleUom = Application.COUNTIFS(criteriaRange1, Val(productUomId), criteriaRange3, 0, criteriaRange4, 1)
                                If (countMiddleUom > 0) Then 
                                    middleUomId    = Slookup(Val(productUomId), ws_uom_con.Range("D8:J500"), CInt(index1), ws_uom_con.Range("I8:I500"), 0, ws_uom_con.Range("J8:J500"), 1)
                                    middleValUom   = Slookup(Val(productUomId), ws_uom_con.Range("D8:J500"), CInt(index), ws_uom_con.Range("I8:I500"), 0, ws_uom_con.Range("J8:J500"), 1)
                                    If CInt(middleUomId) = Val(uomConversionId(k)) Then conversion = middleValUom
                                End If

                                'Check small uom
                                countSmallUom = Application.COUNTIFS(criteriaRange1, Val(productUomId), criteriaRange3, 1, criteriaRange4, 1)
                                If (countSmallUom > 0) Then 
                                    smallUomId    = Slookup(Val(productUomId) , ws_uom_con.Range("D8:J500"), CInt(index1), ws_uom_con.Range("I8:I500"), 1, ws_uom_con.Range("J8:J500"), 1)
                                    If CInt(smallUomId) = Val(uomConversionId(k)) Then conversion = productSmallValUom
                                End If

                                'import product price
                                productPriceData.Cells(productPriceId, 1)  = productPriceId 'id
                                productPriceData.Cells(productPriceId, 2)  = productId 'product id
                                productPriceData.Cells(productPriceId, 3)  = productCode 'product code
                                productPriceData.Cells(productPriceId, 4)  = productName 'product name
                                productPriceData.Cells(productPriceId, 5)  = branchId 'branch id
                                productPriceData.Cells(productPriceId, 6)  = priceTypeId 'price type id
                                productPriceData.Cells(productPriceId, 7)  = Val(uomConversionId(k)) 'uom id
                                productPriceData.Cells(productPriceId, 8)  = Val(uomName(k)) 'Uom Name
                                productPriceData.Cells(productPriceId, 9)  = priceTypeName 'Price Type Name
                                productPriceData.Cells(productPriceId, 10) = unitCost / conversion 'old unit cost
                                productPriceData.Cells(productPriceId, 11) = lastSellingPrice 'amount before
                                productPriceData.Cells(productPriceId, 12) = Val(priceByUom(k)) 'amount
                                productPriceData.Cells(productPriceId, 13) = 0 'percent
                                productPriceData.Cells(productPriceId, 14) = 0 'add on
                                productPriceData.Cells(productPriceId, 15) = 1 'set type
                                productPriceData.Cells(productPriceId, 16) = createdDate 'created
                                productPriceData.Cells(productPriceId, 17) = 1 'created by
                                productPriceData.Cells(productPriceId, 18) = 1 'is active
                                productPriceId = productPriceId + 1
                                messageBox = "New product price saved successful."
                            End If

                            'Update price by uom in product list
                            lastProductRow = ws_product.Cells(Rows.Count, "C").End(xlUp).Row - 7
                            For p = 1 To lastProductRow
                                If (productId = rngProductList.Cells(p, 1) And productUomId = Val(uomConversionId(k))) Then rngProductList.Cells(p, 15) = Val(priceByUom(k)) 'update unit price
                            Next p
                        End If
                        k = k + 1
                    End If
                Next j
            End If
        Next i
        OnEnd
        MsgBox messageBox
    Else
        Exit Sub
    End If
End Sub

Private  Function checkAmountInProductPrice(productId As Integer, _
                                            branchId As Integer, _
                                            priceTypeId As Integer, _
                                            uomId As Integer, _
                                            setType As integer, _
                                            isActive As Integer) As Integer
    OnStart
    'workbook, worksheet variables
    Dim ws_pro_price As Worksheet

    'loop variables
    Dim i As Long,j As Long,k As Long

    'check product variables
    Dim productPriceData As Range
    Dim productPriceId As Integer, checkProductId As Integer, checkBranchId As Integer, checkPriceTypeId As Integer, checkUomId As Integer, checkSetType As Integer, checkIsActive As Integer

    'assign function variables
    Dim checkExistTmp As Integer

    Set ws_pro_price     = Sheets("ProductPrice")
    Set productPriceData = Sheets("ProductPrice").Range("C28:T28")
    productPriceId       = ws_pro_price.Cells(Rows.Count, "C").End(xlUp).Row - 27

    If (productId >0  And priceTypeId >0 And uomId >0) Then
        For i = 1 To productPriceId
            checkProductId    = productPriceData.Cells(i, 2)
            checkBranchId     = productPriceData.Cells(i, 5)
            checkPriceTypeId  = productPriceData.Cells(i, 6)
            checkUomId        = productPriceData.Cells(i, 7)
            checkSetType      = productPriceData.Cells(i, 15)
            checkIsActive     = productPriceData.Cells(i, 18)
        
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
    OnEnd
End Function
