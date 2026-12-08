Attribute VB_Name = "add_quotation"
Option Explicit

Public Sub printquotLetterHead()
  ActiveSheet.Range("quot_print_letter_head").PrintPreview
End Sub

Public Sub printquotNoLetterHead()
  ActiveSheet.Range("quot_print_no_letter_head").PrintPreview
End Sub

Public Sub copyPrintLetterHead()
   'quot_copy_print_letter_head
   Sheets("AddQuotation").Range("quot_print_letter_head").Copy
   Sheets("AddQuotation").Range("quot_print_letter_head").select
End Sub

Public Sub copyPrintNoLetterHead()
   'quot_copy_print_no_letter_head
   ActiveSheet.Range("quot_print_no_letter_head").Copy
   ActiveSheet.Range("quot_print_no_letter_head").select
End Sub

'**********Quotation Service**********
' C - Id
' D - Quote ID
' E - Quote No.
' F - Quote Date
' G - Customer ID
' H - Service Id
' I - Service Code
' J - Service Name
' K - Qty
' L - UoM
' M - Qty Uom Id
' N - Conversion
' O - Discount Id
' P - Discount Amount
' Q - Discount Percent
' R - Total Discount
' S - Unit Cost
' T - Unit Price
' U - Total Price
' V - Status
' W - Week
' X - Month
' Y - Year

Public Sub AddQuotation()
    OnStart
    '*************declaration variables*************
    'workbook,worksheet variables
    Dim activeWorkbook As Workbook, wbDatabase As Workbook
    Dim ws_product As Worksheet, ws_file_setting As Worksheet, ws_quot_detail As Worksheet
    Dim ws_quot_data As Worksheet, ws_add_quote As Worksheet, ws_quot As Worksheet, ws_quot_service As Worksheet

    'loop variables
    Dim i As Long, j As Long, a As Long, b As Long

    'date variables
    Dim quotDate As Date, createdDate As Date, expiredDate As Date, approveDate As Date

    'quotation variables
    Dim salesquotNote As String, msgSave As String
    Dim quotServiceId As Long, isApprove As Integer, isClose As Integer, discountPercent As Integer
    Dim quotId As Long, quotStatus As Long, quotNo As Long
    Dim approvedBy As String, quotServiceType As String
    Dim quotWeek As Integer, quotMonth As Integer, quotYear As Integer
    Dim quotStatusNote As string, quotSheet As string, remark As String

    'quotation details and service variables
    Dim qtyOrder As Long, qtyOrderSmall As Long, quotDetailId As Long, itemType As Long, qty As Long, qtyFree As Long
    Dim conversion As Integer, smallValUom As Integer, vatPercent As Integer, vatSettingId As Integer, vatCal As Integer
    Dim item_row As Range , quotDetailData As Range , quotData As Range 

    'quotation amount variables
    Dim exchangeRate As Integer
    Dim totalCost As Double, totalPriceBeforDis As Double, discountAmount As Double, totalBalance As Double, unitPriceByUom As Double
    Dim unitPrice As Double, newUnitPrice As Double, unitCostByUom As Double, unitPriceBigUom As Double, totalPrice As Double, totalDeposit As Double
    Dim totalDiscount As Double, totalAmount As Double, grandTotalAmount As Double, unitCostBigUom As Double, totalDisItem As Double, disItem As Double, totalVat As Double

    'customer variables
    Dim customerId As Integer
    Dim customerName As String

    'chart of account variables
    Dim coaDefaultRange As Range
    Dim coaSaleDiscount As Integer

    'products variables
    Dim productCode As String, productName As String, productUoM As String, quotCode As String, rngProductList As Range, lotsNumber As String
    Dim productId As Integer

    'settings variables
    Dim branchId As Long, locationId As Long, locationGroupId As Long, priceTypeId As Long, discountTypeId As Long, saleId As Long
    Dim saleName As String, databasePath As String, databaseFile As String, branchName As String
    Dim dataInputPath As String
    Dim shipTo As String, shipTel As String
    Dim currencyId As Integer
    Dim companyId As Integer:companyId=1
    Dim createdBy As String

    'vab variables
    Dim confirmBoxAlert As VbMsgBoxResult

    msgSave           = "Are you want to save this quotation"
    confirmBoxAlert   = MsgBoxW(msgSave, vbYesNoCancel  +  vbQuestion + vbDefaultButton1, "Add Sales quot")
    quotNo            = ActiveSheet.Range("quot_no").Value
    quotCode          = ActiveSheet.Range("quot_code").Value
    customerId        = ActiveSheet.Range("quot_customer_id").Value
    quotDate          = ActiveSheet.Range("quot_date").Value 'Format(ActiveSheet.Range("quot_date").Value, "dd/mm/yyyy")
    branchId          = ActiveSheet.Range("quot_branch_id").Value
    quotServiceType   = ActiveSheet.Range("quot_service_type").Value 'quot_service_type_id = chart account id
    createdBy         = ActiveSheet.Range("quot_seller").Value

    If (ActiveSheet.Range("quot_branch").Value <> "") Then branchName = MID(ActiveSheet.Range("quot_branch").Value,5,100) Else MsgBox "Branch is requied, try again.":Exit Sub

    locationGroupId   = ActiveSheet.Range("quot_location_group_id").Value
    locationId        = ActiveSheet.Range("quot_location_id").Value
    priceTypeId       = ActiveSheet.Range("quot_price_type_id").Value
    discountTypeId    = ActiveSheet.Range("quot_discount_id").Value
    saleId            = ActiveSheet.Range("quot_seller_id").Value
    shipTo            = ActiveSheet.Range("quot_ship_to").value
    shipTel           = ActiveSheet.Range("quot_ship_telephone").value
    saleName          = IIF(ActiveSheet.Range("quot_seller").Value <> "",MID(ActiveSheet.Range("quot_seller").Value,5,100),"General")

    If (ActiveSheet.Range("quot_customer").Value <> "") Then customerName = MID(ActiveSheet.Range("quot_customer").Value,6,100) Else MsgBox "Customer is requied, try again.":Exit Sub

    salesquotNote  = ActiveSheet.Range("quot_note").Value
    currencyId     = ActiveSheet.Range("quot_currency_id").Value

    If (ActiveSheet.Range("quot_date").Value > 0) Then 
        quotMonth  = month(ActiveSheet.Range("quot_date").Value):quotYear = year(ActiveSheet.Range("quot_date").Value)
    Else
        MsgBox "quot date is requied, try again.":Exit Sub
    End If

    quotWeek          = ActiveSheet.Range("quot_week").Value
    createdDate       = Format(Now(), "yyyy/mm/dd hh:mm:ss")

    vatPercent        = ActiveSheet.Range("quot_vat_percent").Value
    vatSettingId      = IIF(ActiveSheet.Range("quot_vat").Value <> "",MID(ActiveSheet.Range("quot_vat").Value,1,2)*1,1)
    vatCal            = ActiveSheet.Range("quot_vat_cal_id").Value
    totalVat          = FormatNumber(ActiveSheet.Range("quot_total_vat").Value, 2, , , vbTrue)

    totalDeposit      = FormatNumber(ActiveSheet.Range("quot_deposit").Value, 2, , , vbTrue)
    totalDiscount     = FormatNumber(ActiveSheet.Range("quot_discount").Value, 2, , , vbTrue)
    totalAmount       = FormatNumber(ActiveSheet.Range("quot_sub_total_amount").Value, 2, , , vbTrue)
    quotStatus        = FormatNumber(ActiveSheet.Range("quot_status").Value, 2, , , vbTrue)
    totalBalance      = FormatNumber(ActiveSheet.Range("quot_total_amount").Value, 2, , , vbTrue)

    isApprove            = 1 '0:approved,1:not approve
    isClose              = 0 '0:close,1:open
    quotStatus           = 1 '0:inactive,1:active
    approveDate          = quotDate
    approvedBy           = ActiveSheet.Range("quot_seller").Value

    If (discountTypeId=1) Then 'discount amount
        discountAmount   = FormatNumber(ActiveSheet.Range("quot_discount_amount").Value, 2, , , vbTrue)
        discountPercent = 0
    ElseIf (discountTypeId=2) Then 'discount percent
        discountAmount  = 0
        discountPercent  = FormatNumber(ActiveSheet.Range("quot_discount_percent").Value, 2, , , vbTrue)
    Else 'no discount
        discountAmount  = 0
        discountPercent = 0
    End If

    exchangeRate  = IIF(ActiveSheet.Range("quot_exchange_rate").Value > 0,ActiveSheet.Range("quot_exchange_rate").Value,4000)

    ' totalDeposit      = 0
    ' totalBalance      = totalAmount + totalVat - (totalDiscount + totalDeposit)
    Set activeWorkbook   = Workbooks("index.xlsm")
    Set ws_add_quote     = activeWorkbook.Sheets("AddQuotation")
    Set ws_product       = activeWorkbook.Sheets("ProductList")
    Set rngProductList   = ws_product.Range("C8:AA" & ws_product.Cells(Rows.Count,"C").End(xlUp).Row)

    If confirmBoxAlert = vbYes And checkDatabaseFile = TRUE  Then

        Set ws_file_setting = activeWorkbook.Sheets("FilesSetting")
        databasePath        = ws_file_setting.Range("database_path").Value
        databaseFile        = databasePath & "database_kscm.xlsm"
        dataInputPath       = ws_file_setting.Range("data_input_path").value

        If (IsWorkbookOpen(CStr(databaseFile)) = FALSE) Then Set wbDatabase = Workbooks.Open(databaseFile)  'add here the path of your text file
        Run resetAllFilter()
        Run resetWorkSheetsFilter()

        If quotStatus > 0 Then
            If IsEmpty(quotDate) Or IsEmpty(priceTypeId) Or IsEmpty(customerId) Or totalAmount = 0 Then
                MsgBox "Please Select require field, try again.":Exit Sub
            Else
                If totalAmount > 0 Then
                    '***Start save quotation***
                    Set ws_quot_data     = wbDatabase.Sheets("QuoteData")
                    Set ws_quot_detail   = wbDatabase.Sheets("QuoteDetailData")
                    Set ws_quot_service  = wbDatabase.Sheets("QuoteServiceData")

                    Set quotData         = ws_quot_data.Range("C8:AJ8")
                    quotId               = ws_quot_data.Cells(Rows.Count, "C").End(xlUp).Row - 6

                    Set quotDetailData   = ws_quot_detail.Range("C8:Z8")
                    quotDetailId         = ws_quot_detail.Cells(Rows.Count, "C").End(xlUp).Row - 6
                    quotServiceId        = ws_quot_service.Cells(Rows.Count, "C").End(xlUp).Row - 6

                    Set item_row         = activeWorkbook.Sheets("AddQuotation").Range("I8:AM87")

                    'insert quotation data
                    If (totalVat<=0) Then vatCal=0:vatSettingId=1:vatPercent=0

                    quotData.Cells(quotId,1)   = quotId 'id
                    quotData.Cells(quotId,2)   = quotCode 'quot code
                    quotData.Cells(quotId,3)   = quotDate 'quot date
                    quotData.Cells(quotId,4)   = companyId 'company id
                    quotData.Cells(quotId,5)   = branchId 'branch id
                    quotData.Cells(quotId,6)   = customerId 'customer id
                    quotData.Cells(quotId,7)   = customerName 'customer name
                    quotData.Cells(quotId,8)   = quotServiceType 'service type
                    quotData.Cells(quotId,9)   = currencyId 'currency id
                    quotData.Cells(quotId,10)  = priceTypeId 'price type id
                    quotData.Cells(quotId,11)  = exchangeRate 'exchange rate

                    quotData.Cells(quotId,12)  = IIF(vatPercent>0,vatPercent,"") 'vat percent
                    quotData.Cells(quotId,13)  = IIF(vatSettingId=1,1,vatSettingId) 'vat setting id
                    quotData.Cells(quotId,14)  = IIF(vatCal>0,vatCal,"") 'vat calculate before and after discount
                    quotData.Cells(quotId,15)  = discountAmount 'discount amount
                    quotData.Cells(quotId,16)  = discountPercent 'discount percent

                    quotData.Cells(quotId,17)  = totalAmount 'sub total
                    quotData.Cells(quotId,18)  = totalVat 'total vat
                    quotData.Cells(quotId,19)  = totalDiscount 'total discount
                    quotData.Cells(quotId,20)  = totalDeposit 'total deposit
                    quotData.Cells(quotId,21)  = totalBalance 'total amount

                    quotData.Cells(quotId,22)  = shipTo 'ship to
                    quotData.Cells(quotId,23)  = shipTel 'ship telephone
                    quotData.Cells(quotId,24)  = salesquotNote 'note
                    quotData.Cells(quotId,25)  = createdDate 'created
                    quotData.Cells(quotId,26)  = createdBy 'created by
                    quotData.Cells(quotId,27)  = approveDate 'approved
                    quotData.Cells(quotId,28)  = approvedBy 'approved by
                    quotData.Cells(quotId,29)  = isClose 'is close
                    quotData.Cells(quotId,30)  = isApprove 'is approve
                    quotData.Cells(quotId,31)  = quotStatus 'quotStatus
                    quotData.Cells(quotId,32)  = quotWeek 'week
                    quotData.Cells(quotId,33)  = quotMonth 'month
                    quotData.Cells(quotId,34)  = quotYear 'year

                    For a = 1 To item_row.Rows.Count
                        If item_row.Cells(a,1) <> "" Then 'old condition => WorksheetFunction.Count(rng.Rows(a)) <> 0
                            'insert quotation detail
                            productId           = item_row.Cells(a,1)
                            productCode         = item_row.Cells(a,3)
                            productName         = Application.VLookup(CInt(productId), rngProductList, 6, False) 'MID(Split(item_row.Cells(a,5),"#")(0),7,100)
                            qty                 = item_row.Cells(a, 6) * 1
                            qtyFree             = item_row.Cells(a, 7) * 1
                            productUoM          = item_row.Cells(a,8)
                            lotsNumber          = item_row.Cells(a,9)
                            expiredDate         = item_row.Cells(a,10)
                            newUnitPrice        = item_row.Cells(a,12)
                            unitPriceByUom      = item_row.Cells(a,13)
                            disItem             = CDec(item_row.Cells(a,15))
                            totalPrice          = FormatNumber(item_row.Cells(a,17), 4, , , vbTrue)
                            remark              = item_row.Cells(a,18)
                            conversion          = IIF(item_row.Cells(a,19)>0,item_row.Cells(a,19),1)
                            smallValUom         = item_row.Cells(a,20)
                            totalDisItem        = FormatNumber(item_row.Cells(a,21), 4, , , vbTrue)
                            unitCostByUom       = FormatNumber(item_row.Cells(a,22), 4, , , vbTrue)
                            'unitCostBigUom      = Format(item_row.Cells(a,23), 4, , , vbTrue)
                            unitPriceBigUom     = FormatNumber(item_row.Cells(a,24), 4, , , vbTrue)
                            itemType            = item_row.Cells(a,25) '1 : product, 2:service
                            unitPrice           = IIF(newUnitPrice > 0,FormatNumber(newUnitPrice, 4, , , vbTrue),FormatNumber(unitPriceByUom, 4, , , vbTrue))

                            If (itemType =1) Then
                                quotDetailData.Cells(quotDetailId, 1)   = quotDetailId 'id
                                quotDetailData.Cells(quotDetailId, 2)   = quotId 'quot id
                                quotDetailData.Cells(quotDetailId, 3)   = quotCode 'quot number
                                quotDetailData.Cells(quotDetailId, 4)   = quotDate 'quot date
                                quotDetailData.Cells(quotDetailId, 5)   = customerId 'customer id
                                quotDetailData.Cells(quotDetailId, 6)   = productId 'product id
                                quotDetailData.Cells(quotDetailId, 7)   = productCode 'barcode product
                                quotDetailData.Cells(quotDetailId, 8)   = productName 'item description/service
                                quotDetailData.Cells(quotDetailId, 9)   = qty 'qty
                                quotDetailData.Cells(quotDetailId, 10)  = qtyFree 'qty free
                                quotDetailData.Cells(quotDetailId, 11)  = productUoM 'uom
                                quotDetailData.Cells(quotDetailId, 12)  = CInt(MID(productUoM,1,3)) 'uom id
                                quotDetailData.Cells(quotDetailId, 13)  = conversion 'uom conversion
                                quotDetailData.Cells(quotDetailId, 14)  = "" 'discount id
                                quotDetailData.Cells(quotDetailId, 15)  = disItem 'discount amount
                                quotDetailData.Cells(quotDetailId, 16)  = "" 'discount percent
                                quotDetailData.Cells(quotDetailId, 17)  = unitCostByUom 'unit cost
                                quotDetailData.Cells(quotDetailId, 18)  = unitPrice 'unit price
                                quotDetailData.Cells(quotDetailId, 19)  = disItem 'discount total price
                                quotDetailData.Cells(quotDetailId, 20)  = totalPrice 'total price
                                quotDetailData.Cells(quotDetailId, 21)  = 1 'quotStatus
                                quotDetailData.Cells(quotDetailId, 22)  = quotWeek 'week
                                quotDetailData.Cells(quotDetailId, 23)  = quotMonth 'month
                                quotDetailData.Cells(quotDetailId, 24)  = quotYear 'year
                                quotDetailId = quotDetailId + 1
                            ElseIf (itemType = 2) Then
                                ws_quot_service.Cells(quotServiceId + 7, "C")  = quotServiceId 'id
                                ws_quot_service.Cells(quotServiceId + 7, "D")  = quotId 'quot id
                                ws_quot_service.Cells(quotServiceId + 7, "E")  = quotCode 'quot number
                                ws_quot_service.Cells(quotServiceId + 7, "F")  = quotDate 'quot date
                                ws_quot_service.Cells(quotServiceId + 7, "G")  = customerId 'customer id
                                ws_quot_service.Cells(quotServiceId + 7, "H")  = productId 'service id
                                ws_quot_service.Cells(quotServiceId + 7, "I")  = productCode 'service code
                                ws_quot_service.Cells(quotServiceId + 7, "J")  = productName 'service name
                                ws_quot_service.Cells(quotServiceId + 7, "K")  = qty 'qty
                                ws_quot_service.Cells(quotServiceId + 7, "L")  = productUoM 'uom
                                ws_quot_service.Cells(quotServiceId + 7, "M")  = CInt(Mid(productUoM, 1, 3)) 'uom id
                                ws_quot_service.Cells(quotServiceId + 7, "N")  = conversion 'uom conversion
                                ws_quot_service.Cells(quotServiceId + 7, "O")  = "" 'discount id
                                ws_quot_service.Cells(quotServiceId + 7, "P")  = disItem 'discount amount
                                ws_quot_service.Cells(quotServiceId + 7, "Q")  = "" 'discount percent
                                ws_quot_service.Cells(quotServiceId + 7, "R")  = disItem 'discount total price
                                ws_quot_service.Cells(quotServiceId + 7, "S")  = unitCostByUom 'unit cost
                                ws_quot_service.Cells(quotServiceId + 7, "T")  = unitPrice 'unit price
                                ws_quot_service.Cells(quotServiceId + 7, "U")  = totalPrice 'total price
                                ws_quot_service.Cells(quotServiceId + 7, "V")  = 1 'quotStatus
                                ws_quot_service.Cells(quotServiceId + 7, "W")  = quotWeek 'week
                                ws_quot_service.Cells(quotServiceId + 7, "X")  = quotMonth 'month
                                ws_quot_service.Cells(quotServiceId + 7, "Y")  = quotYear 'year
                                quotServiceId = quotServiceId + 1
                            End If
                            
                        End If
                    Next a
                    '*******End save quotation*******
                End If

                '***********Reset field after save*****************
                activeWorkbook.Sheets("AddQuotation").Range("quot_column_product").Value = ""
                activeWorkbook.Sheets("AddQuotation").Range("quot_qty").Value = ""
                activeWorkbook.Sheets("AddQuotation").Range("quot_qty_free").Value =""
                activeWorkbook.Sheets("AddQuotation").Range("quot_column_uom").Value = ""
                activeWorkbook.Sheets("AddQuotation").Range("quot_column_new_unit_price").Value = ""
                activeWorkbook.Sheets("AddQuotation").Range("quot_discount_by_item").Value = ""
                activeWorkbook.Sheets("AddQuotation").Range("quot_note").Value = ""
                activeWorkbook.Sheets("AddQuotation").Range("quot_customer").value = activeWorkbook.Sheets("AddQuotation").Range("F11").value
                activeWorkbook.Sheets("AddQuotation").Range("quot_column_expired_date").Value = ""
                activeWorkbook.Sheets("AddQuotation").Range("quot_column_lote_number").Value = ""
                activeWorkbook.Sheets("AddQuotation").Range("quot_column_remark").Value = ""

                '**************Go to sheet quotation after save********************
                ws_quot_data.Select
                ws_quot_data.Range("C" & ws_quot_data.Cells(Rows.Count, "C").End(xlUp).Row & ":" & "AJ" & ws_quot_data.Cells(Rows.Count, "C").End(xlUp).Row).Select 'Select New insert quot row
                ' ws_quot_data.Rows(ActiveSheet.Cells(Rows.Count, "B").End(xlUp).Row).Select 'Select all row
                ' Run "PRint_Click"

                wbDatabase.Save '**************Save workbook database********************
                OnEnd
                MsgBox "Quotation " & quotCode & " saved successful."
                Exit Sub
            End If
        End If
    Else
        Exit Sub
    End If
End Sub

Private Sub todayPickerDate()
   ActiveSheet.Range("quot_exchange_rate").Value = Format(Now(), "mm/dd/yyyy")
End Sub

Private Sub getQuotExchangeRateNBC()
    ActiveSheet.Range("quot_exchange_rate").Value = Sheets("NBC_Exchange_Rate").Range("ExchangeRateToday").Value
End Sub

Private Sub addSeller()
   Run resetAllFilter()
   frmAddSeller.Show
End Sub

Private Sub addShipTo()
   Run resetAllFilter()
   frmAddShipTo.Show
End Sub
