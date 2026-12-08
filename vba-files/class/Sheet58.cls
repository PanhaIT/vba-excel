VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet58"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

'******sales by service data
' C.Id
' D.Invoice ID
' E.Tax Inv No
' F.Invoice No
' G.Invoice Date
' H.Customer ID
' I.Service code
' J.Service Description
' K.Qty
' L.Qty Free
' M.Uom Id
' N.Conversion
' O.Dis ID
' P.Dis Percent
' Q.Dis Amount
' R.Unit Cost
' S.Unit Price
' T.Total Price
' U.Remark
' V.Week
' W.Month
' X.Year
' Y.Status

Private Sub OnStart()
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual 'xlCalculationManual , xlAutomatic
    Application.DisplayStatusBar = False
    Application.ScreenUpdating = False
    ' Application.DisplayAlerts = False
    ' Application.StatusBar = False
    Application.AskToUpdateLinks = False
End Sub

Private Sub OnEnd()
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayStatusBar = True
    ' Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ' Application.StatusBar = True
    Application.AskToUpdateLinks = True
End Sub

Private Sub InvoiceComboBox_Change()
    ' OnStart
    'workbook , worksheet variable
    Dim activeWorkbook As Workbook, wbDatabase As Workbook
    Dim ws_file_setting As Worksheet, ws_print_invoice As Worksheet, ws_gld As Worksheet, ws_gl,ws As Worksheet
    Dim ws_inv_data As Worksheet, ws_inv_item_data As Worksheet, ws_inv_service_data As Worksheet

    'loop variable
    Dim i As Long, j As Long, k As Long, m As Long, LastRow As Long

    'customer variable
    Dim lastRowCustomer As Integer, customerId As Integer
    Dim customerName As String, customerNameEn As String, customerNameKh As String, customerAddressKh As String, customerTel As String, customerEmail As String, customerTinNumber As String

    'invoice variable
    Dim invoiceDate As Date, invoiceDueDate As Date
    Dim statusNote As String, priceTypeId As String, discountTypeId As String, invoiceCode As String, salesInvoiceNote As String
    Dim vatCal As Integer, vatPercent As Integer, netDays As Integer, paymentTermId As Integer, conversion As Integer
    Dim invId As Integer, invDetailId As Integer, exchangeRate As Integer, lastInvoiceDetailId As Integer, lastInvServiceId As Integer
    Dim arrSalesInvoice As Variant
    Dim invoiceId As Long

    'invoice detail variable
    Dim rngInvoiceId As Range, criteriaRange1 As Range, criteriaRange2 As Range
    Dim countService As Integer, countItem As Integer
    Dim arrInvoiceDetailId As Variant, arrInvoiceServiceId As Variant

    'amount variable
    Dim totalAmountt As Double, unitPricet As Double, totalPricet As Double, totalDeposit As Double, totalDiscount As Double
    Dim grandTotalAmount As Double, totalDisItemt As Double, disItemt As Double, totalVat As Double, totalAmount As Double

    'Product variable
    Dim countInvoiceServiceItem As Integer, countInvoiceDetailItem As Integer,countInvoiceNo As Integer, productId As Integer, convertion As Integer, lastRowUom As Integer
    Dim productCode As String, productName As String, productUoM As String
    Dim rngUom As Range, rangeInvoiceList As Range, rangePrintInvItem As Range
    Dim qtyStock As Long, qty As Long, qtyFree As Long

    'branch variablbe
    Dim branchListRange As Range
    Dim lastRowBranch As Integer, branchId As Integer
    Dim branchName As String, bankName As String,accountName As String,accountNo As String
    Dim branchAddressKh As String,branchTel As String,branchEmail As String

    'setting variable
    Dim customerListRange As Range, paymentTermRange As Range
    Dim databasePath As String, databaseFile As String

    Set activeWorkbook     = Workbooks("index.xlsm")
    Set ws_print_invoice   = activeWorkbook.Sheets("PrintInvoice")
    Set rangePrintInvItem  = ws_print_invoice.Range("print_inv_items")

    If (Me.InvoiceComboBox.Value <> "Please select invoice code" And Me.InvoiceComboBox.Value <> "") Then 'checkDatabaseFile = TRUE And 
        ws_print_invoice.Range("Q26:AP143").Value = ""
        Set ws_file_setting = activeWorkbook.Sheets("FilesSetting")
        databasePath        = ws_file_setting.Range("database_path").Value
        databaseFile        = databasePath & "database_kscm.xlsm"

        'If (IsWorkbookOpen(databaseFile) = FALSE) Then
        '    Set wbDatabase = Workbooks.Open(databaseFile)  'add here the path of your text file
        'End If

        Set wbDatabase          = Workbooks("database_kscm.xlsm")
        Set ws_inv_data         = wbDatabase.Sheets("SaleInvoiceData")
        Set ws_inv_item_data    = wbDatabase.Sheets("SalesByItemData")
        Set ws_inv_service_data = wbDatabase.Sheets("SalesByServiceData")

        lastInvoiceDetailId     = ws_inv_item_data.Cells(Rows.Count, "C").End(xlUp).Row
        lastInvServiceId        = ws_inv_service_data.Cells(Rows.Count, "C").End(xlUp).Row

        arrSalesInvoice         = ws_inv_data.Range("C8:C" & ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row)
        arrInvoiceDetailId      = ws_inv_item_data.Range("C8:C" & lastInvoiceDetailId)
        arrInvoiceServiceId     = ws_inv_service_data.Range("C8:C" & lastInvServiceId)

        Set rangeInvoiceList     = ws_inv_data.Range("C8:AI" & ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row)
        'Set rangeInvDetailId    = ws_inv_item_data.Range("C8:C" & lastInvoiceDetailId)
        'Set rangeInvoiceDetail  = ws_inv_item_data.Range("C8:AB" & lastInvoiceDetailId)
        'Set rangeInvServiceId   = ws_inv_service_data.Range("C8:C" & lastInvServiceId)
        'Set rangeInvoiceService = ws_inv_service_data.Range("C8:Y" & lastInvServiceId)

        'countInvoiceServiceItem = Application.CountA(rangeInvServiceId)
        invoiceId         = CInt(Split(Me.InvoiceComboBox.Value,"#")(1))
        invoiceCode       = Split(Me.InvoiceComboBox.Value,"#")(0)

        If numberIsInArray(invoiceId,arrSalesInvoice) Then
            If numberIsInArray(invoiceId,arrInvoiceDetailId) OR numberIsInArray(invoiceId,arrInvoiceServiceId) Then
                paymentTermId     = Application.VLookup(invoiceId, rangeInvoiceList, 13, False)

                customerId        = Application.VLookup(invoiceId, rangeInvoiceList, 12, False)
                invoiceDate       = Format(Application.VLookup(invoiceId, rangeInvoiceList, 4, False), "yyyy/mm/dd")
                
                branchId          = Application.VLookup(invoiceId, rangeInvoiceList, 6, False)
                branchName        = ""
                customerName      = Application.VLookup(invoiceId, rangeInvoiceList, 17, False)
                salesInvoiceNote  = Application.VLookup(invoiceId, rangeInvoiceList, 29, False)

                vatPercent        = Application.VLookup(invoiceId, rangeInvoiceList, 21, False)
                vatCal            = Application.VLookup(invoiceId, rangeInvoiceList, 22, False)
                totalVat          = Application.VLookup(invoiceId, rangeInvoiceList, 24, False)

                exchangeRate      = Application.VLookup(invoiceId, rangeInvoiceList, 18, False)
                totalAmount       = Application.VLookup(invoiceId, rangeInvoiceList, 23, False) 
                totalDiscount     = Application.VLookup(invoiceId, rangeInvoiceList, 25, False)
                totalDeposit      = Application.VLookup(invoiceId, rangeInvoiceList, 26, False)
                grandTotalAmount  = Application.VLookup(invoiceId, rangeInvoiceList, 27, False)

                lastRowCustomer   = activeWorkbook.Sheets("CustomerList").Cells(Rows.Count, "C").End(xlUp).Row
                lastRowBranch     = activeWorkbook.Sheets("Branch").Cells(Rows.Count, "C").End(xlUp).Row
                lastRowUom        = activeWorkbook.Sheets("UoM").Cells(Rows.Count, "C").End(xlUp).Row

                Set customerListRange   = activeWorkbook.Sheets("CustomerList").Range("C5:P" & lastRowCustomer)
                Set branchListRange     = activeWorkbook.Sheets("Branch").Range("C7:AF" & lastRowBranch)
                Set paymentTermRange    = activeWorkbook.Sheets("Setting").Range("payment_term_list")
                Set rngUom              = activeWorkbook.Sheets("UoM").Range("C8:I" & lastRowUom)
                
                netDays                 = Application.VLookup(paymentTermId, paymentTermRange, 3, False)
                invoiceDueDate          = IIF(Not IsEmpty(netDays),DateAdd("d", netDays, invoiceDate), invoiceDate)

                customerNameEn          = Application.VLookup(customerId, customerListRange, 5, False)
                customerNameKh          = Application.VLookup(customerId, customerListRange, 6, False)
                customerAddressKh       = Application.VLookup(customerId, customerListRange, 9, False)
                customerTel             = CStr(Application.VLookup(customerId, customerListRange, 7, False))
                customerEmail           = Application.VLookup(customerId, customerListRange, 10, False)
                customerTinNumber       = Application.VLookup(customerId, customerListRange, 12, False)

                bankName                = Split(Application.VLookup(branchId, branchListRange, 6, False),",")(0)
                accountName             = Split(Application.VLookup(branchId, branchListRange, 6, False),",")(1)
                accountNo               = Split(Application.VLookup(branchId, branchListRange, 6, False),",")(2)
                branchAddressKh         = Application.VLookup(branchId, branchListRange, 22, False)
                branchTel               = CStr(Application.VLookup(branchId, branchListRange, 18, False))
                branchEmail             = Application.VLookup(branchId, branchListRange, 20, False)

                'Invoice Information
                ws_print_invoice.Range("print_inv_id").Value = invoiceId
                ws_print_invoice.Range("print_inv_code").Value = invoiceCode
                ws_print_invoice.Range("print_inv_date").Value = invoiceDate
                ws_print_invoice.Range("print_inv_due_date").Value = invoiceDueDate
                
                ws_print_invoice.Range("print_inv_exchange_rate").Value = exchangeRate
                ws_print_invoice.Range("print_inv_payment_term_id").Value = paymentTermId
                ws_print_invoice.Range("print_inv_payment_net_days").Value = netDays
                ws_print_invoice.Range("print_inv_note").Value = salesInvoiceNote

                'Amount Information
                ws_print_invoice.Range("print_inv_sub_total").Value = totalAmount
                ws_print_invoice.Range("print_inv_sub_total_kh").Value = totalAmount * exchangeRate
                ws_print_invoice.Range("print_inv_toal_discount").Value = totalDiscount
                ws_print_invoice.Range("print_inv_toal_discount_kh").Value = totalDiscount * exchangeRate
                ws_print_invoice.Range("print_inv_toal_deposit").Value = totalDeposit
                ws_print_invoice.Range("print_inv_toal_vat").Value = totalVat
                ws_print_invoice.Range("print_inv_grand_total").Value = grandTotalAmount
                ws_print_invoice.Range("print_inv_grand_total_kh").Value = grandTotalAmount * exchangeRate

                'Branch information
                ws_print_invoice.Range("print_inv_bank_name").Value = bankName
                ws_print_invoice.Range("print_inv_account_name").Value = accountName
                ws_print_invoice.Range("print_inv_account_no").Value = accountNo
                ws_print_invoice.Range("print_inv_branch_address_kh").Value = branchAddressKh
                ws_print_invoice.Range("print_inv_branch_telephone").Value = branchTel
                ws_print_invoice.Range("print_inv_branch_email").Value = branchEmail
                
                'Customer Information
                ws_print_invoice.Range("print_inv_customer_name_kh").Value = customerNameKh
                ws_print_invoice.Range("print_inv_customer_name_en").Value = customerNameEn
                ws_print_invoice.Range("print_inv_customer_address_kh").Value = customerAddressKh
                ws_print_invoice.Range("print_inv_customer_tel").Value = customerTel
                ws_print_invoice.Range("print_inv_customer_email").Value = customerEmail
                ws_print_invoice.Range("print_inv_customer_tin_number").Value = customerTinNumber
                
                ws_print_invoice.Range("C27" & ":C" & rangePrintInvItem.Rows.Count + 26).EntireRow.Hidden = False 'Show all row in range print invoice
                
                If numberIsInArray(invoiceId,arrInvoiceDetailId) Then
                    ' *******advanced filter item data************
                    Dim rngInvItem As Range
                    Dim rngSearchCriteria As Range
                    Dim rngInvItemNoHead As Range

                    'define the database and criteria ranges
                    If ws_inv_item_data.FilterMode Then ws_inv_item_data.ShowAllData
                    On Error Resume Next
                    ActiveSheet.ShowAllData
                    On Error GoTo 0

                    Set rngInvItem = ws_inv_item_data.Range("C7:AB" & lastInvoiceDetailId) 'database range
                    Set rngSearchCriteria = ws_print_invoice.Range("Q20:AP21") 'Q20:AP21
                    
                    'filter the database using the criteria
                    rngInvItem.AdvancedFilter Action:=xlFilterInPlace, CriteriaRange:=rngSearchCriteria, Unique:=False

                    ' 2. Exclude the header row using Offset(1, 0) and Resize
                    On Error Resume Next ' Handles cases where 0 rows match the filter
                        Set rngInvItemNoHead = rngInvItem.Offset(1, 0).Resize(rngInvItem.Rows.Count - 1).SpecialCells(xlCellTypeVisible)
                    On Error GoTo 0

                    If Not rngInvItemNoHead Is Nothing Then
                        rngInvItemNoHead.Copy Destination:=ws_print_invoice.Range("Q27:AP27")
                        countInvoiceDetailItem  = Application.CountA(ws_print_invoice.Range("Q27:Q" & ws_print_invoice.Cells(Rows.Count, "Q").End(xlUp).Row))
                    Else
                        countInvoiceDetailItem = 0
                    End If

                    ' 3. Copy and paste to the next empty row on the destination sheet
                    If ws_inv_item_data.FilterMode Then ws_inv_item_data.ShowAllData
                End If   

                Dim rowCount As Long:rowCount = 0
                If numberIsInArray(invoiceId,arrInvoiceServiceId) Then
                    '*******advanced filter service data************
                    Dim rngInvService As Range
                    Dim rngSearchServiceCriteria As Range
                    Dim rngInvServiceNoHead As Range
                    Dim colCount As Long

                    Set rngInvService = ws_inv_service_data.Range("C7:Y" & lastInvServiceId) 'database range
                    Set rngSearchServiceCriteria = ws_print_invoice.Range("Q18:AM19") 'Q20:AP21

                    'filter the database using the criteria
                    rngInvService.AdvancedFilter Action:=xlFilterInPlace, CriteriaRange:=rngSearchServiceCriteria, Unique:=False

                    ' 2. Exclude the header row using Offset(1, 0) and Resize
                    On Error Resume Next ' Handles cases where 0 rows match the filter
                        Set rngInvServiceNoHead = rngInvService.Offset(1, 0).Resize(rngInvService.Rows.Count - 1).SpecialCells(xlCellTypeVisible)
                    On Error GoTo 0

                    '************Resize array service much sales invoice by item column************

                    ' Exit if no visible rows remain after filtering
                    If ws_inv_service_data.FilterMode Then ws_inv_service_data.ShowAllData 'clear filter on the source sheet
                    
                    If rngInvServiceNoHead Is Nothing Then
                        rowCount = 0
                    Else
                        Dim sourceArr, desArr, arrHeader1, arrHeader2 As Variant
                        Dim r,c, insertAfterCol1 ,numNewCols1 ,insertAfterCol2,numNewCols2 As Long

                        ' Convert the multi-area visible range into a 2D Variant array
                        sourceArr = VisibleRangeToArray(rngInvServiceNoHead)

                        ' 1. Define the new headers to insert after Column U (Column 21)
                        arrHeader1          = Array("Invoice Service ID") 'insert header after column D (column 4)
                        arrHeader2          = Array("Lote Number", "Expired Date") 'insert header after column T (column 20)

                        insertAfterCol1     = 2 'insert between columns D and E (after column D)
                        insertAfterCol2     = 19 'insert between columns T and U (after column T)
                        numNewCols1         = UBound(arrHeader1) - LBound(arrHeader1) + 1
                        numNewCols2         = UBound(arrHeader2) - LBound(arrHeader2) + 1

                        ' 2. Load existing data into a 1-based 2D array (assumes headers are in Row 1)
                        rowCount            = UBound(sourceArr, 1) 'total row service data
                        colCount            = UBound(sourceArr, 2) 'total column service data
   
                        ReDim desArr(1 To rowCount, 1 To colCount + numNewCols1 + numNewCols2)

                        ' 4. Loop through rows and columns to map data and insert headers
                        For r = 1 To rowCount
                            For c = 1 To colCount
                                If c > insertAfterCol1 And c <= insertAfterCol2 Then
                                    desArr(r, c + numNewCols1) = sourceArr(r, c)
                                    If c = 3 Then
                                        desArr(r, insertAfterCol1 + 1) = "" 'invoice service id
                                    End If
                                ElseIf c >= insertAfterCol2 Then
                                    ' Shift columns after the second insertion point
                                    If c = 20 Then
                                        desArr(r, insertAfterCol2 + 1) = "" 'lots number
                                    End If
                                    If c = 21 Then
                                        desArr(r, insertAfterCol2 + 2) = "" 'expired date
                                    End If
                                    desArr(r, c + numNewCols1 + numNewCols2) = sourceArr(r, c)
                                Else
                                    desArr(r, c) = sourceArr(r, c)
                                End If
                            Next c
                        Next r
                        ws_print_invoice.Range("Q" & countInvoiceDetailItem + 27).Resize(rowCount, colCount + numNewCols1 + numNewCols2).Value = desArr
                    End If

                    If ws_inv_service_data.FilterMode Then ws_inv_service_data.ShowAllData 'clear filter on the source sheet
                End If

                lastRow = countInvoiceDetailItem + rowCount + 27
                ws_print_invoice.Range("C" & lastRow & ":C" & rangePrintInvItem.Rows.Count + 26).EntireRow.Hidden = True 'Hide empty row
                ' OnEnd
            End If
        End If
    Else
        ws_print_invoice.Range("Q26:AP143").Value = ""
    End If
End Sub

Private Sub TaxInvoiceComboBox_Change()
    ' OnStart
    'workbook, worksheet variable
    ' Dim activeWorkbook, wbDatabase As Workbook
    ' Dim ws_file_setting, ws_print_invoice, ws_cus, ws_gld, ws_gl, ws, ws_inv_data, ws_inv_item_data,ws_inv_service_data As Worksheet

    ' 'loop variable
    ' Dim i,j,k,n,m As Integer

    ' 'customer variable
    ' Dim customerListRange As Range
    ' Dim lastCustomerId,lastRowCustomer As Integer
    ' Dim customerName As String
    ' Dim customerNameEn,customerNameKh,customerAddressKh,customerTel,customerEmail,customerTinNumber As String

    ' 'invoice variable
    ' Dim invoiceDate,invoiceDueDate As Date
    ' Dim statusNote, invoiceCode, salesInvoiceNote As String
    ' Dim rangeInvServiceId, rangeInvoiceService, rangeInvoiceList,rangeInvoiceDetail,paymentTermRange, rangePrintInvItem, rangeInvDetailId, rngInvoiceList As Range
    ' Dim lastInvoiceDetailId, lastInvoiceId, invoiceId, netDays, paymentTermId, exchangeRate,lastInvServiceId As Integer

    ' 'invoice detail variable
    ' Dim rngInvoiceId, criteriaRange1, criteriaRange2 As Range
    ' Dim countInvoiceServiceItem, countService, countItem As Integer

    ' 'amount variable
    ' Dim totalDis, totalVat, subTotal, unitPrice, totalPrice, totalDeposit,grandTotalAmount As Double

    ' 'Product variable
    ' Dim productCode, productName, productUoM As String
    ' Dim rngUom, item_row As Range
    ' Dim conversion, countInvoiceDetailItem, qty, qtyFree, lastRowUom As Integer

    ' 'branch variablbe
    ' Dim bankName,accountName,accountNo,branchAddressKh,branchTel,branchEmail,branchName As String
    ' Dim branchListRange As Range
    ' Dim branchId,lastRowRngPrintInv,lastRow, lastRowBranch As Integer
    
    ' 'setting variable
    ' Dim priceTypeId,discountTypeId, databasePath, databaseFile As String
    
    ' Set activeWorkbook      = Workbooks("index.xlsm")
    ' Set ws_print_invoice    = activeWorkbook.Sheets("PrintInvoice")
    ' Set rangePrintInvItem   = ws_print_invoice.Range("print_inv_items")
    ' Set rngInvoiceId       = ws_print_invoice.Range("A27:B117")

    ' lastRowCustomer = activeWorkbook.Sheets("CustomerList").Cells(Rows.Count, "C").End(xlUp).Row
    ' lastRowBranch   = activeWorkbook.Sheets("Branch").Cells(Rows.Count, "C").End(xlUp).Row
    ' lastRowUom      = activeWorkbook.Sheets("UoM").Cells(Rows.Count, "C").End(xlUp).Row

    ' Set customerListRange   = activeWorkbook.Sheets("CustomerList").Range("C5:P" & lastRowCustomer)
    ' Set branchListRange     = activeWorkbook.Sheets("Branch").Range("C7:AF" & lastRowBranch)
    ' Set paymentTermRange    = activeWorkbook.Sheets("Setting").Range("payment_term_list")
    ' Set rngUom              = activeWorkbook.Sheets("UoM").Range("C8:I" & lastRowUom)
    
    ' If (Me.TaxInvoiceComboBox.Value <> "Please select tax invoice code" And Me.TaxInvoiceComboBox.Value <> "") Then
    '     rngInvoiceId.ClearContents

    '     ws_print_invoice.Range("C27" & ":C" & rangePrintInvItem.Rows.Count + 26).EntireRow.Hidden = False 'Show all row in range print invoice

    '     Set ws_file_setting = activeWorkbook.Sheets("FilesSetting")
    '     databasePath        = ws_file_setting.Range("database_path").Value
    '     databaseFile        = databasePath & "database_kscm.xlsm"

    '     ' If (IsWorkbookOpen(databaseFile) = FALSE) Then
    '     '     Set wbDatabase = Workbooks.Open(databaseFile)  'add here the path of your text file
    '     ' End If

    '     Set wbDatabase          = Workbooks("database_kscm.xlsm")
    '     Set ws_inv_data         = wbDatabase.Sheets("SaleInvoiceData")
    '     Set ws_inv_item_data    = wbDatabase.Sheets("SalesByItemData")
    '     Set ws_inv_service_data = wbDatabase.Sheets("SalesByServiceData")

    '     lastInvoiceId           = ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row
    '     lastInvoiceDetailId     = ws_inv_item_data.Cells(Rows.Count, "C").End(xlUp).Row
    '     lastInvServiceId        = ws_inv_service_data.Cells(Rows.Count, "C").End(xlUp).Row

    '     Set rangeInvoiceList    = ws_inv_data.Range("D8:AI" & lastInvoiceDetailId) 'invoice_list2

    '     Set rangeInvDetailId    = ws_inv_item_data.Range("C8:C" & lastInvoiceDetailId)
    '     Set rangeInvoiceDetail  = ws_inv_item_data.Range("C8:AB" & lastInvoiceDetailId)

    '     Set rangeInvServiceId   = ws_inv_service_data.Range("C8:C" & lastInvServiceId)
    '     Set rangeInvoiceService = ws_inv_service_data.Range("C8:Y" & lastInvServiceId)

    '     countInvoiceDetailItem  = Application.CountA(rangeInvDetailId)
    '     countInvoiceServiceItem = Application.CountA(rangeInvServiceId)
    '     invoiceCode             = Me.TaxInvoiceComboBox.Value

    '     Set rngInvoiceList      = ws_inv_data.Range("C8:AI" & ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row)
    '     Set ws_cus              = activeWorkbook.Sheets("CustomerList")
    '     lastCustomerId          = ws_cus.Cells(Rows.Count, "C").End(xlUp).Row
    '     Set customerListRange   = ws_cus.Range("C5:P" & lastCustomerId)

    '     Dim arrCustomerId As Variant
    '     Dim arrCusName, arrInvoiceCode As String

    '     arrCusName     = ""
    '     arrInvoiceCode = ""
    '     exchangeRate   = Application.VLookup(invoiceCode, rangeInvoiceList, 17, False)
    '     Dim customerId As Variant
    '     Dim dict As Object
    '     Set dict = CreateObject("Scripting.Dictionary")
    '     For i = 1 To lastInvoiceId
    '         If rngInvoiceList.Cells(i, 1) <> "" Then
    '             If rngInvoiceList.Cells(i, 2) = invoiceCode Then
    '                 'Get unique invoice code value
    '                 If Not dict.Exists(rngInvoiceList.Cells(i, 3)) And rngInvoiceList.Cells(i, 3) <> "" Then
    '                     arrInvoiceCode = arrInvoiceCode & rngInvoiceList.Cells(i, 3) & " , "
    '                     dict.Add rngInvoiceList.Cells(i, 3), True ' Track that this value is processed
    '                 End If
    '                 invoiceDate = rngInvoiceList.Cells(i, 4)

    '                 'Count number of customer
    '                 Dim invoiceCodeCriteriaRng As Range
    '                 Dim countTaxCode As Integer
    '                 Set invoiceCodeCriteriaRng = ws_inv_data.Range("D8:D" & ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row) 'column invoice code
    '                 countTaxCode = Application.COUNTIFS(invoiceCodeCriteriaRng,invoiceCode)

    '                 'Get unique customer name value 
    '                 customerId = rngInvoiceList.Cells(i, 12) 
    '                 If (countTaxCode = 1) Then 
    '                     arrCusName = Application.VLookup(customerId, customerListRange, 6, False) & " , "
    '                 Else
    '                     ' If CInt(rngInvoiceList.Cells(i, 12)) <> CInt(rngInvoiceList.Cells(i + 1, 12)) Then
    '                     If Not dict.Exists(customerId) And customerId <> "" Then
    '                         arrCusName = arrCusName & Application.VLookup(customerId, customerListRange, 6, False) & " , "
    '                         dict.Add customerId, True ' Track that this value is processed
    '                     End If
    '                     ' End If
    '                 End If
    '             End If
    '         End If
    '     Next i
    '     If Len(arrCusName) > 0 Then
    '         arrCusName = Left(arrCusName, Len(arrCusName) - 2)
    '     End If
    '     If Len(arrInvoiceCode) > 0 Then
    '         arrInvoiceCode = Left(arrInvoiceCode, Len(arrInvoiceCode) - 2)
    '     End If

    '     'Branch information
    '     branchId = 1
    '     bankName                = Split(Application.VLookup(branchId, branchListRange, 6, False),",")(0)
    '     accountName             = Split(Application.VLookup(branchId, branchListRange, 6, False),",")(1)
    '     accountNo               = Split(Application.VLookup(branchId, branchListRange, 6, False),",")(2)
    '     branchAddressKh         = Application.VLookup(branchId, branchListRange, 22, False)
    '     branchTel               = Application.VLookup(branchId, branchListRange, 18, False)
    '     branchEmail             = Application.VLookup(branchId, branchListRange, 20, False)

    '     ws_print_invoice.Range("print_inv_bank_name").Value          = bankName
    '     ws_print_invoice.Range("print_inv_account_name").Value       = accountName
    '     ws_print_invoice.Range("print_inv_account_no").Value         = accountNo
    '     ws_print_invoice.Range("print_inv_branch_address_kh").Value  = branchAddressKh
    '     ws_print_invoice.Range("print_inv_branch_telephone").Value   = branchTel
    '     ws_print_invoice.Range("print_inv_branch_email").Value       = branchEmail

    '     'Add customer information
    '     ws_print_invoice.Range("print_inv_customer_name_kh").Value    = arrCusName
    '     ws_print_invoice.Range("print_inv_customer_name_en").Value    = ""
    '     ws_print_invoice.Range("print_inv_customer_address_kh").Value = ""
    '     ws_print_invoice.Range("print_inv_customer_tel").Value        = ""
    '     ws_print_invoice.Range("print_inv_customer_email").Value      = ""
    '     ws_print_invoice.Range("print_inv_customer_tin_number").Value = ""

    '     'Add invoice information
    '     ws_print_invoice.Range("print_inv_code").Value             = invoiceCode
    '     ws_print_invoice.Range("print_inv_date").Value             = invoiceDate
    '     ws_print_invoice.Range("print_inv_due_date").Value         = ""
    '     ' ws_print_invoice.Range("print_inv_note").Value             = arrInvoiceCode
    '     ws_print_invoice.Range("print_inv_exchange_rate").Value    = exchangeRate
    '     ws_print_invoice.Range("print_inv_payment_term_id").Value  = ""
    '     ws_print_invoice.Range("print_inv_payment_net_days").Value = 0

    '     totalDis     = Application.SUMIFS(ws_inv_data.Range("AA8:AA" & lastInvoiceId),ws_inv_data.Range("D8:D" & lastInvoiceId),invoiceCode,ws_inv_data.Range("AD8:AD" & lastInvoiceId),">0") 'SUMIFS(AA8:AA11,D8:D11,D8,AD8:AD11,">0")
    '     totalVat     = Application.SUMIFS(ws_inv_data.Range("Z8:Z" & lastInvoiceId),ws_inv_data.Range("D8:D" & lastInvoiceId),invoiceCode,ws_inv_data.Range("AD8:AD" & lastInvoiceId),">0")  'SUMIFS(Z8:Z11,D8:D11,D8,AD8:AD11,">0")
    '     totalDeposit = 0

    '     If countInvoiceDetailItem > 0 OR countInvoiceServiceItem > 0 Then
    '         k = 0
    '         subTotal = 0
    '         For j = 1 To countInvoiceDetailItem
    '             If (rangeInvoiceDetail.Cells(j, 4) = invoiceCode) Then
    '                 productCode           = rangeInvoiceDetail.Cells(j, 8)
    '                 productName           = rangeInvoiceDetail.Cells(j, 9) 'MID(Split(rangeInvoiceDetail.Cells(j, 7),"#")(0), 7, 100)
    '                 qty                   = rangeInvoiceDetail.Cells(j, 10)
    '                 qtyFree               = rangeInvoiceDetail.Cells(j, 11)
    '                 productUoM            = Application.VLookup(MID(rangeInvoiceDetail.Cells(j, 12), 1, 3) *1, rngUom,5, False)
    '                 unitPrice             = rangeInvoiceDetail.Cells(j, 18)
    '                 totalPrice            = rangeInvoiceDetail.Cells(j, 19)

    '                 Set criteriaRange1 = ws_inv_item_data.Range("F8:F" & countInvoiceDetailItem + 7) 'column invoice id
    '                 Set criteriaRange2 = ws_inv_item_data.Range("AB8:AB" & countInvoiceDetailItem + 7) 'column status
    '                 countItem = Application.COUNTIFS(criteriaRange1,invoiceCode,criteriaRange2,1)

    '                 If (qty > 0) Then
    '                     k = k + 1
    '                     If (countItem >= 26 AND countItem <= 104) Then '26, 52, 78, 104
    '                         If (k Mod 26 = 0) Then 
    '                             k = k + 1
    '                         End If
    '                     Else
    '                         If (k Mod 17 = 0) Then ' k = 13
    '                             k = k + 6
    '                         End If
    '                     End If
    '                     ' ws_print_invoice.Cells(k + 26,"A") = 1
    '                     ' ws_print_invoice.Cells(k + 26,"B") = rangeInvoiceDetail.Cells(j, 1)
    '                     rangePrintInvItem.Cells(k,1) = productCode
    '                     rangePrintInvItem.Cells(k,2) = productName
    '                     rangePrintInvItem.Cells(k,5) = productUoM
    '                     rangePrintInvItem.Cells(k,6) = qty
    '                     rangePrintInvItem.Cells(k,7) = unitPrice
    '                     rangePrintInvItem.Cells(k,8) = totalPrice
    '                     rangePrintInvItem.Cells(k,9) = totalPrice * exchangeRate
    '                     subTotal = subTotal + totalPrice
    '                 End If
    '             End If
    '         Next j

    '         For i = 1 To countInvoiceServiceItem
    '             If (rangeInvoiceService.Cells(i,3) = invoiceCode) Then
    '                 'disItem             = rangeInvoiceDetail.Cells(j,6)
    '                 'totalDisItem        = rangeInvoiceDetail.Cells(j,6)               
    '                 productCode           = rangeInvoiceService.Cells(i, 7)
    '                 productName           = rangeInvoiceService.Cells(i, 8) 'MID(Split(rangeInvoiceDetail.Cells(i, 7),"#")(0), 7, 100)
    '                 qty                   = rangeInvoiceService.Cells(i, 9)
    '                 qtyFree               = rangeInvoiceService.Cells(i, 10)
    '                 productUoM            = Application.VLookup(MID(rangeInvoiceService.Cells(i, 11), 1, 3) *1, rngUom,5, False)
    '                 unitPrice             = rangeInvoiceService.Cells(i, 17)
    '                 totalPrice            = rangeInvoiceService.Cells(i, 18)

    '                 Set criteriaRange1 = ws_inv_service_data.Range("D8:D" & countInvoiceServiceItem + 7) 'column invoice id
    '                 Set criteriaRange2 = ws_inv_service_data.Range("Y8:Y" & countInvoiceServiceItem + 7) 'column status
    '                 countItem = Application.COUNTIFS(criteriaRange1,invoiceCode,criteriaRange2,1)

    '                 If (qty > 0) Then
    '                     k = k + 1
    '                     If (countItem >= 26 AND countItem <= 104) Then '26, 52, 78, 104
    '                         If (k Mod 26 = 0) Then 
    '                             ' Debug.Print "***************k=" & k
    '                             k = k + 1
    '                         End If
    '                     Else
    '                         If (k Mod 17 = 0) Then ' k = 13 or k = 26 or k = 39 or k = 52 or k = 65
    '                             ' Debug.Print "***************k=" & k
    '                             k = k + 6
    '                         End If
    '                     End If
    '                     ' ws_print_invoice.Cells(k + 26,"A") = 2
    '                     ' ws_print_invoice.Cells(k + 26,"B") = rangeInvoiceService.Cells(i, 1)
    '                     rangePrintInvItem.Cells(k,1) = productCode
    '                     rangePrintInvItem.Cells(k,2) = productName
    '                     rangePrintInvItem.Cells(k,5) = productUoM
    '                     rangePrintInvItem.Cells(k,6) = qty
    '                     rangePrintInvItem.Cells(k,7) = unitPrice
    '                     rangePrintInvItem.Cells(k,8) = totalPrice
    '                     rangePrintInvItem.Cells(k,9) = totalPrice * exchangeRate
    '                     subTotal = subTotal + totalPrice
    '                 End If
    '             End If
    '         Next i

    '         lastRow = k + 27
    '         ws_print_invoice.Range("C" & lastRow & ":C" & rangePrintInvItem.Rows.Count + 26).EntireRow.Hidden = True 'Hide empty row

    '         ws_print_invoice.Range("print_inv_sub_total").Value        = subTotal
    '         ws_print_invoice.Range("print_inv_sub_total_kh").Value     = subTotal * exchangeRate
    '         ws_print_invoice.Range("print_inv_toal_discount").Value    = totalDis
    '         ws_print_invoice.Range("print_inv_toal_discount_kh").Value = totalDis * exchangeRate
    '         ws_print_invoice.Range("print_inv_toal_deposit").Value     = totalDeposit
    '         ws_print_invoice.Range("print_inv_toal_vat").Value         = totalVat

    '         grandTotalAmount = Format(subTotal + totalVat - totalDeposit - totalDis, "0.00")

    '         ws_print_invoice.Range("print_inv_grand_total").Value = grandTotalAmount
    '         ws_print_invoice.Range("print_inv_grand_total_kh").Value = grandTotalAmount * exchangeRate
    '     End If
    ' Else
    '     rngInvoiceId.ClearContents
    ' End If
    ' OnEnd
End Sub

Private Sub Worksheet_Activate()
    ' OnStart
    Dim activeWorkbook, wbDatabase As Workbook
    Dim ws_print_invoice, ws_inv_data,ws_file_setting As Worksheet
    Dim rowInvoiceCode, rowInvoiceId, rowTaxInvoiceCode As Range
    Dim i,k, CountaResultCell,lastInvoiceId As Integer
    Dim databasePath, databaseFile As String

    Set activeWorkbook   = Workbooks("index.xlsm")
    Set ws_print_invoice = activeWorkbook.Sheets("PrintInvoice")
    
    ws_print_invoice.TaxInvoiceComboBox.Clear
    ws_print_invoice.InvoiceComboBox.Clear
    ws_print_invoice.InvoiceComboBox.AddItem "Please select invoice code"
    ws_print_invoice.TaxInvoiceComboBox.AddItem "Please select tax invoice code"

    If (checkDatabaseFile = TRUE) Then 
        Set ws_file_setting = activeWorkbook.Sheets("FilesSetting")
        databasePath        = ws_file_setting.Range("database_path").Value
        databaseFile        = databasePath & "database_kscm.xlsm"

        If (IsWorkbookOpen(databaseFile) = FALSE) Then
            ' Set wbDatabase = Workbooks.Open(databaseFile)  'add here the path of your text file
        End If
        
        Set wbDatabase     = Workbooks("database_kscm.xlsm")
        Set ws_inv_data    = wbDatabase.Sheets("SaleInvoiceData")
        lastInvoiceId      = ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row - 7

        Set rowTaxInvoiceCode  = ws_inv_data.Range("D8:D" & ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row) 
        Set rowInvoiceCode     = ws_inv_data.Range("E8:E" & ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row)
        Set rowInvoiceId       = ws_inv_data.Range("C8:C" & ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row)

        For i = 1 To lastInvoiceId
            If rowInvoiceCode.Cells(i) <> "" Then
                ws_print_invoice.InvoiceComboBox.AddItem rowInvoiceCode(i) & " #" & rowInvoiceId(i)
                If rowTaxInvoiceCode(i) <> rowTaxInvoiceCode(i+1) Then
                    ws_print_invoice.TaxInvoiceComboBox.AddItem rowTaxInvoiceCode(i)
                End If
            End If
        Next i
    Else
        ' MsgBox "Database file doesn't exist."
        ' Exit Sub
    End If
    
    ' OnEnd
End Sub
