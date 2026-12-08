VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet64"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

' 1.Id
' 2.Inv Adj Id
' 3.Ref.Inv.Stock
' 4.Inv Date 
' 5.Location
' 6.Lots Number
' 7.Expired date
' 8.Stock Type 
' 9.Item Id
' 10.Item code
' 11.Item Description
' 12.Ending Qty
' 13.Count Qty
' 14.Adjust Qty (+/-)
' 15.UoM
' 16.Conversion
' 17.New Unit Cost
' 18.Avg Cost
' 19.Asset Value
' 20.Created 
' 21.Created By
' 22.Remark
' 23.Status
' 24.Week
' 25.Month
' 26.Year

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

Private Sub invAdjComboBox_Change()
    ' OnStart
    'loop variable
    Dim i As Long, j As Long, k As Long, lastRow As Long

    'workbook/worksheet variable
    Dim activeWorkbook, wbDatabase As Workbook
    Dim ws_gld As Worksheet, ws_gl As Worksheet, ws As Worksheet, ws_inv_data As Worksheet, ws_inv_item_data As Worksheet
    Dim ws_file_setting As Worksheet, ws_print_adj As Worksheet, ws_warehouse As Worksheet, ws_product As Worksheet

    'branch variable
    Dim branchId As Integer
    Dim branchListRange As Range
    Dim branchName As String, branchNameKh As String, branchEmail As String
    Dim bankName As String, accountName As String, accountNo As String, branchAddressKh As String, branchTel As String

    'product variable
    Dim productCode As String, productName As String, productUoM As String
    Dim rngUom As Range, item_row As Range, rngProductList As Range
    Dim productId As Integer, lastProductRow As Integer, smallValUom As Integer
    Dim qty As Long, qtyFree As Long

    'inventory adjustment variable
    Dim adjDate As Date
    Dim statusNote As String, adjCode As String, adjNote As String,warehouseName As String,referenceInvAdj As String
    Dim netDays As Integer, paymentTermId As Integer, conversion As Integer, exchangeRate As Integer, warehouseId As Integer, lastLocationGroupId As Integer
    Dim vatChartAccId As Integer, priceTypeId As Integer, discountTypeId As Integer
    Dim rngInvAdjDataList  As Range, rowInvAdjustmentCode  As Range, rangePrintInvItem  As Range
    Dim criteriaRange1  As Range, criteriaRange2  As Range, rngWarehouse As Range
    Dim arrAdjId As Variant, arrAdjDetailId As Variant
    Dim lastAdjDetailId As Long,countItem As Long, invValId As Long, invId As Long, invDetailId As Long
    Dim lastAdjId As Long, countAdjDetailItem As Long, AdjId As Long, qtyOrder As Long, qtyOrderSmall As Long

    'setting variable
    Dim companyId As Integer
    Dim vatPercent As Integer, vatSettingId As Integer, vatCal As Integer, chartAccIncome As Integer, lastRowLocation As Integer
    Dim companyNameKh As String, companyNameEn As String, companyTinNumber As String, databasePath As String, databaseFile As String, locationName As String
    Dim companyListRange As Range, paymentTermRange As Range, rngLocation As Range

    'amount variable
    Dim totalCost As Double, totalDeposit As Double, totalDiscount As Double, totalAmount As Double, grandTotalAmount As Double
    Dim unitCost As Double, totalDisItem As Double, disItem As Double, totalVat As Double

    Set activeWorkbook     = Workbooks("index.xlsm")
    Set ws_print_adj       = activeWorkbook.Sheets("PrintInvAdjustment")
    Set rangePrintInvItem  = ws_print_adj.Range("print_adj_items")
    Set ws_warehouse       = activeWorkbook.Sheets("LocationGroup")
    Set ws_product         = activeWorkbook.Sheets("ProductList")

    If (Me.invAdjComboBox.Value <> "Please select adjustment code" And Me.invAdjComboBox.Value <> "") Then 'checkDatabaseFile = TRUE And
        ws_print_adj.Range("U27:AT143").Value = ""
        Set ws_file_setting = activeWorkbook.Sheets("FilesSetting")
        databasePath        = ws_file_setting.Range("database_path").Value
        databaseFile        = databasePath & "database_kscm.xlsm"

        ' If (IsWorkbookOpen(CStr(databaseFile)) = FALSE) Then
        '     ' Set wbDatabase = Workbooks.Open(databaseFile)  'add here the path of your text file
        '     MsgBox "Please open database file befor select Adj code."
        ' End If

        Set wbDatabase       = Workbooks("database_kscm.xlsm")
        Set ws_inv_data      = wbDatabase.Sheets("InvAdjData")
        Set ws_inv_item_data = wbDatabase.Sheets("InvAdjDetailData")

        lastAdjId            = ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row
        lastAdjDetailId      = ws_inv_item_data.Cells(Rows.Count, "C").End(xlUp).Row
        lastLocationGroupId  = ws_warehouse.Cells(Rows.Count, "C").End(xlUp).Row
        lastProductRow       = ws_product.Cells(Rows.Count,"C").End(xlUp).Row

        arrAdjId                 = ws_inv_data.Range("C8:C" & lastAdjId)
        arrAdjDetailId           = ws_inv_item_data.Range("D8:D" & lastAdjDetailId)

        Set rngInvAdjDataList    = ws_inv_data.Range("C8:L" & lastAdjId)
        Set rngWarehouse         = ws_warehouse.Range("C8:K" & lastLocationGroupId)
        Set rngProductList       = ws_product.Range("C8:Z" & lastProductRow)

        ' countAdjDetailItem  = Application.CountA(arrAdjDetailId)
        AdjId               = CLng(Split(Me.invAdjComboBox.Value, "#")(1))
        adjCode             = Split(Me.invAdjComboBox.Value, "#")(0)
       
        If numberIsInArray(AdjId,arrAdjId) And numberIsInArray(AdjId,arrAdjDetailId) Then
            companyId       = 1
            adjDate         = Application.VLookup(AdjId, rngInvAdjDataList, 6, False) 'Format(, "mm/dd/yyyy")
            branchId        = Application.VLookup(AdjId, rngInvAdjDataList, 2, False)
            adjNote         = Application.VLookup(AdjId, rngInvAdjDataList, 9, False)
            warehouseId     = Application.VLookup(AdjId, rngInvAdjDataList, 3, False)
            referenceInvAdj = Application.VLookup(AdjId, rngInvAdjDataList, 8, False)

            lastRowLocation = activeWorkbook.Sheets("Location").Cells(Rows.Count,"C").End(xlUp).Row
            ' Set companyListRange  = activeWorkbook.Sheets("Setting").Range("company_list")
            Set branchListRange   = activeWorkbook.Sheets("Branch").Range("branch_list")
            Set rngUom            = activeWorkbook.Sheets("UoM").Range("uom_list")
            Set rngLocation       = activeWorkbook.Sheets("Location").Range("C8:N" & lastRowLocation)

            ' companyNameKh    = Application.VLookup(companyId, companyListRange, 2, False)
            ' companyNameEn    = Application.VLookup(companyId, companyListRange, 3, False)
            ' companyTinNumber = Application.VLookup(companyId, companyListRange, 5, False)
            branchName       = Application.VLookup(branchId, branchListRange, 5, False)
            branchNameKh     = Application.VLookup(branchId, branchListRange, 4, False)
            branchAddressKh  = Application.VLookup(branchId, branchListRange, 22, False)
            branchTel        = Application.VLookup(branchId, branchListRange, 18, False)
            branchEmail      = Application.VLookup(branchId, branchListRange, 20, False)
            warehouseName    = Application.VLookup(warehouseId,rngWarehouse,4,False)

            'adjustment Information
            ws_print_adj.Range("print_adj_id").Value = AdjId
            ws_print_adj.Range("print_adj_code").Value = adjCode
            ws_print_adj.Range("print_adj_date").Value = adjDate
            ws_print_adj.Range("print_adj_note").Value = adjNote
            ' ws_print_adj.Range("print_adj_company_name_kh").Value = companyNameKh
            ' ws_print_adj.Range("print_adj_company_name_en").Value = companyNameEn
            ' ws_print_adj.Range("print_adj_company_tin").Value = companyTinNumber
            ws_print_adj.Range("print_adj_warehouse").Value = warehouseName 
            ws_print_adj.Range("print_adj_reference").Value = referenceInvAdj 
            
            'Branch information 
            ws_print_adj.Range("print_adj_branch_address_kh").Value = branchAddressKh
            ws_print_adj.Range("print_adj_branch_telephone").Value = branchTel
            ws_print_adj.Range("print_adj_branch_email").Value = branchEmail

            ws_print_adj.Range("C27" & ":C" & rangePrintInvItem.Rows.Count + 26).EntireRow.Hidden = False 'Show all row in range print invoice
            ' debug.print "countAdjDetailItem=" & countAdjDetailItem
            
            Dim rngInvAdjItem As Range
            Dim rngSearchCriteria As Range
            Dim rngInvAdjItemNoHead As Range

            'define the database and criteria ranges
            If ws_inv_item_data.FilterMode Then ws_inv_item_data.ShowAllData
            On Error Resume Next
            ActiveSheet.ShowAllData
            On Error GoTo 0

            Set rngInvAdjItem = ws_inv_item_data.Range("C7:AB" & lastAdjDetailId) 'database range
            Set rngSearchCriteria = ws_print_adj.Range("U12:AT13") 
            
            'filter the database using the criteria
            rngInvAdjItem.AdvancedFilter Action:=xlFilterInPlace, CriteriaRange:=rngSearchCriteria, Unique:=False

            ' 2. Exclude the header row using Offset(1, 0) and Resize
            On Error Resume Next ' Handles cases where 0 rows match the filter
                Set rngInvAdjItemNoHead = rngInvAdjItem.Offset(1, 0).Resize(rngInvAdjItem.Rows.Count - 1).SpecialCells(xlCellTypeVisible)
            On Error GoTo 0

            If Not rngInvAdjItemNoHead Is Nothing Then
                rngInvAdjItemNoHead.Copy Destination:=ws_print_adj.Range("U27:AT27")
                countAdjDetailItem  = Application.CountA(ws_print_adj.Range("U27:U" & ws_print_adj.Cells(Rows.Count, "U").End(xlUp).Row))
            Else
                countAdjDetailItem = 0
            End If

            ' 3. Copy and paste to the next empty row on the destination sheet
            If ws_inv_item_data.FilterMode Then ws_inv_item_data.ShowAllData

            lastRow = countAdjDetailItem + 27
            ws_print_adj.Range("C" & lastRow & ":C" & rangePrintInvItem.Rows.Count + 26).EntireRow.Hidden = True 'Hide empty row
        
            ' ws_print_adj.Range("print_adj_total_cost_usd").Value = grandTotalAmount
        End If
    Else
        ws_print_adj.Range("U27:AT143").Value = ""
        ' ws_print_adj.Range("C27:C" & rangePrintInvItem.Rows.Count + 26).EntireRow.Hidden = True 'Hide empty row
    End If
    ' OnEnd
End Sub

Private Sub Worksheet_Activate()
    ' OnStart

    Dim activeWorkbook, wbDatabase As Workbook
    Dim ws_print_adj, ws_inv_data, ws_file_setting As Worksheet
    Dim rowInvAdjustmentCode, rowAdjId As Range
    Dim i, CountaResultCell, lastAdjId As Integer
    Dim databasePath, databaseFile As String

    Set activeWorkbook = Workbooks("index.xlsm")
    Set ws_print_adj    = activeWorkbook.Sheets("PrintInvAdjustment")

    ws_print_adj.invAdjComboBox.Clear
    ws_print_adj.invAdjComboBox.AddItem "Please select adjustment code"

    If (checkDatabaseFile = True) Then
        Set ws_file_setting = activeWorkbook.Sheets("FilesSetting")
        databasePath        = ws_file_setting.Range("database_path").Value
        databaseFile        = databasePath & "database_kscm.xlsm"

        ' If (IsWorkbookOpen(databaseFile) = False) Then
        '     'Set wbDatabase = Workbooks.Open(databaseFile)  'add here the path of your text file
        ' End If

        Set wbDatabase  = Workbooks("database_kscm.xlsm")
        Set ws_inv_data = wbDatabase.Sheets("InvAdjData")
        lastAdjId       = ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row - 7
    
        Set rowInvAdjustmentCode = ws_inv_data.Range("I8:I" & ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row)
        Set rowAdjId             = ws_inv_data.Range("C8:C" & ws_inv_data.Cells(Rows.Count, "C").End(xlUp).Row)
        For i = 1 To lastAdjId
            If rowInvAdjustmentCode.Cells(i) <> "" Then
                ws_print_adj.invAdjComboBox.AddItem rowInvAdjustmentCode(i) & " #" & rowAdjId(i)
            End If
        Next i
    Else
        ' MsgBox "Database file doesn't exist."
        ' Exit Sub
    End If
    
    ' OnEnd
End Sub
