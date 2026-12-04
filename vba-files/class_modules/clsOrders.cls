VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsOrders"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

'********MOUSE MOVE ICON CODES*************************************************************************************************************
#If VBA7 And Win64 Then
    ' // 64bit
    Private Declare PtrSafe Function LoadCursorBynum Lib "user32" Alias "LoadCursorA" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
    Private Declare PtrSafe Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
#Else
    ' // 32bit
    Private Declare Function LoadCursorBynum Lib "user32" Alias "LoadCursorA" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
    Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
#End If

Public WithEvents mForm             As MSForms.UserForm
Attribute mForm.VB_VarHelpID = -1
Public WithEvents mPage             As MSForms.MultiPage
Attribute mPage.VB_VarHelpID = -1
Public WithEvents mFrame            As MSForms.Frame
Attribute mFrame.VB_VarHelpID = -1

Public WithEvents headerFrame       As MSForms.Frame
Attribute headerFrame.VB_VarHelpID = -1
Public WithEvents headerLabel       As MSForms.Label
Attribute headerLabel.VB_VarHelpID = -1
Public WithEvents RowBack           As MSForms.Label
Attribute RowBack.VB_VarHelpID = -1

Public WithEvents tData             As MSForms.Label
Attribute tData.VB_VarHelpID = -1

Public this                         As New clsOrders '#########
Public thisCol                      As New Collection
Public detCol                       As New Collection

Public LabelTop                     As Integer
Public LabelLeft                    As Integer

Private Function MouseMoveIcon()
    Dim lngRet As Long
    lngRet = LoadCursorBynum(0&, 32649&)
    lngRet = SetCursor(lngRet)
End Function

Sub FormResize()
    On Error Resume Next
    With frmMain
        With mFrame
            .Width = frmMain.InsideWidth - mFrameWidth - 15
            .Height = frmMain.InsideHeight - .Top - 60
        End With
         With pageFrame
            .Left = mFrame.Width - pageFrame.Width - 20
            .Top = mFrame.Top + mFrame.Height + 15
         End With
         
         headerFrame.Width = mFrame.Width - 4
         
         With frmMain.btnNewOrder '#########
            .Left = mFrame.Width - 100
            .ZOrder 0
         End With
'         searchFrame.Left = mFrame.Width - searchFrame.Width - 20

         For i = 1 To rowCount
            With mFrame
                .Controls("RowBack" & i).Width = mFrame.Width - 5
            End With
         Next
    End With
End Sub

Private Sub getTableData(colName As String, SortDirection As String)
    Connect
    SQL = "Select * from tbl_Orders WHERE order_id < 11 Order By " & colName & " " & SortDirection
    rs.Open SQL, cn, 1, 3
    rowCount = rs.RecordCount
End Sub

Function GetHeaderValue() As Variant
    headers = Array("order_id", "customer_name", "customer_email", "product_name", "product_price", "order_date", "shipping_address", "shipping_city", "shipping_state", "shipping_zip") '#########
    GetHeaderValue = headers
End Function

Public Sub TableDataList(Optional Params As String, Optional isHeader As Boolean = False,Optional colName As String,Optional SortDirection As String)
    Dim colWidth As Variant
    Dim tDataTop As Variant
    Dim k As Integer, i As Integer
    Dim arr
    Dim arr2 As Variant

    Dim StartTime As Double
    Dim EndTime As Double
    Dim ElapsedTime As Double
    
    Set mForm = frmMain
    Set mPage = frmMain.mp_menu
    Set headerFrame = frmMain.frameHeaderOrder '##########
    Set mFrame = frmMain.frameOrder '##########
       
    colWidth = Array(40, 125, 140, 140, 100, 100, 125, 100, 85, 0, 85, 85, 85, 85, 0, 0, 0, 85)
    tDataTop = Array(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)
       
    Call getTableData(colName, SortDirection)
       
    With rs
        colCount = .Fields.Count
        rowCount = .RecordCount
    End With
    
    '##########HEADERS##################################################
    If isHeader = True Then
        With headerFrame
            .Clear
            .Caption = ""
            .BorderStyle = fmBorderStyleSingle
            .BorderStyle = fmBorderStyleNone
            .ZOrder 1
            
            LabelLeft = 10
            
            For i = 0 To UBound(GetHeaderValue)
                Set headerLabel = .Controls.Add("Forms.Label.1", "headerLabel" & i)
                With headerLabel
                    .Caption = GetHeaderValue(i)
                    .Left = LabelLeft
                    .Top = 8
                    .Width = colWidth(i)
                    .Font.Name = "Nunito Bold"
                    .Font.Size = 11
                    .ForeColor = HeaderColor
                    .WordWrap = False
                    .BackStyle = fmBackStyleTransparent
'                                .BorderStyle = fmBorderStyleSingle
'                                .BorderColor = RGB(212, 212, 212)
                    .Tag = i
                LabelLeft = LabelLeft + .Width + 1
                End With
                
                Set this = New clsOrders '##########
                Set this.headerLabel = headerLabel
                thisCol.Add this
                
                Set headerLabel = Nothing
            Next
            .Width = LabelLeft + 15
        End With
    End If
    '##########HEADERS##################################################

    With mFrame
        .Clear
        .Caption = ""
        .Width = mPage.Width - .Left - 10
        .Height = mPage.Height - .Top - 55
        .BorderStyle = fmBorderStyleSingle
        .BorderStyle = fmBorderStyleNone

        ' // Frame y�ksekli�ine g�re gelecek sat�r say�s� ayarlan�r
        ListRows = ListRowCount(mFrame)
        LastRecVal = PageNumber * ListRows

        If rowCount > 0 Then
            arr = rs.GetRows
        
            '// array Transpose to arr2
            Dim rCount As Integer
            rCount = UBound(arr, 2)
            ReDim arr2(LBound(arr) To UBound(arr, 2), 0 To colCount)
            X = 0: k = 0
            For i = LBound(arr) To UBound(arr, 2)
                '//so that it does not give an error when the parameter is empty.
                If params <> Empty Then
                '//We write the column order we want instead of '2' to search
                '//according to the order of the headers we have added.
                If InStr(1, arr(1, i), params, vbTextCompare) <> 0 Then
                    For Y = 0 To colCount - 1
                        arr2(X, Y) = arr(Y, i)
                    Next
                    X = X + 1
                    End If
                Else
                For Y = 0 To colCount - 1
                    arr2(X, Y) = arr(Y, i)
                Next
                X = X + 1
                End If
            Next
                    
            Erase arr
            arr = arr2
            Erase arr2
            TotalRecVal = X
            rowCount = X

            LabelTop = 0
            If arrIndex > -1 Then _
            arr = SelectionSort(arr, arrIndex) 'when HeaderLabel click,sorting data

            For i = FirstRecVal - 1 To LastRecVal - 1 'rowCount
                If i <= UBound(arr) Then
                    If arr(i, 0) <> "" Then
                        Set RowBack = .Controls.Add("Forms.Label.1", "RowBack" & i + 1)
                        With RowBack
                            .Width = mFrame.Width - 5
                            .Left = 1
                            .Height = 50
                            .Top = LabelTop
                            .BorderStyle = fmBorderStyleSingle
                            .BorderColor = RGB(212, 212, 212)
                            .BackColor = vbWhite
                        
                            LabelLeft = 10
                            For k = 0 To UBound(GetHeaderValue)
                                Set tData = mFrame.Controls.Add("Forms.Label.1", GetHeaderValue(k) & i + 1)
                                With tData
                                    .Width = colWidth(k)
                                    If arr(i, k) <> Empty Then
                                        .Caption = arr(i, k)
                                    Else
                                        .Caption = ""
                                    End If

                                    .Font.Name = "Nunito Medium"
                                    .Font.Size = 10
                                    .Top = LabelTop + tDataTop(k) + 12
                                    .Height = 30
                                    .WordWrap = True
                                    .BackStyle = fmBackStyleTransparent
                                    '.BorderStyle = fmBorderStyleSingle
                                    .Left = headerFrame.Controls("headerLabel" & k).Left
                                    .ForeColor = vbBlack 'vbGrayText
                                    LabelLeft = LabelLeft + .Width
                                End With
                                
                                Set this = New clsOrders '#########
                                Set this.tData = tData
                                Set this.RowBack = RowBack
                                Set this.mFrame = mFrame
                                thisCol.Add this
                            Next
                            LabelTop = LabelTop + .Height + 3
                        End With 'RowBack End

                        Set this = New clsOrders '#########
                        Set this.RowBack = RowBack
                        Set this.mPage = mPage
                        Set this.mFrame = mFrame
                        Set this.mForm = mForm
                        thisCol.Add this
                        Set ActionButton = Nothing
                    End If
                End If
            Next
        End If      
    End With
    FormResize
End Sub

Private Sub headerLabel_Click()
    arrIndex = headerLabel.Tag
    If SortDirection = "asc" Then
        SortDirection = "desc"
    ElseIf SortDirection = "desc" Then
        SortDirection = "asc"
    Else
        SortDirection = "asc"
    End If
    TableDataList
End Sub

Private Sub headerLabel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    MouseMoveIcon
End Sub





