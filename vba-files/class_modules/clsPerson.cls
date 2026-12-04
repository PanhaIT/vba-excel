VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPerson"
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
Public WithEvents actionFrame       As MSForms.Frame
Attribute actionFrame.VB_VarHelpID = -1
Public WithEvents pageFrame         As MSForms.Frame
Attribute pageFrame.VB_VarHelpID = -1
Public WithEvents TotalPageLabel    As MSForms.label
Attribute TotalPageLabel.VB_VarHelpID = -1

Public WithEvents headerFrame       As MSForms.Frame
Attribute headerFrame.VB_VarHelpID = -1
Public WithEvents headerLabel       As MSForms.label
Attribute headerLabel.VB_VarHelpID = -1
Public WithEvents sortIcon       As MSForms.label
Attribute sortIcon.VB_VarHelpID = -1
Public WithEvents HeadBackLabel       As MSForms.label
Attribute HeadBackLabel.VB_VarHelpID = -1

Public WithEvents tData             As MSForms.label
Attribute tData.VB_VarHelpID = -1
Public WithEvents RowBack           As MSForms.label
Attribute RowBack.VB_VarHelpID = -1
Public WithEvents ActionButton      As MSForms.label
Attribute ActionButton.VB_VarHelpID = -1

Public WithEvents actionLabelIconEdit      As MSForms.label
Attribute actionLabelIconEdit.VB_VarHelpID = -1

Public WithEvents actionLabelIconDelete      As MSForms.label
Attribute actionLabelIconDelete.VB_VarHelpID = -1

Public WithEvents ActionLabel        As MSForms.label
Attribute ActionLabel.VB_VarHelpID = -1
Public WithEvents actionRowBack      As MSForms.label
Attribute actionRowBack.VB_VarHelpID = -1

Public this                         As New clsPerson '#########
Public thisCol                      As New Collection
Public detCol                       As New Collection

Public LabelTop                     As Integer
Public LabelLeft                    As Integer
Public actionLabelTop               As Integer

Private Function MouseMoveIcon()
    Dim lngRet As Long
    lngRet = LoadCursorBynum(0&, 32649&)
    lngRet = SetCursor(lngRet)
End Function

Sub FormResize()
    On Error Resume Next
    With frmMain
        With mFrame
            .Width = frmMain.InsideWidth - mFrameWidth - 20
            .Height = frmMain.InsideHeight - .Top - 85 '60
        End With

        With pageFrame
            .Left = mFrame.Width - pageFrame.Width + 20 '- 20
            .Top = mFrame.Top + mFrame.Height  '+ 15
        End With
        
        headerFrame.Width = mFrame.Width '- 4
        actionFrame.Visible = False
        TotalPageLabel.Top = mFrame.Top + mFrame.Height + 10
        
        With frmMain.btnAddPerson '#########
            .Left = mFrame.Width - 98
            .ZOrder 0
        End With

        For i = 1 To rowCount
            With mFrame
                .Controls("ActionButton" & i).Left = mFrame.Width - 28
                .Controls("RowBack" & i).Width = mFrame.Width '- 52
            End With
        Next
    End With
End Sub

Private Sub getTableData(colName As String, SortDirection As String)
    Connect
    SQL = "Select * from tbl_Person WHERE ID > 0 Order By " & colName & " " & SortDirection
    rs.Open SQL, cn, 1, 3
    rowCount = rs.RecordCount
End Sub

Function GetHeaderValue() As Variant
    headers = Array("ID", "FIRST NAME", "LAST NAME", "EMAIL", "PHONE", "JOB", "CITY", "DENDER", "BIRTH DATE") '#########
    GetHeaderValue = headers
End Function

Function GetColumnNameTable() As Variant
    ColumnName = Array("Id", "FirstName", "LastName", "email", "Phone", "Job", "City", "Gender", "BirthDate") '#########
    GetColumnNameTable = ColumnName
End Function

Public Sub TableDataList(Optional Params As String, Optional isHeader As Boolean = False,Optional colName As String,Optional SortDirection As String)
    Dim colWidth As Variant
    Dim tDataTop As Variant
    Dim k, j As Integer, i As Integer
    Dim arr
    Dim arr2 As Variant

    Dim StartTime As Double
    Dim EndTime As Double
    Dim ElapsedTime As Double
    
    Set mForm = frmMain
    Set mPage = frmMain.mp_inventory
    Set mFrame = frmMain.framePerson 'frame that data list stored in
    Set actionFrame = frmMain.actionFramePerson 'frame store event Edit, Delete
    Set pageFrame = frmMain.framePagingPerson 'datatable pagination
    Set headerFrame = frmMain.frameHeaderPerson 'table header
    Set TotalPageLabel = frmMain.lblTotalPagePerson 'total pagination
    
    colWidth = Array(45, 125, 125, 180, 125, 0, 125, 125, 125, 0, 125, 125, 125, 125, 0, 0, 0, 125)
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
            .Height = 35
            .BorderColor = BackLabelMenu 'RGB(233,236,239)  'RGB(230,230,230)
            .BackColor = BackLabelMenu 'RGB(233,236,239) 'RGB(230,230,230)
            .BorderStyle = fmBorderStyleSingle
            ' .ZOrder 1
            LabelLeft = 20

            For i = 0 To UBound(GetHeaderValue)
                Set headerLabel = .Controls.Add("Forms.Label.1", "headerLabel" & i)
                Set sortIcon = .Controls.Add("Forms.Label.1", "sortIcon" & i)

                With sortIcon
                    .Font.Name = "myicons"
                    .Font.Size = 14
                    If i = 0 Then
                    .Left = LabelLeft + .Width - 50 '.Width = 72
                    Else
                    .Left = LabelLeft + .Width '.Width = 72
                    End If
                    .Top = 9
                    .Width = colWidth(i)
                    .ForeColor = ActivePagination ' SortIcon = RGB(152, 175, 210)
                    .BackStyle = fmBackStyleTransparent
                    .TextAlign = fmTextAlignRight ' fmTextAlignCenter 'fmTextAlignRight
                    .AutoSize = True
                    If i = 0 Or i = UBound(GetHeaderValue) Then
                    .Caption = ChrW("&HE08F")  'edit = 0031, Delete = 0040 , sort text = E091 , , sort number = E08F
                    Else
                    .Caption = ChrW("&HE091")  'edit = 0031, Delete = 0040 , sort text = E091 , , sort number = E08F
                    End If
                    .Tag = i & "-0-" & GetColumnNameTable(i)
                End With

                With headerLabel
                    .Caption = GetHeaderValue(i)
                    .TextAlign = fmTextAlignLeft 'fmTextAlignLeft ' fmTextAlignCenter 'fmTextAlignRight
                    .Left = LabelLeft
                    .Top = 10
                    .Width = colWidth(i)
                    .Font.Name = "Roboto Medium" 'Nunito Bold
                    .Font.Size = 11
                    .Tag = i & "-0-" & GetColumnNameTable(i)
                    .ForeColor = HeaderColor 'HeaderColor 'NavForeColor
                    LabelLeft = LabelLeft + .Width + 1
                End With
                
                ' Debug.Print ".InsideHeight=" & .InsideHeight & " ,InsideWidth=" & .InsideWidth
                'result = .InsideHeight=33.55 ,InsideWidth=808.55
                
                Set this = New clsPerson '##########
                Set this.headerLabel = headerLabel
                Set this.sortIcon = sortIcon
                thisCol.Add this

                Set headerLabel = Nothing
                Set sortIcon = Nothing
            Next
        .Width = LabelLeft + 20
        .Top = 78
        End With
    End If
    '##########HEADERS##################################################

    With mFrame
        .Clear
        .Caption = ""
        .Width = mPage.Width '- .Left - 50
        .Height = mPage.Height - .Top - 85 '85= 13rows, 200= 10rows
        .BorderStyle = fmBorderStyleSingle 'fmBorderStyleSingle
        '.BorderStyle = fmBorderStyleNone
        .BorderColor = RowBackBackColor 'RowBackBackColor
        .ScrollBars = fmScrollBarsNone ' Enables both scroll bars
        .ScrollHeight = .InsideHeight * 2 ' Example: content is twice as tall
        .KeepScrollBarsVisible = fmScrollBarsNone ' Ensu
        '// The number of lines to come is adjusted according to the frame height.
        ListRows = ListRowCount(mFrame) 'ListRowCount => function in mdlPublic.bas
        LastRecVal = PageNumber * ListRows
        'Debug.Print ".Left=" & .Left & " , .Top=" & .Top & ", mPage.Width=" & mPage.Width & " , mPage.Height=" & mPage.Height & " , ListRows=" & ListRows & " , LastRecVal=" & LastRecVal
        'result click first page => .Left=6 , .Top=102, mPage.Width=1380 , mPage.Height=756.75 , ListRows=13 , LastRecVal=13
        'result click second page => .Left=6 , .Top=102, mPage.Width=1380 , mPage.Height=756.75 , ListRows=13 , LastRecVal=26
        'result click third  page => .Left=6 , .Top=102, mPage.Width=1380 , mPage.Height=756.75 , ListRows=13 , LastRecVal=39

        If rowCount > 0 Then
            arr = rs.GetRows
            '// array Transpose to arr2
            Dim rCount As Integer
            rCount = UBound(arr, 2)
            'Debug.Print "rowCount=" & rowCount & " , UBound(arr, 2)=" & UBound(arr, 2) & " , LBound(arr,1)=" & LBound(arr,1)  & " , UBound(arr,2)=" & UBound(arr,2) 'result arr index 0 -> 196 (total record count = 197)
            ReDim arr2(LBound(arr) To UBound(arr, 2), 0 To colCount)
            x = 0: k = 0: j = 0

            '***********Start pass text search to data array list******************
            For i = LBound(arr) To UBound(arr, 2)
            '//so that it does not give an error when the parameter is empty.
                If Params <> Empty Then 'params = frmMain.txtSearchPerson
                    '//We write the column order we want instead of '2' to search
                    '//according to the order of the headers we have added.
                    'arr(1, i) = first name, arr(2, i) = last name , arr(3, i) = email , arr(4, i) = phone , arr(5, i) = job , arr(6, i) = city , arr(7, i) = gender , arr(8, i) = birth date
                    For j = 1 To colCount - 1 'loop index column
                        If InStr(1, arr(j, i), Params, vbTextCompare) <> 0 Then 'InStr([start], string1, string2, [compare])
                            For y = 0 To colCount - 1
                                arr2(x, y) = arr(y, i)
                            Next
                            x = x + 1
                            Exit For
                        End If
                    Next j
                Else
                    For y = 0 To colCount - 1
                        arr2(x, y) = arr(y, i)
                    Next
                    x = x + 1
                End If
            Next
            Erase arr
            arr = arr2
            Erase arr2
            TotalRecVal = x
            rowCount = x
            '***********End pass text search to data array list******************

            LabelTop = 0
            'If arrIndex > -1 Then _
            ' arr = SelectionSort(arr, arrIndex) 'when HeaderLabel click,sorting data
           
            For i = FirstRecVal - 1 To LastRecVal - 1 'rowCount 0 - 12
                'Debug.Print "x=" & X & " , arrIndex=" & arrIndex & " ,FirstRecVal=" & FirstRecVal & " , LastRecVal=" & LastRecVal & " , UBound(arr)=" & UBound(arr)
                If i <= UBound(arr) Then
                    If arr(i, 0) <> Empty Then

                        '***********Start Row Background******************
                        Set RowBack = .Controls.Add("Forms.Label.1", "RowBack" & i + 1)
                        With RowBack
                            .Width = mFrame.Width
                            .Left = 1
                            .Height = 40
                            .Top = LabelTop
                            .BackColor = RowBackground '
                            ' .BorderStyle = fmBorderStyleSingle
                            ' .BorderColor = MenuBorder 'RGB(201,201,201) '#c9c9c9
                            .ZOrder 0
                            LabelLeft = 10

                            '***********Start Data list Info******************
                            For k = 0 To UBound(GetHeaderValue)
                                Set tData = mFrame.Controls.Add("Forms.Label.1", GetHeaderValue(k) & i + 1)
                                With tData
                                    .Width = colWidth(k)
                                    If arr(i, k) <> Empty Then
                                        If (k=0) Then 
                                        .Caption = i+1
                                        Else
                                        .Caption = arr(i, k)
                                        End If
                                    Else
                                        .Caption = ""
                                    End If
                                    .Font.Name = "Roboto" 'Nunito Medium
                                    .Font.Size = 11
                                    .Top = LabelTop + tDataTop(k) + 12
                                    .Height = 40
                                    .WordWrap = True
                                    .BackStyle = fmBackStyleTransparent
                                    '.BorderStyle = fmBorderStyleSingle
                                    .Left = headerFrame.Controls("headerLabel" & k).Left
                                    .ForeColor = vbBlack 'vbGrayText
                                    .ZOrder 0
                                    LabelLeft = LabelLeft + .Width
                                End With

                                Set this = New clsPerson '#########
                                Set this.tData = tData
                                Set this.RowBack = RowBack
                                Set this.mFrame = mFrame
                                Set this.actionFrame = actionFrame
                                thisCol.Add this
                            Next
                            '***********End Data list Info******************

                            '***********Start event Edit, Delete******************
                            Set actionLabelIconEdit = mFrame.Controls.Add("Forms.Label.1", "actionLabelIconEdit" & i + 1)
                            With actionLabelIconEdit
                                .Font.Name = "myicons"
                                .Font.Size = 20
                                .ControlTipText = "Edit"
                                .Left = mFrame.Width - 96
                                .Top = LabelTop + 10
                                .ForeColor = EditIconActive
                                .BackStyle = fmBackStyleTransparent
                                .AutoSize = True
                                .Caption = ChrW("&H0031")  'edit = 0031, Delete = 0040
                                .Tag = arr(i, 0) & "-" & i + 1 'arr(i, 0) = Person ID, i + 1 = index suit
                            End With

                            Set actionLabelIconDelete = mFrame.Controls.Add("Forms.Label.1", "actionLabelIconDelete" & i + 1)
                            With actionLabelIconDelete
                                .Font.Name = "myicons"
                                .Font.Size = 18
                                .ControlTipText = "Delete"
                                .Left = mFrame.Width - 68
                                .Top = LabelTop + 10
                                .ForeColor = DeleteIconActive
                                .BackStyle = fmBackStyleTransparent
                                .AutoSize = True
                                .Caption = ChrW("&H0040")  'edit = 0031, Delete = 0040
                                .Tag = arr(i, 0) & "-" & i + 1 'arr(i, 0) = Person ID, i + 1 = index suit
                            End With

                            Set ActionButton = mFrame.Controls.Add("Forms.Label.1", "ActionButton" & i + 1)
                            With ActionButton
                                .Left = mFrame.Width - 40
                                .Font.Name = "myicons"
                                .Font.Size = 18
                                .Caption = ChrW("&HE099")
                                .ControlTipText = "Edit/Delete"
                                .ForeColor = EditIconActive
                                .Top = LabelTop + 10
                                .AutoSize = True
                                .Visible = False
                                .BackStyle = fmBackStyleTransparent
                                .Tag = arr(i, 0) & "-" & i + 1 'arr(i, 0) = Person ID, i + 1 = index suit
                            End With
                            LabelTop = LabelTop + .Height + 2
                            ' Debug.Print "arr(i, 0)=" & arr(i, 0) & " , i+1 = " i+1
                            '***********end event Edit, Delete******************
                        End With
                        '***********End Row Background******************

                        '***********Start reset data list info******************
                        Set this = New clsPerson '#########
                        Set this.ActionButton = ActionButton
                        Set this.actionLabelIconEdit = actionLabelIconEdit
                        Set this.actionLabelIconDelete = actionLabelIconDelete
                        Set this.RowBack = RowBack
                        Set this.actionFrame = actionFrame
                        Set this.mPage = mPage
                        Set this.mFrame = mFrame
                        Set this.mForm = mForm
                        thisCol.Add this

                        Set RowBack = Nothing
                        Set ActionButton = Nothing
                        Set actionLabelIconDelete = Nothing
                        Set actionLabelIconEdit = Nothing
                        '***********end reset data list info******************
                    End If
                End If
            Next
        End If
        '##########PAGING ELEMENT###############################
        paging.AddPageElement mFrame, pageFrame, TotalPageLabel
        '##########PAGING ELEMENT###############################
    End With
    FormResize
End Sub

'**************ACTION FRAME***********************************************************************************************
Private Sub ActionButton_Click()
    Dim actionLabelIcon As MSForms.label
    Dim actionLabelCaption() As Variant
    Dim ActionIcon As Variant
    ActionIcon = Array("0031", "0040") '  'edit = 0031, Delete = 0040 Array("0033", "E0AC")
    actionLabelCaption = Array("Edit", "Delete!")

    With actionFrame
        .Clear
        .Caption = ""
        .BackColor = BackLabelMenu
        .BorderStyle = fmBorderStyleNone
        .BorderColor = BackLabelMenu
        .Width = 100
        .Height = 250
        .Top = ActionButton.Top + mFrame.Top - mFrame.ScrollTop
        .Left = ActionButton.Left - .Width
        .ZOrder 0
        
        actionLabelTop = 10

        For i = 1 To UBound(actionLabelCaption) + 1
             ' // Action Label Row Back
            Set ActionLabel = .Controls.Add("Forms.Label.1", "actionLabel" & i)
            With ActionLabel
                .Caption = actionLabelCaption(i - 1)
                .Font.Name = "Roboto Medium"
                .Font.Size = 11
                .ForeColor = ActionLabelBack '
                .BackStyle = fmBackStyleTransparent
                .Left = 34
                .Top = actionLabelTop
                .Tag = Split(ActionButton.Tag, "-")(0) & "-" & Split(ActionButton.Tag, "-")(1) & "-" & i
                'Split(ActionButton.Tag, "-")(0) = Person ID, Split(ActionButton.Tag, "-")(1)= index suit
                '.WordWrap = False
                '.AutoSize = True
                .Width = actionFrame.Width

                Set actionLabelIcon = .Parent.Controls.Add("Forms.Label.1", "actionLabelIcon" & ActionLabel)
                With actionLabelIcon
                    .Font.Name = "myicons"
                    .Font.Size = 14
                    .Caption = ChrW("&H" & ActionIcon(i - 1))
                    .Left = 10
                    .Top = ActionLabel.Top
                    .ForeColor = ActionLabelBack 'NavForeColor
                    .BackStyle = fmBackStyleTransparent
                    .AutoSize = True
        '            .BorderStyle = fmBorderStyleSingle
                    .ZOrder 1
                End With
        
                actionLabelTop = actionLabelTop + .Height + 14
            End With
            
            Set actionRowBack = .Controls.Add("Forms.Label.1", "actionRowBack")
            With actionRowBack
                .Height = 28
                .Left = 0
                .Width = actionFrame.Width - 2
                ' .ForeColor = RGB(26, 68, 128) 'NavForeColor
                ' .BackColor = RGB(240,240,240)
                ' .BorderStyle = fmBackStyleTransparent 'fmBorderStyleSingle 'fmBorderStyleSingle , fmBorderStyleNone
                ' .BorderColor = RGB(240,240,240) 'NavFrameColor 'RGB(200, 200, 200)
                .ZOrder 1
                .Tag = i
            End With

            Set this = New clsPerson
            Set this.ActionLabel = ActionLabel
            Set this.actionFrame = actionFrame
            Set this.mFrame = mFrame
            detCol.Add this
            
            Set ActionLabel = Nothing
        Next

        .Height = actionLabelTop
        If .Top + .Height > mFrame.Top + mFrame.Height Then
            .Top = ActionButton.Top + mFrame.Top - .Height - mFrame.ScrollTop + 20
        End If
        .Visible = True
    End With
    
    rowBackColorExit True
    RowBack.BackColor = RowBackBackColor
End Sub

' Private Sub actionRowBack_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)

' End Sub

Private Sub ActionButton_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIcon
    With ActionButton
        .ForeColor = EditIconHover 'RGB(52,93,150) '
    End With
End Sub

Private Sub actionFrame_Click()

End Sub

Private Sub actionLabel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIcon
End Sub

Function GetRowValue(colIndex As Integer, rowIndex As Integer)
    head = GetHeaderValue(colIndex)
    GetRowValue = mFrame.Controls(head & rowIndex)
End Function

Private Sub ActionLabel_Click()
    Dim ActionOrder As Integer, ActionID As Integer
    Dim recOrder As Integer
    Dim accountName As String
    
    ActionID = Split(ActionLabel.Tag, "-")(0)
    recOrder = Split(ActionLabel.Tag, "-")(1)

    actionFrame.Visible = False
    Select Case ActionLabel.Caption
        Case Is = "Edit"
            Edit ActionID, recOrder
        Case Is = "Delete!"
            Delete ActionID
    End Select
End Sub

Private Sub actionLabelIconDelete_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIcon
    Dim ActionID, recOrder As Integer
    ActionID = Split(actionLabelIconDelete.Tag, "-")(0)
    recOrder = Split(actionLabelIconDelete.Tag, "-")(1)
    With actionLabelIconDelete
        .ForeColor = DeleteIconHover ' 53       Red vivid              #fb5a47 RGB(251,90,71)  #e52207 RGB(229,34,7)
        .Tag = ActionID & "-" & recOrder 'arr(i, 0) = Person ID, i + 1 = index suit
    End With
End Sub

Private Sub actionLabelIconEdit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIcon
    Dim ActionID, recOrder As Integer
    ActionID = Split(actionLabelIconEdit.Tag, "-")(0)
    recOrder = Split(actionLabelIconEdit.Tag, "-")(1)
    With actionLabelIconEdit
        .ForeColor = EditIconHover '#4a77b4 RGB(74,119,180) #345d96     RGB(52,93,150)
        .Tag = ActionID & "-" & recOrder 'arr(i, 0) = Person ID, i + 1 = index suit
    End With
End Sub

Private Sub PersonEventMouseOut()
    Dim ctrl As control
    For Each ctrl In mFrame.Controls
        If InStr(1, ctrl.Name, "actionLabelIconDelete") <> 0 Then
            ctrl.ForeColor = DeleteIconActive
        End If
        If InStr(1, ctrl.Name, "actionLabelIconEdit") <> 0 Then
            ctrl.ForeColor = EditIconActive
        End If
        If InStr(1, ctrl.Name, "ActionButton") <> 0 Then
            ctrl.ForeColor = EditIconActive
        End If
    Next
End Sub

Private Sub actionLabelIconDelete_Click() 'actionLabelIconDelete actionLabelIconEdit
    Dim ActionID As Integer
    ActionID = Split(actionLabelIconDelete.Tag, "-")(0)
    Delete ActionID
End Sub

Private Sub actionLabelIconDelete_MouseOut()
    Dim ctrl As control
    For Each ctrl In mFrame.Controls
        If InStr(1, ctrl.Name, "actionLabelIconDelete") <> 0 Then
            ctrl.ForeColor = DeleteIconActive
        End If
    Next
End Sub

Private Sub actionLabelIconEdit_Click() 'actionLabelIconDelete actionLabelIconEdit
    Dim ActionID As Integer
    Dim recOrder As Integer
    
    ActionID = Split(actionLabelIconDelete.Tag, "-")(0)
    recOrder = Split(actionLabelIconDelete.Tag, "-")(1)
    Edit ActionID, recOrder
End Sub

'headers = Array("ID", "First Name", "Last Name", "Email", "Phone", "Job", "City", "Gender","Birth Date") '#########
Sub Edit(ActionID As Integer, recOrder As Integer)
    With frmPerson
        .txtID = ActionID
        .txtFirstName = GetRowValue(1, recOrder)
        .txtLastName = GetRowValue(2, recOrder)
        .txtEmail = GetRowValue(3, recOrder)
        .txtPhone = GetRowValue(4, recOrder)
        .txtJob = GetRowValue(5, recOrder)
        .txtCity = GetRowValue(6, recOrder)
        .cbGender = GetRowValue(7, recOrder)
        .txtBirthDate = GetRowValue(8, recOrder)
        .Show
    End With
End Sub

Private Sub Delete(ActionID As Integer) '#########
    Dim answer As String
    answer = MsgBox("Person will be delete! Are you sure?", vbYesNo, "Alert Message!")
    If answer = vbYes Then
        SQL = "Delete from tbl_person where ID = " & ActionID
        cn.Execute SQL
        MsgBox "Person Deleted!"
        person.TableDataList frmMain.txtSearchPerson, True, "ID", "ASC"
    End If
End Sub

'**************ACTION FRAME***********************************************************************************************

Private Sub headerLabel_Click()
    Dim OrderId As Integer
    Dim colName As String
    
    arrIndex = CInt(Split(headerLabel.Tag, "-")(0))
    OrderId = CInt(Split(headerLabel.Tag, "-")(1))
    colName = Split(sortIcon.Tag, "-")(2)

    With sortIcon
        If (OrderId = 0) Then
            If (arrIndex = 0 Or arrIndex = 8) Then
                .Caption = ChrW("&HE090")
            Else
                .Caption = ChrW("&HE092")
            End If
        ElseIf OrderId = 1 Then
            If (arrIndex = 0 Or arrIndex = 8) Then
                .Caption = ChrW("&HE08F")
            Else
                .Caption = ChrW("&HE091")
            End If
        End If
        .Tag = arrIndex & "-" & OrderId 'arr(i, 0) = Person ID, i + 1 = index suit
    End With

    With headerLabel
        If (OrderId = 0) Then
            OrderId = 1
        ElseIf OrderId = 1 Then
            OrderId = 0
        End If
        .Tag = arrIndex & "-" & OrderId 'arr(i, 0) = Person ID, i + 1 = index suit
    End With

    If SortDirection = "asc" Then
        SortDirection = "desc"
    ElseIf SortDirection = "desc" Then
        SortDirection = "asc"
    End If
    TableDataList frmMain.txtSearchPerson, True, colName, SortDirection
End Sub

Private Sub sortIcon_Click()
    Dim OrderId As Integer
    Dim colName As String
    
    arrIndex = CInt(Split(sortIcon.Tag, "-")(0))
    OrderId = Split(sortIcon.Tag, "-")(1)
    colName = Split(sortIcon.Tag, "-")(2)

    With sortIcon
        If (OrderId = 0) Then
            OrderId = 1
            If (arrIndex = 0 Or arrIndex = 8) Then
                .Caption = ChrW("&HE090")
            Else
                .Caption = ChrW("&HE092")
            End If
        ElseIf OrderId = 1 Then
            OrderId = 0
            If (arrIndex = 0) Then
                .Caption = ChrW("&HE08F")
            Else
                .Caption = ChrW("&HE091")
            End If
        End If
        .Tag = arrIndex & "-" & OrderId 'arr(i, 0) = Person ID, i + 1 = index suit
    End With

    With headerLabel
        If (OrderId = 0) Then
            OrderId = 1
        ElseIf OrderId = 1 Then
            OrderId = 0
        End If
        .Tag = arrIndex & "-" & OrderId 'arr(i, 0) = Person ID, i + 1 = index suit
    End With

    If SortDirection = "asc" Then
        SortDirection = "desc"
    ElseIf SortDirection = "desc" Then
        SortDirection = "asc"
    End If

    TableDataList frmMain.txtSearchPerson, True, colName, SortDirection
End Sub

Private Sub headerFrame_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIcon
    For i = 0 To UBound(GetHeaderValue)
        headerFrame.Controls("sortIcon" & i).ForeColor = ActivePagination  'vbWhite
        headerFrame.Controls("headerLabel" & i).ForeColor = HeaderColor  'vbWhite
    Next
End Sub

Private Sub sortIcon_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIcon
    With sortIcon
        .ForeColor = SortIconHover '#005ea2 RGB(201, 201, 201) 'NavForeColor
    End With
    With headerLabel
        .ForeColor = SortIconHover '#005ea2 RGB(201, 201, 201) 'NavForeColor
    End With
End Sub

Private Sub headerLabel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIcon
    With sortIcon
        .ForeColor = SortIconHover '#005ea2 RGB(201, 201, 201) 'NavForeColor
    End With
    With headerLabel
        .ForeColor = SortIconHover '#005ea2 RGB(201, 201, 201) 'NavForeColor
    End With
End Sub

Private Sub mForm_Click()
   rowBackColorExit
End Sub

Private Sub mFrame_Click()
    rowBackColorExit
End Sub

Private Sub mPage_Click(ByVal Index As Long)
    rowBackColorExit
End Sub

Private Sub RowBack_Click()
    rowBackColorExit
End Sub

Private Sub tData_Click()
    rowBackColorExit
End Sub

Private Sub RowBack_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    rowBackColorExitMouseMove
    RowBack.BackColor = RowBackBackColor
End Sub

Sub rowBackColorExit(Optional actionFramevisible As Boolean = False)
    On Error Resume Next
    If actionFramevisible = False Then
        actionFrame.Visible = False
    End If
    ' For i = FirstRecVal To LastRecVal
    '     mFrame.Controls("RowBack" & i).BackColor = RGB(246,246,246) 'vbWhite
    ' Next
    PersonEventMouseOut
End Sub

Sub rowBackColorExitMouseMove(Optional actionFramevisible As Boolean = False)
    On Error Resume Next
    For i = FirstRecVal To LastRecVal
        mFrame.Controls("RowBack" & i).BackColor = RGB(246, 246, 246) 'vbWhite
    Next
    PersonEventMouseOut
End Sub
