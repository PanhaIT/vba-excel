VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTopBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

#If VBA7 And Win64 Then
    ' // 64bit
    Private Declare PtrSafe Function LoadCursorBynum Lib "user32" Alias "LoadCursorA" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
    Private Declare PtrSafe Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
#Else
    ' // 32bit
    Private Declare Function LoadCursorBynum Lib "user32" Alias "LoadCursorA" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
    Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
#End If
Public WithEvents Hamburger              As MSForms.label
Attribute Hamburger.VB_VarHelpID = -1
Public WithEvents ChangeMenuThemeIcon    As MSForms.label
Attribute ChangeMenuThemeIcon.VB_VarHelpID = -1
Public WithEvents UserProfile            As MSForms.label
Attribute UserProfile.VB_VarHelpID = -1
Public WithEvents UserDropdownMenu       As MSForms.Frame
Attribute UserDropdownMenu.VB_VarHelpID = -1
Public WithEvents frmTopBar       As MSForms.Frame
Attribute frmTopBar.VB_VarHelpID = -1

Public WithEvents actionUserLabelIcon    As MSForms.label
Attribute actionUserLabelIcon.VB_VarHelpID = -1
Public WithEvents ActionUserLabel        As MSForms.label
Attribute ActionUserLabel.VB_VarHelpID = -1
Public WithEvents actionUserBack         As MSForms.label
Attribute actionUserBack.VB_VarHelpID = -1

Public WithEvents mainForm      As MSForms.UserForm
Attribute mainForm.VB_VarHelpID = -1

Public NavTopBar                As New clsTopBar
Public topBarCol                As New Collection

Public Sub AddNavTopBar(form As MSForms.UserForm)
    Dim ctrl As control
    Set mainForm = form
    Set frmTopBar = mainForm.Topbar
    With mainForm.Controls("Topbar")
        .Width = mainForm.InsideWidth '- 62
        .Height = 50
         .ZOrder 0
        '.Visible = False
        Set Hamburger = .Controls.Add("Forms.Label.1", "Hamburger")
        With Hamburger
            .Font.Name = "myicons"
            .Font.Size = 32
            .ControlTipText = "Show/Hide Small or Big Menu"
            .Top = 6
            .Left = 18
            .AutoSize = True
            .Caption = ChrW("&HE0A2")
            .ForeColor = vbWhite
            .Tag = 1
        End With

        Set CompanyNameEn = .Controls.Add("Forms.Label.1", "CompanyNameEn")
        With CompanyNameEn
            .Font.Name = "Roboto Medium"
            .Font.Size = 16
            .Top = 14
            .Left = 72
            .AutoSize = True
            .Caption = "LEADTRUST PRODUCT CO.,LTD."
            .ForeColor = vbWhite
            ' .BackColor = NavFrameColor
            .Width = 400
        End With

        Set UserName = .Controls.Add("Forms.Label.1", "UserName")
        With UserName
            .Font.Name = "Roboto"
            .Font.Size = 12
            .Top = 8
            .Left = mainForm.InsideWidth - 275
            .Width = 200
             '  .AutoSize = True
            .Caption = "Bou Panha"
            .ForeColor = vbWhite
            .TextAlign = fmTextAlignRight ' fmTextAlignLeft 'fmTextAlignRight
           ' .BackColor = EditIconActive
        End With
        
        Set UserLogin = .Controls.Add("Forms.Label.1", "UserLogin")
        With UserLogin
            .Font.Name = "Roboto"
            .Font.Size = 11
            .Top = 26
            .Left = mainForm.InsideWidth - 275
            .Width = 200
             '  .AutoSize = True
            .Caption = "Userlogin : Admin"
            .ForeColor = vbWhite
           ' .BackColor = EditIconActive
            .TextAlign = fmTextAlignRight ' fmTextAlignLeft 'fmTextAlignRight
        End With
        
        Dim WIAImage As WIA.ImageFile
        Set WIAImage = New WIA.ImageFile
        pathName = "D:\vba-project\inv_sys\src\system_image\user_form1.jpg"
        Set WIAImage = New WIA.ImageFile
        WIAImage.LoadFile pathName
  
        Set UserProfile = .Controls.Add("Forms.Label.1", "UserProfile")
        With UserProfile
            .Top = 4
            .Left = mainForm.InsideWidth - 62
            .Height = 40
            .Width = 40
            '.ZOrder 1
            .Visible = True
            .Picture = WIAImage.FileData.Picture
            .PicturePosition = fmPicturePositionCenter
            .Tag = 0
            '.BackColor = BackLabelMenu 'RGB(230,230,230) '#e6e6e6
            '.BorderColor = BackLabelMenu 'RGB(201,201,201) '#c9c9c9
        End With

        ''***********Change Theme menu background****************
        Set ChangeMenuThemeIcon = .Controls.Add("Forms.Label.1", "ChangeMenuThemeIcon")
        With ChangeMenuThemeIcon
            'Nav.IconDesign ChangeMenuThemeIcon, ThemeIcon, 14
            .Left = mainForm.InsideWidth - 250 '-40
            .Top = 13
            .ForeColor = NavForeColor
        End With
        ''***********Change Theme menu background****************

        Set NavTopBar = New clsTopBar
        Set NavTopBar.Hamburger = Hamburger
        Set NavTopBar.UserProfile = UserProfile
        Set NavTopBar.mainForm = mainForm
        Set NavTopBar.frmTopBar = frmTopBar
        topBarCol.Add NavTopBar
        
        Set Hamburger = Nothing
        Set UserProfile = Nothing
        Set frmTopBar = Nothing
    End With

End Sub

Private Function MouseMoveIconMain()
    Dim lngRet As Long
    lngRet = LoadCursorBynum(0&, 32649&)
    lngRet = SetCursor(lngRet)
End Function

Private Sub TopBar_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIconMain
    With Hamburger
        .Font.Size = 32
        ' .ForeColor = vbWhite
        ' .BackColor = topBarInfo
        .Width = 32
        .Height = 32
    End With
End Sub

Private Sub frmTopBar_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIconMain
    With Hamburger
        .Font.Size = 32
        ' .ForeColor = vbWhite
        ' .BackColor = topBarInfo
        .Width = 32
        .Height = 32
    End With
End Sub

Private Sub frmTopBar_Click()
    With mainForm.Controls("UserDropdownMenuTop")
        .Clear
        .Visible = False
    End With
    With UserProfile
        .Tag = 0
    End With
End Sub

Private Sub Hamburger_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIconMain
    Nav.SubMenuVisibleFalse
    With Hamburger
        .Font.Size = 34
        ' .ForeColor = RGB(0, 105, 184)
        ' .BackColor = RGB(240, 240, 240) '   #0076d6     #0b4778 RGB(11,71,120)             .BackColor = RGB(0, 105, 184) '   #0076d6
        .Width = 34
        .Height = 34
    End With
End Sub

Private Sub ActionUserLabel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIconMain
    UserDropdownMenu.Controls("actionUserBack").Top = ActionUserLabel.Top - 7
    UserDropdownMenu.Controls("actionUserBack").BackColor = RowBackBackColor
End Sub

Private Sub ActionUserLabel_Click()
    'actionLabelCaption = Array("Logout", "User Profile", "Change  Theme", "Setting")
    Select Case ActionUserLabel.Tag
        Case Is = 1
            Unload mainForm
            Exit Sub
        Case Is = 2
            MsgBox "User Profile"
        Case Is = 3
            MsgBox "Change  Theme"
        Case Is = 4
            MsgBox "Setting"
    End Select
    mainForm.Controls("UserDropdownMenuTop").Visible = False
End Sub

Sub UserProfile_Click()
    Dim actionUserLabelIcon As MSForms.label
    Dim actionLabelCaption() As Variant
    Dim ActionIcon As Variant
    ActionIcon = Array("E07F", "007E", "E101", "006C") '  'edit = 0031, Delete = 0040 Array("0033", "E0AC")
    actionLabelCaption = Array("Logout", "User Profile", "Change  Theme", "Setting")

    Set UserDropdownMenu = mainForm.UserDropdownMenuTop

    With UserDropdownMenu 'mainForm.Controls("UserDropdownMenuTop")
        .Clear
        .Caption = ""
        .Width = 150
        .Height = 130
        .Top = 50
        .Left = mainForm.InsideWidth - 170
        .ZOrder 0
        If UserProfile.Tag = 1 Then
          .Visible = False
          UserProfileTagAction = 0
        ElseIf UserProfile.Tag = 0 Then
          .Visible = True
          UserProfileTagAction = 1
        End If

        .BackColor = BackLabelMenu
        .BorderStyle = fmBorderStyleSingle 'fmBorderStyleSingle , fmBorderStyleNone
        .BorderColor = SortIconHead 'MenuBorder 'RGB(47,70,104) 'RGB(201,201,201) 'topBarInfo 'RGB(200, 200, 200)

        actionLabelTop = 15
        For i = 1 To UBound(actionLabelCaption) + 1
            Set ActionUserLabel = .Controls.Add("Forms.Label.1", "ActionUserLabel" & i)
            With ActionUserLabel
                .Caption = actionLabelCaption(i - 1)
                .Font.Name = "Roboto"
                .Font.Size = 11
                .ForeColor = HeaderColor '
                .Left = 40
                .Top = actionLabelTop
                .BackStyle = fmBackStyleTransparent
                .Tag = i
                .Width = 150
               
                Set actionUserLabelIcon = .Parent.Controls.Add("Forms.Label.1", "actionUserLabelIcon" & ActionUserLabel)
                With actionUserLabelIcon
                    .Font.Name = "myicons"
                    .Font.Size = 14
                    .Caption = ChrW("&H" & ActionIcon(i - 1))
                    .Left = 15
                    .Top = ActionUserLabel.Top
                    .ForeColor = MenuLabel 'NavForeColor
                    .BackStyle = fmBackStyleTransparent
                    .AutoSize = True
        '            .BorderStyle = fmBorderStyleSingle
                    .ZOrder 1
                    .Tag = i
                End With
                actionLabelTop = actionLabelTop + 28
            End With

            Set NavTopBar = New clsTopBar
            Set NavTopBar.ActionUserLabel = ActionUserLabel
            Set NavTopBar.actionUserLabelIcon = actionUserLabelIcon
            Set NavTopBar.UserDropdownMenu = UserDropdownMenu
            Set NavTopBar.mainForm = mainForm
            topBarCol.Add NavTopBar
            
            Set actionUserLabelIcon = Nothing
            Set ActionUserLabel = Nothing
        Next
        
        Set actionUserBack = .Controls.Add("Forms.Label.1", "actionUserBack")
        With actionUserBack
            .Height = 28
            .Left = 0
            .Width = 150
            .Top = 0 'actionLabelTop - 35
           ' .BackColor = RowBackBackColor
           '   .BorderStyle = fmBorderStyleNone 'fmBorderStyleSingle 'fmBorderStyleSingle , fmBorderStyleNone
           '   .BorderColor = RowBackBackColor 'NavFrameColor 'RGB(200, 200, 200)
            .ZOrder 1
        End With
        Set NavTopBar = New clsTopBar
        Set NavTopBar.actionUserBack = actionUserBack

        topBarCol.Add NavTopBar
        Set actionUserBack = Nothing
    End With
    With UserProfile
        .Tag = UserProfileTagAction
    End With
End Sub

Private Sub UserProfile_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIconMain
End Sub

Sub Hamburger_Click()
    Dim HamTag  As Integer
    Nav.SubMenuVisibleFalse
    With mainForm.Controls("Topbar")
        If .Hamburger.Tag = 2 Then
            mainForm.frameNavLittle.Visible = True
            mainForm.FrameNavBig.Visible = False
            Nav.CreateNavMenuLittle

            With mainForm.FrameNavBig
                .BorderStyle = fmBorderStyleNone
                Do While .Width > 4
                    DoEvents
                    .Width = .Width - 4
                Loop
            End With
            mFrameWidth = 80 '72
            HamTag = 1

        ElseIf .Hamburger.Tag = 1 Then
            mainForm.frameNavLittle.Visible = False
            mainForm.FrameNavBig.Visible = True
            Nav.CreateNavMenuBig

            With mainForm.FrameNavBig
                Do While .Width < 180
                    DoEvents
                    .Width = .Width + 4
                Loop
                mFrameWidth = 180
            End With
            HamTag = 2
        End If
        .Height = 50
        With .Hamburger
            .Tag = HamTag
        End With

    End With
    Nav.FormResize
End Sub

Sub SetMenuTheme(themeType As String, ThemeIcon As String)
    Connect
    SQL = "Update tbl_Settings Set MenuTheme ='" & themeType & "' , " _
                               & " ThemeIcon = '" & ThemeIcon & "'"
    cn.Execute SQL
End Sub

Private Sub ChangeMenuThemeIcon_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIconMain
End Sub

Public Sub LoadPNGWithWIA(destinationPath As String, TargetControl As Object)
    Dim WIAImage As WIA.ImageFile
    Set WIAImage = New WIA.ImageFile

    ' Assign the loaded picture to the control's Picture property
    Set WIAImage = New WIA.ImageFile
    WIAImage.LoadFile destinationPath
    
    'Set AddEditStudentForm.Picture = WIAImage.FileData.Picture 'set background dialog
    Set TargetControl.Picture = WIAImage.FileData.Picture
    TargetControl.PictureSizeMode = fmPictureSizeModeZoom 'set default photo size when upload
    Set WIAImage = Nothing
End Sub
