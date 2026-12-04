VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsNavMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

'********MOUSE MOVE ICON CODES*************************************************************************************************************
#If VBA7 And Win64 Then
    ' // 64bit
    Private Declare PtrSafe Function LoadCursorBynum Lib "user32" Alias "LoadCursorA" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
    Private Declare PtrSafe Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long

    Private Declare PtrSafe Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hWnd As LongPtr, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
#Else
    ' // 32bit
    Private Declare Function LoadCursorBynum Lib "user32" Alias "LoadCursorA" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
    Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long

    Private Declare Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hWnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
#End If
'    Private Function MouseMoveIcon()
'        Dim lngRet As Long
'        lngRet = LoadCursorBynum(0&, 32649&)
'        lngRet = SetCursor(lngRet)
'    End Function
'********MOUSE MOVE ICON CODES*************************************************************************************************************

Public WithEvents mForm          As MSForms.UserForm
Public WithEvents mPage          As MSForms.MultiPage
Public WithEvents InvPage        As MSForms.MultiPage
Public WithEvents mpSale         As MSForms.MultiPage
Public WithEvents mFrame         As MSForms.Frame
Public WithEvents SubMenuFrame   As MSForms.Frame
Public WithEvents framePerson As MSForms.Frame

' Public WithEvents oFrame As MsForms.Frame
' Public WithEvents oPage As MsForms.Page

' Public WithEvents Hamburger      As MSForms.label
' Attribute Hamburger.VB_VarHelpID = -1
Public WithEvents MenuIcon       As MSForms.label
Attribute MenuIcon.VB_VarHelpID = -1
Public WithEvents BackLabel      As MSForms.label
Attribute BackLabel.VB_VarHelpID = -1
' Public WithEvents BackSubMenuLabel  As MSForms.label
' Attribute BackSubMenuLabel.VB_VarHelpID = -1

Public WithEvents seperator      As MSForms.label
Attribute seperator.VB_VarHelpID = -1
Public WithEvents ActiveBack     As MSForms.label
Attribute ActiveBack.VB_VarHelpID = -1
Public WithEvents DropArrow      As MSForms.label
Attribute DropArrow.VB_VarHelpID = -1
Public WithEvents MenuCaption    As MSForms.label
Attribute MenuCaption.VB_VarHelpID = -1
Public WithEvents Topbar         As MSForms.label
Attribute Topbar.VB_VarHelpID = -1
Public WithEvents SubMenuTitle   As MSForms.label
Attribute SubMenuTitle.VB_VarHelpID = -1

' Public WithEvents MenuThemeIcon  As MSForms.label
' Attribute MenuThemeIcon.VB_VarHelpID = -1

Public Nav                       As New clsNavMenu
Public navCol                    As New Collection
Public LabelTop                  As Integer
Public TopBarWidth               As Integer

Private Function MouseMoveIcon()
    Dim lngRet As Long
    lngRet = LoadCursorBynum(0&, 32649&)
    lngRet = SetCursor(lngRet)
End Function

Sub FormResize()
    With mPage
        .Width = mForm.InsideWidth - mFrameWidth
        .Height = mForm.InsideHeight
    End With

    With InvPage
        .Width = mForm.InsideWidth - mFrameWidth
        .Height = mForm.InsideHeight
    End With

    With mpSale
        .Width = mForm.InsideWidth - mFrameWidth
        .Height = mForm.InsideHeight
    End With

    With mFrame
        .Height = mForm.InsideHeight + 2
    End With
    TopbarDesign 0
    ' MenuThemeIcon.Top = frmMain.InsideHeight - 40
End Sub

Function MenuTheme()
    Connect
    SQL = "Select menu_theme,theme_icon From theme_settings"
    rs.Open SQL, cn, 1, 3
    If Not rs.EOF Then
        MenuTheme = rs(0)
        ThemeIcon = rs(1)
    End If
End Function

Sub GetNavMenu(Optional Params As String)
    Connect
    ' SQL = "Select * from tbl_Topmenu where isActive = True "
    SQL = "SELECT * FROM module_groups WHERE status = 1"
    
    If Params <> "" Then
        SQL = SQL & " and menu_type ='" & Params & "'"
    End If
    
    SQL = SQL & " order by id"
    rs.Open SQL, cn, 1, 3
    MenuCount = rs.RecordCount
End Sub

Public Function GetSubMenu(ByVal Params As Integer)
    Dim SqlSubMenu As String
    Dim SubMenuCount As Integer
    Set rss = New ADODB.Recordset
    'SqlSubMenu = "SELECT * FROM tbl_SubMenu WHERE TopMenuId LIKE '%" & Params & "%' ORDER BY ID"
    SqlSubMenu = "SELECT * FROM tbl_SubMenu WHERE TopMenuId = " & Params & " ORDER BY ID"
    
    rss.Open SqlSubMenu, cn, 1, 3
    SubMenuCount = rss.RecordCount
End Function

Sub TopbarDesign(tLeft As Integer)
    With mForm.Controls("TopBar")
        ' .Clear
        .Height = 50
        .Left = tLeft
        .Top = 0
        .Width = mForm.InsideWidth '((mPage.Width) / (MenuCount - 1)) * (mPage.Value + 1)
        .Caption = ""
        .Visible = True
        .BackColor = topBarInfo
        .BorderStyle = fmBorderStyleSingle 'fmBorderStyleSingle , fmBorderStyleNone
        .BorderColor = topBarInfo 'RGB(47,70,104) 'RGB(201,201,201) 'topBarInfo 'RGB(200, 200, 200)
    End With
End Sub

Sub CreateNavMenuBig()
    SubMenuVisibleFalse
    Set mForm = frmMain
    Set mPage = frmMain.mp_menu
    Set InvPage = frmMain.mp_inventory
    Set mpSale = frmMain.mp_sale
    Set mFrame = frmMain.FrameNavBig
    With frmMain.frameNavLittle
        .Clear
        .ZOrder 1
    End With

    '//is dark or ligth theme
    MenuThemeColor (MenuTheme)
    With mFrame
        .Clear
        .Caption = ""
        .Left = 0
        .Top = 50 '-1 '40
        .Visible = True
        .BackColor = NavFrameColor
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = MenuBorder 'RGB(201,201,201) '#c9c9c9
        .ZOrder 0
        .ScrollBars = fmScrollBarsNone ' Enables both scroll bars
        .ScrollHeight = .InsideHeight + 2 ' Example: content is twice as tall
        .KeepScrollBarsVisible = fmScrollBarsNone ' Ensu

        Set ActiveBack = .Controls.Add("Forms.Label.1", "ActiveBack")
        With ActiveBack
            .Height = 24
            .Left = 4
            .Width = 4
            .Top = 0
            .BackColor = ActiveBackLeftMenu 'RGB(0,94,162) '#005ea2
            .ZOrder 0
        End With

        GetNavMenu
        LabelTop = 20  '20 '72
        'Debug.Print "rs.RecordCount=" & rs.RecordCount
         
                 
        For i = 1 To rs.RecordCount
            If Not rs.EOF Then
                Set MenuIcon = .Controls.Add("Forms.Label.1", "MenuIcon" & i)
                
                ' Sub IconDesign(ctrl As control, IconCode, Optional FontSize As Integer = 30)
                '     With ctrl
                '         .Font.Name = "myicons"
                '         .Font.Size = FontSize
                '         .Caption = ChrW("&H" & IconCode)
                '         .ForeColor = RGB(0, 94, 162) 'RGB(26,68,128) 'RGB(11,71,120)  'NavForeColor
                '         .BackStyle = fmBackStyleTransparent
                '         .TextAlign = fmTextAlignCenter
                '         .Top = LabelTop
                '         .Left = 0
                '     End With
                ' End Sub

                With MenuIcon
                    .AutoSize = True
                        IconDesign MenuIcon, rs(3), 18
                    .Left = 18
                    LabelTop = LabelTop + .Height + 22
                End With

                Set MenuCaption = .Controls.Add("Forms.Label.1", "MenuCaption" & i)
                With MenuCaption
                    .Width = 180
                    .Caption = UCase(Space(14) & rs(4))
                    .Top = MenuIcon.Top + 4
                    .Left = 0
                    .ForeColor = MenuLabel ' RGB(0,94,162) '#005ea2
                    .Font.Name = "Roboto Medium"
                    .Height = 40
                    .Font.Size = 11
                    .Tag = rs(0) & "-" & rs(5)
                    .BackStyle = fmBackStyleTransparent
                    '.BorderStyle = fmBorderStyleSingle
                    .ZOrder 0
                End With
             
                '*********************Start Sub Menu***********************
                'Call GetSubMenu(rs(0))    'rs(0)=Menu ID rss.RecordCount
                Dim SqlSubMenu As String
                Dim SubMenuCount As Integer
                
                Set rss = New ADODB.Recordset
                SqlSubMenu = "SELECT * FROM module_types WHERE status = 1 AND module_group_id = " & rs(0) & " ORDER BY id"

                rss.Open SqlSubMenu, cn, 1, 3
                SubMenuCount = rss.RecordCount

                If Not rss.EOF Then
                    'Debug.Print "SubMenuCount=" & SubMenuCount & " => submenu name = " & rss(1)
                    If SubMenuCount >= 1 Then
                        Set DropArrow = .Controls.Add("Forms.Label.1", "DropArrow" & rs(5))
                        With DropArrow
                            .Font.Name = "myicons"
                            .Font.Size = 10
                            .Caption = vbCr & ChrW(&HE04C)
                            .Left = 150
                            .Top = MenuIcon.Top - 6
                            .Height = 20
                            .Width = 20
                            .Tag = rs(5)
                            .ForeColor = MenuLabel
                            .BackStyle = fmBackStyleTransparent
                            .TextAlign = fmTextAlignCenter
                        End With
    
                        '\\****SUBMENUFRAME START****\\
                        Set SubMenuFrame = frmMain.Controls.Add("Forms.Frame.1", "SubMenuFrame" & rs(5))
                        With SubMenuFrame
                            .Clear
                            .Left = 180
                            .Top = MenuIcon.Top + 41
                            .BackColor = NavFrameColor 'BackLabelMenu
                            .BorderStyle = fmBorderStyleSingle
                            ' .BorderStyle = fmBorderStyleNone
                            .BorderColor = MenuBorder 'SortIconHead
                            .Visible = False
                            .Tag = rs(5)
                            '\\****SUBMENUTITLE START****\\
                            Dim SmTop, SmWidth, k As Integer

                            SmTop = 13
                            SmWidth = 0
                            For k = 1 To SubMenuCount
                                Set SubMenuTitle = .Controls.Add("Forms.Label.1", "SubMenuTitle" & MenuCaption & k)
                                ' Debug.Print "SubMenuTitle.Name=" & SubMenuTitle.Name & " , UCase(rss(1))=" & UCase(rss(1))
                                With SubMenuTitle
                                    .Caption = UCase(rss(4))
                                    ' If Len(.Caption) * 7 > SmWidth Then
                                    '     Debug.Print "Len(.Caption)=" & Len(.Caption)
                                    '     SmWidth = Len(.Caption) * 7
                                    ' Else
                                    '     SmWidth = SmWidth
                                    ' End If
                                    .Width = 200
                                    .Height = 28
                                    .Top = SmTop
                                    .Left = 15
                                    .Tag = rss(0) & "-" & rss(2) & "-" &  rs(5) & "-" & rss(5)   'rss(0)= submenu_id , rss(2) = main menu id, rs(5) = ordering menu, rss(5)=ordering sub menu
                                    .Font.Name = "Roboto"
                                    .Font.Size = 11
                                    .ForeColor = HeaderColor 'MenuLabel
                                    .BackStyle = fmBackStyleTransparent
                                    '.BorderStyle = fmBorderStyleSingle
                                    '.BorderStyle = fmBorderStyleNone
                                    .ZOrder (0)
                                    SmTop = SmTop + .Height + 1
                                End With

                                ' Set BackSubMenuLabel = .Controls.Add("Forms.Label.1", "BackSubMenuLabel" & K)
                                ' With BackSubMenuLabel
                                '     '.BackStyle = fmBackStyleTransparent
                                '     .Width = 200
                                '     .Top = 0 'SmTop - 35 - 13
                                '     .Left = 0
                                '     .Height = 35
                                '     .ZOrder 1
                                '     .Tag = K
                                '     '.Visible = False
                                '     '.BorderStyle = fmBorderStyleSingle
                                '     ' .Picture = frmElement.Controls("BackLabelBig" & Theme).Picture
                                '     ' .PicturePosition = fmPicturePositionCenter
                                '     .BackColor = BackLabelMenu 'BackLabelMenu 'RGB(230,230,230) '#e6e6e6
                                ' End With
                               
                                
                                rss.MoveNext
    
                                Set Nav = New clsNavMenu
                                Set Nav.SubMenuTitle = SubMenuTitle
                                Set Nav.mPage = mPage
                                Set Nav.InvPage = InvPage
                                Set Nav.mpSale = mpSale
                                ' Set Nav.BackSubMenuLabel = BackSubMenuLabel
                                navCol.Add Nav
                            Next k

                            
                            
                            ' '//****SUBMENUTITLE END****//
    
                            .Width = 200 'SmWidth
                            .Height = SmTop
                            Set Nav = New clsNavMenu
                            Set Nav.SubMenuFrame = SubMenuFrame
                            navCol.Add Nav

                            Set SubMenuFrame = Nothing
                            Set SubMenuTitle = Nothing
                            ' Set BackSubMenuLabel = Nothing
                        End With
                        '//****SUBMENUFRAME END****//
                        
                    End If
                End If
                '*********************End Sub Menu***********************

                ' If mPage.Value = i - 1 Then
                '     ActiveBack.Top = MenuIcon.Top - 2
                ' End If

                Set Nav = New clsNavMenu
                Set Nav.MenuCaption = MenuCaption
                Set Nav.mFrame = mFrame
                Set Nav.mPage = mPage
                Set Nav.mForm = mForm
                Set Nav.InvPage = InvPage
                Set Nav.mpSale = mpSale
                Set Nav.DropArrow = DropArrow
                navCol.Add Nav
                Set MenuIcon = Nothing
                Set DropArrow = Nothing
                rs.MoveNext
            End If
        Next

        Set BackLabel = .Controls.Add("Forms.Label.1", "BackLabel")
        With BackLabel
            '.BackStyle = fmBackStyleTransparent
            .Width = 180
            .Top = 10
            .Left = 0
            .Height = 40
            .ZOrder 1
            '.BorderStyle = fmBorderStyleSingle
            ' .Picture = frmElement.Controls("BackLabelBig" & Theme).Picture
            ' .PicturePosition = fmPicturePositionCenter
            .BackColor = BackLabelMenu 'RGB(230,230,230) '#e6e6e6
        End With

        ' Set MenuThemeIcon = .Controls.Add("Forms.Label.1", "MenuThemeIcon")
        ' With MenuThemeIcon
        '     IconDesign MenuThemeIcon, ThemeIcon, 14
        '     .Top = mForm.InsideHeight '- 40
        '     .ForeColor = NavForeColor
        ' End With

        With mPage
            .Style = fmTabStyleNone
            .Top = 50
            .Left = 180
            .Width = mForm.InsideWidth
            .ZOrder 1
        End With

        With InvPage
            .Style = fmTabStyleNone
            .Top = -10
            .Left = 0
            .Width = mForm.InsideWidth
            .ZOrder 1
        End With
        With mpSale
            .Style = fmTabStyleNone
            .Top = -10
            .Left = 0
            .Width = mForm.InsideWidth
            .ZOrder 1
        End With
        ' If TopBar Is Nothing Then
        '     Set TopBar = mForm.Controls.Add("Forms.Label.1", "Topbar")
        ' End If
                
        .Height = mForm.InsideHeight
        mFrameWidth = .Width
    End With
    FormResize
End Sub

Sub CreateNavMenuLittle()
    Set mForm = frmMain
    Set mPage = frmMain.mp_menu
    Set InvPage = frmMain.mp_inventory
    Set mpSale = frmMain.mp_sale
    Set mFrame = frmMain.frameNavLittle
    frmMain.frameNavLittle.Width = 72
    With frmMain.FrameNavBig
        .Clear
    '.Visible = False
        .ZOrder 0
    End With
    
    ' '//is dark or ligth theme
    MenuThemeColor (MenuTheme) 'Dark / light theme from database assess in table <<tbl_Settings>>

    ' ActiveBackLeftMenu = RGB(0,94,162) '#005ea2
    ' MenuLabel = RGB(0,94,162) '#005ea2
    ' MenuBorder = RGB(201,201,201) '#c9c9c9
    ' BackLabelMenu = RGB(230,230,230) '#e6e6e6

    With mFrame
        .Clear
        .Caption = ""
        .Left = -1
        .Top = 50 '-1
        .Visible = True

        .ScrollBars = fmScrollBarsNone ' Enables both scroll bars
        .ScrollHeight = .InsideHeight * 2 ' Example: content is twice as tall
        .KeepScrollBarsVisible = fmScrollBarsNone 'fmScrollBarsNone ' Ensures

        .BackColor = NavFrameColor
        .BorderStyle = fmBorderStyleSingle 'fmBorderStyleSingle , fmBorderStyleNone
        .BorderColor = MenuBorder ' RGB(201,201,201) '#c9c9c9

        '***********Hide/Show Big Menu & Small Menu Icon****************
        ' Set Hamburger = .Controls.Add("Forms.Label.1", "Hamburger")
        ' With Hamburger
        '     .Font.Name = "myicons"
        '     .Font.Size = 24
        '     .Top = 12
        '     .Left = 28
        '     .AutoSize = True
        '     .Caption = ChrW("&HE0A2") 'ChrW("&HE0A2") = display icon
        '     .ForeColor = NavForeColor
        ' End With
        '***********Hide/Show Big Menu & Small Menu Icon****************

        Set ActiveBack = .Controls.Add("Forms.Label.1", "ActiveBack")
        With ActiveBack
            .Height = 55
            .Left = 4
            .Width = 4
            .Top = 0  '50
            .BackColor = ActiveBackLeftMenu 'RGB(0,94,162) '#005ea2
            .Visible = False
            .ZOrder 1
        End With

        GetNavMenu "small" 'get small menu from database assess tbl_Topmenu
        LabelTop = 10 '72

        ' Set CompanyLogo = .Controls.Add("Forms.Label.1", "CompanyLogo")
        ' With CompanyLogo
        '     ' .BackStyle = fmBackStyleTransparent
        '     .Width = 72 'mFrame.Width
        '     .Top = 50 '-1
        '     .Left = 1
        '     .Height = 50
        '     .ZOrder 1
        '     .BorderStyle = fmBorderStyleSingle 'fmBorderStyleSingle , fmBorderStyleNone
        '     .BorderColor = RGB(240,240,240) 'RGB(200, 200, 200)
        '     .BackColor = RGB(240,240,240) 'HeaderColor 'vbRed
        '     ' .BorderStyle = fmBorderStyleNone ' Or use 0
        '     ' Set SpecialEffect to None/Flat (Value 0) to remove any visual effects that resemble a border
        '     ' .SpecialEffect = fmSpecialEffectFlat ' Or use 0
        '     ' .Picture = frmElement.Controls("CompanyLogo" & Theme).Picture 'Theme = themeType in Sub MenuThemeColor
        '     ' .PicturePosition = fmPicturePositionCenter
        ' End With

        '***********Loop icon from table tbl_Topmenu****************
  
        For i = 1 To rs.RecordCount 'rs.RecordCount from tbl_Topmenu
            If Not rs.EOF Then
                '***********Add Menu Icon****************
                Set MenuIcon = .Controls.Add("Forms.Label.1", "MenuIcon" & i)
                        
                With MenuIcon
                    .Height = 72
                    .Width = 72
                    .Left = 0
                    .TextAlign = fmTextAlignCenter 'fmTextAlignRight
                    IconDesign MenuIcon, rs(3)
                    LabelTop = LabelTop + .Height
                End With
                    
                MenuIcon.Tag = rs(0) & "-" & rs(5)
                'tbl_Topmenu =>  rs(0) = ID, rs(1) = MenuName, rs(2) = IconCode, rs(3) = Index, rs(4) = menuType, rs(5)= isActive
                '***********Add Menu Icon****************

                '***********Add Menu Label****************
                Set MenuCaption = .Controls.Add("Forms.Label.1", "MenuCaption" & i)
                With MenuCaption
                    .Width = mFrame.Width
                    .Caption = rs(4)
                    .Top = MenuIcon.Top + MenuIcon.Height - 35
                    .Left = 0
                    .ForeColor = MenuLabel 'RGB(0,94,162) '#005ea2
                    .Font.Name = "Roboto"
                    .TextAlign = fmTextAlignCenter
                    .Font.Size = 10
                    .BackStyle = fmBackStyleTransparent
                    .ZOrder 1
                    .Tag = rs(0) & "-" & rs(5)
                End With
                '***********Add Menu Label****************

                ' If mPage.Value = Split(MenuIcon.Tag, "-")(1) Then
                '     With ActiveBack
                '         .Top = MenuIcon.Top - 6
                '         .Visible = True
                '     End With
                ' End If
                '*********************Start Sub Menu***********************
                'Call GetSubMenu(rs(0))    'rs(0)=Menu ID rss.RecordCount
                Dim SqlSubMenu As String
                Dim SubMenuCount As Integer
                
                Set rss = New ADODB.Recordset
                SqlSubMenu = "SELECT * FROM module_types WHERE status = 1 AND module_group_id = " & rs(0) & " ORDER BY id"

                rss.Open SqlSubMenu, cn, 1, 3
                SubMenuCount = rss.RecordCount

                If Not rss.EOF Then
                    'Debug.Print "SubMenuCount=" & SubMenuCount & " => submenu name = " & rss(1)
                    If SubMenuCount >= 1 Then

                        '\\****SUBMENUFRAME START****\\
                        Set SubMenuFrame = frmMain.Controls.Add("Forms.Frame.1", "SubMenuFrame" & rs(5))
                        With SubMenuFrame
                            .Clear
                            .Left = 180
                            .Top = MenuIcon.Top + 38
                            .BackColor = NavFrameColor 'BackLabelMenu
                            .BorderStyle = fmBorderStyleSingle
                            ' .BorderStyle = fmBorderStyleNone
                            .BorderColor = MenuBorder 'SortIconHead
                            .Visible = False
                            .Tag = rs(5)
                            '\\****SUBMENUTITLE START****\\
                            Dim SmTop, SmWidth, k As Integer

                            SmTop = 13
                            SmWidth = 0
                            For k = 1 To SubMenuCount
                                Set SubMenuTitle = .Controls.Add("Forms.Label.1", "SubMenuTitle" & MenuCaption & k)
                                ' Debug.Print "SubMenuTitle.Name=" & SubMenuTitle.Name & " , UCase(rss(1))=" & UCase(rss(1))
                                With SubMenuTitle
                                    .Caption = UCase(rss(4))
                                    .Width = 200
                                    .Height = 28
                                    .Top = SmTop
                                    .Left = 15
                                    .Tag = rss(0) & "-" & rss(2) & "-" &  rs(5) & "-" & rss(5)   'rs(5) = ordering menu, rss(5)=ordering sub menu
                                    .Font.Name = "Roboto"
                                    .Font.Size = 11
                                    .ForeColor = HeaderColor 'MenuLabel
                                    .BackStyle = fmBackStyleTransparent
                                    '.BorderStyle = fmBorderStyleSingle
                                    '.BorderStyle = fmBorderStyleNone
                                    .ZOrder (0)
                                    SmTop = SmTop + .Height + 1
                                End With

                                
                                rss.MoveNext
    
                                Set Nav = New clsNavMenu
                                Set Nav.SubMenuTitle = SubMenuTitle
                                Set Nav.mPage = mPage
                                Set Nav.InvPage = InvPage
                                Set Nav.mpSale = mpSale
                                ' Set Nav.BackSubMenuLabel = BackSubMenuLabel
                                navCol.Add Nav
                            Next k

                            
                            
                            ' '//****SUBMENUTITLE END****//
    
                            .Width = 200 'SmWidth
                            .Height = SmTop
                            Set Nav = New clsNavMenu
                            Set Nav.SubMenuFrame = SubMenuFrame
                            navCol.Add Nav

                            Set SubMenuFrame = Nothing
                            Set SubMenuTitle = Nothing
                            ' Set BackSubMenuLabel = Nothing
                        End With
                        '//****SUBMENUFRAME END****//
                        
                    End If
                End If
                ' '*********************End Sub Menu***********************

                Set Nav = New clsNavMenu
                Set Nav.MenuIcon = MenuIcon 'event mouse over on icon
                Set Nav.mFrame = mFrame 'mFrame = frmMain.frameNavLittle
                Set Nav.mPage = mPage 'mPage = frmMain.mp_menu
                Set Nav.InvPage = InvPage
                Set Nav.mpSale = mpSale
                Set Nav.mForm = mForm

                navCol.Add Nav
                
                Set MenuIcon = Nothing
                rs.MoveNext
            End If
        Next
        '***********Loop icon from table tbl_Topmenu****************


        '***********Shape menu background****************
        Set BackLabel = .Controls.Add("Forms.Label.1", "BackLabel")
        With BackLabel
            ' .BackStyle = fmBackStyleTransparent
            .Width = 72 'mFrame.Width
            .Top = -4  '50
            .Left = 0
            .Height = 72
            .ZOrder 1
            ' .BorderStyle = fmBorderStyleNone ' Or use 0
            ' Set SpecialEffect to None/Flat (Value 0) to remove any visual effects that resemble a border
            ' .SpecialEffect = fmSpecialEffectFlat ' Or use 0
            ' .Picture = frmElement.Controls("BackLabelDark").Picture
            ' .Picture = frmElement.Controls("BackLabel" & Theme).Picture 'Theme = themeType in Sub MenuThemeColor
            ' .PicturePosition = fmPicturePositionCenter
            .BackColor = BackLabelMenu  'RGB(230,230,230) '#e6e6e6
        End With
        ''***********Shape menu background****************


        ''***********Change Theme menu background****************
        ' Set MenuThemeIcon = .Controls.Add("Forms.Label.1", "MenuThemeIcon")
        ' With MenuThemeIcon
        '     IconDesign MenuThemeIcon, ThemeIcon, 14
        '     .Top = mForm.InsideHeight - 40 '-40
        '     .ForeColor = NavForeColor
        ' End With
        ''***********Change Theme menu background****************


        ''***********Resize mp_menu****************
        With mPage 'mPage = frmMain.mp_menu
        '.Value = 0
            .Style = fmTabStyleNone
            .Top = 50 '4
            .Left = mFrame.Width
            .Width = mForm.InsideWidth 'set the InsideWidth property to resize the form's window
            .Left = 72
            .ZOrder 1
        End With

        With InvPage
            .Style = fmTabStyleNone
            .Top = -10
            .Left = 0
            .Width = mForm.InsideWidth
            .ZOrder 1
        End With

        With mpSale
            .Style = fmTabStyleNone
            .Top = -10
            .Left = 0
            .Width = mForm.InsideWidth
            .ZOrder 1
        End With

        '***********Resize mp_menu****************

        '***********Top shape over Search Textbox****************
        ' If TopBar Is Nothing Then
        '     Set TopBar = mForm.Controls.Add("Forms.Label.1", "Topbar")
        ' End If
        '***********Top shape over Search Textbox****************
        
        .Height = mForm.InsideHeight
        mFrameWidth = .Width

    End With
    FormResize
End Sub

Sub IconDesign(ctrl As control, IconCode, Optional FontSize As Integer = 30)
    With ctrl
        .Font.Name = "myicons"
        .Font.Size = FontSize
        .Caption = ChrW("&H" & IconCode)
        .ForeColor = RGB(0, 94, 162) 'RGB(26,68,128) 'RGB(11,71,120)  'NavForeColor
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
        .Top = LabelTop
        .Left = 0
    End With
End Sub

Sub MouseOut()
    Dim ctrl As control
    For Each ctrl In mFrame.Controls
        If InStr(1, ctrl.Name, "MenuIcon") <> 0 Then
            ctrl.ForeColor = vbBlack
        End If
    Next
End Sub

Private Sub mFrame_Click()
    SubMenuVisibleFalse
End Sub

Public Sub SubMenuVisibleFalse()
    Dim sm As control
    For Each sm In frmMain.Controls
        If Left(sm.Name, 12) = "SubMenuFrame" Then
            frmMain.Controls(sm.Name).Visible = False
        End If
    Next sm
End Sub

' Private Sub DropArrow_Click()
'     Dim i As Integer
'     SubMenuVisibleFalse
'     i = DropArrow.Tag
'     'MsgBox "DropArrow.Tag=" & i
'     With frmMain.Controls("SubMenuFrame" & i)
'         .Visible = True
'     End With
' End Sub

' Private Sub DropArrow_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
'     MouseMoveIcon
' End Sub

Sub ListAllModuleNames()
    Dim VBComp As Object
    ' Loop through all components in the active workbook's VBA project
    For Each VBComp In ThisWorkbook.VBProject.VBComponents
        ' Print the name of the component to the Immediate Window
        Debug.Print VBComp.Name
    Next VBComp
End Sub

Sub ListAllClassModules()
    Dim vbComp As Object ' VBIDE.VBComponent
    Dim i As Integer
    
    ' Loop through all components in the active workbook project
    For Each vbComp In ActiveWorkbook.VBProject.VBComponents
        ' Check if the component is a Class Module (Type 2)
        If vbComp.Type = 2 Then
            i = i + 1
            Debug.Print  vbComp.Name
            ' Optional: Print to worksheet
            ' Cells(i, 1).Value = vbComp.Name
        End If
    Next vbComp
End Sub

Private Function GetClassFromString(strType As String) As Object
    Dim tableId As String
    Dim textSearch As String
    tableId = "Id"
    textSearch = ""
    ' ListAllClassModules

    Select Case strType
        Case "product"
            Set GetClassFromString = product
        Case "inv_adj"
            Set GetClassFromString = Nothing
            UserForm2.Show
        Case "transfer_order"
            Set GetClassFromString = orders
            tableId = "order_id"
        Case "customer"
            Set GetClassFromString = customer
        Case Else
            Set GetClassFromString = Nothing
    End Select
    
    If Not GetClassFromString Is Nothing Then
        GetClassFromString.TableDataList textSearch, True, tableId, "ASC"
    End If

End Function

Private Sub SubMenuTitle_Click()
    SubMenuVisibleFalse
    Dim subMenuIndex, menuIndex, i As Integer
    Dim subMenuName, className As String
    
    Set mPage               = frmMain.mp_menu
    Set mpGeneralSetting    = frmMain.setting_general_setting
    Set mpInventory         = frmMain.mp_inventory
    Set mpPurchase          = frmMain.mp_purchase
    Set mpSale              = frmMain.mp_sale
    ' .Tag = rss(0) & "-" & rss(2) & "-" &  rs(5) & "-" & rss(5)   
    'rss(0)= submenu_id , rss(2) = main menu id, rs(5) = ordering menu, rss(5)=ordering sub menu
    className       = ""
    menuIndex       = CInt(Split(SubMenuTitle.Tag, "-")(2))
    subMenuIndex    = CInt(Split(SubMenuTitle.Tag, "-")(3))
    subMenuName     = LCase(SubMenuTitle.Caption)
    mPage.Value     = menuIndex
    
    If menuIndex = 0 Then
        orders.TableDataList True
    ElseIf menuIndex = 1 Then
        'framePerson
        With mpInventory
            ' Loop through all pages in the MultiPage control
            For i = 0 To .pages.Count - 1
                ' Check if the current page's caption matches the desired caption
                If LCase(.pages(i).Caption) = subMenuName Then
                    
                    ' Set the MultiPage's Value to the index of the matching page
                    .Value = i
                    className = Split(.pages(i).Tag,"-")(0)
                    Exit For ' Exit the loop once the page is found and selected
                End If
            Next i
            If (className <> "") Then
                GetClassFromString(className)
            End If
        End With
    ElseIf menuIndex = 2 Then
        With mpPurchase
            ' Loop through all pages in the MultiPage control
            For i = 0 To .pages.Count - 1
                ' Check if the current page's caption matches the desired caption
                If LCase(.pages(i).Caption) = subMenuName Then
                    ' Set the MultiPage's Value to the index of the matching page
                    .Value = i
                    className = Split(.pages(i).Tag,"-")(0)
                    Exit For ' Exit the loop once the page is found and selected
                End If
            Next i
            If (className <> "") Then
                GetClassFromString(className)
            End If
        End With
    ElseIf menuIndex = 3 Then
        With mpSale
            ' Loop through all pages in the MultiPage control
            For i = 0 To .pages.Count - 1
                ' Check if the current page's caption matches the desired caption
                If LCase(.pages(i).Caption) = subMenuName Then
                    ' Set the MultiPage's Value to the index of the matching page
                    .Value = i
                    className = Split(.pages(i).Tag,"-")(0)
                    Exit For ' Exit the loop once the page is found and selected
                End If
            Next i
            
            If (className <> "") Then
                GetClassFromString(className)
            End If
        End With
    ElseIf menuIndex = 42 Then
        With mpGeneralSetting
            ' Loop through all pages in the MultiPage control
            For i = 0 To .pages.Count - 1
                ' Check if the current page's caption matches the desired caption
                If LCase(.pages(i).Caption) = subMenuName Then
                    ' Set the MultiPage's Value to the index of the matching page
                    .Value = i
                    className = Split(.pages(i).Tag,"-")(0)
                    Exit For ' Exit the loop once the page is found and selected
                End If
            Next i
            If (className <> "") Then
                GetClassFromString(className)
            End If
        End With
    ElseIf menuIndex > 9 & menuIndex <> 42 Then
        Exit Sub
    End If
End Sub

Function AddFrameToPage(TargetPage As MSForms.Page, FrameName As String, FrameCaption As String)
    Dim NewFrame As MSForms.Frame
    
    ' Add the frame control to the specified page's controls collection
    ' The ProgID for a Frame is "Forms.Frame.1"
    Set NewFrame = TargetPage.Controls.Add("Forms.Frame.1", FrameName, True)

    ' Set properties for the new frame
    With NewFrame
        .Caption = FrameCaption
        .Top = 100    ' Position from the top of the page
        .Left = 100   ' Position from the left of the page
        .Width = 300
        .Height = 200
        .Visible = True
    End With
End Function

Public Function BackSubMenuLabelVisibleFalse(SubMenuId As Integer)
    Dim sm As control
    For Each sm In frmMain.Controls
        If sm.Name = "BackSubMenuLabel" & SubMenuId Then
        '   frmMain.Controls(sm.Name).Visible = False
          frmMain.Controls(sm.Name).BackColor = MenuBorder
        End If
    Next sm
End Function

Public Sub MenuTitleForeColor()
    Dim ctr As control
    For Each ctr In frmMain.Controls
        If Left(ctr.Name, 12) = "SubMenuTitle" Then
            frmMain.Controls(ctr.Name).ForeColor = HeaderColor
            ' frmMain.Controls(ctr.Name).Font.Name = "Roboto"
            ' frmMain.Controls(ctr.Name).Font.Size = 11
        End If
    Next ctr
End Sub

Private Sub SubMenuTitle_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    Dim SubMenuId As Integer
    
    SubMenuId = CInt(Split(SubMenuTitle.Tag, "-")(0)) 'CInt(Split(SubMenuTitle.Tag, "-")(0))
    ' SubMenuOrderId = CInt(Split(SubMenuTitle.Tag, "-")(1))
    ' BackSubOrderId = CInt(Split(BackSubMenuLabel.Tag, "-")(1))

    MouseMoveIcon
    MenuTitleForeColor
    With SubMenuTitle
        ' .Font.Name = "Roboto" ' Medium
        ' .Font.Size = 11
        .ForeColor = MenuLabel
    End With

    ' frmMain.Controls("BackSubMenuLabel").Top = SubMenuTitle.Top - 13

    ' If SubMenuOrderId = BackSubOrderId Then
    '     ' frmMain.Controls("BackSubMenuLabel" & i).Visible = True
    '     frmMain.Controls("BackSubMenuLabel" & SubMenuId).BackColor = BackLabelMenu
    ' Else
    '     'BackSubMenuLabelVisibleFalse CInt(SubMenuId)
    '     frmMain.Controls("BackSubMenuLabel" & SubMenuId).BackColor = MenuBorder
    ' End If
End Sub

Sub MenuClick(ctrl As MSForms.label)
    Dim menuId, menuIndex As String
    Dim TopBarLeft As Integer
    SubMenuVisibleFalse

    menuId = CInt(Split(ctrl.Tag, "-")(0))
    menuIndex = CInt(Split(ctrl.Tag, "-")(1))
    If menuId = 1 Then
        mPage.Value = 0
        ' orders.TableDataList True
    ElseIf menuId = 9 Then
        Unload mForm
        Exit Sub
    End If

    'mPage.Value = Split(ctrl.Tag, "-")(1)

    With mForm.Controls("ActiveBack")
        .Visible = True
        .Top = ctrl.Top - 6
    End With
    
    If menuId > 1 And menuId <> 9 Then
        With frmMain.Controls("SubMenuFrame" & menuIndex)
            .Visible = True
            .Top = ctrl.Top + 38
            If mFrame.Name = "frameNavLittle" Then
                .Left = 71
            Else
                .Left = 180
            End If
        End With
    End If

    On Error GoTo skip
    With mForm.Controls("Topbar")
        ' If mFrame.Name = "FrameNavBig" Then
        '     TopBarLeft = 0 '206
        '     TopBarWidth = frmMain.InsideWidth'((mPage.Width - 134) / (MenuCount - 1)) * (mPage.Value + 1)
        '     ' TopBarWidth = ((mPage.Width - 134) / (MenuCount - 1)) * (mPage.Value + 1)
        ' Else
        '     TopBarLeft = 0 '80 ' 72
        '     ' TopBarWidth = ((mPage.Width) / (MenuCount - 1)) * (mPage.Value + 1)
        '     TopBarWidth = frmMain.InsideWidth '((mPage.Width) / (MenuCount - 1)) * (mPage.Value + 1)
        ' End If
        .BackColor = topBarInfo 'Colors
        .Height = 50
        .Left = TopBarLeft
        .Width = frmMain.InsideWidth
        ' Do While .Width < TopBarWidth
        '     DoEvents
        '     .Width = .Width + 1
        ' Loop
        ' Do While TopBarWidth < .Width
        '     DoEvents
        '     .Width = .Width - 1
        ' Loop
    End With
skip:
End Sub

Private Sub MenuCaption_Click()
    MenuClick MenuCaption
End Sub

Private Sub MenuCaption_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIcon
    mFrame.Controls("BackLabel").Top = MenuCaption.Top - 14
End Sub

Private Sub MenuIcon_Click()
   MenuClick MenuIcon
End Sub

Private Sub MenuIcon_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIcon
    ActiveBackPosition MenuIcon
End Sub

Sub ActiveBackPosition(ctrl As control)
    mFrame.Controls("BackLabel").Top = MenuIcon.Top - 14
End Sub

' Private Sub MenuThemeIcon_Click()
'     Dim IconTop As Integer
'     IconTop = frmMain.Height - 30
'     With MenuThemeIcon
'         If .Caption = ChrW("&HE0FE") Then
'             Do While .Top < IconTop
'                 DoEvents
'                 .Top = .Top + 0.1
'             Loop
'            .Caption = ChrW("&HE103")
           
'             Do While .Top > IconTop - 40
'                 DoEvents
'                 .Top = .Top - 0.1
'             Loop
'             SetMenuTheme "Light", "E103"
'             If mFrame.Name = "FrameNavBig" Then
'                 CreateNavMenuBig
'             Else
'                 CreateNavMenuLittle
'             End If
'         Else
        
'             Do While .Top < IconTop
'                 DoEvents
'                 .Top = .Top + 0.1
'             Loop
'            .Caption = ChrW("&HE0FE")
           
'             Do While .Top > IconTop - 40
'                 DoEvents
'                 .Top = .Top - 0.1
'             Loop
'             SetMenuTheme "Dark", "E0FE"
'             If mFrame.Name = "FrameNavBig" Then
'                 CreateNavMenuBig
'             Else
'                 CreateNavMenuLittle
'             End If
'         End If
'     End With
' End Sub

' Sub SetMenuTheme(themeType As String, ThemeIcon As String)
'     Connect
'     SQL = "Update tbl_Settings Set MenuTheme ='" & themeType & "' , " _
'                                & " ThemeIcon = '" & ThemeIcon & "'"
'     cn.Execute SQL
' End Sub

' Private Sub MenuThemeIcon_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
'     MouseMoveIcon
' End Sub
