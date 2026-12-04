VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTabMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Public WithEvents myform        As MSForms.UserForm
Public WithEvents myFrame       As MSForms.Frame
Public WithEvents myPage        As MSForms.MultiPage
Public WithEvents TabLabel      As MSForms.label
Public WithEvents LabelIcon     As MSForms.label
Public WithEvents ActiveNavBar  As MSForms.label
Public WithEvents exitTabIcon As MSForms.label
Public WithEvents LabelBackground As MSForms.label

Public tabMenu As New Collection
Public onMouseOver As Boolean
Public tb As New clsTabMenu
Public LabelLeft
Public NavLabelTop

Public Enum Color
    ForeColor = 10921638        'RGB(166, 166, 166)
    LinkColor = 106716          'rgb(220,160,1)
    MouseOverColor = 5789784    'RGB(88, 88, 88)
End Enum

Private Sub LabelDesign(ctrl As control)
    With ctrl
        .Font.Name = "Roboto" 'Medium
        .Font.Size = 11
        .ForeColor =  RGB(114,146,199) ' #7292c7	 EditIconActive 'MenuLabel
        .AutoSize = True
        .WordWrap = False
        .Left = LabelLeft
        .BackStyle = fmBackStyleTransparent
        .Tag = "TabMenu"
'            .BorderStyle = fmBorderStyleSingle
        ' .BackColor = SortIconHead
        ' .BorderStyle = fmBorderStyleSingle 'fmBorderStyleSingle , fmBorderStyleNone
        ' .BorderColor = SortIconHead ' RGB(201,201,201) '#c9c9c9
    End With
End Sub

Private Sub IconDesign(LabelIcon As control, Optional ctrl As control)
    With LabelIcon
        .Font.Name = "myicons"
        .Width = 14
        .Font.Size = 12
        If ctrl.ControlTipText <> "" Then
            .Caption = ChrW(ctrl.ControlTipText)
        Else
            .Caption = ChrW("&H0037")
        End If
        .ForeColor = RGB(114,146,199) ' #7292c7	 EditIconActive 'MenuLabel
        .Left = ctrl.Left - .Width
        .Top = ctrl.Top
        .Tag = "TabMenu"
        .BackStyle = fmBackStyleTransparent
    End With
End Sub

Sub CreateTabMenu(form As Object)
    Dim ctrl                As control
    Dim ActiveNavBarLeft    As Integer
    Dim ActiveNavBarWidth   As Integer
    Dim ActiveNavBarTop     As Integer
   
    Set myform = form
    Set myPage = form.mp_tab_menu
    LabelLeft = myPage.Left + 30
    Index = 1
   
    For Each ctrl In myform.Controls
        If TypeName(ctrl) = "Label" And ctrl.Tag = "TabMenu" Then
            ' Debug.Print "ctrl.Name=" & ctrl.Name
            LabelDesign ctrl
            
            With ctrl
                Set LabelIcon = .Parent.Controls.Add("Forms.Label.1", "LabelIcon" & ctrl.Name)
                    IconDesign LabelIcon, ctrl

                Set exitTabIcon = .Parent.Controls.Add("Forms.Label.1", "ExitTabMenuIcon" & ctrl.Name)
                With exitTabIcon
                    .Font.Name = "myicons"
                    .Width = 16
                    .Font.Size = 12
                    .ForeColor =  RGB(114,146,199) ' #7292c7	 EditIconActive 'MenuLabel
                    .Caption = ChrW("&HE0D3") 'E0D3 , E0B3
                    .Left = LabelLeft + ctrl.Width + LabelIcon.Width - 10
                    .Top = ctrl.Top
                    .Tag = "TabMenu"
                    .BackStyle = fmBackStyleTransparent
                End With

                Set LabelBackground = myform.Controls.Add("Forms.Label.1", "LabelBackground" & ctrl.Name, True)
                With LabelBackground
                    .Height = 30
                    .Width = ctrl.Width + exitTabIcon.Width + 24
                    .Left = ctrl.Left - 18
                    .Top = ctrl.Top
                    .ZOrder 1
                    .Tag = "TabMenu"
                    .BackColor = RowBackBackColor 'RowBackBackColor ' DeleteIconActive 'MenuBorder
                    ' .BorderStyle = fmBorderStyleNone 'fmBorderStyleSingle , fmBorderStyleNone
                    ' .BorderColor = RowBackBackColor ' RGB(201,201,201) '#c9c9c9
                End With
            End With

            If Index = 1 Then
                ActiveNavBarLeft = ctrl.Left - 18
                ActiveNavBarWidth = ctrl.Width + exitTabIcon.Width + 24
                ActiveNavBarTop = ctrl.Top + ctrl.Height + 4
                NavLabelTop = ctrl.Top
                ctrl.ForeColor = SortIconHover 'MenuLabel 'Color.LinkColor
                ' exitTabIcon.ForeColor = SortIconHover
                ' LabelIcon.ForeColor = SortIconHover
                
                Index = Index + 1
            End If

            ctrl.ControlTipText = ctrl.Caption
            ctrl.Top = NavLabelTop
            LabelIcon.Top = NavLabelTop
            exitTabIcon.Top = NavLabelTop
            LabelBackground.Top = NavLabelTop - 10
            LabelLeft = LabelLeft + ctrl.Width + LabelIcon.Width + 28 '20
            
            Set tb = New clsTabMenu
            Set tb.TabLabel = ctrl
            Set tb.LabelIcon = LabelIcon
            Set tb.exitTabIcon = exitTabIcon
            Set tb.LabelBackground = LabelBackground
            Set tb.myPage = myPage
            Set tb.myform = myform
            tabMenu.Add tb

            ' Set TabLabel = Nothing
            ' Set LabelIcon = Nothing
            ' Set exitTabIcon = Nothing
            ' Set LabelBackground = Nothing
        End If
    Next ctrl

    With myPage
        .Top = NavLabelTop + 24
        .Style = fmTabStyleNone
        .Value = 0
        For i = 0 To myPage.pages.Count - 1
            With myPage.pages(i)
                .TransitionEffect = 10
                .TransitionPeriod = 200
            End With
        Next i
    End With

    Set ActiveNavBar = myform.Controls.Add("Forms.Label.1", "ActiveNavBar", True)
    With ActiveNavBar
        .Height = 2
        .Width = ActiveNavBarWidth
        .BackColor = SortIconHover 'MenuLabel
        .Left = ActiveNavBarLeft
        .Top = ActiveNavBarTop
        .ZOrder (0)
        .Tag = "TabMenu"
    End With
End Sub

Private Sub Class_Terminate()
    Set tabMenu = Nothing
End Sub

Private Sub myform_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    LabelMouseOut
End Sub

Private Sub TabLabel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    MouseMoveIcon
    If Not PassiveTabLabel Is Nothing Then _ 
        If TabLabel <> PassiveTabLabel Then _ 
            LabelMouseOut TabLabel
            TabLabel.ForeColor  = SortIconHover 'Color.MouseOverColor
            LabelIcon.ForeColor = SortIconHover
            exitTabIcon.ForeColor = SortIconHover
            
            onMouseOver = True
            Set PassiveTabLabel = TabLabel
End Sub

Sub LabelMouseOut(Optional lbl As control) 'lbl = pass label name when mouse over
    If onMouseOver = True Then
        Dim ctrl As control
        Dim tagName As String
        For Each ctrl In myform.Controls
            If Not lbl Is Nothing Then
                If TypeName(ctrl) = "Label" Then
                    If ctrl.Name = lbl.Name And ctrl.Tag = "TabMenu" Then
                        ctrl.ForeColor = SortIconHover
                    Else
                        ctrl.ForeColor  = RGB(114,146,199) ' #7292c7	 EditIconActive 'MenuLabel
                    End If
                End If
            ElseIf TypeName(ctrl) = "Label" And ctrl.Tag = "TabMenu" Then
                ctrl.ForeColor = RGB(114,146,199) ' #7292c7	 EditIconActive 'MenuLabel
            End If
        Next ctrl

        If Not ActiveTabLabel Is Nothing Then 
            ActiveTabLabel.ForeColor = SortIconHover 'Color.LinkColor
        End If
    End If

    onMouseOver = False
End Sub

Private Sub TabLabel_Click()
    TableLabel
End Sub

Private Sub TableLabel()
    Set ActiveTabLabel = TabLabel
    With myform.ActiveNavBar
        .ZOrder (0)
        .Width = TabLabel.Width + LabelIcon.Width + exitTabIcon.Width + 10  'ctrl.Width + exitTabIcon.Width + 24
        .Left = TabLabel.Left - 18
        .Tag = 1
         ' If TabLabel.Left >= .Left - 14 Then
        '     spd = ((TabLabel.Left - .Left)) / 500
        '     Do While .Left <= TabLabel.Left - 14
        '         DoEvents
        '         .Left = .Left + spd
        '     Loop
        '     .Left = TabLabel.Left - 14
        ' Else
        '     spd = (.Left - TabLabel.Left) / 500
        '     Do While TabLabel.Left <= .Left - 14
        '         DoEvents
        '         .Left = .Left - spd
        '     Loop
        '     .Left = TabLabel.Left - 14
        ' End If
        
        For i = 0 To myPage.pages.Count - 1
            If TabLabel.TabIndex <= i Then
                myPage.Value = TabLabel.TabIndex
            End If
        Next i
    End With
    LabelMouseOut TabLabel
End Sub

Private Sub exitTabIcon_Click()
    MsgBox "exitTabIcon.Tag=" & exitTabIcon.Tag
End Sub

Private Sub LabelIcon_Click()
    TableLabel
    ' Set ActiveTabLabel = LabelIcon
    ' With myform.ActiveNavBar
    '     .ZOrder (0)
    '     .Width = TabLabel.Width + LabelIcon.Width + exitTabIcon.Width + 10  'ctrl.Width + exitTabIcon.Width + 24
    '     .Left = TabLabel.Left - 18
    '     .Tag = 1
    '      ' If TabLabel.Left >= .Left - 14 Then
    '     '     spd = ((TabLabel.Left - .Left)) / 500
    '     '     Do While .Left <= TabLabel.Left - 14
    '     '         DoEvents
    '     '         .Left = .Left + spd
    '     '     Loop
    '     '     .Left = TabLabel.Left - 14
    '     ' Else
    '     '     spd = (.Left - TabLabel.Left) / 500
    '     '     Do While TabLabel.Left <= .Left - 14
    '     '         DoEvents
    '     '         .Left = .Left - spd
    '     '     Loop
    '     '     .Left = TabLabel.Left - 14
    '     ' End If
        
    '     For i = 0 To myPage.pages.Count - 1
    '         If TabLabel.TabIndex <= i Then
    '             myPage.Value = TabLabel.TabIndex
    '         End If
    '     Next i
    ' End With
    ' LabelMouseOut LabelIcon
End Sub

