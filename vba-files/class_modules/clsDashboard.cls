VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDashboard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Public WithEvents mForm             As MSForms.UserForm
Attribute mForm.VB_VarHelpID = -1
Public WithEvents mPage             As MSForms.MultiPage
Attribute mPage.VB_VarHelpID = -1
'Public WithEvents mFrame            As MSForms.Frame

Public WithEvents DashBackLabel     As MSForms.Label
Attribute DashBackLabel.VB_VarHelpID = -1
Public WithEvents DashIcon          As MSForms.Label
Attribute DashIcon.VB_VarHelpID = -1
Public WithEvents DashIconBig       As MSForms.Label
Attribute DashIconBig.VB_VarHelpID = -1
Public WithEvents DashCircle        As MSForms.Label
Attribute DashCircle.VB_VarHelpID = -1
Public WithEvents DashLabel         As MSForms.Label
Attribute DashLabel.VB_VarHelpID = -1
Public WithEvents DashSubLabel      As MSForms.Label
Attribute DashSubLabel.VB_VarHelpID = -1
Public WithEvents DashBottom        As MSForms.Label
Attribute DashBottom.VB_VarHelpID = -1

Public dashLeft As Integer
Public IconCode

Public Sub DashBoardCreate()
    Set mForm = frmMain
    Set mPage = frmMain.mp_menu
    
    Dim CircleColor
    Dim IconColor
'    Dim IconCode
    Dim BottomColor
    Dim LabelCaption
    
    CircleColor = Array(RGB(255, 239, 199), RGB(217, 225, 242), RGB(226, 239, 218), RGB(255, 219, 211))
    IconColor = Array(RGB(255, 199, 39), RGB(142, 169, 219), RGB(0, 176, 80), RGB(255, 155, 111))
    IconCode = Array("007D", "E0AD", "E07E", "E0DD")
      
    dashLeft = 7
    With mPage.Pages(0)
        mPage.Value = 0
        For i = 1 To UBound(IconCode) + 1
            Set DashBackLabel = .Controls.Add("Forms.Label.1", "DashBackLabel" & i)
            With DashBackLabel
                .Top = 4
                .Left = dashLeft
                
                .Picture = frmElement.DashBoardBack.Picture
                .Height = 90
                .Width = 200
                    
                Set DashLabel = .Parent.Controls.Add("Forms.Label.1", "DashLabel" & i)
                With DashLabel
                    .ForeColor = RGB(122, 122, 122)
                    .BackStyle = fmBackStyleTransparent
                    .Left = DashBackLabel.Left + 64
                    .Top = ((DashBackLabel.Top + DashBackLabel.Height) / 2) - (.Height / 2)
                    .Font.Size = 15
                    .Font.Name = "nunito bold"
                    .Caption = 43436
                    
                    .Height = 36
                    .Width = 120
                End With
                
                Set DashSubLabel = .Parent.Controls.Add("Forms.Label.1", "DashSubLabel" & i)
                With DashSubLabel
                    .ForeColor = RGB(156, 156, 156)
                    .BackStyle = fmBackStyleTransparent
                    .Left = DashLabel.Left
                    .Top = DashLabel.Top + 20
                    .Font.Size = 10
                    .AutoSize = True
                    .WordWrap = False
                    .Font.Name = "nunito bold"
                    .Caption = "Montly Subscription"
                End With
                    
                Set DashCircle = .Parent.Controls.Add("Forms.Label.1", "DashCircle" & i)
                IconDesign DashCircle, "E029"
                With DashCircle
                    .Left = DashBackLabel.Left + 8
                    .Top = ((DashBackLabel.Top + DashBackLabel.Height) / 2) - (.Height / 2) - 6
                    .Font.Size = 46
                    .ForeColor = CircleColor(i - 1)
                    
                End With
                
                Set DashIcon = .Parent.Controls.Add("Forms.Label.1", "DashIcon" & i)
                Dim iCode As String
                iCode = IconCode(i - 1)
                IconDesign DashIcon, iCode
                With DashIcon
                    .Left = DashCircle.Left + 14
                    .Top = DashCircle.Top + 14
                    .ForeColor = IconColor(i - 1)
                End With
                
                Set DashIconBig = .Parent.Controls.Add("Forms.Label.1", "DashIconBig" & i)
                iCode = IconCode(i - 1)
                IconDesign DashIconBig, iCode
                With DashIconBig
                    .Font.Size = 58
                    .Left = (DashBackLabel.Width + DashBackLabel.Left) - 45
                    .Top = ((DashBackLabel.Top + DashBackLabel.Height) / 2) - (.Height / 2)
                    .ForeColor = CircleColor(i - 1)
                    
                End With
                
                Set DashBottom = .Parent.Controls.Add("Forms.Label.1", "DashBottom" & i)
                With DashBottom
                    .Height = 4
                    .Left = DashBackLabel.Left
                    .Width = DashBackLabel.Width
                    .Top = DashBackLabel.Top + DashBackLabel.Height - 4
                    .BackColor = IconColor(i - 1)
'                                    .Visible = False
                End With
                dashLeft = dashLeft + .Width + 10
            End With
        Next i
    End With
    DashResize
End Sub

Public Sub IconDesign(ctrl As MSForms.Label, IconCode As String)
    With ctrl
        .Font.Name = "myicons"
        .Caption = ChrW("&H" & IconCode)
        .Font.Size = 18
        .BackStyle = fmBackStyleTransparent
        .AutoSize = True
    End With
End Sub

Public Sub DashResize()
    Dim appWidth As Integer, reLeft As Integer, fwidth As Integer
    Dim mainControl As control
    
    On Error Resume Next
    Set mForm = frmMain
    
    If frmMain.Width > 800 Then
        appWidth = frmMain.mp_menu.Width * 0.25 - 10
        reLeft = 7

        For i = 1 To UBound(IconCode) + 1
            Set mainControl = mForm.Controls("DashBackLabel" & i)
            
            With mForm.Controls("DashBackLabel" & i)
                .Width = appWidth
                .Left = reLeft
                
                With mForm.Controls("DashLabel" & i)
                    .Left = mainControl.Left + 58
                End With
                
                With mForm.Controls("DashSubLabel" & i)
                    .Left = mainControl.Left + 58
                End With
                
                With mForm.Controls("DashCircle" & i)
                    .Left = mainControl.Left + 8
                End With

                With mForm.Controls("DashIcon" & i)
                    .Left = mForm.Controls("DashCircle" & i).Left + 14
                End With
                
                With mForm.Controls("DashIconBig" & i)
                    If appWidth > 200 Then
                        .Visible = True
                        .Left = mForm.Controls("DashBackLabel" & i).Left + mForm.Controls("DashBackLabel" & i).Width - .Width - 5
                    Else
                        .Visible = False
                    End If
                End With
                
                With mForm.Controls("DashBottom" & i)
                    .Left = mainControl.Left + 20
                    .Width = mainControl.Width - 40
                End With
            reLeft = reLeft + .Width + 7
            End With
        Next i
'        If appWidth < 120 Then
'
'        End If
    End If
End Sub
