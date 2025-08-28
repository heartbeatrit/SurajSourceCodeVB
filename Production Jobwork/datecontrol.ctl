VERSION 5.00
Begin VB.UserControl datecontrol 
   BackColor       =   &H00FFFFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   390
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1665
   LockControls    =   -1  'True
   ScaleHeight     =   390
   ScaleWidth      =   1665
   ToolboxBitmap   =   "datecontrol.ctx":0000
   Begin VB.CommandButton cmdcalender 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Height          =   280
      Left            =   1380
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   10
      Width           =   175
   End
   Begin VB.TextBox txtdate 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   30
      TabIndex        =   0
      Text            =   "01/04/2005"
      Top             =   10
      Width           =   1335
   End
   Begin VB.Shape Shape1 
      Height          =   310
      Left            =   0
      Top             =   0
      Width           =   1575
   End
End
Attribute VB_Name = "datecontrol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
    Public mDocDate As String
    Public mdateok As Boolean
    Public periodcheck As String
    Public Event nextsetfocus()
    Public Event cmdcalenderclick()
    Public mDate As Date

Public Function caldate(mxdate As Date)
    txtDate.text = mxdate
End Function

Private Sub cmdcalender_Click()
    RaiseEvent cmdcalenderclick
End Sub

Private Sub txtdate_Click()
    txtDate.SelLength = Len(txtDate.text)
End Sub

Private Sub txtdate_KeyPress(KeyAscii As Integer)
    'DateValue (mdate)= Converts Date into a String
    If KeyAscii = 13 And Len(txtDate.text) = 6 Then
        txtDate.text = Mid(txtDate.text, 1, 2) + "/" + Mid(txtDate.text, 3, 2) + "/" + Mid(Trim(Str(Year(Date))), 1, 2) + Mid(txtDate.text, 5, 4)
    End If
    If KeyAscii = 13 And Len(txtDate.text) = 8 Then
        txtDate.text = Mid(txtDate.text, 1, 2) + "/" + Mid(txtDate.text, 3, 2) + "/" + Mid(txtDate.text, 5, 4)
        If IsDate(txtDate.text) = True Then
            mDocDate = txtDate.text
            mdateok = True
        Else
            txtDate.SetFocus
            mdateok = False
            Exit Sub
        End If
    End If
    If KeyAscii = 43 And IsDate(txtDate.text) = True Then
        mDate = txtDate.text
        KeyAscii = 0
        mDate = DateAdd("d", 1, mDate)
        txtDate.text = mDate
        If IsDate(mDate) = True Then
            txtDate.text = mDate
            txtDate.SetFocus
        End If
    ElseIf KeyAscii = 45 And IsDate(txtDate.text) = True Then
        mDate = txtDate.text
        KeyAscii = 0
        mDate = DateAdd("d", -1, mDate)
        If IsDate(mDate) = True Then
            txtDate.text = mDate
            txtDate.SetFocus
        End If
    ElseIf KeyAscii = 13 And IsDate(txtDate.text) = True Then
        txtdate_LostFocus
        RaiseEvent nextsetfocus
    End If
    'Call numerictext(KeyAscii, txtdate)
End Sub

Public Function datesetfocus()
    If txtDate.Enabled = True Then
       txtDate.SetFocus
       txtDate.SelLength = 10
    End If
End Function

Private Sub txtdate_LostFocus()
    If IsDate(txtDate.text) = False Then
        mdateok = False
        txtDate.SetFocus
        Exit Sub
    Else
        If periodcheck = "YES" Then
            If DateValue(Format(txtDate.text, "dd-mm-yyyy")) < DateValue(Format(YearStDate, "dd-mm-yyyy")) Or DateValue(Format(txtDate.text, "dd-mm-yyyy")) > DateValue(Format(YearEdDate, "dd-mm-yyyy")) Then
                MsgBox "Dear " + frmmain.userid + ", Date range must be in Financial Account Period", vbOKOnly + vbCritical
                txtDate.SetFocus
                mdateok = False
                Exit Sub
            End If
        ElseIf periodcheck = "NO" Then
            If txtDate.text >= frmmain.YearStDate Then
                MsgBox "Dear " + frmmain.userid + ", Date range must be Before Financial Account Period", vbOKOnly + vbCritical
                txtDate.SetFocus
                mdateok = False
                Exit Sub
            End If
        End If
        mdateok = True
    End If
    mDocDate = txtDate.text
End Sub

Public Function todaydate(mtdate As Date)
    mtdate = Date
    txtDate.text = mtdate
    mDocDate = mtrdate
End Function

Public Function GetmDate()
    If IsDate(txtDate.text) Then
        mDate = txtDate.text
    End If
End Function

Public Function getdate(mgetdate As Date)
    txtDate.text = mgetdate
    mDocDate = mgetdate
    mDate = mgetdate
End Function

Private Sub UserControl_Initialize()
    UserControl.Height = Shape1.Height
    UserControl.Width = Shape1.Width
    periodcheck = "YES"
    
End Sub

Public Function dateselect()
    txtDate.SelLength = Len(txtDate.text)
End Function

Public Function lockdate()
    txtDate.Enabled = False
    cmdcalender.Enabled = False
End Function

Public Function opendate()
    txtDate.Enabled = True
    cmdcalender.Enabled = True
End Function

Private Sub UserControl_Resize()
    UserControl.Height = Shape1.Height
    UserControl.Width = Shape1.Width
End Sub

