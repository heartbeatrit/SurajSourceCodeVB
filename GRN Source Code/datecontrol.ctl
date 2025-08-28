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
       txtdate.text = mxdate
End Function
Private Sub cmdcalender_Click()
        RaiseEvent cmdcalenderclick
End Sub
Private Sub txtdate_Click()
        txtdate.SelLength = Len(txtdate.text)
End Sub
Private Sub txtdate_KeyPress(KeyAscii As Integer)
        'DateValue (mdate)= Converts Date into a String
        If KeyAscii = 13 And Len(txtdate.text) = 6 Then
           txtdate.text = Mid(txtdate.text, 1, 2) + "/" + Mid(txtdate.text, 3, 2) + "/" + Mid(Trim(Str(Year(Date))), 1, 2) + Mid(txtdate.text, 5, 4)
        End If
        If KeyAscii = 13 And Len(txtdate.text) = 8 Then
           txtdate.text = Mid(txtdate.text, 1, 2) + "/" + Mid(txtdate.text, 3, 2) + "/" + Mid(txtdate.text, 5, 4)
           If IsDate(txtdate.text) = True Then
              mDocDate = txtdate.text
              mdateok = True
           Else
              txtdate.SetFocus
              mdateok = False
              Exit Sub
           End If
        End If
        If KeyAscii = 43 And IsDate(txtdate.text) = True Then
           mDate = txtdate.text
           KeyAscii = 0
           mDate = DateAdd("d", 1, mDate)
           txtdate.text = mDate
           If IsDate(mDate) = True Then
              txtdate.text = mDate
              txtdate.SetFocus
           End If
        ElseIf KeyAscii = 45 And IsDate(txtdate.text) = True Then
           mDate = txtdate.text
           KeyAscii = 0
           mDate = DateAdd("d", -1, mDate)
           If IsDate(mDate) = True Then
              txtdate.text = mDate
              txtdate.SetFocus
           End If
        ElseIf KeyAscii = 13 And IsDate(txtdate.text) = True Then
           txtdate_LostFocus
           RaiseEvent nextsetfocus
        End If
        'Call numerictext(KeyAscii, txtdate)
End Sub
Public Function datesetfocus()
       txtdate.SetFocus
       txtdate.SelLength = 10
End Function
Private Sub txtdate_LostFocus()
        If IsDate(txtdate.text) = False Then
           mdateok = False
           txtdate.SetFocus
           Exit Sub
        Else
           If periodcheck = "YES" Then
'              If txtdate.Text < frmmain.yearstdate Then
'                 MsgBox "Dear " + gUser + ", Date range must be in Financial Account Period", vbOKOnly + vbCritical
'                 txtdate.SetFocus
'                 mdateok = False
'                 Exit Sub
'              End If

' Added By Ritesh on 01-01-2013 for accounting period checking
            Dim a As String, b As String
              a = DateDiff("D", Format(frmmain.YearEdDate, "dd-mmm-yyyy"), Format(txtdate.text, "dd-mmm-yyyy"))
              b = DateDiff("D", Format(frmmain.YearStDate, "dd-mmm-yyyy"), Format(txtdate.text, "dd-mmm-yyyy"))
               If Val(a) > 0 Or Val(b) < 0 Then
                 MsgBox "Dear " + gUser + ", Date range must be in Financial Account Period", vbOKOnly + vbCritical
                 txtdate.SetFocus
                 mdateok = False
                 Exit Sub
              End If
              
           ElseIf periodcheck = "NO" Then
              If txtdate.text >= frmmain.YearStDate Then
                 MsgBox "Dear " + frmmain.userid + ", Date range must be Before Financial Account Period", vbOKOnly + vbCritical
                 txtdate.SetFocus
                 mdateok = False
                 Exit Sub
              End If
           End If
           mdateok = True
        End If
        mDocDate = txtdate.text
End Sub
Public Function todaydate(mtdate As Date)
       mtdate = Date
       txtdate.text = mtdate
       mDocDate = mtrdate
End Function
Public Function getmdate()
       If IsDate(txtdate.text) Then
          mDate = txtdate.text
       End If
End Function
Public Function getdate(mgetdate As Date)
       txtdate.text = mgetdate
       mDocDate = mgetdate
       mDate = mgetdate
End Function
Private Sub UserControl_Initialize()
        UserControl.Height = Shape1.Height
        UserControl.Width = Shape1.Width
        periodcheck = "YES"
End Sub
Public Function dateselect()
       txtdate.SelLength = Len(txtdate.text)
End Function
Public Function lockdate()
       txtdate.Enabled = False
       cmdcalender.Enabled = False
End Function
Public Function opendate()
       txtdate.Enabled = True
       cmdcalender.Enabled = True
End Function

