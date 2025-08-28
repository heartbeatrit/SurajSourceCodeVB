VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmOpening 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   2415
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   8175
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Trebuchet MS"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2415
   ScaleWidth      =   8175
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton ChkCredit 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Credit"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   4440
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1200
      Width           =   1215
   End
   Begin VB.OptionButton ChkDebit 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Debit"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   3240
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1200
      Width           =   1215
   End
   Begin VB.TextBox TxtOpening 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   390
      Left            =   1440
      TabIndex        =   3
      Top             =   1200
      Width           =   1695
   End
   Begin VB.ComboBox cmbParty 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1440
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   480
      Width           =   5895
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   6240
      TabIndex        =   4
      Top             =   1800
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmOpening.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   788934
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   7680
      TabIndex        =   7
      Top             =   0
      Width           =   495
      _ExtentX        =   873
      _ExtentY        =   820
      ForeColor       =   0
      ImageLeft       =   6.533
      Picture         =   "FrmOpening.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   788934
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Opening"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   360
      TabIndex        =   2
      Top             =   1200
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Party"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   360
      TabIndex        =   1
      Top             =   480
      Width           =   1935
   End
End
Attribute VB_Name = "FrmOpening"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmbParty_LostFocus()
    TxtOpening.Text = FindValue("Select Isnull(opening,0) from Master Where Name = '" + cmbParty.Text + "' and Branch = '" + gBranch + "'")
    If Val(TxtOpening.Text) < 0 Then ChkCredit.Value = True
    If Val(TxtOpening.Text) > 0 Then ChkDebit.Value = True
    If Val(TxtOpening.Text) = 0 Then
        ChkDebit.Value = False
        ChkCredit.Value = False
    End If
End Sub

Private Sub cmdCancel_Click()
    Unload Me
    Unload FrmLogin
    Unload FrmPassWord
End Sub

Private Sub cmdSave_Click()
    If cmbParty.Text = "" Then
        MsgBox "Party not selected"
        Exit Sub
    End If
    If Val(TxtOpening.Text) = 0 Then
        MsgBox "Opening not entered"
        Exit Sub
    End If
    If ChkCredit.Value = True Then
        Dim mOP As Double
        mOP = TxtOpening.Text * -1
        Cnndatabase.Execute "Update Master Set Authids = '" + FrmPassWord.gUser + "',Opening = " & mOP & " Where Name = '" + cmbParty.Text + "' and Branch='" + gBranch + "'"
    Else
        Cnndatabase.Execute "Update Master Set Authids = '" + FrmPassWord.gUser + "',Opening = " & TxtOpening.Text & " Where Name = '" + cmbParty.Text + "'  and Branch='" + gBranch + "'"
    End If
    MsgBox "Updated Successfully", vbOKOnly + vbInformation
    'cmbParty.Text = ""
    TxtOpening.Text = 0
End Sub

Private Sub Form_Load()
    ComboAdd cmbParty, "Select Name from Master where Flag='L' And Branch='" + gBranch + "' order by Name"
End Sub

Private Sub Image1_Click()
    Unload FrmMain
    Unload Me
End Sub
