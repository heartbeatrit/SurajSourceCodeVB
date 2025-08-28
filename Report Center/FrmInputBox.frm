VERSION 5.00
Begin VB.Form FrmInputBox 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3030
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   4560
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3030
   ScaleWidth      =   4560
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtPWD 
      Appearance      =   0  'Flat
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   2040
      PasswordChar    =   "*"
      TabIndex        =   0
      Tag             =   "NN"
      Top             =   960
      Width           =   2175
   End
   Begin ReportCenter.xpcmdbutton cmdSave 
      Height          =   735
      Left            =   1800
      TabIndex        =   1
      Top             =   2160
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1296
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin ReportCenter.xpcmdbutton cmdExit 
      Height          =   735
      Left            =   3240
      TabIndex        =   2
      Top             =   2160
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   1296
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Enter Password"
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Tag             =   "NN"
      Top             =   960
      Width           =   1815
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   4560
      Y1              =   2040
      Y2              =   2040
   End
   Begin VB.Label lblHeading 
      BackStyle       =   0  'Transparent
      Caption         =   "Prove Your Authority"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   45
      Width           =   2535
   End
   Begin VB.Image ImageBar 
      Height          =   375
      Left            =   0
      Picture         =   "FrmInputBox.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   18975
   End
End
Attribute VB_Name = "FrmInputBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdExit_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub cmdSave_Click()
    If txtPWD.Text <> Me.Tag Then
        MsgBox "Enter PassWord is Wrong", vbOKOnly + vbInformation
        Exit Sub
    End If
    Me.Tag = txtPWD.Text
    Me.Hide
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If Shift = 2 And KeyCode = vbKeyX Then
        Unload Me
    ElseIf KeyCode = vbKeyInsert Then
        cmdSave_Click
    End If
End Sub

Private Sub Form_Load()
    FormSetup Me, False
    cmdSave.ImageSetup "Save", "Accept (Insert)"
    cmdExit.ImageSetup "Exit", "Exit (Alt+X)"
    txtPWD.SetFocus
End Sub

Private Sub txtPWD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub
