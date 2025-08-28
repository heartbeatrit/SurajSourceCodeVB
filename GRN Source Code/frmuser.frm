VERSION 5.00
Begin VB.Form frmuser 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   2970
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4635
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   2970
   ScaleWidth      =   4635
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtPwd 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   2400
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   1080
      Width           =   1575
   End
   Begin VB.CommandButton cmdcancel 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2400
      Picture         =   "frmuser.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Tag             =   "SAVE"
      Top             =   1800
      Width           =   735
   End
   Begin VB.CommandButton cmdok 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   1440
      Picture         =   "frmuser.frx":020A
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "SAVE"
      Top             =   1800
      Width           =   735
   End
   Begin VB.TextBox txtuser 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2400
      TabIndex        =   0
      Top             =   480
      Width           =   1575
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Password"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   840
      TabIndex        =   5
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "User Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   840
      TabIndex        =   3
      Top             =   480
      Width           =   1455
   End
   Begin VB.Shape Shape2 
      BackStyle       =   1  'Opaque
      Height          =   2655
      Left            =   120
      Top             =   120
      Width           =   4335
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      Height          =   2895
      Left            =   0
      Top             =   0
      Width           =   4575
   End
End
Attribute VB_Name = "frmuser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    '
    
Private Sub cmdcancel_Click()
    Unload frmmain
End Sub
    
Private Sub cmdok_Click()
    Dim rsUser As New ADODB.Recordset
    
    If UCase(FindValue("select IsNull(Ids,'') from " + gnTfatSet + ".dbo.tfatpass where ids='" + txtUser.Text + "'")) <> UCase(txtUser.Text) Then
        MsgBox "No user ID Found, Please type again", vbOKOnly + vbCritical
        txtUser.SetFocus
        Exit Sub
    End If
    
   ' If txtPwd.Text <> xLib.DeCrypt(FindValue("Select IsNull(PassWords,'') From " + gnTfatSet + ".dbo.TfatPass where Ids='" + txtuser.Text + "'")) Then
   '     MsgBox "Password not match", vbOKOnly + vbInformation
   '     Exit Sub
   ' End If
    
    'If InStr(Findvalue("Select IsNull(xAdd+xEdit+xDelete+xPrint+xCess,'') From " + gnTfatSet + ".dbo.TfatUserOpt where Ids='" + txtuser.Text + "' and Descr In (Select '%Type%'+Code From DocTypes where SubType='IC' And Branch='" + gbranch + "')"), "Y") = 0 And UCase(txtuser.Text) <> "SUPER" Then
    '    MsgBox "You have not right of this module", vbOKOnly + vbInformation
    '    Exit Sub
    'End If
    
    gUser = txtUser.Text
    'frmmain.mnudataentry.Enabled = True
    Unload frmuser
End Sub

Private Sub Form_Load()
    Call formsetting(frmuser)
End Sub
