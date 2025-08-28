VERSION 5.00
Begin VB.Form FrmAllowEdit 
   BackColor       =   &H0085FAF1&
   BorderStyle     =   1  'Fixed Single
   Caption         =   " "
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   405
   ClientWidth     =   7650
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
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   7650
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDiscard 
      Caption         =   "&Discard"
      Height          =   480
      Left            =   6120
      TabIndex        =   21
      Top             =   5280
      Width           =   1215
   End
   Begin VB.CommandButton cmdAccept 
      Caption         =   "&Accept"
      Height          =   480
      Left            =   4800
      TabIndex        =   20
      Top             =   5280
      Width           =   1215
   End
   Begin VB.CheckBox chkAppFPF 
      BackColor       =   &H0085FAF1&
      Caption         =   "FPF"
      Height          =   240
      Left            =   6240
      TabIndex        =   19
      Top             =   3480
      Width           =   1215
   End
   Begin VB.CheckBox chkAppPT 
      BackColor       =   &H0085FAF1&
      Caption         =   "Prof. Tax"
      Height          =   240
      Left            =   6240
      TabIndex        =   18
      Top             =   3840
      Width           =   1215
   End
   Begin VB.CheckBox chkAppTDS 
      BackColor       =   &H0085FAF1&
      Caption         =   "TDS"
      Height          =   240
      Left            =   6240
      TabIndex        =   17
      Top             =   4200
      Width           =   1215
   End
   Begin VB.CheckBox chkAppLWF 
      BackColor       =   &H0085FAF1&
      Caption         =   "LWF"
      Height          =   240
      Left            =   6240
      TabIndex        =   16
      Top             =   4560
      Width           =   1215
   End
   Begin VB.CheckBox chkAppPF 
      BackColor       =   &H0085FAF1&
      Caption         =   "PF"
      Height          =   240
      Left            =   6240
      TabIndex        =   15
      Top             =   3120
      Width           =   1215
   End
   Begin VB.CheckBox chkAppESIC 
      BackColor       =   &H0085FAF1&
      Caption         =   "ESIC"
      Height          =   240
      Left            =   6240
      TabIndex        =   14
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CheckBox chkToPrint 
      BackColor       =   &H0085FAF1&
      Caption         =   "Print"
      Height          =   240
      Left            =   2880
      TabIndex        =   13
      Top             =   4320
      Width           =   1575
   End
   Begin VB.CheckBox chkToConsider 
      BackColor       =   &H0085FAF1&
      Caption         =   "Consider"
      Height          =   240
      Left            =   2880
      TabIndex        =   12
      Top             =   3840
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H0085FAF1&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   255
      Left            =   2760
      TabIndex        =   9
      Top             =   3120
      Width           =   2175
      Begin VB.OptionButton OptNoAction 
         BackColor       =   &H0085FAF1&
         Caption         =   "No Action"
         Height          =   255
         Left            =   720
         TabIndex        =   11
         Top             =   0
         Width           =   1335
      End
      Begin VB.OptionButton OptAdd 
         BackColor       =   &H0085FAF1&
         Caption         =   "Add"
         Height          =   255
         Left            =   0
         TabIndex        =   10
         Top             =   0
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin VB.TextBox txtEquation 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2280
      TabIndex        =   8
      Text            =   "Text1"
      Top             =   960
      Width           =   5175
   End
   Begin VB.TextBox txtHead 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2280
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   360
      Width           =   3255
   End
   Begin VB.TextBox txtCurrAmt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2280
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label lblFld 
      BackStyle       =   0  'Transparent
      Caption         =   ".."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6720
      TabIndex        =   22
      Top             =   360
      Width           =   735
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   7200
      Y1              =   5040
      Y2              =   5040
   End
   Begin VB.Shape Shape1 
      Height          =   3135
      Left            =   6000
      Top             =   1920
      Width           =   2415
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Calculation Method"
      Height          =   375
      Left            =   480
      TabIndex        =   5
      Top             =   2520
      Width           =   1815
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Equation"
      Height          =   375
      Left            =   480
      TabIndex        =   4
      Top             =   960
      Width           =   1815
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Current Value"
      Height          =   375
      Left            =   480
      TabIndex        =   3
      Top             =   1680
      Width           =   1815
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Consider For"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6240
      TabIndex        =   2
      Top             =   2280
      Width           =   1815
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Document Amount"
      Height          =   375
      Left            =   840
      TabIndex        =   1
      Top             =   3120
      Width           =   1815
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Description"
      Height          =   375
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   1815
   End
End
Attribute VB_Name = "FrmAllowEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    '
    
Private Sub cmdAccept_Click()
    Me.Tag = "S"
    Me.Hide
End Sub

Private Sub cmdDiscard_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub Form_Load()
    Me.BackColor = 2736808#
    Me.BackColor = 8780529#

End Sub
