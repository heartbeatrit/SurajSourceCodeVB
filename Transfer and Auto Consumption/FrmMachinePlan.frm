VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMachinePlan 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5805
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   6615
   ControlBox      =   0   'False
   Enabled         =   0   'False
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
   ScaleHeight     =   5805
   ScaleWidth      =   6615
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtQty 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2280
      TabIndex        =   16
      Top             =   3480
      Width           =   1575
   End
   Begin VB.ComboBox cmbPQty 
      Height          =   360
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   2880
      Width           =   1575
   End
   Begin VB.TextBox txtQtyEqsn 
      Appearance      =   0  'Flat
      Height          =   720
      Left            =   2280
      MaxLength       =   100
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Text            =   "FrmMachinePlan.frx":0000
      Top             =   4080
      Visible         =   0   'False
      Width           =   3975
   End
   Begin VB.TextBox txtDely 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   5520
      TabIndex        =   5
      Top             =   2280
      Width           =   735
   End
   Begin MSComCtl2.DTPicker txtTargetDate 
      Height          =   375
      Left            =   2280
      TabIndex        =   4
      Top             =   2280
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   96010241
      CurrentDate     =   40836
   End
   Begin VB.ComboBox cmbMachine 
      Height          =   360
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1680
      Width           =   3975
   End
   Begin VB.ComboBox cmbStore 
      Height          =   360
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1080
      Width           =   3975
   End
   Begin VB.ComboBox cmbProcess 
      Height          =   360
      Left            =   2280
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   480
      Width           =   3975
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   465
      Left            =   4080
      TabIndex        =   7
      Top             =   5160
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmMachinePlan.frx":0006
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1052880
   End
   Begin XButtons.XButton cmdDiscard 
      Height          =   465
      Left            =   5160
      TabIndex        =   8
      Top             =   5160
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "FrmMachinePlan.frx":03D8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1052880
   End
   Begin VB.Shape Shape1 
      BorderWidth     =   5
      Height          =   5775
      Left            =   0
      Top             =   0
      Width           =   6615
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Planning Qty."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   17
      Top             =   3480
      Width           =   1455
   End
   Begin VB.Label lblProcess 
      BackStyle       =   0  'Transparent
      Caption         =   "Process No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   15
      Top             =   2880
      Width           =   1455
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Remark"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   13
      Top             =   4080
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Process Days"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4080
      TabIndex        =   12
      Top             =   2280
      Width           =   1455
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   -360
      X2              =   6600
      Y1              =   5040
      Y2              =   5040
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Planning Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   11
      Top             =   2280
      Width           =   1455
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Machine"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   10
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Store"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   9
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Process"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   1455
   End
End
Attribute VB_Name = "FrmMachinePlan"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub cmdaccept_Click()
    If cmbProcess.Visible = True Then
        If BlankComboValidation(cmbProcess, "Process") = False Then Exit Sub
    End If
    
    Me.Tag = "S"
    Me.Hide
End Sub
Private Sub cmddiscard_Click()
    Me.Tag = ""
    Me.Hide
End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys "{Tab}"
    End If
    FrmMachinePlan.Enabled = True
End Sub
Private Sub Form_Load()
    comboboxaddfromdata cmbProcess, "Select ProcessCode From ProcessMaster  where Branch='" + gBranch + "' order by ProcessCode", "ProcessCode"
    comboboxaddfromdata cmbMachine, "Select Name From Machines where Branch='" + gBranch + "' order by Name", "Name"
    comboboxaddfromdata cmbStore, "Select Name From Stores where Branch='" + gBranch + "' order by Name", "Name"
End Sub
