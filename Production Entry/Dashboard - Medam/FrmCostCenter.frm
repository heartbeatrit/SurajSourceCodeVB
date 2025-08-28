VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmCostcenter 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Purchase Account Posting Breakup"
   ClientHeight    =   4965
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   8310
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
   ScaleHeight     =   4965
   ScaleWidth      =   8310
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtValue 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFC0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   5280
      TabIndex        =   9
      Top             =   960
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.ComboBox cmbParty 
      Appearance      =   0  'Flat
      Height          =   360
      ItemData        =   "FrmCostCenter.frx":0000
      Left            =   1200
      List            =   "FrmCostCenter.frx":0002
      Sorted          =   -1  'True
      TabIndex        =   6
      Text            =   "cmbParty"
      Top             =   840
      Visible         =   0   'False
      Width           =   3975
   End
   Begin VB.TextBox txtCredit 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   6480
      TabIndex        =   5
      Text            =   "0"
      Top             =   3480
      Width           =   1455
   End
   Begin VB.TextBox txtDebit 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   4800
      TabIndex        =   4
      Text            =   "0"
      Top             =   3480
      Width           =   1455
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   2895
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   7935
      _ExtentX        =   13996
      _ExtentY        =   5106
      _Version        =   393216
      Cols            =   4
      FixedCols       =   0
      RowHeightMin    =   500
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      Appearance      =   0
      FormatString    =   "Code       |Account Posting                                          |      Debit       |        Credit        "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   4
      _Band(0).TextStyleBand=   0
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   6885
      TabIndex        =   1
      Top             =   4200
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "FrmCostCenter.frx":0004
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526344
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   5760
      TabIndex        =   2
      Top             =   4200
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmCostCenter.frx":055E
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526344
   End
   Begin XButtons.XButton CmdDiscard 
      Height          =   465
      Left            =   1320
      TabIndex        =   7
      Top             =   4200
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Remove"
      Picture         =   "FrmCostCenter.frx":0AB8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526344
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   465
      Left            =   240
      TabIndex        =   8
      Top             =   4200
      Visible         =   0   'False
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Add"
      Picture         =   "FrmCostCenter.frx":1276
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526344
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Total"
      Height          =   375
      Left            =   1920
      TabIndex        =   3
      Top             =   3480
      Width           =   1095
   End
End
Attribute VB_Name = "FrmCostcenter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmbParty_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Grid.ColSel = 1 Then
    End If
End Sub

Private Sub cmdcancel_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub cmdsave_Click()
    Dim i As Integer, mtag As String, mTot As Double
    For i = 1 To Grid.Rows - 1
        If Val(Grid.TextMatrix(i, 2)) <> 0 Then
            mtag = Grid.TextMatrix(i, 0)
            mTot = mTot + Val(Grid.TextMatrix(i, 2))
        End If
    Next
    If Val(txtDebit.text) + Val(txtCredit.text) <> Val(mTot) Then
        MsgBox " Debit not tally , can't Save", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Me.Tag = mtag
    Me.Hide
    'FrmReceipt.SaveData
End Sub


 

Private Sub Grid_Click()
    Dim i As Integer
'    For i = 1 To Grid.Rows - 1
'        Grid.TextMatrix(i, 2) = ""
'    Next
    If Grid.ColSel = 2 Then
         Dim mRow As Integer
         Dim mCol As Integer
         mRow = Grid.RowSel
         txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
         txtValue.text = ""
         txtValue.text = IIf(txtDebit.text <> 0, txtDebit.text, txtCredit.text)
         txtValue.Visible = True
         txtValue.SetFocus
    End If
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        If Val(txtValue.text) > Val(txtDebit.text + txtCredit.text) Then Exit Sub
        Grid.TextMatrix(Grid.RowSel, Grid.ColSel) = Val(txtValue.text)
        txtValue.Visible = False
        'CalcTotal
     End If
End Sub

Private Function CalcTotal()
         
End Function
