VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmPurchBreak 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Purchase Account Posting Breakup"
   ClientHeight    =   4965
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   10215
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
   ScaleWidth      =   10215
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
      ItemData        =   "FrmPurchBreak.frx":0000
      Left            =   1200
      List            =   "FrmPurchBreak.frx":0002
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridBreakUp 
      Height          =   2895
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   5106
      _Version        =   393216
      Cols            =   5
      FixedCols       =   0
      RowHeightMin    =   500
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      Appearance      =   0
      FormatString    =   "Code       |Account Posting                                          |      Debit       |        Credit         | Cost Ledger "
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
      _Band(0).Cols   =   5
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
      Picture         =   "FrmPurchBreak.frx":0004
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   264098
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
      Picture         =   "FrmPurchBreak.frx":055E
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   264098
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
      Picture         =   "FrmPurchBreak.frx":0AB8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   264098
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
      Picture         =   "FrmPurchBreak.frx":1276
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   264098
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
Attribute VB_Name = "FrmPurchBreak"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmbParty_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And GridBreakUp.ColSel = 1 Then
        GridBreakUp.TextMatrix(GridBreakUp.RowSel, 1) = CmbParty.text
        GridBreakUp.TextMatrix(GridBreakUp.RowSel, 0) = FindValue("select Code From Master Where name ='" + CmbParty.text + "'")
        If GridBreakUp.RowSel = 2 Then FrmDNCN.GridCharges.TextMatrix(1, 7) = FindValue("Select Code From Master Where name ='" + CmbParty.text + "'")
        CmbParty.Visible = False
        cmdSave.SetFocus
    End If
End Sub

Private Sub cmbParty_LostFocus()
        GridBreakUp.TextMatrix(GridBreakUp.RowSel, 1) = CmbParty.text
        GridBreakUp.TextMatrix(GridBreakUp.RowSel, 0) = FindValue("select Code From Master Where name ='" + CmbParty.text + "'")
        If GridBreakUp.RowSel = 2 Then FrmDNCN.GridCharges.TextMatrix(1, 7) = FindValue("select Code From Master Where name ='" + CmbParty.text + "'")
        CmbParty.Visible = False
        cmdSave.SetFocus
End Sub

Private Sub cmdaccept_Click()
    GridBreakUp.Rows = GridBreakUp.Rows + 1
End Sub

Private Sub cmdcancel_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub cmddiscard_Click()
    GridBreakUp.RemoveItem GridBreakUp.RowSel
End Sub

Private Sub cmdsave_Click()
    If Val(txtDebit.text) <> Val(txtCredit.text) Then
        MsgBox " Debit / Credit not tally , can't Save", vbOKOnly + vbInformation
        Exit Sub
    End If
    Me.Tag = "S"
    Me.Hide
    FrmReceipt.SaveData
End Sub

Private Sub Form_Activate()
    txtDebit.text = 0: txtCredit.text = 0
    With GridBreakUp
        Dim i As Integer
        For i = .FixedRows To .Rows - 1
            txtDebit.text = Val(txtDebit.text) + Val(.TextMatrix(i, 2))
            txtCredit.text = Val(txtCredit.text) + Val(.TextMatrix(i, 3))
            If (Val(.TextMatrix(i, 2)) <> 0 Or Val(.TextMatrix(i, 3)) <> 0) And .TextMatrix(i, 0) = "" Then
                txtDebit.text = "-1"
                txtCredit.text = "-1"
                Exit For
            End If
        Next
    End With
End Sub

Private Sub GridBreakUp_DblClick()
    If GridBreakUp.ColSel = 1 Then
        CostCenter
        FrmCostcenter.txtDebit.text = GridBreakUp.TextMatrix(GridBreakUp.RowSel, 2)
        FrmCostcenter.txtCredit.text = GridBreakUp.TextMatrix(GridBreakUp.RowSel, 3)
        For i = 1 To FrmCostcenter.Grid.Rows - 1
            If FrmCostcenter.Grid.TextMatrix(i, 1) = "Office" Then
                If Val(FrmCostcenter.txtCredit.text) <> 0 Then
                    FrmCostcenter.Grid.TextMatrix(i, 2) = Val(FrmCostcenter.txtCredit.text)
                Else
                    FrmCostcenter.Grid.TextMatrix(i, 2) = Val(FrmCostcenter.txtDebit.text)
                End If
            End If
        Next
        FrmCostcenter.Show vbModal
        If FrmCostcenter.Tag <> "" Then GridBreakUp.TextMatrix(GridBreakUp.RowSel, 4) = FrmCostcenter.Tag
    End If
End Sub
Private Sub CostCenter()
    Dim mCode As String, n As Integer, mFind As Boolean, mBankCode As String
    With FrmCostcenter
        FrmCostcenter.Grid.Clear
    End With
    
    With FrmCostcenter
        Dim mRs As New Recordset
        mRs.Open "Select Code,Name,'' as Amt From CostCentre where branch='HO' and flag ='l' and grp ='000001' and locked = 0 Order by Code,grp", CnnDatabase, adOpenStatic
        If mRs.EOF <> True Then
            Set FrmCostcenter.Grid.DataSource = mRs
        End If
        mRs.Close
        
        If FrmCostcenter.Grid.Rows = 1 Then FrmCostcenter.Grid.Rows = 2
        FrmCostcenter.Grid.FixedRows = 1
    End With
End Sub

Public Function FindInGrid(Grid As MSHFlexGrid, mCol As Integer, mValue As String) As Currency
    FindInGrid = -1
    Dim i As Integer
    With Grid
        For i = .FixedRows To .Rows - 1
            If .TextMatrix(i, mCol) = mValue Then
   FindInGrid = i
   Exit For
            End If
        Next
    End With
End Function

Private Sub txtValue_KeyPress(KeyAscii As Integer)
'     If KeyAscii = 13 Then
'        GridBreakUp.TextMatrix(GridBreakUp.RowSel, GridBreakUp.ColSel) = Val(txtValue.text)
'        txtValue.Visible = False
'        CalcTotal
'     End If
End Sub

Private Function CalcTotal()
        txtDebit.text = 0: txtCredit.text = 0
        Dim i As Integer
        For i = GridBreakUp.FixedRows To GridBreakUp.Rows - 1
            txtDebit.text = Val(txtDebit.text) + Val(GridBreakUp.TextMatrix(i, 2))
            txtCredit.text = Val(txtCredit.text) + Val(GridBreakUp.TextMatrix(i, 3))
            If (Val(GridBreakUp.TextMatrix(i, 2)) <> 0 Or Val(GridBreakUp.TextMatrix(i, 3)) <> 0) And GridBreakUp.TextMatrix(i, 0) = "" Then
                txtDebit.text = "-1"
                txtCredit.text = "-1"
                Exit For
            End If
        Next
End Function
