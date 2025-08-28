VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmReceipt 
   Appearance      =   0  'Flat
   BackColor       =   &H008EAFC1&
   BorderStyle     =   0  'None
   ClientHeight    =   8550
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12615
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
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   12615
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox PicCurr 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   4560
      ScaleHeight     =   585
      ScaleWidth      =   6105
      TabIndex        =   23
      Top             =   1320
      Width           =   6135
      Begin VB.ComboBox CmbCurrName 
         Height          =   360
         Left            =   1440
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   120
         Width           =   1815
      End
      Begin VB.TextBox txtCurrRate 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   5040
         TabIndex        =   24
         Top             =   120
         Width           =   855
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Curr. Name"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   120
         TabIndex        =   26
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Curr. Rate"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   3840
         TabIndex        =   25
         Top             =   120
         Width           =   1335
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   525
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   12585
      TabIndex        =   20
      Top             =   0
      Width           =   12615
      Begin XButtons.XButton cmdexit 
         Height          =   525
         Left            =   12120
         TabIndex        =   21
         Top             =   0
         Width           =   510
         _ExtentX        =   900
         _ExtentY        =   926
         ForeColor       =   0
         ImageLeft       =   7
         Picture         =   "FrmReceipt.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   10619110
      End
      Begin VB.Label lblHeading 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   240
         TabIndex        =   22
         Top             =   120
         Width           =   180
      End
   End
   Begin MSComCtl2.DTPicker txtDocDate 
      Height          =   375
      Left            =   1200
      TabIndex        =   19
      Top             =   1320
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   203948033
      CurrentDate     =   41709
   End
   Begin VB.TextBox txtCredit 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   10680
      TabIndex        =   16
      Text            =   "888888888.88"
      Top             =   5880
      Width           =   1215
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   3615
      Left            =   240
      TabIndex        =   4
      Top             =   2040
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   6376
      _Version        =   393216
      BackColor       =   16777215
      Cols            =   10
      RowHeightMin    =   400
      BackColorFixed  =   14673902
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   $"FrmReceipt.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   10
   End
   Begin VB.TextBox txtSrl 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1200
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   840
      Width           =   1575
   End
   Begin VB.TextBox txtNarr 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   1320
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Text            =   "FrmReceipt.frx":0624
      Top             =   6600
      Width           =   10575
   End
   Begin VB.ComboBox cmbBank 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   4560
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   840
      Width           =   6855
   End
   Begin VB.TextBox txtDebit 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   8880
      TabIndex        =   12
      Text            =   "888888888.88"
      Top             =   5880
      Width           =   1215
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   11445
      TabIndex        =   14
      Top             =   7980
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmReceipt.frx":062A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5965670
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   10320
      TabIndex        =   8
      Top             =   7980
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmReceipt.frx":0B84
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5965670
   End
   Begin XButtons.XButton cmdProdNew 
      Height          =   345
      Left            =   240
      TabIndex        =   2
      Top             =   5880
      Width           =   870
      _ExtentX        =   1535
      _ExtentY        =   609
      ForeColor       =   0
      Caption         =   "&New"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5965670
   End
   Begin XButtons.XButton cmdProdChange 
      Height          =   345
      Left            =   1080
      TabIndex        =   6
      Top             =   5880
      Width           =   870
      _ExtentX        =   1535
      _ExtentY        =   609
      ForeColor       =   0
      Caption         =   "&Change"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5965670
   End
   Begin XButtons.XButton cmdProdDelete 
      Height          =   345
      Left            =   1920
      TabIndex        =   7
      Top             =   5880
      Width           =   870
      _ExtentX        =   1535
      _ExtentY        =   609
      ForeColor       =   0
      Caption         =   "&Delete"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5965670
   End
   Begin XButtons.XButton cmdAddon 
      Height          =   465
      Left            =   360
      TabIndex        =   18
      Top             =   7980
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "Addons"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5965670
   End
   Begin VB.Shape Shape1 
      Height          =   8055
      Left            =   0
      Top             =   480
      Width           =   12615
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Cr."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   10200
      TabIndex        =   17
      Top             =   5880
      Width           =   375
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Dr."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8280
      TabIndex        =   15
      Top             =   5880
      Width           =   375
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   12600
      Y1              =   7920
      Y2              =   7920
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Narration"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   13
      Top             =   6600
      Width           =   2415
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Bank Account"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3120
      TabIndex        =   11
      Top             =   840
      Width           =   1575
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Doc. No."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   840
      Width           =   1335
   End
End
Attribute VB_Name = "FrmReceipt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
      Option Explicit
    Dim mRow As Integer, mConstantMode As Integer, mBankAmt As Currency
    Public mTempTableot As String, mCareOf As String
    
Private Sub CmbCurrName_Click()
    txtCurrRate.text = Val(FindValue("Select isnuLL(CurrRate,0) FROM " + gnTfatSet + ".dbo.TfatCountry WHERE CurCode='" + CmbCurrName.text + "' Order By Name"))

End Sub

Private Sub cmdAddon_Click()
    FrmAddon.Show vbModal
End Sub

Private Sub cmdcancel_Click()
    If UCase(gEntrymode) = "ADD" Then
        TextBoxBlank Me
        Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
        FrmAddon.BlankGrid
        txtCurrRate.text = "1"
    Else
        DropTable mTempTableot
        'DropTable FrmRefAdj.mTempTableot
        Unload Me
        Unload frmmain
        Unload FrmPurchBreak
        Unload FrmCostcenter
    End If
End Sub

Private Sub cmdExit_Click()
    DropTable mTempTableot
    DropTable FrmRefAdj.mTempTableot
    Unload Me
    Unload FrmCostcenter
    Unload FrmReceiptEdit
    Unload FrmPurchBreak
    Unload frmmain
End Sub

Private Sub cmdProdChange_Click()
    mRow = Grid.RowSel
    If Grid.TextMatrix(mRow, 2) = "" Then Exit Sub
    With FrmReceiptEdit
        .Tag = "E"
        .txtAmt.text = Val(Grid.TextMatrix(mRow, 3)) + Val(Grid.TextMatrix(mRow, 4))
        .CmbAccount.text = Grid.TextMatrix(mRow, 2)
        .CmbAccount.Tag = Grid.TextMatrix(mRow, 1)
        .TxtCareof.text = mCareOf
        .txtNarr.text = Grid.TextMatrix(mRow, 6)
        .txtRefNO.text = Grid.TextMatrix(mRow, 7)
        .txtCheque.text = Grid.TextMatrix(mRow, 5)
        .txtDocDate.Value = Grid.TextMatrix(mRow, 8)
        .LblBalance.Caption = Val(FindValue("Select .dbo.GetBalanceAll('" + Grid.TextMatrix(mRow, 1) + "','" + gBranch + "')"))
        .lblSno.Caption = Grid.TextMatrix(mRow, 0)
        .Show vbModal
        If .Tag <> "" Then
            Grid.TextMatrix(mRow, 1) = .CmbAccount.Tag
            Grid.TextMatrix(mRow, 2) = .CmbAccount.text
            Grid.TextMatrix(mRow, 3) = CStr(IIf(.optDebit.Value = True, Val(.txtAmt.text), 0))
            Grid.TextMatrix(mRow, 4) = CStr(IIf(.optCredit.Value = True, Val(.txtAmt.text), 0))
            Grid.TextMatrix(mRow, 5) = .txtCheque.text
            Grid.TextMatrix(mRow, 6) = .txtNarr.text
            Grid.TextMatrix(mRow, 7) = .txtRefNO.text
            Grid.TextMatrix(mRow, 8) = .txtDocDate.Value
            mCareOf = .TxtCareof.text
        End If
        CalcAmt
    End With
End Sub

Private Sub cmdProdDelete_Click()
    mRow = Grid.RowSel
    If Grid.TextMatrix(mRow, 2) = "" Then Exit Sub
    If Grid.Rows = 2 Then Grid.FixedRows = 0
    Grid.RemoveItem mRow
    CnnDatabase.Execute "Delete from " + mTempTableot + " where Sno='" + PAD1(CStr(mRow), 5) + "'"
    If Grid.Rows = 1 Then Grid.Rows = 2: Grid.FixedRows = 1
    CalcAmt
End Sub

Private Sub cmdProdNew_Click()
    With FrmReceiptEdit
        .Tag = "A"
        .txtAmt.text = ""
        '.cmbAccount.ListIndex = -1
        .CmbAccount.text = ""
        .txtNarr.text = ""
        .txtCheque.text = ""
        .TxtCareof.text = ""
        .txtRefNO.text = ""
        If Grid.TextMatrix(1, 1) <> "" Then
            .lblSno.Caption = GetSnoIncrease(Grid.Rows, 5)
        Else
        .lblSno.Caption = GetSnoIncrease(Grid.Rows - 1, 5)
        End If
        .txtDocDate.Value = Now
        .Show vbModal
        If .Tag <> "" Then
            If Grid.Rows = 2 And Grid.TextMatrix(1, 1) = "" Then Grid.Rows = 1
            'Sr. |  Account Code   | Account Name | Debit | Credit  |Cheque|    Narration
            Grid.AddItem CStr(.lblSno.Caption) + vbTab _
            & .CmbAccount.Tag + vbTab _
            & .CmbAccount.text + vbTab _
            & CStr(IIf(.optDebit.Value = True, Val(.txtAmt.text), 0)) + vbTab _
            & CStr(IIf(.optCredit.Value = True, Val(.txtAmt.text), 0)) + vbTab _
            & .txtCheque.text + vbTab _
            & .txtNarr.text + vbTab _
            & .txtRefNO.text + vbTab _
            & Format(.txtDocDate.Value, "DD-MMM-YYYY")
            Grid.FixedRows = 1
            mCareOf = FrmReceiptEdit.TxtCareof.text
            Grid.ColWidth(2) = 3500
        End If
        CalcAmt
    End With
End Sub

Private Sub cmdsave_Click()
    If DatePeriodCheck(MMddYY(txtDocDate.Value)) = True Then Exit Sub
    If BlankComboValidation(cmbBank, "Bank") = False Then Exit Sub
    
    If (Val(txtDebit.text) <> Val(txtCredit.text)) Or (Val(txtDebit.text) + Val(txtCredit.text)) = 0 Then
        MsgBox "Debit/Credit mismatch or amount not entered. Can't Save", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbCurrName.text = "" Then
        MsgBox "Currency not selected. Can't Save", vbOKOnly + vbInformation
        Exit Sub
    End If
    If txtCurrRate.text = "" Then
        MsgBox "Currency rate not entered. Can't Save", vbOKOnly + vbInformation
        Exit Sub
    End If
    If Grid.TextMatrix(1, 1) = "" Then
        MsgBox "Account not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If FrmAddon.CheckValidations() = False Then Exit Sub
    
    If gType = "BNP" Then
    If cmdSave.Caption <> "Delete" Then
        If Val(FindValue("Select count(*) from " + FrmRefAdj.mTempTableot + " where Amount<>0")) = 0 Then
            MsgBox "Ref not selected", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    End If
    If cmdSave.Caption = "Delete" Then
        If MsgBox("Are you sure to delete this record?", vbYesNo) = vbYes Then
            CnnDatabase.BeginTrans
            CnnDatabase.Execute "Update Cheques Set HWSerial2='SPL079',Party='', Type='', Prefix='', Srl='', Sno = '', Amt=0, Chequedate= '00:00:00'  Where Type = '" + gType + "' And Prefix = '" + gPrefix + "' and Srl = '" + gSrl + "' and Sno = '00001' and Branch = 'HO' And YearCode='" + gYearcode + "'"
'            Dim mRec As New ADODB.Recordset
'            mRec.Open "Select * from Outstanding Where Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "' And ltrim(rtrim(Flag))=''", CnnDatabase, adOpenStatic, adLockReadOnly
'            If mRec.EOF <> True Then
'                Do While mRec.EOF <> True
'                    CnnDatabase.Execute "Update Outstanding set Pending=Pending+" + CStr(mRec!Amount) + " Where Branch ='" + gBranch + "' And YearCode='" + mRec!aYearCode + "' and Type='" + mRec!aType + "' and  Srl='" + mRec!aSerial + "' and Sno='" + mRec!aSno + "' and Ltrim(Rtrim(Flag))<>'' And Code='" + mRec!Code + "'"
'                    mRec.MoveNext
'                Loop
'            End If
'            mRec.Close
           
           DeleteData "Ledger", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
           DeleteData "LedgerNarr", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
           DeleteData "LedgerBranch", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
            
            DeleteData "Outstanding", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
            DeleteData "Outstanding", "", "Branch='" + gBranch + "' And AYearCode='" + gYearcode + "' And AType='" + gType + "' And  aSerial='" + gSrl + "'"
            DeleteData "AddonBP", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
            DeleteData "UnGRNPayment", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
            DeleteData "CostLedger", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
            CnnDatabase.CommitTrans
            cmdcancel_Click
            Exit Sub
        End If
    End If
    
    PurchaseBreakup
    FrmPurchBreak.Show vbModal
End Sub
Public Function SaveData()
    If UCase(gEntrymode) = "ADD" Then
        gSrl = GetSnoIncrease("", 6, "Ledger", "Srl", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "'")
    End If
    
    If BlankStringValidation(gSrl, "Document No.") = False Then Exit Function
    
    Dim rsLedger As New ADODB.Recordset, mBank As String, mAltCode As String, mTouchValue As String, mAmt As Currency, rsOutst As New ADODB.Recordset
    mBank = FindData("Master", "Code", "Name='" + cmbBank.text + "'")
    mAltCode = Grid.TextMatrix(1, 1)
    mTouchValue = CStr(TouchValueGet)
    
    If txtNarr.text = "" Then txtNarr.text = Grid.TextMatrix(1, 6)
    
    OpenRsAdd rsLedger, "Ledger", ""
    OpenRsAdd rsOutst, "Outstanding", ""
    
    CnnDatabase.BeginTrans
    
    DeleteData "Ledger", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
    DeleteData "Outstanding", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
    DeleteData "UnGRNPayment", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
    DeleteData "Addon" + gSubtype, "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
    DeleteData "LedgerNarr", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
    DeleteData "CostLedger", "", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'"
    
    With rsLedger
        .AddNew
        NullValueChange rsLedger
        !MainType = gMaintype
        !SubType = gSubtype
        !TouchValue = mTouchValue
        !YearCode = gYearcode
        !Prefix = "        "
        !Branch = gBranch
        !Type = gType
        !srl = gSrl
        !Docdate = MMddYY(txtDocDate.Value)
        !Sno = "00001"
        !Narr = txtNarr.text
        !Code = mBank
        !AltCode = mAltCode
        !Debit = IIf(InStr("BR CR", gSubtype) <> 0, mBankAmt, 0)
        !Credit = IIf(InStr("BR CR", gSubtype) = 0, mBankAmt, 0)
        !Cheque = Grid.TextMatrix(1, 5)
        !RecoFlag = "P"
        !CurrName = CmbCurrName.text
        !CurrRate = txtCurrRate.text
        !BillDate = !Docdate
        .Update
        
        Dim Rs As New ADODB.Recordset
        OpenRsAdd Rs, "LedgerNarr", ""
        Rs.AddNew
        NullValueChange Rs
        Rs!MainType = gMaintype
        Rs!SubType = gSubtype
        Rs!TouchValue = mTouchValue
        Rs!YearCode = gYearcode
        Rs!Prefix = "        "
        Rs!Branch = gBranch
        Rs!Type = gType
        Rs!srl = gSrl
        'Rs!Docdate = MMddYY(txtDocDate.Value)
        Rs!Sno = ""
        Rs!Narr = txtNarr.text
        Rs.Update
        Rs.Close
        
        
        txtDebit.Tag = !Debit
        txtCredit.Tag = !Credit
        
        Dim i As Integer
        For i = Grid.FixedRows To Grid.Rows - 1
            .AddNew
            NullValueChange rsLedger
            !MainType = gMaintype
            !SubType = gSubtype
            !TouchValue = mTouchValue
            !YearCode = gYearcode
            !Prefix = "        "
            !Branch = gBranch
            !Type = gType
            !srl = gSrl
            !Docdate = MMddYY(txtDocDate.Value)
            !BillDate = !Docdate
            !ValueDate = MMddYY(Grid.TextMatrix(i, 8))
            !Sno = PAD1(CStr(i + 1), 5)
            !Narr = Grid.TextMatrix(i, 6)
            !Code = Grid.TextMatrix(i, 1)
            !AltCode = mBank
            !Debit = Val(Grid.TextMatrix(i, 3))
            !Credit = Val(Grid.TextMatrix(i, 4))
            !Cheque = Grid.TextMatrix(i, 5)
            !Narr = Grid.TextMatrix(i, 6)
            !RecoFlag = "P"
            !CurrName = CmbCurrName.text
            !CurrRate = Val(txtCurrRate.text)
            !OSAdj = Grid.TextMatrix(i, 7)
            '!Party = IsNull(mCareOf, "")
            txtDebit.Tag = !Debit + Val(txtDebit.Tag)
            txtCredit.Tag = !Credit + Val(txtCredit.Tag)
            .Update
   '     On Error Resume Next
            If InStr("S C D", FindData("Master", "BaseGR", "Code='" + Grid.TextMatrix(i, 1) + "'")) <> 0 Then
                 mAmt = Val(FindValue("Select IsNull(Sum(Amount),0) from " + FrmRefAdj.mTempTableot + " where Code='" + Grid.TextMatrix(i, 1) + "'"))
                 rsOutst.AddNew
                 NullValueChange rsOutst
                 
                 rsOutst!Branch = gBranch
                 rsOutst!TouchValue = mTouchValue
                 rsOutst!MainType = gMaintype
                 rsOutst!SubType = gSubtype
                 rsOutst!Type = gType
                 rsOutst!YearCode = gYearcode
                 rsOutst!srl = gSrl
                 rsOutst!Sno = PAD1(CStr(i + 1), 5)
                 rsOutst!AmainType = gMaintype
                 rsOutst!aSubType = gSubtype
                 rsOutst!aType = gType
                 rsOutst!aYearCode = gYearcode
                 rsOutst!aSerial = gSrl
                 rsOutst!aSno = rsOutst!Sno
                 rsOutst!aPrefix = "        "
                 rsOutst!Prefix = "        "
                 rsOutst!CurrName = CmbCurrName.text
                 rsOutst!CurrRate = txtCurrRate.text
                 rsOutst!Docdate = MMddYY(txtDocDate.Value)
                 rsOutst!ValueDate = rsOutst!Docdate
                 'rsOutst!Code = mAltCode
                 rsOutst!Code = Grid.TextMatrix(i, 1)
                 rsOutst!Amount = Val(Grid.TextMatrix(i, 3))
                 rsOutst!Pending = Val(Grid.TextMatrix(i, 3)) - mAmt
                 'rsOutst!Flag = IIf(gSubType = "BR", "C", "D")
                 If gSubtype = "BR" Or gSubtype = "CR" Then
                     rsOutst!Flag = "C"
                 Else
                     rsOutst!Flag = "D"
                 End If
                 rsOutst!TouchValue = mTouchValue
                 rsOutst.Update
            End If
            
            Dim mRs As New ADODB.Recordset, mRec As New ADODB.Recordset
            If Grid.TextMatrix(i, 7) <> "" Then
                mRs.Open "Select * From Purchase Where Branch='HO' And YearCode+Type+PRefix+Srl in (" + Grid.TextMatrix(i, 7) + ")", CnnDatabase, adOpenDynamic
                Do While mRs.EOF <> True
                    OpenRsAdd mRec, "UnGRNPayment", ""
                    mRec.AddNew
                    NullValueChange mRec
                    mRec!Branch = gBranch
                    mRec!Type = gType
                    mRec!YearCode = gYearcode
                    mRec!srl = gSrl
                    mRec!Prefix = "        "
                    mRec!GRNType = mRs!Type
                    mRec!GRNNo = mRs!srl
                    mRec!GRNDate = mRs!Docdate
                    mRec!GRNAmt = mRs!Amt
                    mRec.Update
                    mRec.Close
                    mRs.MoveNext
                Loop
                mRs.Close
            End If
        Next
        rsOutst.Close
        rsLedger.Close
    End With
    
    
    For i = 1 To FrmPurchBreak.GridBreakUp.Rows - 1
        If FrmPurchBreak.GridBreakUp.TextMatrix(i, 4) <> "" Then
                    OpenRsAdd rsLedger, "CostLedger", ""
                    rsLedger.AddNew
                    NullValueChange rsLedger
                    rsLedger!Branch = gBranch
                    rsLedger!SubType = gSubtype
                    rsLedger!MainType = "PM"
                    rsLedger!Type = gType
                    rsLedger!YearCode = gYearcode
                    rsLedger!srl = gSrl
                    rsLedger!Prefix = "        "
                    rsLedger!Sno = GetSnoIncrease(i - 1, 5)
                    rsLedger!Code = FrmPurchBreak.GridBreakUp.TextMatrix(i, 0)
                    rsLedger!CostGRP = "000001"
                    rsLedger!CostCode = FrmPurchBreak.GridBreakUp.TextMatrix(i, 4)
                    rsLedger!Debit = Val(FrmPurchBreak.GridBreakUp.TextMatrix(i, 2))
                    rsLedger!Credit = Val(FrmPurchBreak.GridBreakUp.TextMatrix(i, 3))
                    rsLedger!Docdate = MMddYY(txtDocDate.Value)
                    rsLedger!TouchValue = Format(Now, "YYYYMMDDHHMM")
                    rsLedger!Authorise = "A00"
                    rsLedger!Authids = gUser
                    rsLedger!xbranch = gBranch
                    rsLedger.Update
                    rsLedger.Close
        End If
    Next
    
    FrmAddon.SaveData gYearcode, "IM", gSubtype, gType, gYearcode, gSrl, Val(mTouchValue), MMddYY(txtDocDate.Value)
    
    If Val(txtDebit.Tag) <> Val(txtCredit.Tag) Then
        MsgBox "Dear " + gUser + ", Debit and credit amount posting is mismatch. You can't save it", vbOKOnly + vbCritical
        CnnDatabase.RollbackTrans
        Set rsLedger = Nothing
        Exit Function
    End If
    
    'Outstanding Adjustment
    'On Error Resume Next
    'Dim rsOutst As New ADODB.Recordset
    If Val(FindValue("Select count(*) from " + FrmRefAdj.mTempTableot + " where Amount<>0")) <> 0 Then
        OpenRsView rsLedger, FrmRefAdj.mTempTableot, "Amount<>0"
        If rsLedger.EOF = False Then
            rsLedger.MoveFirst
            OpenRsAdd rsOutst, "Outstanding", ""
            Do While rsLedger.EOF = False
                rsOutst.AddNew
                NullValueChange rsOutst
                rsOutst!TouchValue = mTouchValue
                rsOutst!MainType = gMaintype
                rsOutst!SubType = gSubtype
                
                rsOutst!Type = gType
                rsOutst!YearCode = gYearcode
                rsOutst!srl = gSrl
                rsOutst!Sno = rsLedger!Sno
                rsOutst!Prefix = rsLedger!Prefix
                
                rsOutst!AmainType = rsLedger!AmainType
                rsOutst!aSubType = rsLedger!aSubType
                rsOutst!aType = rsLedger!aType
                rsOutst!aPrefix = rsLedger!aPrefix
                rsOutst!aSerial = rsLedger!aSerial
                rsOutst!aYearCode = rsLedger!aYearCode
                rsOutst!aSno = rsLedger!aSno
                
                rsOutst!Docdate = MMddYY(txtDocDate.Value)
                rsOutst!ValueDate = MMddYY(txtDocDate.Value)
                rsOutst!Code = rsLedger!Code
                rsOutst!Amount = rsLedger!Amount
                rsOutst!Pending = 0
                rsOutst!Flag = ""
                rsOutst!TouchValue = mTouchValue
                rsOutst!Branch = gBranch
                rsOutst!CurrName = CmbCurrName.text
                rsOutst!CurrRate = txtCurrRate.text
        
                rsOutst.Update

                rsOutst.AddNew
                NullValueChange rsOutst
                rsOutst!TouchValue = mTouchValue
                rsOutst!MainType = rsLedger!AmainType
                rsOutst!AmainType = gMaintype
                rsOutst!aSubType = gSubtype
                
                rsOutst!aType = gType
                rsOutst!aYearCode = gYearcode
                rsOutst!aSerial = gSrl
                rsOutst!aSno = rsLedger!Sno
                rsOutst!aPrefix = "        "
                
                rsOutst!SubType = rsLedger!aSubType
                rsOutst!Type = rsLedger!aType
                rsOutst!YearCode = rsLedger!aYearCode
                rsOutst!Prefix = rsLedger!aPrefix
                rsOutst!srl = rsLedger!aSerial
                rsOutst!Sno = rsLedger!aSno
                rsOutst!Docdate = MMddYY(txtDocDate.Value)
                rsOutst!Code = rsLedger!Code
                rsOutst!Amount = rsLedger!Amount
                rsOutst!Pending = 0
                rsOutst!Flag = ""
                rsOutst!BillNumber = rsLedger!BillNumber
                rsOutst!Branch = gBranch
                rsOutst!TouchValue = mTouchValue
                rsOutst!ValueDate = MMddYY(txtDocDate.Value)
                rsOutst!CurrName = CmbCurrName.text
                rsOutst!CurrRate = txtCurrRate.text
        
                rsOutst.Update
                
                
                CnnDatabase.Execute "Update Outstanding set Pending=Pending-" + CStr(rsLedger!Amount) + " Where  Branch ='" + gBranch + "' And YearCode='" + rsLedger!aYearCode + "' and  Type='" + rsLedger!aType + "' and Srl='" + rsLedger!aSerial + "' and Sno='" + rsLedger!aSno + "' and Ltrim(Rtrim(Flag))<>'' and Code='" + rsLedger!Code + "'"
                rsLedger.MoveNext
            Loop
        End If
    End If
    
    'On Error Resume Next
    CnnDatabase.Execute "Delete from " + mTempTableot
    If FrmRefAdj.mTempTableot <> "" Then CnnDatabase.Execute "Delete from " + FrmRefAdj.mTempTableot
    'cnnDataBase.Execute "Delete from " + FrmReceiptEdit.mTempTableOT
    CnnDatabase.CommitTrans
    
    AuditTrailSave Format(Now, "YYYYMMDDMMHH"), Format(Now, "DD-MMM-YYYY"), gType, gPrefix, gSrl, Format(txtDocDate.Value, "DD-MMM-YYYY"), gEntrymode, "", lblheading.Caption, Val(txtCredit.text), "A00"
    
    PostSaveQuery
    
    mCareOf = ""
    
    txtDebit.text = 0
    txtCredit.text = 0
    
    cmdcancel_Click
    
'merror:
'    MsgBox Err.Description
End Function
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys "{Tab}"
    End If
End Sub

Private Sub Form_Load()
    'cmbBank.Tag = FindData("DocTypes", "Constant", "Code='" + gType + "' And Branch='" + gBranch + "'")
    If FindValue("Select isnull(name,'') From sysobjects where name = 'UnGRNPayment'") = "" Then
        CnnDatabase.Execute "Create Table UnGRNPayment (Branch varchar(6),YearCode varchar(20),Type varchar(3),Srl varchar(100),Prefix varchar(10),GRNType varchar(3),GRNNo varchar(100),GRNDate DateTime,GRNAmt Money)"
    End If
    Me.Height = 8550
    Me.Width = 12615
    CenterMe Me
     gMaintype = "PM"
    comboboxaddfromdata cmbBank, "Select Name From Master where Flag='L' And BaseGr='B' Order by Name", "Name"
    If cmbBank.ListCount = 0 Then comboboxaddfromdata cmbBank, "Select Name From Master where Flag='L' And BaseGr='B' Order by Name", "Name"
    lblheading.Caption = FindData("DocTypes", "Name", "Code='" + gType + "' And Branch='" + gBranch + "'")
    TextBoxBlank Me
    comboboxaddfromdata CmbCurrName, "Select CurCode FROM " + gnTfatSet + ".dbo.TfatCountry WHERE CurName<>'' Order By Name", "CurCode"
    
    mTempTableot = TempFileCreate("Outstanding", "")
    mCareOf = ""
    Load FrmReceiptEdit
    'FrmReceiptEdit.mTempTableOT = mTempTableOT
    Load FrmRefAdj
    
    FrmRefAdj.mTempTableot = TempFileCreate("Outstanding", "")
    
    Grid.ColWidth(1) = 0
    txtDocDate.Value = Now
    
    Load FrmAddon
    FrmAddon.msubtype = gSubtype
    FrmAddon.mtype = gType
    FrmAddon.SetData
    
    mConstantMode = 0
    
    FrmReceiptEdit.optDebit.Value = IIf(InStr("BR CR", gSubtype) <> 0, False, True)
    FrmReceiptEdit.optCredit.Value = IIf(InStr("BR CR", gSubtype) <> 0, True, False)
    If mConstantMode = 1 Then FrmReceiptEdit.FrameDrCr.Enabled = True
    ComboDataSelect CmbCurrName, "INR"
    
    If UCase(gEntrymode) <> "ADD" Then GetDataEdit
End Sub

Private Sub PostSaveQuery()
    Dim mStr As String
    mStr = FindData("DocTypes", "PostSave", "Code='" + gType + "' And Branch='" + gBranch + "'")
    If mStr = "" Then Exit Sub
    mStr = Replace(UCase(mStr), "~BRANCH", gBranch)
    mStr = Replace(UCase(mStr), "~TYPE", gType)
    mStr = Replace(UCase(mStr), "~YEARCODE", gYearcode)
    mStr = Replace(UCase(mStr), "~SRL", gSrl)
    Dim mArr() As String, i As Integer
    mArr = Split(mStr, "^")
    For i = 0 To UBound(mArr)
        If mArr(i) <> "" Then CnnDatabase.Execute mArr(i)
    Next
End Sub
    
Private Sub GetDataEdit()
    Dim rsLedger As New ADODB.Recordset, rsAddonBR As New ADODB.Recordset
    
    OpenRsView rsLedger, "Ledger", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And Srl='" + gSrl + "' ", , "*"
    OpenRsView rsAddonBR, "AddonBR", "Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "'", , "*"
    
    If rsLedger.EOF = False Then
        Grid.Rows = 1
        rsLedger.MoveFirst
        txtDocDate.Value = rsLedger!Docdate
        TxtSrl.text = rsLedger!srl
        txtNarr.text = rsLedger!Narr
        ComboDataSelect cmbBank, ""
        ComboDataSelect cmbBank, FindData("Master", "Name", "Code='" + rsLedger!Code + "'")
        ComboDataSelect CmbCurrName, FindData("" + gnTfatSet + ".dbo.TfatCountry", "CurCode", "CurCode='" + rsLedger.Fields("CurrName") + "'")
        CmbCurrName_Click
        mCareOf = ""
        rsLedger.MoveNext
        Do While rsLedger.EOF = False
            Grid.AddItem GetSnoIncrease(CStr(Grid.Rows), 5) + vbTab _
                & rsLedger!Code + vbTab _
                & FindData("Master", "Name", "Code='" + rsLedger!Code + "' And  Flag='L'") + vbTab _
                & CStr(rsLedger!Debit) + vbTab _
                & CStr(rsLedger!Credit) + vbTab _
                & rsLedger!Cheque + vbTab _
                & rsLedger!Narr + vbTab _
                & rsLedger!OSAdj + vbTab _
                & rsLedger!ValueDate

            rsLedger.MoveNext
        Loop
        If UCase(gEntrymode) <> "EDIT" Then
            cmdSave.Caption = "Delete"
            Grid.Enabled = False
            cmdprodchange.Enabled = False: cmdProdNew.Enabled = False: cmdProdDelete.Enabled = False
        End If
        
        
        
        CnnDatabase.Execute "Insert into " + mTempTableot + " Select * from Outstanding Where Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "' And Amaintype <> ''"
        'CnnDatabase.Execute "Insert into " + FrmRefAdj.mTempTableot + " Select * from Outstanding Where Branch='" + gBranch + "' And YearCode='" + gYearcode + "' And Type='" + gType + "' And  Srl='" + gSrl + "' And AMaintype = ''"
        
        If FindValue("Select IsNull(Srl,'') from Outstanding where Branch='" + gBranch + "' And Yearcode='" + gYearcode + "' and Flag='' and Type='" + gType + "' and Srl='" + gSrl + "' and subtype<>''") <> "" Then
            MsgBox "You can't edit/delete this outstanding adjsuted amount", vbOKOnly + vbInformation
            cmdSave.Enabled = False
            cmdCancel.Enabled = False
            Grid.Enabled = False
            cmbBank.Enabled = False
        End If
        
        
    End If
    rsLedger.Close
    rsAddonBR.Close
    If Grid.Rows = 1 Then Grid.Rows = 2
    Grid.FixedRows = 1
    CalcAmt
    FrmAddon.GetDataEdit
    If FindValue("Select Locked from PeriodLock Where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And LockDate= '" + Format(txtDocDate.Value, "DD-MMM-YYYY") + "'  And Type='" + gType + "'") = True Then
        cmdSave.Enabled = False
    End If
    
End Sub

Private Sub CalcAmt()
    Dim i As Integer
    txtDebit.text = "": txtCredit.text = ""
    For i = Grid.FixedRows To Grid.Rows - 1
        txtDebit.text = Val(txtDebit.text) + Val(Grid.TextMatrix(i, 3))
        txtCredit.text = Val(txtCredit.text) + Val(Grid.TextMatrix(i, 4))
    Next
    
    txtDebit.Tag = Val(txtDebit.text)
    txtCredit.Tag = Val(txtCredit.text)
    
    If InStr("BR CR", gSubtype) <> 0 Then
        mBankAmt = Val(txtCredit.text) - Val(txtDebit.text)
        txtDebit.text = Val(txtCredit.text)
    Else
        mBankAmt = Val(txtDebit.text) - Val(txtCredit.text)
        txtCredit.text = Val(txtDebit.text)
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'DropTable mTempTableOT
    Unload FrmReceiptEdit
    Unload FrmAddon
    Unload FrmRefAdj
End Sub

Private Sub PurchaseBreakup()
    Dim mCode As String, n As Integer, mFind As Boolean, mBankCode As String
    With FrmPurchBreak
        .txtDebit.text = ""
        .txtCredit.text = ""
    End With
    
    With FrmPurchBreak.GridBreakUp
        .Rows = 1
        mBankCode = FindData("Master", "Code", "Name='" + cmbBank.text + "'")
        .AddItem mBankCode + vbTab + cmbBank.text + vbTab + "0" + vbTab + CStr(txtCredit.text)
        Dim i As Integer
        For i = 1 To Grid.Rows - 1
            If Grid.TextMatrix(i, 2) <> "" And Val(Grid.TextMatrix(i, 3)) <> 0 Then
                n = FindInGrid(FrmPurchBreak.GridBreakUp, 0, Grid.TextMatrix(i, 1))
                If n < 1 Then
                    .Rows = .Rows + 1
                    n = .Rows - 1
                End If
                .TextMatrix(n, 0) = Grid.TextMatrix(i, 1)
                .TextMatrix(n, 1) = FindData("Master", "Name", "Code='" + Grid.TextMatrix(i, 1) + "'")
                .TextMatrix(n, 2) = Val(.TextMatrix(n, 2)) + Val(Grid.TextMatrix(i, 3))
                .TextMatrix(n, 3) = Val(.TextMatrix(n, 3)) + Val(Grid.TextMatrix(i, 4))
            End If
        Next
        
'        Dim mTDSAppl As String
'
'        mTdsCode = FindValue("Select isnull(tdscode,'') from Master where flag = 'l' and tdscode <>'' And Code ='" + mCode + "'")
'        mTDSAppl = FindValue("Select isnull(CutTDS,0) from Master where flag = 'l' and tdscode <>'' And Code ='" + mCode + "'")
'        If mTDSAppl = "" Then mTDSAppl = False
'
'        If mTDSAppl = True Then
'            chkTDS.Visible = True
'        Else
'            chkTDS.Visible = False
'        End If
'        If mTdsCode <> "" And mTDSAppl = True And chkTDS.Value = 1 And chkTDS.Visible = True Then
'            Dim mRec As New ADODB.Recordset
'
'           ' mRec.Open "Select * from TDSRates Where Code ='" + mTdsCode + "'", cnndatabase, adOpenStatic, adLockReadOnly
'            mRec.Open "Select Top 1 (Select PostCode From TDSMaster Where Code=TDsRates.Code) as PCode,*  From TDSRates Where Code= " & mTdsCode & " and effdate<='" + Format(txtDocDate.Value, "DD-MMM-YYYY") + "' Order by EffDate Desc ", CnnDatabase, adOpenStatic, adLockReadOnly
'            If mRec.EOF <> True Then
'                mTdsRate = mRec!Tax
'                mTdsPostingAc = mRec!PCode
'            End If
'            mRec.Close
'
'            If mTdsPostingAc <> "" And Val(mTdsRate) <> 0 Then
'                n = FindInGrid(FrmPurchBreak.GridBreakUp, 0, mTdsPostingAc)
'                If n < 1 Then
'                    .Rows = .Rows + 1
'                    n = .Rows - 1
'                End If
'                .TextMatrix(n, 0) = mTdsPostingAc
'                .TextMatrix(n, 1) = FindData("Master", "Name", "Code='" + mTdsPostingAc + "'")
'                .TextMatrix(n, 3) = Round(Val(txtAmt.text) * Val(mTdsRate) / 100, 2)
'
'                n = n + 1
'                .Rows = .Rows + 1
'                .TextMatrix(n, 0) = mCode
'                .TextMatrix(n, 1) = FindData("Master", "Name", "Code='" + mCode + "'")
'                .TextMatrix(n, 2) = Round(Val(txtAmt.text) * Val(mTdsRate) / 100, 2)
'
'            End If
'        End If
'
        
        
        If .Rows = 1 Then .Rows = 2
        .FixedRows = 1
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
