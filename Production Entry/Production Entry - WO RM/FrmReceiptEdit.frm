VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmReceiptEdit 
   Appearance      =   0  'Flat
   BackColor       =   &H008EAFC1&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   9870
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
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5400
   ScaleWidth      =   9870
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtRefNO 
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
      Height          =   375
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   4080
      Width           =   8415
   End
   Begin VB.TextBox CmbAccount 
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
      Height          =   375
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   21
      Top             =   600
      Width           =   5535
   End
   Begin VB.CommandButton CmdSearch 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Search"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7080
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   600
      Width           =   975
   End
   Begin VB.TextBox TxtCareof 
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
      Height          =   375
      Left            =   1320
      TabIndex        =   2
      Top             =   1080
      Visible         =   0   'False
      Width           =   6735
   End
   Begin VB.Frame FrameDrCr 
      BackColor       =   &H008EAFC1&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Enabled         =   0   'False
      Height          =   375
      Left            =   2880
      TabIndex        =   17
      Top             =   1680
      Width           =   1935
      Begin VB.OptionButton optDebit 
         BackColor       =   &H008EAFC1&
         Caption         =   "Debit"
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
         Left            =   0
         TabIndex        =   4
         Top             =   0
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optCredit 
         BackColor       =   &H008EAFC1&
         Caption         =   "Credit"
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
         Left            =   960
         TabIndex        =   5
         Top             =   0
         Width           =   975
      End
   End
   Begin VB.TextBox txtCheque 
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
      Height          =   360
      Left            =   5880
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   1680
      Width           =   1455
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
      Height          =   1575
      Left            =   1320
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   8
      Text            =   "FrmReceiptEdit.frx":0000
      Top             =   2280
      Width           =   8415
   End
   Begin VB.TextBox txtAmt 
      Alignment       =   1  'Right Justify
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
      Height          =   360
      Left            =   1320
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   1680
      Width           =   1455
   End
   Begin VB.ComboBox cmbAccount1 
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
      Left            =   1320
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   600
      Visible         =   0   'False
      Width           =   5535
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   8685
      TabIndex        =   13
      Top             =   4800
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "FrmReceiptEdit.frx":0006
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   9832646
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   7560
      TabIndex        =   11
      Top             =   4800
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmReceiptEdit.frx":0560
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   9832646
   End
   Begin XButtons.XButton cmdRefAdj 
      Height          =   465
      Left            =   240
      TabIndex        =   10
      Top             =   4800
      Visible         =   0   'False
      Width           =   1470
      _ExtentX        =   2593
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "Reference Adjustment"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   9832646
   End
   Begin MSComCtl2.DTPicker txtDocDate 
      Height          =   375
      Left            =   8280
      TabIndex        =   7
      Top             =   1680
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
      Format          =   377487361
      CurrentDate     =   41709
   End
   Begin VB.Label LblBalance 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   8160
      TabIndex        =   24
      Top             =   120
      Width           =   1455
   End
   Begin VB.Label Label8 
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
      Left            =   7560
      TabIndex        =   23
      Top             =   1680
      Width           =   495
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Ref No."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   22
      Top             =   4080
      Width           =   855
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "C/O"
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
      TabIndex        =   20
      Top             =   1080
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label lblSno 
      BackStyle       =   0  'Transparent
      Caption         =   "."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7080
      TabIndex        =   19
      Top             =   120
      Width           =   975
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Sno"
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
      Left            =   480
      TabIndex        =   18
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Cheque"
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
      Left            =   5040
      TabIndex        =   16
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Line Line1 
      X1              =   -2760
      X2              =   10320
      Y1              =   4680
      Y2              =   4680
   End
   Begin VB.Label Label3 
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
      Height          =   375
      Left            =   240
      TabIndex        =   15
      Top             =   2280
      Width           =   1095
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Amount"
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
      TabIndex        =   14
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Name"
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
      TabIndex        =   12
      Top             =   600
      Width           =   1575
   End
End
Attribute VB_Name = "FrmReceiptEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mTempTableot As String

Private Sub CmbAccount_Click()
    CmdSearch_Click
End Sub
Private Sub CmbAccount_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF4 Then
        CmdSearch_Click
    End If
End Sub
Private Sub cmdcancel_Click()
    Me.Tag = ""
    Me.Hide
End Sub
Private Sub cmdRefAdj_Click()
    On Error Resume Next
    If CmbAccount.text = "" Then Exit Sub
    If Val(LblBalance.Caption) = 0 Then
        MsgBox "No Records Found"
        Exit Sub
    End If
    With FrmRefAdj
        .mSno = CStr(lblSno.Caption)
        .mCode = ""
        .mCode = FindValue("Select isnull(Code,'') From Master Where Name ='" + CmbAccount.text + "'")
        .mFlag = IIf(optDebit.Value = True, "C", "D")
        .txtAmt.text = Val(txtAmt.text)
        .txtAdjAmt.text = ""
        .Show vbModal
    End With
    'If Val(txtAmt.Text) = 0 Then txtAmt.Text = FindValue("Select Isnull(Sum(Amount),0) From  " + FrmRefAdj.mTempTableOT + "  where Sno='" + lblSno.Caption + "'")
End Sub
Private Sub cmdsave_Click()
    If CmbAccount.text = "" Then Exit Sub
    If BlankTextBoxValidation(txtAmt, "Amount") = False Then Exit Sub
    Dim ms As String
    Dim mAllowType As String
    
    If InStr("S C D", FindData("Master", "BaseGR", "Name='" + CmbAccount.text + "'")) <> 0 Then
        If txtRefNO.text = "" And gType <> "BNP" Then
                MsgBox "GRN Ref no not selected", vbOKOnly + vbInformation
                Exit Sub
        End If
        If Val(FindValue("Select count(*) from " + FrmRefAdj.mTempTableot + " where Amount<>0")) = 0 And gType <> "BPS" Then
                MsgBox "Ref not selected", vbOKOnly + vbInformation
                Exit Sub
        End If
    End If
    Me.Tag = "S"
    Me.Hide
End Sub
Private Sub CmdSearch_Click()
       With FrmMaster
            .Tag = "Master"
            .mName = ""
            .mCode = ""
            .Show vbModal
            If .Tag <> "" Then
                CmbAccount.text = .mName
                CmbAccount.Tag = .mCode
                LblBalance.Caption = Val(FindValue("Select .dbo.GetBalanceAll('" + .mCode + "','" + gBranch + "')"))
            End If
        End With
        Unload FrmMaster
End Sub
Private Sub Form_Activate()
    FrmRefAdj.Tag = ""
    If gType = "BNP" Then
        txtRefNO.Visible = False
        Label7.Visible = False
        cmdRefAdj.Visible = True
    Else
        txtRefNO.Visible = True
        Label7.Visible = True
        cmdRefAdj.Enabled = False
    End If
End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys "{Tab}"
    End If
End Sub
Private Sub Form_Load()
'Dim mGRPCheck As String
'mGRPCheck = FindValue("Select AssGRPS From doctypes Where Branch ='" + gbranch + "' And Code= '" + gType + "'")
'    If mGRPCheck <> " " And mGRPCheck <> "" Then
'        ComboAdd cmbAccount, "Select Name,Code from Master where Flag='L' and Branch='" + gbranch + "' And Charindex(Grp,'" + mGRPCheck + "')<>0  Order by Name", "Code"
'    Else
'        ComboAdd cmbAccount, "Select Name,Code from Master where Flag='L' and Branch='" + gbranch + "' Order by Name", "Code"
'    End If
End Sub

Private Sub txtAmt_KeyPress(KeyAscii As Integer)
    NumericText KeyAscii, txtAmt
End Sub

Private Sub txtNarr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Or KeyAscii = 10 Then KeyAscii = 0
End Sub



Private Sub txtRefNO_DblClick()
    With frmpickdata
            Dim mPCode As String
            mPCode = FindValue("Select isnull(Code,'') From master where name = '" + CmbAccount.text + "'")
            .mRepStr = "Select Purchase.YearCode,Purchase.Type,Purchase.Prefix,Purchase.Srl,Convert(varchar(10),Purchase.Docdate,103) as Date,(Select F145 From AddonIC Where branch=Purchase.Branch and yearcode=purchase.YearCode and Type=purchase.type and prefix =purchase.prefix and srl=purchase.srl) as RefNo,(Select Round(Cast(isnull(Sum(Amt),0) as Money) " + _
                " ,2) From Stock Where branch=Purchase.Branch and yearcode=purchase.YearCode and Type=purchase.type and prefix =purchase.prefix and srl=purchase.srl)  as AmtINR,(Select Round(Cast(isnull(Sum((Amt)/CurrRate),0) as MOney),2) From Stock Where branch=Purchase.Branch and yearcode=purchase.YearCode and Type=purchase.type and prefix =purchase.prefix and srl=purchase.srl) as AmtCurr From  Purchase Where Purchase.Branch='ho' and Purchase.Code = '" + mPCode + "' and Left(Purchase.Authorise,1)='N' and Purchase.Type+Purchase.Srl+convert(varchar(10),Purchase.Docdate,103) not in (Select GrnType+GRNno+convert(varchar(10),GRNDate,103) from UnGrnpayment) Order by Purchase.Type,Purchase.Srl"
            .lblHeading.Caption = "Pick from UnAuthorised GRN"
            .mRepCode = "UNGRN"
            .Tag = "UNGRN"
            .mMultiSelect = True
            .Show vbModal
            txtRefNO.text = .Tag
        
    End With
    Unload frmpickdata
End Sub
