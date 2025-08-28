VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmDocumentManagement 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   8490
   ClientLeft      =   120
   ClientTop       =   105
   ClientWidth     =   13710
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   8490
   ScaleWidth      =   13710
   Begin VB.TextBox txtValue1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Height          =   350
      Left            =   2280
      TabIndex        =   23
      Top             =   3960
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.ComboBox CmbReason 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFC0&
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
      ItemData        =   "FrmDocumentManagement.frx":0000
      Left            =   1440
      List            =   "FrmDocumentManagement.frx":0002
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   19
      Top             =   1800
      Visible         =   0   'False
      Width           =   4095
   End
   Begin VB.ComboBox CmbFumi 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   312
      Left            =   5280
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   3720
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.ComboBox CmbForwader 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   312
      Left            =   2280
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   3360
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.ComboBox CmbChA 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFC0&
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
      Left            =   5520
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   3360
      Visible         =   0   'False
      Width           =   3375
   End
   Begin VB.TextBox txtValue 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Height          =   350
      Left            =   6720
      TabIndex        =   9
      Top             =   3240
      Visible         =   0   'False
      Width           =   1695
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   5895
      Left            =   240
      TabIndex        =   7
      Top             =   2280
      Width           =   13335
      _ExtentX        =   23521
      _ExtentY        =   10398
      _Version        =   393216
      Cols            =   22
      RowHeightMin    =   350
      BackColorFixed  =   16761024
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   $"FrmDocumentManagement.frx":0004
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   22
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Selection Options"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   972
      Left            =   240
      TabIndex        =   2
      Top             =   600
      Width           =   13335
      Begin VB.ComboBox cmbtype 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFC0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   312
         ItemData        =   "FrmDocumentManagement.frx":0266
         Left            =   8880
         List            =   "FrmDocumentManagement.frx":0268
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   360
         Width           =   4095
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   615
         Left            =   4440
         ScaleHeight     =   585
         ScaleWidth      =   3225
         TabIndex        =   10
         Top             =   240
         Width           =   3255
         Begin VB.OptionButton OptPending 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Pending"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   375
            Left            =   2040
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   120
            Width           =   1095
         End
         Begin VB.OptionButton OptSub 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "Submitted"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   375
            Left            =   960
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   120
            Width           =   1095
         End
         Begin VB.OptionButton OptAll 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "All"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   375
            Left            =   120
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   120
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin MSComCtl2.DTPicker txtDateFrom 
         Height          =   375
         Left            =   840
         TabIndex        =   3
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   101777409
         CurrentDate     =   40985
      End
      Begin MSComCtl2.DTPicker txtDateTo 
         Height          =   375
         Left            =   2760
         TabIndex        =   4
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         OLEDropMode     =   1
         Format          =   101777409
         CurrentDate     =   40985
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Type"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   252
         Left            =   8160
         TabIndex        =   22
         Top             =   360
         Width           =   732
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "To"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2400
         TabIndex        =   6
         Top             =   360
         Width           =   255
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "From"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   240
         TabIndex        =   5
         Top             =   360
         Width           =   615
      End
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   468
      Left            =   12396
      TabIndex        =   0
      Top             =   1680
      Width           =   1092
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmDocumentManagement.frx":026A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2687938
   End
   Begin XButtons.XButton cmdGenerate 
      Height          =   468
      Left            =   5760
      TabIndex        =   1
      Top             =   1680
      Width           =   1476
      _ExtentX        =   2593
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Generate"
      Picture         =   "FrmDocumentManagement.frx":07C4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2687938
   End
   Begin XButtons.XButton cmdSave 
      Height          =   468
      Left            =   11280
      TabIndex        =   8
      Top             =   1680
      Width           =   1116
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmDocumentManagement.frx":0B96
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2687938
   End
   Begin XButtons.XButton cmdexit 
      Height          =   492
      Left            =   13200
      TabIndex        =   18
      Top             =   0
      Width           =   500
      _ExtentX        =   900
      _ExtentY        =   873
      ForeColor       =   0
      ImageLeft       =   6.533
      Picture         =   "FrmDocumentManagement.frx":10F0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2687938
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "ExciseType"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   252
      Left            =   240
      TabIndex        =   20
      Top             =   1800
      Visible         =   0   'False
      Width           =   1092
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Document Management System"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   10.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   252
      Left            =   120
      TabIndex        =   17
      Top             =   120
      Width           =   3252
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   492
      Left            =   0
      Top             =   0
      Width           =   13692
   End
End
Attribute VB_Name = "FrmDocumentManagement"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
   
  Dim mCol As Integer, mRow As Integer
 

Private Sub CmbChA_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
        If CmbChA.text <> "" Then
            mRow = Grid.RowSel
            mCol = Grid.ColSel
            Grid.TextMatrix(mRow, mCol) = CmbChA.text
            CmbChA.Visible = False
            Grid.SetFocus
        End If
    End If
End Sub

Private Sub CmbChA_LostFocus()
    CmbChA.Visible = False
End Sub

Private Sub CmbForwader_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If CmbForwader.text <> "" Then
            mRow = Grid.RowSel
            mCol = Grid.ColSel
            Grid.TextMatrix(mRow, mCol) = CmbForwader.text
            CmbForwader.Visible = False
            Grid.SetFocus
        End If
    End If
End Sub

Private Sub CmbForwader_LostFocus()
    CmbForwader.Visible = False
End Sub

Private Sub CmbFumi_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If CmbFumi.text <> "" Then
            mRow = Grid.RowSel
            mCol = Grid.ColSel
            Grid.TextMatrix(mRow, mCol) = CmbFumi.text
            CmbFumi.Visible = False
            Grid.SetFocus
        End If
    End If
End Sub

Private Sub CmbFumi_LostFocus()
    CmbFumi.Visible = False
End Sub

Private Sub cmbtype_change()
'    If cmbtype.Text = "EXPORT DOCUMENTATION" Then
'        CmbReason.Visible = False
'        Label1.Visible = False
'    Else
'        CmbReason.Visible = True
'        Label1.Visible = True
'    End If
End Sub

Private Sub cmbtype_Click()
cmbtype_change
End Sub

Private Sub cmbtype_LostFocus()
    cmbtype_change
End Sub

Private Sub cmdcancel_Click()
    cmbtype.Enabled = True
    'Unload Me
End Sub

Private Sub cmdExit_Click()
    Unload Me
   ' Unload FrmPassWord
   ' Unload frmmain
End Sub

Private Sub cmdGenerate_Click()
    Dim mRs As New ADODB.Recordset, mStr As String
    If cmbtype.text = "" Then Exit Sub
    cmbtype.Enabled = False
    Dim i As Integer
    i = 1
    Grid.Rows = 2
    Grid.Clear
   If OptAll.Value = True Then
       ' If cmbtype.Visible = "EXPORT DOCUMENTATION" Then
            mRs.Open "Select  ROW_NUMBER() Over (order By sales.type,Sales.srl) as Rn,Sales.Type +'^'+ Sales.Srl as Invno, (Select Country From Address Where Code = Sales.Code and Sno = Sales.AltAddress) as Country,(Select Name From Master Where Code = Sales.Code) as Party,Sales.Docdate as InvDate,Sales.Amt as InvAmt,Sales.totQty as Qty,Sales.Currrate,Sales.CurrName,isnull((Select Debit From Ledger Where Branch = Sales.Branch And YearCode=Sales.YearCode  And Type = Sales.Type And Prefix = Sales.Prefix And Srl = Sales.Srl And Sno = '00015'),0) as MiscAmt,AddonXS.F083,Sales.Amt1 as NetAmt,ltrim(rtrim(Replace(F159,'FOB ','')))  as F159 " _
            & " From Sales Left Outer Join AddonXS On Sales.Branch = AddonXS.Branch And Sales.YearCode = AddonXS.YearCode And Sales.Type = Addonxs.Type And Sales.Prefix = AddonXS.Prefix And Sales.Srl = Addonxs.Srl Where Sales.Docdate Between '" & Format(txtDateFrom.Value, "DD-MMM-YYYY") & "' And '" & Format(txtDateTo.Value, "DD-MMM-YYYY") & "' And Sales.Subtype in ('XS') Order by sales.Type, " _
            & " sales.srl ", CnnDatabase, adOpenStatic, adLockReadOnly
       ' Else
       '     mRs.Open "Select  ROW_NUMBER() Over (order By sales.type,Sales.srl) as Rn,Sales.Type +'^'+ Sales.Srl as Invno,(Select Country From Address Where Code = Sales.Code and Sno = Sales.AltAddress) as Country," _
       '         & "(Select Name From Master Where Code = Sales.Code)  as Party,Sales.Docdate as InvDate,Sales.Amt as InvAmt,Sales.totQty as Qty,Sales.Currrate,Sales.CurrName,isnull((Select Debit From Ledger Where Branch = Sales.Branch And YearCode=Sales.YearCode  And Type = Sales.Type And Prefix = Sales.Prefix  And Srl = Sales.Srl And Sno = '00015'),0) as MiscAmt,AddonXS.F083,Sales.Amt1 as NetAmt,F159 From Sales Left Outer Join AddonXS On Sales.Branch = AddonXS.Branch And Sales.YearCode = AddonXS.YearCode And Sales.Type = Addonxs.Type And Sales.Prefix = AddonXS.Prefix And Sales.Srl = Addonxs.Srl Where Sales.Docdate Between '" & Format(txtDateFrom.Value, "DD-MMM-YYYY") & "' And '" & Format(txtDateTo.Value, "DD-MMM-YYYY") & "' And Sales.Subtype in ('XS') And AddonXS.f114 ='" + CmbReason.text + "'  Order BY Sales.Type,Sales.Srl", CnnDatabase, adOpenStatic, adLockReadOnly
       ' End If
    ElseIf OptSub.Value = True Then
        If cmbtype.text = "EXPORT DOCUMENTATION" Then
            mRs.Open "Select  ROW_NUMBER() Over (order By sales.type,Sales.srl) as Rn,Sales.Type +'^'+ Sales.Srl as Invno,(Select Country From Address Where Code = Sales.Code and Sno = Sales.AltAddress) as Country, (Select Name From Master Where Code = Sales.Code) as  Party,Sales.Docdate as InvDate,Sales.Amt as InvAmt,Sales.totQty as Qty,Sales.Currrate,Sales.CurrName,isnull((Select Debit From Ledger Where Branch = Sales.Branch And YearCode=Sales.YearCode  And Type = Sales.Type And Prefix = Sales.Prefix  And Srl = Sales.Srl And Sno = '00015'),0) as MiscAmt,AddonXS.F083,Sales.Amt1 as NetAmt,ltrim(rtrim(Replace(F159,'FOB ',''))) as F159" _
                    & " From  Sales Left Outer Join AddonXS On Sales.Branch = AddonXS.Branch And Sales.YearCode = AddonXS.YearCode And Sales.Type = Addonxs.Type And Sales.Prefix = AddonXS.Prefix And Sales.Srl = Addonxs.Srl Inner jOin DocumentManage On Sales.Type+'^'+Sales.Srl = DocumentManage.InvNo And Sales.Docdate = Documentmanage.InvDate Where Sales.Docdate Between '" & Format(txtDateFrom.Value, "DD-MMM-YYYY") & "' And '" & Format(txtDateTo.Value, "DD-MMM-YYYY") & "' And Sales.Subtype in ( 'XS') And isnull(DocumentManage.claimsubmitdate,'') <>''  Order by sales.type,Sales.srl ", CnnDatabase, adOpenStatic, adLockReadOnly
        Else
            mRs.Open "Select  ROW_NUMBER() Over (order By sales.type,Sales.srl) as Rn,Sales.Type +'^'+ Sales.Srl as Invno, (Select Country From Address Where Code = Sales.Code and Sno = Sales.AltAddress) as Country,(Select Name From Master Where Code = Sales.Code) as Party,Sales.Docdate as InvDate,Sales.Amt as InvAmt,Sales.totQty as Qty,Sales.Currrate,Sales.CurrName,isnull((Select Debit From Ledger Where Branch = Sales.Branch And YearCode=Sales.YearCode  And Type = Sales.Type And Prefix = Sales.Prefix  And Srl = Sales.Srl And Sno = '00015'),0) as MiscAmt,AddonXS.F083,Sales.Amt1 as NetAmt,ltrim(rtrim(Replace(F159,'FOB ',''))) as F159" _
                & " From Sales Left Outer Join AddonXS On Sales.Branch = AddonXS.Branch And Sales.YearCode = AddonXS.YearCode And Sales.Type = Addonxs.Type And Sales.Prefix = AddonXS.Prefix And Sales.Srl = Addonxs.Srl Inner jOin DocumentManage On Sales.Type+'^'+Sales.Srl = DocumentManage.InvNo And Sales.Docdate = Documentmanage.InvDate Where Sales.Docdate Between '" & Format(txtDateFrom.Value, "DD-MMM-YYYY") & "' And '" & Format(txtDateTo.Value, "DD-MMM-YYYY") & "' And Sales.Subtype in ( 'XS') And DocumentManage.MEISSubmitdate <>''  Order by sales.type,Sales.srl   ", CnnDatabase, adOpenStatic, adLockReadOnly
        End If
    ElseIf OptPending.Value = True Then
        If cmbtype.text = "EXPORT DOCUMENTATION" Then
            mRs.Open "Select  ROW_NUMBER() Over (order By sales.type,Sales.srl) as Rn,Sales.Type +'^'+ Sales.Srl as Invno ,(Select Country From Address Where Code = Sales.Code and Sno = Sales.AltAddress) as Country,(Select Name From Master Where Code = Sales.Code)  as  Party,Sales.Docdate as InvDate,Sales.Amt as InvAmt,Sales.totQty as Qty,Sales.Currrate,Sales.CurrName,isnull((Select Debit From Ledger Where Branch = Sales.Branch And YearCode=Sales.YearCode  And Type = Sales.Type And Prefix = Sales.Prefix  And Srl = Sales.Srl And Sno = '00015'),0) as MiscAmt,AddonXS.F083,Sales.Amt1 as NetAmt,ltrim(rtrim(Replace(F159,'FOB ',''))) as F159 " _
            & " From Sales Left Outer Join AddonXS On Sales.Branch = AddonXS.Branch And Sales.YearCode = AddonXS.YearCode And Sales.Type = Addonxs.Type And Sales.Prefix = AddonXS.Prefix And Sales.Srl = Addonxs.Srl Left outer join DocumentManage On Sales.Type+'^'+Sales.Srl = DocumentManage.InvNo And Sales.Docdate = Documentmanage.InvDate Where Sales.Docdate Between '" & Format(txtDateFrom.Value, "DD-MMM-YYYY") & "' And '" & Format(txtDateTo.Value, "DD-MMM-YYYY") & "' And Sales.Subtype in ( 'XS') And   isnull(DocumentManage.claimsubmitdate,'') =''   Order by sales.type,Sales.srl  ", CnnDatabase, adOpenStatic, adLockReadOnly
        Else
           mRs.Open "Select  ROW_NUMBER() Over (order By sales.type,Sales.srl) as Rn,Sales.Type +'^'+ Sales.Srl as Invno,(Select Country From Address Where Code = Sales.Code and Sno = Sales.AltAddress) as Country,(Select Name From Master Where Code = Sales.Code)  as Party,Sales.Docdate as InvDate,Sales.Amt as InvAmt,Sales.totQty as Qty,Sales.Currrate,Sales.CurrName,isnull((Select Debit From Ledger Where Branch = Sales.Branch And YearCode=Sales.YearCode  And Type = Sales.Type And Prefix = Sales.Prefix  And Srl = Sales.Srl And Sno = '00015'),0) as MiscAmt,AddonXS.F083,Sales.Amt1 as NetAmt,ltrim(rtrim(Replace(F159,'FOB ',''))) as F159 " _
                    & "From Sales Left Outer Join AddonXS On Sales.Branch = AddonXS.Branch And Sales.YearCode = AddonXS.YearCode And Sales.Type = Addonxs.Type And Sales.Prefix = AddonXS.Prefix And Sales.Srl = Addonxs.Srl Left outer join DocumentManage On Sales.Type+'^'+Sales.Srl = DocumentManage.InvNo And Sales.Docdate = Documentmanage.InvDate Where Sales.Docdate Between '" & Format(txtDateFrom.Value, "DD-MMM-YYYY") & "' And '" & Format(txtDateTo.Value, "DD-MMM-YYYY") & "' And Sales.Subtype in ( 'XS')  And isnull(DocumentManage.MEISSubmitdate,'') = '' Order by sales.type,Sales.srl ", CnnDatabase, adOpenStatic, adLockReadOnly
            End If
    End If
    
    Grid.ColWidth(0) = 0
    'mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
    
    If cmbtype.text = "EXPORT DOCUMENTATION" Then
        Grid.Cols = 23
        Grid.TextMatrix(0, 1) = "Sr No."
        Grid.TextMatrix(0, 2) = "Invoice No."
        Grid.TextMatrix(0, 3) = "Invoice Date"
        Grid.TextMatrix(0, 4) = "Payment LC/T.T./ CAD"
        Grid.TextMatrix(0, 5) = "Party Name"
        Grid.TextMatrix(0, 6) = "Country"
        Grid.TextMatrix(0, 7) = "Currency"
        Grid.TextMatrix(0, 8) = "Curr Rate"
        Grid.TextMatrix(0, 9) = "Invoice Amt"
        Grid.TextMatrix(0, 10) = "CHA Name"
        Grid.TextMatrix(0, 11) = "Comm. Invoice"
        Grid.TextMatrix(0, 12) = "Packing List"
        Grid.TextMatrix(0, 13) = "Cert. Of Origin"
        Grid.TextMatrix(0, 14) = "Shipping Bill"
        Grid.TextMatrix(0, 15) = "GSP"
        Grid.TextMatrix(0, 16) = "Fumigation Certi."
        Grid.TextMatrix(0, 17) = "FORWARDER NAME"
        Grid.TextMatrix(0, 18) = "B/L"
        Grid.TextMatrix(0, 19) = "Inspection Certi."
        Grid.TextMatrix(0, 20) = "Insurance Certi."
        Grid.TextMatrix(0, 21) = "Doc.Submit Date"
        Grid.TextMatrix(0, 22) = "PORT Of Loading"
        Grid.FixedCols = 3
        
     ElseIf cmbtype.text = "PROOF OF EXPORT DOCUMENT & M.E." Then
        Grid.Cols = 20
        Grid.TextMatrix(0, 1) = "Sr No."
        Grid.TextMatrix(0, 2) = "Invoice No."
        Grid.TextMatrix(0, 3) = "Invoice Date"
        Grid.TextMatrix(0, 4) = "Party Name"
        Grid.TextMatrix(0, 5) = "Country"
        Grid.TextMatrix(0, 6) = "Currency"
        Grid.TextMatrix(0, 7) = "Curr Rate"
        Grid.TextMatrix(0, 8) = "Invoice Amt"
        Grid.TextMatrix(0, 9) = "Mate Receipt"
        Grid.TextMatrix(0, 10) = "ARE–1 BUFF COPY"
        Grid.TextMatrix(0, 11) = "ARE–1 WHITE COPY"
        Grid.TextMatrix(0, 12) = "EP COPY"
        Grid.TextMatrix(0, 13) = "Excise Sub.Date"
        Grid.TextMatrix(0, 14) = "Landing Certi."
        Grid.TextMatrix(0, 15) = "BRC"
        Grid.TextMatrix(0, 16) = "Net Amt"
        Grid.TextMatrix(0, 17) = "MEIS Amt"
        Grid.TextMatrix(0, 18) = "PORT of Loading"
        Grid.TextMatrix(0, 19) = "MEIS Submit Date"
           Grid.FixedCols = 3
     
    End If
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            If cmbtype.text = "EXPORT DOCUMENTATION" Then
                Grid.TextMatrix(i, 1) = mRs.Fields(0)
                Grid.TextMatrix(i, 2) = mRs!InvNo
                Grid.TextMatrix(i, 3) = mRs!InvDate
                Grid.TextMatrix(i, 4) = mRs!f083
                Grid.TextMatrix(i, 5) = mRs!Party
                Grid.TextMatrix(i, 6) = mRs!Country
                Grid.TextMatrix(i, 7) = mRs!CurrName
                Grid.TextMatrix(i, 8) = mRs!CurrRate
                Grid.TextMatrix(i, 9) = mRs!InvAmt
                Grid.TextMatrix(i, 22) = mRs!F159
            ElseIf cmbtype.text = "PROOF OF EXPORT DOCUMENT & M.E." Then
                Grid.TextMatrix(i, 1) = mRs.Fields(0)
                Grid.TextMatrix(i, 2) = mRs!InvNo
                Grid.TextMatrix(i, 3) = mRs!InvDate
                Grid.TextMatrix(i, 4) = mRs!Party
                Grid.TextMatrix(i, 5) = mRs!Country
                Grid.TextMatrix(i, 6) = mRs!CurrName
                Grid.TextMatrix(i, 7) = mRs!CurrRate
                Grid.TextMatrix(i, 8) = mRs!InvAmt
                Grid.TextMatrix(i, 16) = mRs!NetAmt
                Grid.TextMatrix(i, 17) = mRs!MISCAmt
                Grid.TextMatrix(i, 18) = mRs!F159
                
            End If
            i = i + 1
            Grid.Rows = Grid.Rows + 1
            mRs.MoveNext
        Loop
    Else
        MsgBox "No data found", vbOKOnly + vbInformation
        Grid.Clear
        Grid.Rows = 2
        Exit Sub
    End If
    mRs.Close
    i = 1
     For i = 1 To Grid.Rows - 1
        If Grid.TextMatrix(i, 1) <> "" Then
            mStr = "Select * from DocumentManage Where Branch = 'HO' And InvNo = '" + Grid.TextMatrix(i, 2) + "' And InvDate = '" + Format(Grid.TextMatrix(i, 3), "DD-MMM-YYYY") + "' And Dtype = '" + cmbtype.text + "'"
            mRs.Open mStr, CnnDatabase, adOpenDynamic, adLockReadOnly
            If mRs.EOF <> True Then
                If mRs!Dtype = "EXPORT DOCUMENTATION" Then
                     Grid.TextMatrix(i, 11) = mRs!CommInvoice
                     Grid.TextMatrix(i, 12) = mRs!PackingList
                     Grid.TextMatrix(i, 13) = mRs!CertiOfOrigin
                     Grid.TextMatrix(i, 14) = mRs!BillCopy
                     Grid.TextMatrix(i, 15) = mRs!GSP
                     Grid.TextMatrix(i, 16) = mRs!FumigatiionCerti
                     Grid.TextMatrix(i, 17) = mRs!forwader
                     Grid.TextMatrix(i, 10) = mRs!Cha
                     Grid.TextMatrix(i, 18) = mRs!BL
                     Grid.TextMatrix(i, 20) = mRs!Insurance
                     Grid.TextMatrix(i, 19) = mRs!Inspectioncerti
                     Grid.TextMatrix(i, 21) = Format(mRs!Claimsubmitdate, "DD/MM/YYYY")
                     Grid.TextMatrix(i, 22) = mRs!Port
                ElseIf cmbtype.text = "PROOF OF EXPORT DOCUMENT & M.E." Then
                        Grid.TextMatrix(i, 9) = mRs!Matereceipt
                        Grid.TextMatrix(i, 10) = mRs!Are1Buff
                        Grid.TextMatrix(i, 11) = mRs!Are1
                        Grid.TextMatrix(i, 12) = mRs!Epcopy
                        Grid.TextMatrix(i, 13) = IIf(Format(mRs!ExcSubmitdate, "DD/MM/YYYY") = "01/01/1900", "", Format(mRs!ExcSubmitdate, "DD/MM/YYYY"))
                        Grid.TextMatrix(i, 14) = mRs!LandingCerti
                        Grid.TextMatrix(i, 15) = mRs!BRC
                        Grid.TextMatrix(i, 18) = mRs!Port
                        Grid.TextMatrix(i, 19) = Format(mRs!MEISSubmitdate, "DD/MM/YYYY")
                End If
            Else
                If Grid.TextMatrix(i, 1) <> "" Then
                If UCase(cmbtype.text) = "EXPORT DOCUMENTATION" Then
                    Grid.TextMatrix(i, 10) = ""
                    Grid.TextMatrix(i, 11) = "No"
                    Grid.TextMatrix(i, 12) = "No"
                    Grid.TextMatrix(i, 13) = "No"
                    Grid.TextMatrix(i, 14) = "No"
                    Grid.TextMatrix(i, 15) = "No"
                    Grid.TextMatrix(i, 16) = "No"
                    Grid.TextMatrix(i, 17) = ""
                    Grid.TextMatrix(i, 18) = "No"
                    Grid.TextMatrix(i, 19) = "No"
                    Grid.TextMatrix(i, 20) = "No"
                 ElseIf cmbtype.text = "PROOF OF EXPORT DOCUMENT & M.E." Then
                     Grid.TextMatrix(i, 9) = "No"
                     Grid.TextMatrix(i, 10) = "No"
                     Grid.TextMatrix(i, 11) = "No"
                     Grid.TextMatrix(i, 12) = "No"
                     Grid.TextMatrix(i, 13) = ""
                     Grid.TextMatrix(i, 14) = "No"
                     Grid.TextMatrix(i, 15) = "No"
                     Grid.TextMatrix(i, 19) = ""
                End If
                End If
            End If
            mRs.Close
         End If
     Next
    
    Dim n As Integer
    Grid.ColWidth(0) = 4500
    For i = 1 To Grid.Cols - 1
        If cmbtype.text = "EXPORT DOCUMENTATION" Then
                If i <> 10 And i <> 17 Then
                    Grid.ColWidth(i) = TextWidth(Grid.TextMatrix(0, i)) + 200
                Else
                    Grid.ColWidth(i) = CmbChA.Width
                End If
        Else
                    Grid.ColWidth(i) = TextWidth(Grid.TextMatrix(0, i)) + 200
        End If
       ' grid.ColWidth(4) = 0
    Next
    
    FlexGrid_AutoSizeColumns Grid, Me
    
    Grid.ColWidth(0) = 0
    Grid.ColWidth(4) = 1500
    
    Grid.ColWidth(2) = 1200
    If cmbtype.text = "EXPORT DOCUMENTATION" Then
        Grid.ColWidth(10) = CmbChA.Width
        Grid.ColWidth(17) = CmbChA.Width
    End If
End Sub
Private Sub cmdsave_Click()
Dim i As Integer
Dim mRs As New ADODB.Recordset
For i = 1 To Grid.Rows - 1
    If cmbtype.text = "EXPORT DOCUMENTATION" Then
        Exportsave (i)
    ElseIf cmbtype.text = "PROOF OF EXPORT DOCUMENT & M.E." Then
                If Grid.TextMatrix(i, 1) <> "" Then
                CnnDatabase.Execute "Delete From DocumentManage Where Branch = 'HO' And Invno ='" + Grid.TextMatrix(i, 2) + "' And Invdate = '" + Format(Grid.TextMatrix(i, 3), "DD-MMM-YYYY") + "' And Dtype = '" + cmbtype.text + "'"
                OpenRsAdd mRs, "DocumentManage", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                    !userid = FrmPassWord.gUser
                    !Branch = "HO"
                    !Party = Grid.TextMatrix(i, 4)
                    !InvNo = Grid.TextMatrix(i, 2)
                    !InvDate = Format(Grid.TextMatrix(i, 3), "DD-MMM-YYYY")
                    !InvAmt = Val(Grid.TextMatrix(i, 8))
                    !Dtype = cmbtype.text
                    !Country = Grid.TextMatrix(i, 5)
                    !Matereceipt = Grid.TextMatrix(i, 9)
                    !Are1Buff = Grid.TextMatrix(i, 10)
                    !Are1 = Grid.TextMatrix(i, 11)
                    !Epcopy = Grid.TextMatrix(i, 12)
                    If Grid.TextMatrix(i, 13) <> "" Then
                        If Grid.TextMatrix(i, 9) = "Yes" And Grid.TextMatrix(i, 10) = "Yes" And Grid.TextMatrix(i, 11) = "Yes" And Grid.TextMatrix(i, 12) = "Yes" Then
                            !ExcSubmitdate = Grid.TextMatrix(i, 13)
                        Else
                        End If
                    End If
                    If Grid.TextMatrix(i, 19) <> "" Then
                        If Grid.TextMatrix(i, 9) = "Yes" And Grid.TextMatrix(i, 10) = "Yes" And Grid.TextMatrix(i, 11) = "Yes" And Grid.TextMatrix(i, 12) = "Yes" Then
                            !MEISSubmitdate = Grid.TextMatrix(i, 19)
                        Else
                        End If
                    End If
                    !LandingCerti = Grid.TextMatrix(i, 14)
                    !BRC = Grid.TextMatrix(i, 15)
                    !MISCAmt = Val(Grid.TextMatrix(i, 17))
                    !Port = Grid.TextMatrix(i, 18)
                    .Update
                End With
                mRs.Close
    End If

    End If
Next
    MsgBox "Saved Successfully", vbOKOnly + vbInformation
    Grid.Clear
    Grid.Rows = 2
    Grid.TextMatrix(1, 0) = ""
    Grid.TextMatrix(1, 1) = ""
    Grid.TextMatrix(1, 2) = ""
    Grid.TextMatrix(1, 3) = ""
    Grid.TextMatrix(1, 4) = ""
    Grid.TextMatrix(1, 5) = ""
    Grid.TextMatrix(1, 6) = ""
    Grid.TextMatrix(1, 7) = ""
    Grid.TextMatrix(1, 8) = ""
    Grid.TextMatrix(1, 9) = ""
    Grid.TextMatrix(1, 10) = ""
    Grid.TextMatrix(1, 11) = ""
    Grid.TextMatrix(1, 12) = ""
    Grid.TextMatrix(1, 13) = ""
    Grid.TextMatrix(1, 14) = ""
    Grid.TextMatrix(1, 15) = ""
    Grid.TextMatrix(1, 16) = ""
    Grid.TextMatrix(1, 17) = ""
End Sub
Private Sub Form_Load()
   ' Me.Width = 13920
   ' Me.Height = 8700
   Me.Width = Screen.Width - 1000
   Me.Height = Screen.Height - 1000
   
   Shape2.Width = Me.Width
   
   cmdexit.Left = Me.Width - (cmdexit.Width + 250)
   
   Grid.Width = Me.Width - 1000
   Grid.Height = Me.Height - 2500
    Me.txtDateFrom.Value = Now
    Me.txtDateTo.Value = Now
    If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'DocumentManage'") = "" Then
        CnnDatabase.Execute "Create Table DocumentManage (UserId varchar(100),Branch Varchar(6), Invno Varchar(10),InvDate Datetime,InvAmt money,ExcAmt Money,ClaimSubDueDate varchar(50),CommInvoice varchar(3),PackingList varchar(3),BL varchar(3),CertiOfOrigin varchar(3),GSP varchar(3),BillCopy varchar(3),FumigatiionCerti varchar(3),CustomStampInvoice varchar(3),EPCopy varchar(3),ARE1 varchar(3),MateReceipt varchar(3),ClaimSubmitDate varchar(50),CHA varchar(254),Forwader Varchar(254),Fumigation varchar(254),CHA1 varchar(254),CHA2 varchar(254),DType varchar(100),Inspectioncerti varchar(10)) "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='ExcType'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add Exctype varchar(100)"
        CnnDatabase.Execute "Update DocumentManage Set Exctype= '' "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='Party'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add Party varchar(254)"
        CnnDatabase.Execute "Update DocumentManage Set Party= '' "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='MISCAmt'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add MISCAmt Money"
        CnnDatabase.Execute "Update DocumentManage Set MISCAmt= 0 "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='ARE1Buff'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add ARE1Buff Varchar(10)"
        CnnDatabase.Execute "Update DocumentManage Set ARE1Buff = '' "
    End If
    
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='LandingCerti'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add LandingCerti Varchar(10)"
        CnnDatabase.Execute "Update DocumentManage Set LandingCerti = '' "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='BRC'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add BRC Varchar(10)"
        CnnDatabase.Execute "Update DocumentManage Set BRC = '' "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='Insurance'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add Insurance Varchar(10)"
        CnnDatabase.Execute "Update DocumentManage Set Insurance = '' "
    End If
    
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='ExcSubmitDate'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add ExcSubmitDate Datetime"
        CnnDatabase.Execute "Update DocumentManage Set ExcSubmitDate= '' "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='Country'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add Country varchar(100)"
        CnnDatabase.Execute "Update DocumentManage Set Country= '' "
    End If
    
    
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='PORT'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add PORT varchar(254)"
        CnnDatabase.Execute "Update DocumentManage Set PORT= '' "
    End If
    
    
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='LICNO'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add LICNO varchar(254)"
        CnnDatabase.Execute "Update DocumentManage Set LICNO= '' "
    End If
    
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'DocumentManage'  And COLUMN_NAME ='MEISSubmitDate'") = "" Then
        CnnDatabase.Execute "Alter Table DocumentManage Add MEISSubmitDate Varchar(50)"
        CnnDatabase.Execute "Update DocumentManage Set MEISSubmitDate = '' "
    End If
    
    'Insurance
    
    Call comboboxaddfromdata(CmbReason, "Select Distinct F114 From AddonXS Where YearCode>='00101042015'", "F114")
    Call comboboxaddfromdata(CmbChA, "Select Name From Master Where Code In (Select code from Addon@A Where f007 = 'CHA')", "Name")
    Call comboboxaddfromdata(CmbForwader, "Select Name From Master Where Code In (Select code from Addon@A Where f007 = 'Forwader')", "Name")
    Call comboboxaddfromdata(CmbFumi, "Select Name From Master Where Code In (Select code from Addon@A Where f007 = 'Fumigation Vendor')", "Name")
    
    If UCase(FrmPassWord.gUser) = "SUPER" Then
        cmbtype.AddItem "EXPORT DOCUMENTATION"
        cmbtype.AddItem "PROOF OF EXPORT DOCUMENT & M.E."
    Else
        Dim mCn As New ADODB.Connection
        mCn.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb"
        Dim rsmain As New ADODB.Recordset
        rsmain.CursorLocation = adUseClient
        
        rsmain.Open "Select * from Userid Where Id ='" + FrmPassWord.gUser + "'", mCn, adOpenKeyset, adLockPessimistic
        If rsmain.EOF = False Then
            Do While rsmain.EOF <> True
                If rsmain!Allow = True Then
                    cmbtype.AddItem rsmain!Descr
                End If
                rsmain.MoveNext
            Loop
        End If
        rsmain.Close
    End If
    
End Sub
Private Sub Grid_DblClick()
    mCol = Grid.ColSel
    mRow = Grid.RowSel
    If mRow = 0 Then Exit Sub
    If Grid.TextMatrix(mRow, 1) = "" Then Exit Sub
    txtValue.Visible = False
    CmbForwader.Visible = False
    CmbChA.Visible = False
    CmbFumi.Visible = False
    If UCase(cmbtype.text) = "EXPORT DOCUMENTATION" Then
        If mCol >= 10 And mCol <= 22 Then
            If mCol = 21 Then
                    Grid.Row = mRow: Grid.Col = mCol
                    txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
                    If Grid.TextMatrix(mRow, mCol) <> "" Then
                        txtValue.text = Format(Grid.TextMatrix(mRow, mCol), "DD/MM/YYYY")
                    Else
                        txtValue.text = Format(Now, "DD/MM/YYYY")
                    End If
                    txtValue.Visible = True
                    txtValue.SetFocus
            ElseIf mCol = 10 Then
                    Grid.Row = mRow: Grid.Col = mCol
                    ComboDataSelect CmbChA, Grid.TextMatrix(mRow, mCol)
                    CmbChA.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth
                    CmbChA.Visible = True
                    CmbChA.SetFocus
            ElseIf mCol = 17 Then ' farwaders
                    Grid.Row = mRow: Grid.Col = mCol
                    CmbForwader.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth
                    ComboDataSelect CmbForwader, Grid.TextMatrix(mRow, mCol)
                    CmbForwader.Visible = True
                    CmbForwader.SetFocus
            ElseIf mCol = 22 Then
                Grid.Row = mRow: Grid.Col = mCol
                txtValue1.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
                txtValue1.text = Grid.TextMatrix(mRow, mCol)
                txtValue1.Visible = True
                txtValue1.SetFocus
        
            Else
                Grid.TextMatrix(mRow, mCol) = IIf(Grid.TextMatrix(mRow, mCol) = "Yes", "No", "Yes")
                Grid.Col = mCol
                Grid.Row = mRow
                Grid.CellBackColor = vbGreen
                txtValue1.Visible = False
            End If
        End If
    Else
        If mCol >= 9 And mCol <= 15 Then
            If mCol = 13 Then
                Grid.Row = mRow: Grid.Col = mCol
                txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
                If Grid.TextMatrix(mRow, mCol) <> "" Then
                    txtValue.text = Format(Grid.TextMatrix(mRow, mCol), "DD/MM/YYYY")
                Else
                    txtValue.text = Format(Now, "DD/MM/YYYY")
                End If
                txtValue.Visible = True
                txtValue.SetFocus
            Else
                Grid.TextMatrix(mRow, mCol) = IIf(Grid.TextMatrix(mRow, mCol) = "Yes", "No", "Yes")
                Grid.Col = mCol
                Grid.Row = mRow
                Grid.CellBackColor = vbGreen
            End If
        End If
        If mCol = "19" Then
                Grid.Row = mRow: Grid.Col = mCol
                txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
                If Grid.TextMatrix(mRow, mCol) <> "" Then
                    txtValue.text = Format(Grid.TextMatrix(mRow, mCol), "DD/MM/YYYY")
                Else
                    txtValue.text = Format(Now, "DD/MM/YYYY")
                End If
                txtValue.Visible = True
                txtValue.SetFocus
        End If
        If mCol = 18 Then
                Grid.Row = mRow: Grid.Col = mCol
                txtValue1.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
                txtValue1.text = Grid.TextMatrix(mRow, mCol)
                txtValue1.Visible = True
                txtValue1.SetFocus
        End If
    End If
End Sub
Private Sub Option1_Click()
'     cmdGenerate_Click
End Sub

Private Sub Grid_KeyPress(KeyAscii As Integer)
    If KeyAscii = 32 Then
        Grid_DblClick
    End If
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If IsDate(txtValue.text) = False Then
            MsgBox "Not date format", vbOKOnly + vbInformation
            txtValue.SetFocus
            Exit Sub
        End If
        mRow = Grid.RowSel
        mCol = Grid.ColSel
        Grid.TextMatrix(mRow, mCol) = Format(txtValue.text, "DD-MMM-YYYY")
        txtValue.Visible = False
        Grid.SetFocus
    End If
End Sub

Private Function Exportsave(i As Integer)
    Dim mRs As New ADODB.Recordset
    If Grid.TextMatrix(i, 1) <> "" Then
        CnnDatabase.Execute "Delete From DocumentManage Where Branch = 'HO' And Invno ='" + Grid.TextMatrix(i, 2) + "' And Invdate = '" + Format(Grid.TextMatrix(i, 3), "DD-MMM-YYYY") + "' And Dtype = '" + cmbtype.text + "'"
        OpenRsAdd mRs, "DocumentManage", ""
        With mRs
            .AddNew
            NullValueChange mRs
            !userid = FrmPassWord.gUser
            !Branch = "HO"
            !Party = Grid.TextMatrix(i, 5)
            !InvNo = Grid.TextMatrix(i, 2)
            !InvDate = Format(Grid.TextMatrix(i, 3), "DD-MMM-YYYY")
            !InvAmt = Val(Grid.TextMatrix(i, 9))
            !CommInvoice = Grid.TextMatrix(i, 11)
            !PackingList = Grid.TextMatrix(i, 12)
            !CertiOfOrigin = Grid.TextMatrix(i, 13)
            !BillCopy = Grid.TextMatrix(i, 14)
            !GSP = Grid.TextMatrix(i, 15)
            !FumigatiionCerti = Grid.TextMatrix(i, 16)
            !forwader = Grid.TextMatrix(i, 17)
            !Cha = Grid.TextMatrix(i, 10)
            !BL = Grid.TextMatrix(i, 18)
            !Insurance = Grid.TextMatrix(i, 20)
            !Inspectioncerti = Grid.TextMatrix(i, 19)
            !Country = Grid.TextMatrix(i, 6)
            !Port = Grid.TextMatrix(i, 22)
            If Grid.TextMatrix(i, 21) <> "" Then
                If Grid.TextMatrix(i, 11) = "Yes" And Grid.TextMatrix(i, 12) = "Yes" And Grid.TextMatrix(i, 13) = "Yes" And Grid.TextMatrix(i, 14) = "Yes" And Grid.TextMatrix(i, 15) = "Yes" And Grid.TextMatrix(i, 16) = "Yes" And Grid.TextMatrix(i, 13) = "Yes" And Grid.TextMatrix(i, 15) = "Yes" And Grid.TextMatrix(i, 20) = "Yes" And Grid.TextMatrix(i, 18) = "Yes" And Grid.TextMatrix(i, 19) = "Yes" Then
                    !Claimsubmitdate = Format(Grid.TextMatrix(i, 21), "DD-MMM-YYYY")
                End If
            End If
            !Dtype = cmbtype.text
            .Update
        End With
        mRs.Close
    End If

End Function


Public Sub FlexGrid_AutoSizeColumns(ByRef pGrid As MSHFlexGrid, _
                                    ByRef pForm As Form, _
                                    Optional ByVal pIncludeHeaderRows As Boolean = True, _
                                    Optional ByVal pAllowShrink As Boolean = True, _
                                    Optional ByVal pMinCol As Long = 0, _
                                    Optional ByVal pMaxCol As Long = -1, _
                                    Optional ByVal pBorderSize As Long = 8)
'Set flexgrid column widths to the minimum for viewing all text
 
'Note that this will not be accurate if Cells have different fonts,
'or if .FontWidth (or .CellFontWidth) has been set
 
'Parameters:
'  pGrid              - the grid to work with
'  pForm              - the form the grid is on
'  pIncludeHeaderRows - whether to take the width of text in FixedRows into account
'  pAllowShrink       - allow column widths to get smaller than current?
'  pMinCol            - the first column to work with
'  pMaxCol            - the last column to work with (-1 means the right-most column)
'  pBorderSize        - the number of pixels used as a border around text (seems like 8 to me!)
 
Dim lngMinCol As Long, lngMaxCol As Long, lngCurrRow As Long
Dim lngMinRow As Long, lngMaxRow As Long, lngCurrCol As Long
Dim lngMaxWidth As Long, lngCurrWidth As Long
Dim fntFormFont As StdFont
 
                            'Store current form font (so can restore later)
  Set fntFormFont = New StdFont
  Call CopyFont(pForm.Font, fntFormFont)
                            'Set font of form to same as grid, to get accurate values
  Call CopyFont(pGrid.Font, pForm.Font)
 
  With pGrid                'Set rows/columns to check
    lngMinCol = pMinCol
    lngMaxCol = IIf(pMaxCol = -1, .Cols - 1, pMaxCol)
    lngMinRow = IIf(pIncludeHeaderRows, 0, .FixedRows)
    lngMaxRow = .Rows - 1
                            'For each column in specified range..
    For lngCurrCol = lngMinCol To lngMaxCol
                                                '..set min allowed size based on options
      lngMaxWidth = IIf(pAllowShrink, 0, pForm.ScaleX(.ColWidth(lngCurrCol), vbTwips, pForm.ScaleMode))
 
      For lngCurrRow = lngMinRow To lngMaxRow   '..find widest text (in scalemode of the form)
        lngCurrWidth = pForm.TextWidth(.TextMatrix(lngCurrRow, lngCurrCol))
        If lngMaxWidth < lngCurrWidth Then lngMaxWidth = lngCurrWidth
      Next lngCurrRow
                                                '..as the scalemode of the form may differ, convert to twips
      lngMaxWidth = pForm.ScaleX(lngMaxWidth, pForm.ScaleMode, vbTwips)
                                                '..resize the column as apt (with specified border size)
      .ColWidth(lngCurrCol) = lngMaxWidth + (pBorderSize * Screen.TwipsPerPixelX)
    Next lngCurrCol
  End With
                            'Restore form font
  Call CopyFont(fntFormFont, pForm.Font)
 
End Sub
 
 
Public Sub CopyFont(ByVal pFontFrom As StdFont, ByRef pFontTo As StdFont)
'Copy the properties of a font object to another
 
  With pFontFrom
    pFontTo.Bold = .Bold
    pFontTo.Charset = .Charset
    pFontTo.Italic = .Italic
    pFontTo.Name = .Name
    pFontTo.Size = .Size
    pFontTo.Strikethrough = .Strikethrough
    pFontTo.Underline = .Underline
    pFontTo.Weight = .Weight
  End With
 
End Sub

Private Sub txtValue1_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
        mRow = Grid.RowSel
        mCol = Grid.ColSel
        Grid.TextMatrix(mRow, mCol) = txtValue1.text
        txtValue1.Visible = False
        Grid.SetFocus
    End If
End Sub
