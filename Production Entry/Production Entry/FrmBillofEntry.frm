VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2olds.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmBillofEntry 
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
   Begin VB.ComboBox CmbValue 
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
      TabIndex        =   11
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
      RowHeightMin    =   400
      BackColorFixed  =   16761024
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   $"FrmBillofEntry.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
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
         ItemData        =   "FrmBillofEntry.frx":010E
         Left            =   8880
         List            =   "FrmBillofEntry.frx":0110
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   14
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
            TabIndex        =   18
            Top             =   120
            Value           =   -1  'True
            Width           =   855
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
            TabIndex        =   17
            Top             =   120
            Width           =   1095
         End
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
            TabIndex        =   16
            Top             =   120
            Width           =   1095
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
         Format          =   39976961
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
         Format          =   39976961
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
         TabIndex        =   15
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
      Picture         =   "FrmBillofEntry.frx":0112
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   920300
   End
   Begin XButtons.XButton cmdGenerate 
      Height          =   465
      Left            =   240
      TabIndex        =   1
      Top             =   1680
      Width           =   1470
      _ExtentX        =   2593
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Generate"
      Picture         =   "FrmBillofEntry.frx":066C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   920300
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
      Picture         =   "FrmBillofEntry.frx":0A3E
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   920300
   End
   Begin XButtons.XButton cmdexit 
      Height          =   492
      Left            =   13200
      TabIndex        =   13
      Top             =   0
      Width           =   500
      _ExtentX        =   900
      _ExtentY        =   873
      ForeColor       =   0
      ImageLeft       =   6.533
      Picture         =   "FrmBillofEntry.frx":0F98
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   920300
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Bill of Entry"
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
      TabIndex        =   12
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
Attribute VB_Name = "FrmBillofEntry"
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
End Sub

Private Sub cmdexit_Click()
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
    Dim mtype As String
    mtype = Right(cmbtype, 3)
   If OptAll.Value = True Then
            mRs.Open "Select  ROW_NUMBER() Over (order By Purchase.type,Purchase.srl) as Rn,Purchase.Type +'-'+ Purchase.Srl as Invno,(Select Name From Master Where Code = Purchase.Code) as Party," _
            & " Purchase.Docdate as InvDate,Purchase.Amt as InvAmt,Purchase.Currrate,Purchase.CurrName,Purchase.Billnumber,Purchase.Billdate,Purchase.TaxCode, " _
            & " Isnull(BillofEntry.BillOfEntryNo,'') as BillOfEntryNo,Isnull(BillOfEntry.BillOfEntryDate,'') as BillofEntryDate,isnull(BillOfEntry.BankRef,'') as BankRef,IsNUll(BillOfEntry.SubNotes,'') as SubNotes " _
            & " From Purchase Left Outer Join BillOfEntry On Purchase.Type+'-'+Purchase.Srl = BillofEntry.InvNo And Purchase.Docdate = BillofEntry.InvDate " _
            & " Where Purchase.Docdate Between '" & Format(txtDateFrom.Value, "DD-MMM-YYYY") & "' And '" & Format(txtDateTo.Value, "DD-MMM-YYYY") & "' And Purchase.Type in ('" + mtype + "')  " _
            & " Order By Purchase.Type,Purchase.srl ", CnnDatabase, adOpenStatic, adLockReadOnly
   ElseIf OptPending.Value = True Then
            mRs.Open "Select  ROW_NUMBER() Over (order By Purchase.type,Purchase.srl) as Rn,Purchase.Type +'-'+ Purchase.Srl as Invno,(Select Name From Master Where Code = Purchase.Code) as Party," _
            & " Purchase.Docdate as InvDate,Purchase.Amt as InvAmt,Purchase.Currrate,Purchase.CurrName,Purchase.Billnumber,Purchase.Billdate,Purchase.TaxCode, " _
            & " Isnull(BillofEntry.BillOfEntryNo,'') as BillOfEntryNo,Isnull(BillOfEntry.BillOfEntryDate,'') as BillofEntryDate,isnull(BillOfEntry.BankRef,'') as BankRef,IsNUll(BillOfEntry.SubNotes,'') as SubNotes " _
            & " From Purchase Left Outer Join BillOfEntry On Purchase.Type+'-'+Purchase.Srl = BillofEntry.InvNo And Purchase.Docdate = BillofEntry.InvDate " _
            & " Where Purchase.Docdate Between '" & Format(txtDateFrom.Value, "DD-MMM-YYYY") & "' And '" & Format(txtDateTo.Value, "DD-MMM-YYYY") & "' And Purchase.Type in ('" + mtype + "')  and Isnull(Billofentry.InvNo,'')='' " _
            & " Order By Purchase.Type,Purchase.srl ", CnnDatabase, adOpenStatic, adLockReadOnly
   ElseIf OptSub.Value = True Then
            mRs.Open "Select  ROW_NUMBER() Over (order By Purchase.type,Purchase.srl) as Rn,Purchase.Type +'-'+ Purchase.Srl as Invno,(Select Name From Master Where Code = Purchase.Code) as Party," _
            & " Purchase.Docdate as InvDate,Purchase.Amt as InvAmt,Purchase.Currrate,Purchase.CurrName,Purchase.Billnumber,Purchase.Billdate,Purchase.TaxCode, " _
            & " Isnull(BillofEntry.BillOfEntryNo,'') as BillOfEntryNo,Isnull(BillOfEntry.BillOfEntryDate,'') as BillofEntryDate,isnull(BillOfEntry.BankRef,'') as BankRef,IsNUll(BillOfEntry.SubNotes,'') as SubNotes " _
            & " From Purchase Left Outer Join BillOfEntry On Purchase.Type+'-'+Purchase.Srl = BillofEntry.InvNo And Purchase.Docdate = BillofEntry.InvDate " _
            & " Where Purchase.Docdate Between '" & Format(txtDateFrom.Value, "DD-MMM-YYYY") & "' And '" & Format(txtDateTo.Value, "DD-MMM-YYYY") & "' And Purchase.Type in ('" + mtype + "')  and Isnull(Billofentry.InvNo,'')<>'' " _
            & " Order By Purchase.Type,Purchase.srl ", CnnDatabase, adOpenStatic, adLockReadOnly
   End If
   
    Grid.Cols = 13
    Grid.ColWidth(0) = 0
    Grid.FormatString = "Serial            |            Doc.Date|             Bill No.    |              Bill Date     |                                             Party                |Tax Code|Bill Of Entry No.|Bill Of Entry Date|USD Amt  |  USD Rate|INR Amt    |Bank Ref. |  Sub Notes    | "
    
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Grid.TextMatrix(i, 0) = mRs!InvNo
            Grid.TextMatrix(i, 1) = mRs!InvDate
            Grid.TextMatrix(i, 2) = mRs!BillNumber
            Grid.TextMatrix(i, 3) = mRs!BillDate
            Grid.TextMatrix(i, 4) = mRs!Party
            Grid.TextMatrix(i, 5) = mRs!taxcode
            Grid.TextMatrix(i, 6) = mRs!BillOfEntryNo
            Grid.TextMatrix(i, 7) = IIf(mRs!BillOfentrydate = "01/01/1900", "", mRs!BillOfentrydate)
            If UCase(mRs!CurrName) = "INR" Then
                Grid.TextMatrix(i, 8) = 0
                Grid.TextMatrix(i, 9) = 0
            Else
                Grid.TextMatrix(i, 8) = Round(mRs!InvAmt / mRs!CurrRate, 2)
                Grid.TextMatrix(i, 9) = mRs!CurrRate
            End If
            Grid.TextMatrix(i, 10) = mRs!InvAmt
            Grid.TextMatrix(i, 11) = mRs!BankRef
            Grid.TextMatrix(i, 12) = mRs!SubNotes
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
    FlexGrid_AutoSizeColumns Grid, Me
    Grid.ColWidth(11) = 2500
    Grid.ColWidth(12) = 2500
End Sub
Private Sub cmdsave_Click()
Dim i As Integer, mtype As String

mtype = Right(cmbtype.text, 3)

Dim mRs As New ADODB.Recordset
    For i = 1 To Grid.Rows - 1
        If Grid.TextMatrix(i, 6) <> "" Then
            Dim mBillNo As String
            mBillNo = CStr(Grid.TextMatrix(i, 0))
            CnnDatabase.Execute "Delete From BillOfEntry Where Branch = 'HO' And Invno ='" + mBillNo + "' And Invdate = '" + Format(Grid.TextMatrix(i, 1), "DD-MMM-YYYY") + "'"
                OpenRsAdd mRs, "BillOfEntry", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                    !userid = FrmPassWord.gUser
                    !InvNo = Grid.TextMatrix(i, 0)
                    !InvDate = Format(Grid.TextMatrix(i, 1), "DD-MMM-YYYY")
                    !BillNo = Grid.TextMatrix(i, 2)
                    If Grid.TextMatrix(i, 3) <> "" Then
                        !BillDate = Format(Grid.TextMatrix(i, 3), "DD-MMM-YYYY")
                    End If
                    !PartyName = Grid.TextMatrix(i, 4)
                    !taxcode = Grid.TextMatrix(i, 5)
                    !BillOfEntryNo = Grid.TextMatrix(i, 6)
                    If Grid.TextMatrix(i, 7) <> "" Then
                        !BillOfentrydate = Format(Grid.TextMatrix(i, 7), "DD-MMM-YYYY")
                    End If
                    !USDAmt = Val(Grid.TextMatrix(i, 8))
                    !USDRate = Val(Grid.TextMatrix(i, 9))
                    !BillAMt = Val(Grid.TextMatrix(i, 10))
                    !BankRef = Grid.TextMatrix(i, 11)
                    !SubNotes = Grid.TextMatrix(i, 12)
                    .Update
                End With
                    mRs.Close
                'End With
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
End Sub
Private Sub Form_Load()
   Me.Width = Screen.Width - 1000
   Me.Height = Screen.Height - 1000
   Shape2.Width = Me.Width
   cmdexit.Left = Me.Width - (cmdexit.Width + 250)
   Grid.Width = Me.Width - 1000
    Grid.Height = Me.Height - 2500
    Me.txtDateFrom.Value = Now
    Me.txtDateTo.Value = Now
    If FindValue("SELECT Distinct isnull(Table_Name,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'BillOfEntry'") = "" Then
        CnnDatabase.Execute "Create Table BillOfEntry (UserId varchar(100),Branch Varchar(6), Invno Varchar(50),InvDate Datetime,BillNo varchar(100),BillDate Datetime,PartyName Varchar(254),TaxCode varchar(50),BillofEntryNo varchar(254),BillOfEntryDate Datetime,USDAmt money,USDRate Money,BillAmt Money,Bankref varchar(254),SubNotes text) "
    End If
    Dim mBilltype As String
    mBilltype = ReadFile1(App.Path + "\TfatBillType.inf")
        Dim rsmain As New ADODB.Recordset
        rsmain.CursorLocation = adUseClient

        rsmain.Open "Select Name+'-'+Code as billtype from Doctypes  Where Branch='HO' And Subtype in ('RP','IM') and Code in (" + mBilltype + ") ", CnnDatabase, adOpenKeyset, adLockPessimistic
        If rsmain.EOF = False Then
            Do While rsmain.EOF <> True
                cmbtype.AddItem rsmain!billtype
                rsmain.MoveNext
            Loop
        End If
        rsmain.Close
End Sub
Private Sub Grid_DblClick()
    mCol = Grid.ColSel
    mRow = Grid.RowSel
    If mRow = 0 Then Exit Sub
    If Grid.TextMatrix(mRow, 1) = "" Then Exit Sub
    txtValue.Visible = False
        If mCol = 6 Or mCol = 7 Or mCol = 11 Or mCol = 12 Then
            If mCol = 7 Then
                    Grid.Row = mRow: Grid.Col = mCol
                    txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
                    If Grid.TextMatrix(mRow, mCol) <> "" Then
                        txtValue.text = Format(Grid.TextMatrix(mRow, mCol), "DD/MM/YYYY")
                    Else
                        txtValue.text = Format(Now, "DD/MM/YYYY")
                    End If
                    txtValue.Visible = True
                    txtValue.SetFocus
            ElseIf mCol = 6 Or mCol = 11 Or mCol = 12 Then
                    Grid.Row = mRow: Grid.Col = mCol
                    txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
                    txtValue.text = Grid.TextMatrix(mRow, mCol)
                    txtValue.Visible = True
                    txtValue.SetFocus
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
        mRow = Grid.RowSel
        mCol = Grid.ColSel
        If mCol = 7 Then
            If IsDate(txtValue.text) = False Then
                MsgBox "Not date format", vbOKOnly + vbInformation
                txtValue.SetFocus
                Exit Sub
            End If
            Grid.TextMatrix(mRow, mCol) = Format(txtValue.text, "DD-MMM-YYYY")
        Else
            Grid.TextMatrix(mRow, mCol) = txtValue.text
        End If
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

Private Sub txtValue_LostFocus()
    txtValue_KeyPress (13)
End Sub
