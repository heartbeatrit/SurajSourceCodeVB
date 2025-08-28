VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmPayslip 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   9315
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   14550
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9315
   ScaleWidth      =   14550
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   120
      Picture         =   "frmPaySlip.frx":0000
      ScaleHeight     =   345
      ScaleWidth      =   465
      TabIndex        =   18
      Top             =   -120
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.PictureBox Picture4 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      ForeColor       =   &H80000008&
      Height          =   1275
      Left            =   120
      ScaleHeight     =   1245
      ScaleWidth      =   14145
      TabIndex        =   0
      Top             =   720
      Width           =   14175
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   9360
         ScaleHeight     =   495
         ScaleWidth      =   4095
         TabIndex        =   13
         Top             =   120
         Width           =   4095
         Begin VB.OptionButton OptTransfer 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Caption         =   "Transfer"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   3240
            TabIndex        =   17
            Top             =   120
            Width           =   975
         End
         Begin VB.OptionButton OptCheque 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Caption         =   "Cheque"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   2280
            TabIndex        =   16
            Top             =   120
            Width           =   975
         End
         Begin VB.OptionButton OptCash 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            Caption         =   "Cash"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   1440
            TabIndex        =   15
            Top             =   120
            Width           =   975
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Payment Mode"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   14
            Top             =   120
            Width           =   1455
         End
      End
      Begin VB.CheckBox ChkDept 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Department"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   270
         Left            =   4440
         TabIndex        =   7
         Top             =   240
         Width           =   1455
      End
      Begin VB.ComboBox CmbDepartment 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "frmPaySlip.frx":0645
         Left            =   6000
         List            =   "frmPaySlip.frx":064F
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   240
         Width           =   3015
      End
      Begin VB.ComboBox CmbShift 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "frmPaySlip.frx":065C
         Left            =   6000
         List            =   "frmPaySlip.frx":0666
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   720
         Width           =   1455
      End
      Begin VB.CheckBox chkShift 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Shift"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   270
         Left            =   4440
         TabIndex        =   4
         Top             =   720
         Width           =   855
      End
      Begin VB.TextBox txtpresentDays 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   10680
         TabIndex        =   3
         Top             =   1800
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.ComboBox dbcMonth 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "frmPaySlip.frx":0673
         Left            =   1680
         List            =   "frmPaySlip.frx":069B
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   240
         Width           =   1035
      End
      Begin VB.ComboBox dbcYr 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         ItemData        =   "frmPaySlip.frx":06DB
         Left            =   1650
         List            =   "frmPaySlip.frx":074B
         TabIndex        =   1
         Text            =   "Combo1"
         Top             =   720
         Width           =   1095
      End
      Begin XButtons.XButton CmdGenerate 
         Height          =   465
         Left            =   12480
         TabIndex        =   12
         Top             =   720
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Refresh"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   462346
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Holidays"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Index           =   1
         Left            =   9480
         TabIndex        =   10
         Top             =   1800
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Month"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Index           =   0
         Left            =   240
         TabIndex        =   9
         Top             =   240
         Width           =   540
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Year"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Index           =   31
         Left            =   225
         TabIndex        =   8
         Top             =   720
         Width           =   375
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grid 
      Height          =   6375
      Left            =   120
      TabIndex        =   11
      Top             =   2160
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   11245
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   350
      BackColorFixed  =   15521442
      BackColorBkg    =   16777215
      GridColorFixed  =   0
      GridLinesFixed  =   1
      AllowUserResizing=   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   13275
      TabIndex        =   19
      Top             =   8805
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "frmPaySlip.frx":0827
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1573600
   End
   Begin XButtons.XButton CmdPrint 
      Height          =   465
      Left            =   12240
      TabIndex        =   20
      Top             =   8805
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "frmPaySlip.frx":0FE5
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1573600
   End
   Begin XButtons.XButton CmdExit 
      Height          =   525
      Left            =   14040
      TabIndex        =   21
      Top             =   0
      Width           =   510
      _ExtentX        =   900
      _ExtentY        =   926
      ForeColor       =   0
      ImageLeft       =   7
      Picture         =   "frmPaySlip.frx":161F
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1573600
   End
   Begin XButtons.XButton XButton1 
      Height          =   465
      Left            =   120
      TabIndex        =   22
      Top             =   8805
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Select All"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1573600
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   615
      Left            =   0
      Top             =   8760
      Width           =   14655
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   525
      Left            =   0
      Top             =   0
      Width           =   14655
   End
End
Attribute VB_Name = "FrmPayslip"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancel_Click()
    Unload Me
    Unload frmmain
End Sub

Private Sub cmdexit_Click()
    Unload Me
    Unload frmmain
End Sub

Private Sub cmdGenerate_Click()
    Dim mStr As String
    Dim mMon As String
    mMon = dbcMonth.ListIndex + 1
    Dim mRs As New ADODB.Recordset
    Dim mMode As String
    If OptCash.Value = True Then
        mMode = "0"
    ElseIf OptCheque.Value = True Then
        mMode = "1"
    ElseIf OptTransfer.Value = True Then
        mMode = "2"
    Else
        MsgBox "Payment mode not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    mStr = " Select '' as Srno,isnull((Select isnull(name,'') from master where code = M.Bkcode),'')  as BankName,M.Empid," _
        & " (Select E.EName+' '+E.EFname+' ' +E.Esname as Name from Employee e where branch = M.branch and empid = m.empid) as Name ,  " _
        & " M.Accno,M.Cheque,convert(varchar(10),M.Chequedt ,103) as ChqDate,M.NetSalary,M.Bankcharges,M.Netsalary-M.Bankcharges as NetAmt " _
        & " from Monthly M Inner Join Dept on dept.Deptno = M.Dept and m.branch = Dept.Branch " _
        & "  Where M.branch = 'HO' And month(Mondate) ='" + mMon + "' and YEAR(mondate) = '" + dbcYr.text + "' And M.paymode = '" + mMode + "'"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Set Grid.DataSource = mRs
    End If
    mRs.Close
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 450
    Dim i As Integer
    For i = 1 To Grid.Rows - 1
        Grid.TextMatrix(i, 1) = i
    Next
End Sub

Private Sub cmdPrint_Click()
   Dim mStr As String
    Dim mMon As String
    mMon = dbcMonth.ListIndex + 1
    Dim mRs As New ADODB.Recordset
    Dim mMode As String
    If OptCash.Value = True Then
        mMode = "0"
    ElseIf OptCheque.Value = True Then
        mMode = "1"
    ElseIf OptTransfer.Value = True Then
        mMode = "2"
    Else
        MsgBox "Payment mode not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim MEmpid As String
    MEmpid = ""
    Dim i As Integer
    For i = 1 To Grid.Rows - 1
        Grid.Row = i
        Grid.Col = 1
        If Grid.CellPicture <> 0 Then
            If MEmpid = "" Then
                MEmpid = "'" + Grid.TextMatrix(i, 3) + "'"
            Else
                MEmpid = MEmpid + ",'" + Grid.TextMatrix(i, 3) + "'"
            End If
        End If
    Next
    If MEmpid <> "" Then MEmpid = Mid(MEmpid, 1, Len(MEmpid))
    If MEmpid = "" Then Exit Sub
    mStr = " Select (Select E.Pfno as Pfno from Employee e where branch = M.branch and empid = m.empid) as PFno,M.Accno,Grade.Grade,Post.Post,'' as Srno,isnull((Select isnull(name,'') from master where code = M.Bkcode),'')  as BankName,M.Empid," _
        & "  (Select E.EName+' '+E.EFname+' ' +E.Esname as Name from Employee e where branch = M.branch and empid = m.empid) as Name ,  " _
        & "  M.Accno,M.Cheque,convert(varchar(10),M.Chequedt ,103) as ChqDate,M.NetSalary,M.Bankcharges,M.Netsalary-M.Bankcharges as NetAmt,P.Days as PL,M.Presentday as P,H.Days as PH,WH.Days as WH,(isnull(P.Days,0)+isnull(M.Presentday,0)+Isnull(H.Days,0)+isnull(WH.Days,0)) as Totp,Day(M.Mondate)-(isnull(P.Days,0)+isnull(M.Presentday,0)+Isnull(H.Days,0)+isnull(WH.Days,0)) as Absent, " _
        & "  Employeeleave.Total as TotalLeave,Isnull(Employeeleave.total,0)-Isnull(EmployeeLeave.Balance,0) as Used,Isnull(EMployeeleave.Balance,0) as BalanceL ," _
        & "  M.AllAmt1,M.AllAmt2,M.Allamt3,Abs(M.AllAmt4) as AllAmt4,abs(M.Allamt5) as AllAmt5,M.AllAmt6,M.AllAmt7,(M.TotalAllow+M.All4) as CBasic," _
        & "  M.EsicEmp,M.PfAmtEmp,M.ProfTax,M.Totln,M.Tds,M.EsicEmp+m.PfAmtemp+M.ProfTax+M.Totln+M.TDS+Abs(M.AllAmt4) as totDed" _
        & "  from Monthly M Inner Join Dept on dept.Deptno = M.Dept and m.branch = Dept.Branch " _
        & "  Inner join post on Post.Postno = M.Post And M.Branch  = Post.Branch " _
        & "  Inner join Grade on grade.gradeno = M.grade And M.Branch  = grade.Branch " _
        & "  Left Join Monthlyleave P On P.Branch = M.Branch And P.Empid = M.Empid And P.Mondate = M.Mondate And P.Type = 'PL' " _
        & "  Left Join Monthlyleave H On H.Branch = M.Branch And H.Empid = M.Empid And H.Mondate = M.Mondate And H.Type = 'H' " _
        & "  Left Join Monthlyleave AP On AP.Branch = M.Branch And AP.Empid = M.Empid And AP.Mondate = M.Mondate And AP.Type = 'AP' " _
        & "  Left Join Monthlyleave WH On WH.Branch = M.Branch And WH.Empid = M.Empid And WH.Mondate = M.Mondate And WH.Type = 'WH' " _
        & "  Left outer join EmployeeLeave on M.Branch = Employeeleave.Branch And m.Empid = employeeleave.EmpID And (M.MonDate>=Employeeleave.FromDate and M.Mondate<=EmployeeLeave.ToDate) And EmployeeLeave.Leave ='PL'" _
        & "  Where M.branch = 'HO' And m.Empid in (" + MEmpid + ") And month(M.Mondate) ='" + mMon + "' and YEAR(M.mondate) = '" + dbcYr.text + "' And M.paymode = '" + mMode + "'"
    
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Set Payslip.DataSource = Nothing
        Set Payslip.DataSource = mRs
        Payslip.Sections("Section2").Controls("lblmon").Caption = dbcMonth.text + "-" + dbcYr.text
        Payslip.TopMargin = 1
        Payslip.RightMargin = 0.25
        Payslip.LeftMargin = 0.25
                'Dim i As Integer
                For i = 1 To 10000
                Next
                Payslip.Show
    End If
   ' Mrs.Close
End Sub

Private Sub Form_Load()
     Me.Left = 500
    Me.Top = 500
    Me.Height = 9405
    Me.Width = 14640
    
    dbcMonth.ListIndex = Month(Date) - 1
    dbcYr.text = Year(Date)
    
    
     Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    Dim rsFind As New ADODB.Recordset
     'Department
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dept From Dept Order By Dept", CnnDatabase, adOpenKeyset, adLockReadOnly
        CmbDepartment.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbDepartment.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
'    'shift
'    With rsFind
'        .CursorLocation = adUseClient
'        .Open "Select Distinct f013 From Addonmas  order by f013", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
'        'cmbItemName.Clear
'        CmbShift.Clear
'        If .EOF = False Then
'            .MoveFirst
'            Do While .EOF = False
'                'cmbItemName.AddItem .Fields(0)
'                CmbShift.AddItem .Fields(0)
'                .MoveNext
'            Loop
'        End If
'        .Close
'    End With
End Sub

Private Sub Grid_DblClick()
    Dim mRow As Integer, mCol As Integer
    mRow = Grid.RowSel
    mCol = Grid.ColSel
    Grid.Col = 1
    Grid.Row = mRow
    If Grid.Cols = 2 Then Exit Sub
    If Grid.CellPicture = 0 Then
        Set Grid.CellPicture = Picture2.Picture
    Else
        Set Grid.CellPicture = Nothing
    End If
End Sub
Private Sub XButton1_Click()
    Dim i As Integer
    If XButton1.Caption = "Select All" Then
        For i = 1 To Grid.Rows - 1
            Grid.Row = i
            Grid.Col = 1
            Set Grid.CellPicture = Picture2.Picture
        Next
    Else
        For i = 1 To Grid.Rows - 1
            Grid.Row = i
            Grid.Col = 1
            Set Grid.CellPicture = Nothing
        Next
    End If
    
    If XButton1.Caption = "Select All" Then
        XButton1.Caption = "Unselect All"
    Else
        XButton1.Caption = "Select All"
    End If
    
End Sub
