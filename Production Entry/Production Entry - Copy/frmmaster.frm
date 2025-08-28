VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmMaster 
   Appearance      =   0  'Flat
   BackColor       =   &H008EAFC1&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6090
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   8865
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6090
   ScaleWidth      =   8865
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox TFATFrame20122 
      Appearance      =   0  'Flat
      BackColor       =   &H00B8CDD8&
      ForeColor       =   &H80000008&
      Height          =   570
      Left            =   0
      ScaleHeight     =   540
      ScaleWidth      =   9210
      TabIndex        =   3
      Top             =   0
      Width           =   9240
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   8320
         TabIndex        =   4
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "frmmaster.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2558848
      End
      Begin VB.Label Label12 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "A/C Ledger Selection"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   120
         TabIndex        =   5
         Top             =   60
         Width           =   2385
      End
   End
   Begin VB.TextBox TxtSearch 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   -15
      TabIndex        =   0
      Top             =   5250
      Width           =   8880
   End
   Begin VB.PictureBox TFATFrame20121 
      BackColor       =   &H00FFFFFF&
      Height          =   645
      Left            =   0
      ScaleHeight     =   585
      ScaleWidth      =   9060
      TabIndex        =   1
      Top             =   5580
      Width           =   9120
      Begin XButtons.XButton cmdDiscard 
         Height          =   465
         Left            =   7650
         TabIndex        =   6
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "Cance&l"
         Picture         =   "frmmaster.frx":07BE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   7932234
      End
      Begin XButtons.XButton cmdAccept 
         Height          =   465
         Left            =   6435
         TabIndex        =   7
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Select"
         Picture         =   "frmmaster.frx":0F7C
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   7932234
      End
      Begin XButtons.XButton cmdrefresh 
         Height          =   465
         Left            =   0
         TabIndex        =   8
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Refresh"
         Picture         =   "frmmaster.frx":14CE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   7932234
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridDeb 
      Height          =   4710
      Left            =   0
      TabIndex        =   2
      Top             =   550
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   8308
      _Version        =   393216
      BackColor       =   16777215
      FixedRows       =   0
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   12632064
      BackColorSel    =   16777152
      ForeColorSel    =   16711680
      BackColorBkg    =   16777215
      BackColorUnpopulated=   9351105
      GridColor       =   4210752
      GridColorFixed  =   14737632
      GridColorUnpopulated=   9351105
      WordWrap        =   -1  'True
      GridLinesFixed  =   0
      AllowUserResizing=   3
      MousePointer    =   1
      BandDisplay     =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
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
End
Attribute VB_Name = "FrmMaster"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public mName As String, mCode As String
Dim mRs As New ADODB.Recordset
Dim mStr As String

Private Sub cmdaccept_Click()
    Dim mRow As Integer
    mRow = GridDeb.RowSel
    mCode = GridDeb.TextMatrix(mRow, 0)
    mName = GridDeb.TextMatrix(mRow, 1)
    
    Me.Tag = mCode
    Me.Hide
End Sub

Private Sub cmdclose_Click()
    Unload Me
End Sub

Private Sub cmddiscard_Click()
    Unload FrmMaster
    Me.Tag = ""
End Sub

Private Sub cmdRefresh_Click()
    FillData
    TxtSearch.text = ""
  '  LblGrp.Caption = ""
    
End Sub

Private Sub Form_Activate()
    LoadData
End Sub

Private Sub Form_Load()
    FillGrid
    TxtSearch.text = ""
    'LblGrp.Caption = ""
End Sub
Private Sub LoadData()
    'TabMaster.TabEnabled(1) = True
    FillData
End Sub
Private Sub FillGrid()
    GridDeb.Cols = 1
    
    GridDeb.RowHeightMin = 300
    
    GridDeb.ColWidth(0) = "10000"
End Sub

Private Sub FillData()
    Dim mGRPCheck As String
    mGRPCheck = FindValue("Select AssGRPS From doctypes Where Branch ='" + gBranch + "' And Code= '" + gType + "'")
    If mGRPCheck <> " " And mGRPCheck <> "" Then
        mStr = "Select Code,Name,Shortname as Alias from Master where Flag='L' and Charindex(Grp,'" + mGRPCheck + "')<>0  Order by Name"
    Else
        mStr = "Select Code,Name,ShortName as Alias from Master where Flag='L' Order by Name"
    End If
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If mRs.EOF = False Then
        Set GridDeb.DataSource = mRs
        GridDeb.ColWidth(0) = 0
        GridDeb.ColWidth(1) = 5500
        GridDeb.ColWidth(2) = 2500
    End If
    mRs.Close
End Sub

Private Sub GridAll_Click()
    Dim mGrp As String
    TxtSearch.text = GridAll.text
    'LblGrp.Caption = FindValue("Select Name from Master where Flag='G' and Branch='" + gBranch + "' and Code=(Select top 1 Grp From master where Flag='L' and Branch='" + gBranch + "' and Name='" + TxtSearch.text + "')")
    'LblGrp.Caption = FindValue("Select Name from Master where Flag='G' and appBranch like '%" + gbranch + "%' and Code=(Select top 1 Grp From master where Flag='L' and appBranch like '%" + gbranch + "%' and Name='" + TxtSearch.Text + "')")
End Sub

Private Sub GridAll_DblClick()
    cmdaccept_Click
End Sub

Private Sub GridAll_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdaccept_Click
    Else
        TxtSearch.text = ""
        TxtSearch.SetFocus
    End If
End Sub

Private Sub GridCB_Click()
    Dim mGrp As String
    TxtSearch.text = GridCB.text
    'LblGrp.Caption = FindValue("Select Name from Master where Flag='G' and appBranch like '%" + gbranch + "%' and Code=(Select top 1 Grp From master where Flag='L' and AppBranch  like '%" + gbranch + "%' and Name='" + TxtSearch.Text + "')")
End Sub

Private Sub GridCB_DblClick()
    cmdaccept_Click
End Sub

Private Sub GridCB_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdaccept_Click
    Else
        TxtSearch.text = ""
        TxtSearch.SetFocus
    End If
End Sub

Private Sub GridCed_Click()
    Dim mGrp As String
    TxtSearch.text = GridCed.text
    'LblGrp.Caption = FindValue("Select Name from Master where Flag='G' and appBranch like '%" + gbranch + "%' and Code=(Select top 1 Grp From master where Flag='L' and AppBranch like '%" + gbranch + "%' and Name='" + TxtSearch.Text + "')")
End Sub

Private Sub GridCed_DblClick()
    cmdaccept_Click
End Sub

Private Sub GridCed_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdaccept_Click
    Else
        TxtSearch.text = ""
        TxtSearch.SetFocus
    End If
End Sub

Private Sub GridDeb_Click()
    'TxtSearch.Text = GridDeb.Text
    'LblGrp.Caption = FindValue("Select GRP from Master where Flag='G' and branch = '" + FrmPassWord.gBranch + "'")
    'cmdAccept_Click
   ' GridDeb.Row = GridDeb.TopRow
   GridDeb.Row = GridDeb.RowSel
   GridDeb.Col = GridDeb.ColSel
End Sub

Private Sub GridDeb_DblClick()
    cmdaccept_Click
End Sub

Private Sub GridDeb_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdaccept_Click
    Else
            TxtSearch.text = ""
            TxtSearch.SetFocus
    End If
End Sub

Private Sub GridExp_Click()
    Dim mGrp As String
    TxtSearch.text = GridExp.text
   'LblGrp.Caption = FindValue("Select Name from Master where Flag='G' and appBranch like '%" + gbranch + "%' and Code=(Select top 1 Grp From master where Flag='L' and appBranch  like '%" + gbranch + "%' and Name='" + TxtSearch.Text + "')")
End Sub

Private Sub GridExp_DblClick()
    cmdaccept_Click
End Sub

Private Sub GridExp_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdaccept_Click
    Else
        TxtSearch.text = ""
        TxtSearch.SetFocus
    End If
End Sub

Private Sub GridInc_Click()
    Dim mGrp As String
    TxtSearch.text = GridInc.text
    'mGrp = FindValue("Select Grp From master where Flag='L' and AppBranch like '%" + gbranch + "%' and Name='" + TxtSearch.Text + "'")
    'LblGrp.Caption = FindValue("Select Name from Master where Flag='G' and appBranch like '%" + gbranch + "%' and Code=(Select top 1 Grp From master where Flag='L' and appBranch like '%" + gbranch + "%' and Name='" + TxtSearch.Text + "')")
    End Sub

Private Sub GridInc_DblClick()
    cmdaccept_Click
End Sub

Private Sub GridInc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdaccept_Click
    Else
        TxtSearch.text = ""
        TxtSearch.SetFocus
    End If
End Sub

Private Sub GridLoan_Click()
    Dim mGrp As String
    TxtSearch.text = GridLoan.text
    'LblGrp.Caption = FindValue("Select Name from Master where Flag='G' and appBranch like '%" + gbranch + "%' and Code=(Select top 1 Grp From master where Flag='L' and AppBranch like '%" + gbranch + "%' and Name='" + TxtSearch.Text + "')")
End Sub

Private Sub GridLoan_DblClick()
    cmdaccept_Click
End Sub

Private Sub GridLoan_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdaccept_Click
    Else
        TxtSearch.text = ""
        TxtSearch.SetFocus
    End If
End Sub

Private Sub TabMaster_Click(PreviousTab As Integer)
    If TxtSearch.text = "" Then
        FillData
    End If
End Sub

Private Sub txtSearch_Change()
    Dim mCol As Integer
    mCol = GridDeb.ColSel
    Dim mGRPCheck As String
    mGRPCheck = FindValue("Select AssGrps From doctypes Where Branch ='" + gBranch + "' And Code= '" + gType + "'")
    
    If mCol = 2 Then
        mStr = "Select Code,Name,Shortname as Alias  from Master where Flag='L' And Hide=0  And Name like '" + Trim(TxtSearch.text) + "%' And charindex(grp,'" + mGRPCheck + "',1) <>'0' order by name"
    Else
        mStr = "Select Code,Name,Shortname as Alias  from Master where Flag='L' And Hide=0  And Name like '" + Trim(TxtSearch.text) + "%'  And charindex(GRP,'" + mGRPCheck + "',1) <>'0' order by name"
    End If
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If mRs.EOF = False Then
        Set GridDeb.DataSource = mRs
        GridDeb.ColWidth(0) = 0
        GridDeb.ColWidth(1) = 5500
        GridDeb.ColWidth(2) = 2500
        
    Else
        GridDeb.Clear
    End If
    mRs.Close
    If TxtSearch.Enabled And TxtSearch.Visible Then TxtSearch.SetFocus
End Sub
Private Sub TxtSearch_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 38 Or KeyCode = 40 Then
            GridDeb_Click
            GridDeb.SetFocus
    End If
End Sub

Private Sub TxtSearch_KeyPress(KeyAscii As Integer)
' '     TxtSearch_Validate True
'    'For All Ac
''    mStr = "Select Upper(Name) as Name from Master where Flag='L' And appBranch like '%" + gBranch + "%' And Hide=0    and Name like '%" + TxtSearch.text + "%' order by name"
''    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
''    If mRs.EOF = False Then
''        Set GridDeb.DataSource = mRs
''    End If
''    mRs.Close
''
''    'For Debtors
'    'If TxtSearch.text = "" Then Exit Sub
'
'    Select Case KeyAscii
'     Case 65 To 90, 97 To 122, 48 To 57 'valid characters(letters & numbers only)
'            TxtSearch.text = IIf(TxtSearch.text = "", Chr(KeyAscii) & TxtSearch.text, TxtSearch.text & Chr(KeyAscii))
'     Case 8        'backspace
'      If Len(TxtSearch.text) > 0 Then
'            TxtSearch.text = Left(TxtSearch.text, (Len(TxtSearch.text) - 1))
'      End If
'     Case Else       'invalid characters
'        KeyAscii = 0
'        'TxtSearch.text = ""
'        Beep
'    End Select
'
'    mStr = "Select Upper(Name) as Name from Master where Flag='L' And (BaseGr='D' Or BaseGr='U' Or BaseGr='H') And appBranch like '%" + gBranch + "%' And Hide=0  And Name like '" + Trim(TxtSearch.text) + "%' order by name"
'    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
'    If mRs.EOF = False Then
'        Set GridDeb.DataSource = mRs
'    Else
'        GridDeb.Clear
'    End If
'    mRs.Close
''
''    'For Creditors
''    mStr = "Select Upper(Name) as Name from Master where Flag='L' And (BaseGr='S' Or BaseGr='U' Or BaseGr='H') And Branch='" + gBranch + "' And Hide=0  And NonActive=0  and Name like '%" + TxtSearch.text + "%' order by name"
''    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
''    If mRs.EOF = False Then
''        Set GridCed.DataSource = mRs
''    End If
''    mRs.Close
''
''    'For Loans
''    mStr = "Select Upper(Name) as Name from Master where Flag='L' And BaseGr='O' And Branch='" + gBranch + "' And Hide=0  And NonActive=0  and Name like '%" + TxtSearch.text + "%' order by name"
''    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
''    If mRs.EOF = False Then
''        Set GridLoan.DataSource = mRs
''    End If
''    mRs.Close
''
''    'For Expenses
''    mStr = "Select Upper(Name) as Name from Master where Flag='L' And AcType='E' And Branch='" + gBranch + "' And Hide=0  And NonActive=0 and Name like '%" + TxtSearch.text + "%' order by name"
''    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
''    If mRs.EOF = False Then
''        Set GridExp.DataSource = mRs
''    End If
''    mRs.Close
''
''    'For Incomes
''    mStr = "Select Upper(Name) as Name from Master where Flag='L' And AcType='I' And Branch='" + gBranch + "' And Hide=0  And NonActive=0  and Name like '%" + TxtSearch.text + "%' order by name"
''    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
''    If mRs.EOF = False Then
''        Set GridInc.DataSource = mRs
''    End If
''    mRs.Close
''
''    'For Cash/banks
''    mStr = "Select Upper(Name) as Name from Master where Flag='L' And (BaseGr='B' Or BaseGr='C') And Branch='" + gBranch + "' And Hide=0  And NonActive=0  and Name like '%" + TxtSearch.text + "%' order by name"
''    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
''    If mRs.EOF = False Then
''        Set GridCB.DataSource = mRs
''    End If
''    mRs.Close
'If TxtSearch.text <> "" Then TxtSearch.text = Left(TxtSearch.text, Len(TxtSearch.text) - 1)
    FillData
End Sub

Private Sub TxtSearch_Validate(Cancel As Boolean)
    If TxtSearch.text = "" Then Exit Sub
    mStr = "Select Code,Name,ShortName from Master where Flag='L' And Hide=0  And Name like '" + Trim(TxtSearch.text) + "%' order by name"
    mRs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If mRs.EOF = False Then
        Set GridDeb.DataSource = mRs
        GridDeb.ColWidth(0) = 0
        GridDeb.ColWidth(1) = 5500
        GridDeb.ColWidth(2) = 2500
    End If
    mRs.Close
End Sub
