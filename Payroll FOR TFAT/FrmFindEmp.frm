VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmFindEmp 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7530
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9090
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7530
   ScaleWidth      =   9090
   Begin VB.OptionButton OptName 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Name"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7920
      TabIndex        =   8
      Top             =   6600
      Value           =   -1  'True
      Width           =   1095
   End
   Begin VB.OptionButton OptCode 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Code"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6960
      TabIndex        =   7
      Top             =   6600
      Width           =   735
   End
   Begin VB.TextBox TxtCode 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   6600
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   6100
      Width           =   2520
   End
   Begin VB.TextBox TxtSearch 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   5
      TabIndex        =   0
      Top             =   6100
      Width           =   6600
   End
   Begin VB.PictureBox TFATFrame20121 
      Appearance      =   0  'Flat
      BackColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   550
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   9330
      TabIndex        =   1
      Top             =   6960
      Width           =   9360
      Begin XButtons.XButton CmdRefresh 
         Height          =   495
         Left            =   0
         TabIndex        =   9
         Top             =   15
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Refresh"
         Picture         =   "FrmFindEmp.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   655770
      End
      Begin XButtons.XButton CmdAccept 
         Height          =   495
         Left            =   6840
         TabIndex        =   10
         Top             =   10
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "FrmFindEmp.frx":0352
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   655770
      End
      Begin XButtons.XButton CmdCancel 
         Height          =   495
         Left            =   7920
         TabIndex        =   11
         Top             =   15
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmFindEmp.frx":0724
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   655770
      End
   End
   Begin VB.PictureBox TFATFrame20122 
      Appearance      =   0  'Flat
      BackColor       =   &H00404040&
      ForeColor       =   &H80000008&
      Height          =   570
      Left            =   0
      ScaleHeight     =   540
      ScaleWidth      =   9210
      TabIndex        =   2
      Top             =   0
      Width           =   9240
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   8520
         TabIndex        =   12
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmFindEmp.frx":0EE2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1049156
      End
      Begin VB.Label Label12 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Employee Selection"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   120
         TabIndex        =   3
         Top             =   60
         Width           =   2745
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridAll 
      Height          =   5310
      Left            =   0
      TabIndex        =   5
      Top             =   795
      Width           =   9120
      _ExtentX        =   16087
      _ExtentY        =   9366
      _Version        =   393216
      BackColor       =   16777215
      FixedRows       =   0
      FixedCols       =   0
      RowHeightMin    =   300
      BackColorFixed  =   12632064
      BackColorSel    =   65280
      ForeColorSel    =   65280
      BackColorBkg    =   16777215
      BackColorUnpopulated=   9351105
      GridColor       =   9351105
      GridColorFixed  =   9351105
      GridColorUnpopulated=   9351105
      WordWrap        =   -1  'True
      GridLinesFixed  =   0
      AllowUserResizing=   3
      Appearance      =   0
      BandDisplay     =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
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
   Begin VB.Label Label1 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00FFC0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Sorted on :"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   210
      Left            =   6000
      TabIndex        =   6
      Top             =   6600
      Width           =   840
   End
End
Attribute VB_Name = "FrmFindEmp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public mCode As String, mName As String
Dim mRs As New ADODB.Recordset
Dim mstr As String, mTag As String

Private Sub cmdAccept_Click()
    Dim mRow As Integer
    mRow = GridAll.RowSel
    mCode = GridAll.TextMatrix(mRow, 0)
    mName = GridAll.TextMatrix(mRow, 1)
    Me.Tag = mCode
    Me.Hide
    'Me.Tag = mName
   ' Unload FrmFindEmp
End Sub

Private Sub cmdDiscard_Click()
    Unload FrmFindEmp
End Sub

Private Sub CmdExit1_Click()
    Unload FrmFindEmp
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdRefresh_Click()
    FillData
    TxtSearch.Text = ""
    'LblGrp.Caption = ""
    TxtCode.Text = ""
End Sub

Private Sub Form_Activate()
    mTag = Me.Tag
    Me.Left = 2500
    Me.Top = 800
    'Me.Top = FrmEmployeeMaster.Top + 1500
    FillGrid
    FillData
    TxtSearch.Text = ""
 '   LblGrp.Caption = ""
End Sub

Private Sub FillGrid()
    GridAll.Cols = 2
    GridAll.RowHeightMin = 300
    GridAll.ColWidth(0) = "3000"
    GridAll.ColWidth(1) = "5800"
End Sub

Private Sub FillData()
     If Me.Tag = "Salesman" Or Me.Tag = "TL" Then
        If OptName.Value = True Then
            mstr = "Select Upper(Code) as Code,Upper(Name) as Name from Salesman Where Branch = '" + gBranch + "' order by name"
            mRs.Open mstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If mRs.EOF = False Then
                Set GridAll.DataSource = mRs
            End If
        ElseIf OptCode.Value = True Then
            mstr = "Select Upper(Code) as Code,Upper(Name) as Name from Salesman Where Branch = '" + gBranch + "' order by Empid"
            mRs.Open mstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If mRs.EOF = False Then
                Set GridAll.DataSource = mRs
            End If
        End If
     ElseIf Me.Tag = "EmpMaster" Then
        If OptName.Value = True Then
            mstr = "Select Upper(Empid) as EmpId,Upper(Name) as Name from Employee Where Branch = '" + FrmEmployeeMaster.gBranch + "' order by name"
            mRs.Open mstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If mRs.EOF = False Then
                Set GridAll.DataSource = mRs
            End If
        ElseIf OptCode.Value = True Then
            mstr = "Select Upper(Empid) as Empid,Upper(Name) as Name from Employee Where Branch = '" + FrmEmployeeMaster.gBranch + "' order by Empid"
            mRs.Open mstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If mRs.EOF = False Then
                Set GridAll.DataSource = mRs
            End If
        End If
    Else
        If OptName.Value = True Then
            mstr = "Select Upper(Code) as EmpId,Upper(Name) as Name from Salesman Where Branch = '" + gBranch + "' order by name"
            mRs.Open mstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If mRs.EOF = False Then
                Set GridAll.DataSource = mRs
            End If
        ElseIf OptCode.Value = True Then
            mstr = "Select Upper(Code) as Empid,Upper(Name) as Name from Salesman Where Branch = '" + gBranch + "' order by Empid"
            mRs.Open mstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If mRs.EOF = False Then
                Set GridAll.DataSource = mRs
            End If
        End If
    End If
        mRs.Close
        
        GridAll.ColWidth(0) = 1000
End Sub

Private Sub GridAll_Click()
'    Dim mGrp As String, mRow As Integer, mCol As Integer
'    mRow = GridAll.RowSel
'    TxtSearch.text = GridAll.TextMatrix(mRow, 1)
'    TxtCode.text = FindValue("Select Code From ItemMaster where Flag='L' And CanSale<>0 And Hide=0  and Name ='" + TxtSearch.text + "'")
'    LblGrp.Caption = FindValue("select Name from itemmaster where Flag='G' and code=(Select top 1 Grp from ItemMaster where flag='L' And CanSale<>0 And Hide=0  and Name= '" + TxtSearch.text + "')")
End Sub

Private Sub GridAll_DblClick()
    cmdAccept_Click
End Sub

Private Sub GridAll_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        cmdAccept_Click
    Else
        TxtSearch.Text = ""
        TxtSearch.SetFocus
    End If
End Sub

Private Sub OptCode_Click()
    FillData
End Sub

Private Sub OptName_Click()
    FillData
End Sub

Private Sub txtSearch_Change()
    
    If Me.Tag = "Salesman" Or Me.Tag = "TL" Then
        If OptName.Value = True Then
            mstr = "Select Upper(Code) as Code,Upper(Name) as Name from Salesman where Branch ='" + FrmEmployeeMaster.gBranch + "'  and Name like '" + TxtSearch.Text + "%' order by name"
        Else
            mstr = "Select Upper(Code) as Code,Upper(Name) as Name from SalesMan where branch='" + FrmEmployeeMaster.gBranch + "' and Code like '" + TxtSearch.Text + "%' order by Code"
        End If
    Else
        If OptName.Value = True Then
            mstr = "Select Upper(Empid) as EmpId,Upper(Name) as Name from Employee where Branch ='" + FrmEmployeeMaster.gBranch + "'  and Name like '" + TxtSearch.Text + "%' order by name"
        Else
            mstr = "Select Upper(Empid) as EmpId,Upper(Name) as Name from Employee where branch='" + FrmEmployeeMaster.gBranch + "' and Empid like '" + TxtSearch.Text + "%' order by Empid"
        End If
    End If
    
    mRs.Open mstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If mRs.EOF = False Then
        Set GridAll.DataSource = mRs
    Else
        GridAll.Clear
        GridAll.Rows = 2
    End If
    mRs.Close
    If TxtSearch.Enabled And TxtSearch.Visible Then TxtSearch.SetFocus
End Sub

Private Sub TxtSearch_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 38 Or KeyCode = 40 Then
            GridAll.SetFocus
    End If
End Sub

Private Sub TxtSearch_KeyPress(KeyAscii As Integer)
    'For All Ac
    
End Sub

