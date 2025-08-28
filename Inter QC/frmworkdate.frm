VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmworkdate 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Process Wise Inter Inspection"
   ClientHeight    =   8955
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10335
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
   ScaleHeight     =   8955
   ScaleWidth      =   10335
   StartUpPosition =   1  'CenterOwner
   WindowState     =   1  'Minimized
   Begin VB.TextBox txtQCRemark 
      Appearance      =   0  'Flat
      Height          =   615
      Left            =   7080
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   36
      Top             =   6240
      Width           =   3015
   End
   Begin VB.TextBox txtNarr 
      Appearance      =   0  'Flat
      Height          =   615
      Left            =   7080
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   34
      Top             =   7080
      Width           =   3015
   End
   Begin VB.ComboBox cmbMachine 
      Height          =   360
      Left            =   6000
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   32
      Top             =   1680
      Width           =   2655
   End
   Begin VB.TextBox txtQC 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2040
      Locked          =   -1  'True
      TabIndex        =   30
      Top             =   7320
      Width           =   1695
   End
   Begin VB.TextBox txtValue 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   8160
      TabIndex        =   29
      Top             =   2400
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txtQty2 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2040
      Locked          =   -1  'True
      TabIndex        =   27
      Top             =   6840
      Width           =   1695
   End
   Begin VB.TextBox txtQty 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2040
      Locked          =   -1  'True
      TabIndex        =   25
      Top             =   6360
      Width           =   1695
   End
   Begin VB.TextBox txtItem 
      Appearance      =   0  'Flat
      Height          =   975
      Left            =   2040
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   23
      Top             =   4920
      Width           =   3255
   End
   Begin VB.TextBox txtDocNo 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2040
      Locked          =   -1  'True
      TabIndex        =   21
      Top             =   2520
      Width           =   1695
   End
   Begin VB.TextBox txtProcessStage 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2040
      Locked          =   -1  'True
      TabIndex        =   20
      Top             =   3000
      Width           =   1695
   End
   Begin VB.TextBox txtTransferFrom 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2040
      Locked          =   -1  'True
      TabIndex        =   19
      Top             =   3720
      Width           =   2775
   End
   Begin VB.TextBox txtTransferDate 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   2040
      Locked          =   -1  'True
      TabIndex        =   18
      Top             =   4200
      Width           =   1695
   End
   Begin VB.CommandButton cmdGenerate 
      Caption         =   "Click Here To Get Data"
      Height          =   855
      Left            =   8520
      TabIndex        =   14
      Top             =   480
      Width           =   1575
   End
   Begin VB.ComboBox cmbShift 
      Height          =   360
      ItemData        =   "frmworkdate.frx":0000
      Left            =   6000
      List            =   "frmworkdate.frx":000D
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   960
      Width           =   1695
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   3255
      Left            =   5640
      TabIndex        =   9
      Top             =   2760
      Width           =   4455
      _ExtentX        =   7858
      _ExtentY        =   5741
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   500
      BackColorBkg    =   16777215
      Appearance      =   0
      FormatString    =   "   Parameter                 |           Value       "
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.TextBox txtDate 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   6000
      Locked          =   -1  'True
      TabIndex        =   8
      Top             =   360
      Width           =   1695
   End
   Begin VB.ComboBox cmbQC 
      Height          =   360
      Left            =   1440
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1680
      Width           =   2655
   End
   Begin VB.ComboBox cmbGodown 
      Height          =   360
      Left            =   1440
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   960
      Width           =   2655
   End
   Begin VB.ComboBox cmbWo 
      Height          =   360
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   360
      Width           =   2655
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   8925
      TabIndex        =   11
      Top             =   8400
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "frmworkdate.frx":001A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   394888
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   7800
      TabIndex        =   12
      Top             =   8400
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "frmworkdate.frx":0574
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   394888
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "Q.C.Remark"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5640
      TabIndex        =   37
      Top             =   6240
      Width           =   1455
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "other Remark"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5760
      TabIndex        =   35
      Top             =   7080
      Width           =   1215
   End
   Begin VB.Label Label15 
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
      Height          =   495
      Left            =   4800
      TabIndex        =   33
      Top             =   1680
      Width           =   1695
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "No. of QC Done"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   31
      Top             =   7320
      Width           =   1815
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Qty. (Pcs.)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   28
      Top             =   6840
      Width           =   1815
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Qty. (Kgs.)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   26
      Top             =   6360
      Width           =   1815
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Product Detail"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   24
      Top             =   4920
      Width           =   1815
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "QC Reading Detail"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5640
      TabIndex        =   22
      Top             =   2400
      Width           =   1815
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Process Stage"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   17
      Top             =   3000
      Width           =   1815
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Trasfer on Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   16
      Top             =   4200
      Width           =   1815
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Transfer From"
      BeginProperty Font 
         Name            =   "Tahoma"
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
      Top             =   3720
      Width           =   1815
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Document No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   13
      Top             =   2520
      Width           =   1815
   End
   Begin VB.Line Line2 
      X1              =   -120
      X2              =   10320
      Y1              =   8280
      Y2              =   8280
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   10320
      Y1              =   2280
      Y2              =   2280
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "QC Test"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   4
      Top             =   1680
      Width           =   1695
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Process "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   3
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Date "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4800
      TabIndex        =   2
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Shift"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4800
      TabIndex        =   1
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Lot No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   1695
   End
End
Attribute VB_Name = "frmworkdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim GUser As String
    Dim CnnData As New ADODB.Connection
    Dim gBranch As String, gYearCode As String, mWoType As String, gHWserial As String
    Dim mType As String, mPrefix As String, mSrl As String, mSno As String
    Dim mWType As String, mWPrefix As String, mWSrl As String
    Dim rsFind As New ADODB.Recordset, mPlant As String
    Dim mStore As String, mRow As Integer, mCol As Integer

Private Sub cmbWo_Click()
    If cmbWo.ListIndex = -1 Then Exit Sub
    cmbGodown.Clear
    cmbQC.Clear
    Grid.Rows = 1
    
    txtDate = FindValue("Select convert(varchar(10),getdate(),103)")
    
    mWType = "": mWPrefix = "": mWSrl = ""
    rsFind.CursorLocation = adUseClient
    rsFind.Open "Select Type,Prefix,Srl from workorder where Type+' '+Srl+space(40)+Prefix='" + cmbWo.Text + "'", CnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.EOF = False Then
        mWType = rsFind!Type
        mWPrefix = rsFind!Prefix
        mWSrl = rsFind!Srl
    End If
    rsFind.Close
    
    If mWType = "WML" Then mPlant = "MPD"
    If mWType = "WDL" Then mPlant = "WPL"
    If mWType = "WSL" Then mPlant = "STD"
    If mWType = "WPL" Then mPlant = "WPD"
    
    rsFind.CursorLocation = adUseClient
    rsFind.Open "Select Name from Stores where name like '%" + mPlant + "-%' and Branch='" + gBranch + "' order by Name", CnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.EOF = False Then
        rsFind.MoveFirst
        Do While rsFind.EOF = False
            cmbGodown.AddItem rsFind!Name
            rsFind.MoveNext
        Loop
    End If
    rsFind.Close
    
    rsFind.CursorLocation = adUseClient
    'rsFind.Open "Select Distinct Description from QCMaster where description like '%" + mPlant + "%'  order by Description", CnnData, adOpenStatic, adLockReadOnly, adCmdText
    rsFind.Open "Select Distinct Description from QCMaster order by Description", CnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.EOF = False Then
        rsFind.MoveFirst
        Do While rsFind.EOF = False
            cmbQC.AddItem rsFind!Description
            rsFind.MoveNext
        Loop
    End If
    rsFind.Close
End Sub

Private Sub cmdCancel_Click()
    txtDate.Text = ""
    txtDocNo.Text = ""
    txtItem.Text = ""
    txtProcessStage.Text = ""
    txtQty.Text = ""
    txtQty2.Text = ""
    txtTransferDate.Text = ""
    txtTransferFrom.Text = ""
    txtValue.Text = ""
    cmbGodown.Clear
    cmdSave.Enabled = False
    cmbWo.Enabled = True
    cmbGodown.Enabled = True
    cmbQC.Enabled = True
    cmbShift.Enabled = True
    
    Grid.Rows = 1
    Grid.Rows = 2
    Grid.FixedRows = 1
End Sub

Private Sub cmdGenerate_Click()
    mType = "": mPrefix = "": mSrl = "": mSno = ""
    If cmbWo.ListIndex = -1 Or cmbGodown.ListIndex = -1 Or cmbQC.ListIndex = -1 Or cmbShift.ListIndex = -1 Then
        MsgBox "Dear User, Workorder / Process / QC Para / Shift is not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbGodown.Text + "' and Branch='" + gBranch + "'")
    
    Dim mProcessStage As Integer, mStr As String
    txtDate.Text = FindValue("Select convert(varchar(10),getdate(),103)")
    
    mStr = "Select * from Stock " _
        & " where YearCode='" + gYearCode + "' and Branch='" + gBranch + "' and Store='" + mStore + "'" _
        & " and SubType='GT' and Qty>0" _
        & " order by ProcessStage desc"
    rsFind.CursorLocation = adUseClient
    rsFind.Open mStr, CnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.EOF = False Then
        mType = rsFind!Type
        mPrefix = rsFind!Prefix
        mSrl = rsFind!Srl
        mSno = rsFind!Sno
        
        txtDocNo.Text = rsFind!Type + " " + rsFind!Srl
        txtQty.Text = rsFind!Qty
        txtQty2.Text = rsFind!Qty2
        txtItem.Text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + rsFind!Code + "'") + Chr(10)
        If Trim(rsFind!xod) <> "" Then txtItem.Text = txtItem.Text + " od = " + rsFind!xod
        If Trim(rsFind!xThk) <> "" Then txtItem.Text = txtItem.Text + " Thickness = " + rsFind!xThk
        If Trim(rsFind!xLength) <> "" Then txtItem.Text = txtItem.Text + " Length = " + rsFind!xLength
        
        txtProcessStage.Text = rsFind!DocDate
        If rsFind!SubType <> "GT" Then
            txtTransferFrom.Text = FindValue("Select IsNull(Store,'') from Stock where Store='" + mStore + "' and Qty>0 and ProcessStage='" + rsFind!ProcessStage + "' and WoNumber='" + gYearCode + mWType + mWPrefix + mWSrl + "'")
            txtTransferDate.Text = FindValue("Select IsNull(DocDate,'') from Stock where Store='" + mStore + "' and Qty>0 and ProcessStage='" + rsFind!ProcessStage + "' and WoNumber='" + gYearCode + mWType + mWPrefix + mWSrl + "'")
        Else
            txtTransferFrom.Text = FindValue("Select IsNull(Store,'') from Stock where YearCode='" + gYearCode + "' and Type='" + mType + "' and Prefix='" + mPrefix + "' and Srl='" + mSrl + "' And Qty<0")
        End If
        
        If txtTransferFrom.Text <> "" Then txtTransferFrom.Text = FindValue("Select IsNull(Name,'') from Stores where Code='" + txtTransferFrom.Text + "' and Branch='" + gBranch + "'")
        
        Dim rsQC As New ADODB.Recordset
        rsQC.CursorLocation = adUseClient
        rsQC.Open "Select * from QCMaster where Description='" + cmbQC.Text + "' order by TotalQcHrs", CnnData, adOpenStatic, adLockReadOnly, adCmdText
        If rsQC.EOF = False Then
            rsQC.MoveFirst
            Do While rsQC.EOF = False
                Grid.AddItem rsQC!Paramerter + vbTab + ""
                rsQC.MoveNext
            Loop
        End If
        rsQC.Close
        If Grid.Rows = 1 Then Grid.Rows = 2
        Grid.FixedRows = 1
        
        cmdSave.Enabled = True
        cmbGodown.Enabled = False
        cmbQC.Enabled = False
        cmbWo.Enabled = False
        cmdSave.Enabled = True
        
        txtQC.Text = FindValue("Select Count(*) from QCReadings where YearCode='" + gYearCode + "' and Branch='" + gBranch + "' and Type='" + mType + "' and Prefix='" + mPrefix + "' and Srl='" + mSrl + "'")
    End If
    rsFind.Close
End Sub

Private Sub cmdSave_Click()
    If mType = "" And mPrefix = "" And mSrl = "" And mSno = "" Then
        MsgBox "Dear User, You have not select document proper", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    'If cmbMachine.ListIndex = -1 Then
    '    MsgBox "Dear User, Machine not selected", vbOKOnly + vbInformation
    '    Exit Sub
    'End If
    
    Dim rsQC As New ADODB.Recordset, i As Integer
    rsQC.CursorLocation = adUseClient
    rsQC.Open "Select * from QCReadings where 1=2", CnnData, adOpenKeyset, adLockOptimistic, adCmdText
    With rsQC
        For i = 1 To Grid.Rows - 1
            If Grid.TextMatrix(i, 1) <> "" Then
                .AddNew
                NullValueChange rsQC
                !TouchValue = Val(GetTouchValue)
                !AuthIDS = GUser
                !Authorise = "A00"
                !Branch = gBranch
                !Code = cmbQC.Text
                !HWSerial = gHWserial
                !Prefix = mPrefix
                !QCPara = Grid.TextMatrix(i, 0)
                !QcReading = Grid.TextMatrix(i, 1)
                !Qty = 0
                !Sno = mSno
                !YearCode = gYearCode
                !Type = mType
                !Srl = mSrl
                !HWSerial2 = gHWserial
                !EnteredBy = GUser
                !QCTime = Mid(FindValue("select convert(Varchar(10),getdate(),108)"), 1, 5)
                !DocDate = Format(txtDate.Text, "dd-mmm-yyyy")
                !Machine = cmbMachine.Text
                !Narr = txtNarr.Text
                !QCRemark = txtQCRemark.Text
                !Shift = cmbShift.Text
                !WoNumber = gYearCode + mWType + mWPrefix + mWSrl
                .Update
            End If
        Next
    End With
    rsQC.Close

    cmdCancel_Click
End Sub

Private Sub Form_Load()
    'select * from tfatuseropt where ids='excise' and descr like '%type%QC%' and xcess='Y'
    'Consider following points for internal QC
    'open new 4 tr.type QCW-WPD,QCM-MPD,QCS-SPD,QCT-STD  under any trcode
    'set user wise right with Access only (TfatUseropt.xAccess)
    gBranch = Trim(Mid(Command(), 12, 2))
    GUser = Trim(Mid(Command(), 14, 10))
    gYearCode = Mid(Command(), 1, 11)
    
    'gYearCode = "00101042009"
    'GUser = "Super"
    'gBranch = "Ho"
    
    CnnData.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb"
    
    Dim mConnstr As String
    Dim rsmain As New ADODB.Recordset
    Dim mserver  As String, mDataBaseName As String, mnTfatSet As String
    
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", CnnData, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
       mserver = rsmain.Fields("servername")
       mDataBaseName = rsmain!DatabaseName
       mnTfatSet = rsmain!nTfatSet
       gHWserial = rsmain!HWSerial
    End If
    CnnData.Close
    mConnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" + mserver + ";Initial Catalog=" + mDataBaseName
    CnnData.ConnectionString = mConnstr
    CnnData.Open
    
    '%Type%GLT
    Dim rsType As New ADODB.Recordset
    rsType.CursorLocation = adUseClient
    rsType.Open "Select * from " + mnTfatSet + ".Dbo.TfatUseropt where Ids='" + GUser + "' and Left(Descr,8)='%type%QC' and xCess='Y'", CnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsType.EOF = False Then
        rsType.MoveFirst
        Do While rsType.EOF = False
            If Mid(rsType!Descr, 7, 3) = "QCM" Then
                mWoType = mWoType + "'WML',"
            ElseIf Mid(rsType!Descr, 7, 3) = "QCW" Then
                mWoType = mWoType + "'WPL',"
            ElseIf Mid(rsType!Descr, 7, 3) = "QCS" Then
                mWoType = mWoType + "'WDL',"
            ElseIf Mid(rsType!Descr, 7, 3) = "QCT" Then
                mWoType = mWoType + "'WSL',"
            End If
            'mWoType = mWoType + "'" + Mid(rsType!Descr, 7, 3) + "',"
            rsType.MoveNext
        Loop
    End If
    rsType.Close
    
    If GUser = "Super" Then mWoType = "'WML','WPD','WPL','WSL',"
    If mWoType <> "" Then
        mWoType = Mid(mWoType, 1, Len(mWoType) - 1)
        rsType.CursorLocation = adUseClient
        rsType.Open "Select distinct Type+' '+Srl+space(40)+Prefix as srl from Workorder where Branch='" + gBranch + "' and YearCode='" + gYearCode + "' and Type in (" + mWoType + ")", CnnData, adOpenStatic, adLockReadOnly, adCmdText
        If rsType.EOF = False Then
            Do While rsType.EOF = False
                cmbWo.AddItem rsType!Srl
                rsType.MoveNext
            Loop
        End If
        rsType.Close
    End If
    cmdSave.Enabled = False
    
    rsFind.CursorLocation = adUseClient
    rsFind.Open "Select Name from Machines order by Name", CnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.EOF = False Then
        rsFind.MoveFirst
        Do While rsFind.EOF = False
            cmbMachine.AddItem rsFind!Name
            rsFind.MoveNext
        Loop
    End If
    rsFind.Close
    
    CheckFieldinTable "QCReadings", "QCTime", "Varchar(10)", "''"
    CheckFieldinTable "QCReadings", "DocDate", "DateTime", "'01-01-1900'"
    CheckFieldinTable "QCReadings", "Machine", "Varchar(25)", "''"
    CheckFieldinTable "QCReadings", "Narr", "Text", "''"
    CheckFieldinTable "QCReadings", "QCRemark", "Text", "''"
    CheckFieldinTable "QCReadings", "Shift", "Integer", "0"
    CheckFieldinTable "QCReadings", "WoNumber", "Varchar(50)", "''"
End Sub

Private Function FindValue(mSqlStr As String)
    Dim rsData As New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.Open mSqlStr, CnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.RecordCount > 0 Then
        FindValue = rsData.Fields(0)
    End If
    rsData.Close
End Function

Private Sub Form_Unload(Cancel As Integer)
    CnnData.Close
End Sub

Private Sub Grid_Click()
    mRow = Grid.RowSel
    mCol = Grid.ColSel
    
    If mRow = 0 Or mCol = 0 Then Exit Sub
    
    Grid.Row = mRow
    Grid.Col = mCol
    txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
    txtValue.Text = Grid.TextMatrix(mRow, mCol)
    txtValue.Visible = True
    txtValue.SetFocus
End Sub

Private Sub Grid_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Grid_Click
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        Grid.TextMatrix(mRow, mCol) = txtValue.Text
        txtValue.Visible = False
        Grid.Row = mRow
        Grid.Col = mCol
        Grid.SetFocus
    End If
End Sub

Private Sub txtValue_LostFocus()
    txtValue.Visible = False
End Sub

Private Function GetTouchValue() As String
    Dim mTouch As String
    mTouch = FindValue("select convert(varchar(10),getdate(),102) + convert(varchar(5),getdate(),108)")
    mTouch = Replace(mTouch, ".", "")
    mTouch = Replace(mTouch, ":", "")
    GetTouchValue = mTouch
End Function

Public Function NullValueChange(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        If xdatabase.Fields(i).Type = 200 Then 'varchar
            xdatabase.Fields(i) = ""
        ElseIf xdatabase.Fields(i).Type = 6 Then 'money
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 5 Then 'float
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 3 Then 'int
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 135 Then 'datetime
            xdatabase.Fields(i) = "01/01/1900"
        ElseIf xdatabase.Fields(i).Type = 131 Then 'numeric
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 201 Then 'text
            xdatabase.Fields(i) = ""
        ElseIf xdatabase.Fields(i).Type = 11 Then 'bit
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 2 Then 'smallint
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 17 Then 'tinyint
            xdatabase.Fields(i) = 0
        End If
    Next
End Function

Public Function CheckFieldinTable(mTable As String, mField As String, mDataType As String, mValue As String)
    Dim rsData As New ADODB.Recordset, i As Integer, mFind As Boolean
    rsData.CursorLocation = adUseClient
    rsData.Open "Select * from QCReadings where 1=2", CnnData, adOpenStatic, adLockReadOnly, adCmdText
    For i = 0 To rsData.Fields.Count - 1
        If UCase(rsData.Fields(i).Name) = UCase(mField) Then mFind = True
    Next
    rsData.Close
    If mFind = False Then
        CnnData.Execute "Alter Table " + mTable + " add " + mField + " " + mDataType
        CnnData.Execute "Update " + mTable + " set " + mField + "=" + mValue
    End If
End Function
