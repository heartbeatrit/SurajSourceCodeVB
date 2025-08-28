VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmGeneralSetup 
   Appearance      =   0  'Flat
   BackColor       =   &H00F4B977&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7935
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9225
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7935
   ScaleWidth      =   9225
   Begin VB.OptionButton CmdDept 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Dept"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   8160
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   1080
      Width           =   855
   End
   Begin VB.OptionButton OptLeave 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Leave"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   1080
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txtExcelFile 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFF80&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1440
      TabIndex        =   13
      ToolTipText     =   "Double Click here to fetch excel file"
      Top             =   2775
      Width           =   6135
   End
   Begin VB.OptionButton OptShift 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Shift"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   7320
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   1080
      Width           =   855
   End
   Begin VB.OptionButton OptReligion 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Religion"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   6240
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   1080
      Width           =   1095
   End
   Begin VB.OptionButton OptDesignation 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Designation"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   4800
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   1080
      Width           =   1455
   End
   Begin VB.OptionButton OptPlace 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Place"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   3960
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1080
      Width           =   855
   End
   Begin VB.OptionButton OptLoan 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Loan"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1080
      Width           =   855
   End
   Begin VB.OptionButton OptGrade 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Grade"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   2280
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1080
      Width           =   855
   End
   Begin VB.OptionButton OptCategory 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Category"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   1200
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1080
      Width           =   1095
   End
   Begin VB.OptionButton OptAssets 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Assets"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   375
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1080
      Width           =   975
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00AA6D00&
      ForeColor       =   &H80000008&
      Height          =   500
      Left            =   0
      ScaleHeight     =   465
      ScaleWidth      =   9345
      TabIndex        =   0
      Top             =   0
      Width           =   9375
      Begin XButtons.XButton cmdClose 
         Height          =   450
         Left            =   14640
         TabIndex        =   1
         ToolTipText     =   "Close the Form"
         Top             =   120
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   794
         ImageLeft       =   5
         Picture         =   "FrmGeneralSetup.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   70016
      End
      Begin XButtons.XButton XButton1 
         Height          =   450
         Left            =   8760
         TabIndex        =   23
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   450
         _ExtentX        =   794
         _ExtentY        =   794
         ImageLeft       =   2.533
         Picture         =   "FrmGeneralSetup.frx":07BE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   70016
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Update General Master "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   120
         TabIndex        =   3
         Top             =   30
         Width           =   5415
      End
      Begin VB.Label lblMode 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "View Mode"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   13440
         TabIndex        =   2
         Top             =   225
         Width           =   1935
      End
   End
   Begin XButtons.XButton Command1 
      Height          =   510
      Left            =   12960
      TabIndex        =   17
      Top             =   7080
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   900
      ForeColor       =   0
      Caption         =   "&Update in Tfat"
      Picture         =   "FrmGeneralSetup.frx":0F7C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   396212
   End
   Begin MSComDlg.CommonDialog cmdlExcel 
      Left            =   1560
      Top             =   7200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Select Excel (xls) file "
      FileName        =   "*.xls"
      Filter          =   "*.xls"
   End
   Begin VB.PictureBox CmdExcel 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      ScaleHeight     =   315
      ScaleWidth      =   1275
      TabIndex        =   18
      Top             =   7320
      Width           =   1335
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   3615
      Left            =   120
      TabIndex        =   16
      Top             =   3480
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   6376
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   16761024
      ForeColorFixed  =   16777215
      BackColorSel    =   4210688
      BackColorBkg    =   16777215
      GridColor       =   4210688
      GridColorFixed  =   4210688
      AllowUserResizing=   3
      Appearance      =   0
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
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.PictureBox CmdRefresh 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7800
      ScaleHeight     =   315
      ScaleWidth      =   1155
      TabIndex        =   22
      Top             =   2760
      Width           =   1215
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   8055
      TabIndex        =   25
      Top             =   7320
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "Cance&l"
      Picture         =   "FrmGeneralSetup.frx":12CE
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   396212
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   6960
      TabIndex        =   26
      Top             =   7320
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmGeneralSetup.frx":1A8C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   396212
   End
   Begin VB.Label LblOpt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "lblOption"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   210
      Left            =   3870
      TabIndex        =   20
      Top             =   1860
      Width           =   960
   End
   Begin VB.Label Lblmsg 
      BackStyle       =   0  'Transparent
      Caption         =   "Please Wait..."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   375
      Left            =   3120
      TabIndex        =   19
      Top             =   7320
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      X1              =   0
      X2              =   9240
      Y1              =   7200
      Y2              =   7200
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Choose Excel File"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   240
      TabIndex        =   15
      Top             =   2085
      Width           =   2205
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Select File"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   14
      Top             =   2775
      Width           =   1335
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Choose Master"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   240
      TabIndex        =   9
      Top             =   585
      Width           =   2205
   End
   Begin VB.Shape Shape1 
      Height          =   1095
      Left            =   120
      Top             =   660
      Width           =   9015
   End
   Begin VB.Shape Shape2 
      Height          =   1095
      Left            =   120
      Top             =   2280
      Width           =   9015
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00F4B977&
      BorderColor     =   &H00C0C0C0&
      Height          =   6615
      Left            =   45
      Top             =   600
      Width           =   9135
   End
End
Attribute VB_Name = "FrmGeneralSetup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

    Public gDataBase As String, gDataBaseGen As String, gDataBaseGenStr As String, gSQLServer As String, mAc As String
    Private m_iMin As Long ' min value
    Private m_iValue As Long ' current counter value
    Private m_iMaxValue As Long ' max counter value
    Private m_sWidth As Single ' progress bar width
    Public mBal As Double
    Public mBroker As String, mHPA As String, mMaster As String
    Public mModelname As String
    Public xLib As New TfatStdLib
    Public rsmain As New ADODB.Recordset, mPwd As String
    Public cnn As New ADODB.Connection, msqlserver As String
    Public Cnndatabase As New ADODB.Connection
    Public mlx As Long, mly   As Long, gHWSERial As String, gUser As String
    Public gBranch As String, mItemcode As String, mitemCodeTfat As String
    Dim WorkBook As New Excel.WorkBook, wSheet As New Excel.Worksheet, i As Integer, rsOutst As New ADODB.Recordset
    Public TempTable As String, TempAssetEmp As String, TempEmpCategory As String, TempGrade As String
    Public TempLeave As String, TempLoan As String, TempPlace As String, TempPost As String, TempReligion As String, TempShift As String
    Public mEmpId As String, mEmpcompid As String, mEmpName As String, mJoinDate As String, mBirthDate As String, mEpfAppl As String, mEsicAppl As String
    Public mShort As String
    Public mMarried As String, mSex As String, mReligion As String, mBranch As String, mDepartment As String, mPost As String
    Public mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCity As String, mDistrict As String, mState As String, mPincode As String
    Public mNativeAdrl1 As String, mNativeAdrl2 As String, mNativeAdrl3 As String, mNativeCity As String, mNativeDistrict As String, mNativeState As String, mNativePincode As String
    Public mEmailid As String, mESICName As String, mESICRel As String, mEsicAddress As String
    Public mFlyName1 As String, mFlyDOB1 As String, mFlyRel1 As String, mFlyCity1 As String, mFlyState1 As String, mFlyAddress1 As String, mFlyPer1 As String
    Public mFlyName2 As String, mFlyDOB2 As String, mFlyRel2 As String, mFlyCity2 As String, mFlyState2 As String, mFlyAddress2 As String, mFlyPer2 As String
    Public mFlyName3 As String, mFlyDOB3 As String, mFlyRel3 As String, mFlyCity3 As String, mFlyState3 As String, mFlyAddress3 As String, mFlyPer3 As String
    Public mMobileNo As String, mContactNo As String, mBankACNo As String, mBank As String, mBankBranch As String, mPrevEmp As String
    Public mEPFNo As String, mESICNO As String, mBasic As String, mTDSAppl As String, mProfAppl As String, mEducation As String, mSenior As String, mWorkingday As String, mPaymentBy As String

Private Sub cmdCancel_Click()
    OptAssets.Value = False
    OptCategory.Value = False
    OptDesignation.Value = False
    OptGrade.Value = False
    OptLeave.Value = False
    OptLoan.Value = False
    OptPlace.Value = False
    OptReligion.Value = False
    OptShift.Value = False
    CmdRefresh.Enabled = False
    cmdSave.Enabled = False
    CmdExcel.Enabled = False
    txtExcelFile.Text = ""
    GridData.Clear
    GridData.Rows = 2
    LblOpt.Caption = "..."
End Sub

Private Sub CmdExit1_Click()
    Unload FrmGeneralSetup
  '  FrmMain.Toolbar1.Visible = True
End Sub

Private Sub CmdDept_Click()
    If CmdDept.Value = True Then
        LblOpt.Caption = CmdDept.Caption
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Dept' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE dept DROP COLUMN RecordKey"
        End If
        mMaster = "Dept"
        TempTable = TempFileCreate("Dept", "")
End If
End Sub

Private Sub cmdRefresh_Click()
    Lblmsg.Visible = True
    mEmpId = ""
        If txtExcelFile.Text = "" Then
            MsgBox "Please select xls file", vbOKOnly + vbInformation
            Exit Sub
        End If
        Set WorkBook = Nothing
        Set wSheet = Nothing
        
        Set WorkBook = Excel.Workbooks.Open(txtExcelFile.Text)
        Set wSheet = WorkBook.Sheets(1)
        Dim i As Integer, n As String
        Dim i1 As Long
        Dim j1 As Long
        Dim iMin As Long
        Dim iMax As Long
        Dim Rs As New ADODB.Recordset
        Dim mstr As String
        
        ' for asset update
        If OptAssets.Value = True Then
            With wSheet
             
              iMin = CLng(Val(2))
              iMax = CLng(Val(2000))
              'InitProgress iMin, iMax
              txtExcelFile.Enabled = False
              
              Cnndatabase.Execute "Delete from " + TempTable + ""
              For i = 2 To 2000
                    If .Cells(i, 1) <> "" Then
                        mEmpName = .Cells(i, 1)
                        mEmpName = FindValue("Select AssetName From  " + TempTable + " Where branch ='" + gBranch + "' And AssetName ='" + mEmpName + "'")
                        If mEmpName = "" Then
                            mEmpName = FindValue("Select AssetName From AssetEmp Where branch ='" + gBranch + "' And AssetName ='" + mEmpName + "'")
                        End If
                        If mEmpName = "" Then
                            If mEmpId = "" Then
                                mEmpId = GetSnoIncrease("", 6, "AssetEmp", "Code", "Branch='" + gBranch + "'")
                            Else
                                mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                            End If
                            mEmpName = .Cells(i, 1)
                            mEmpName = FindValue("Select AssetName From AssetEmp Where branch ='" + gBranch + "' And AssetName ='" + mEmpName + "'")
                            If mEmpName = "" Then
                                mEmpName = .Cells(i, 1)
                                mShort = .Cells(i, 2)
                                If FindValue("Select AssetName From AssetEmp Where branch ='" + gBranch + "' And AssetName ='" + mEmpName + "'") <> "" Then
                                    n = i
                                    'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                                Else
                                    UpdateEmployee
                                End If
                            Else
                                n = i
                                'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                            End If
                           ' SetProgress i
                        End If
                    End If
                Next
            End With
                txtExcelFile.Enabled = True
                'WorkBook.Save
                WorkBook.Close
                'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
                'Unload Me
                mstr = "Select Code,AssetName from " + TempTable + " where Branch='" + gBranch + "'"
                
                Rs.CursorLocation = adUseClient
                Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
            
        'for category update
        ElseIf OptCategory.Value = True Then
              With wSheet
                
                iMin = CLng(Val(2))
                iMax = CLng(Val(2000))
                'InitProgress iMin, iMax
                txtExcelFile.Enabled = False
                
                Cnndatabase.Execute "Delete from " + TempTable + ""
               
                For i = 2 To 2000
                    If .Cells(i, 1) <> "" Then
                        mEmpName = .Cells(i, 1)
                        mEmpName = FindValue("Select Category From " + TempTable + " Where branch ='" + gBranch + "' And Category ='" + mEmpName + "'")
                        If mEmpName = "" Then
                            mEmpName = FindValue("Select Category From EmpCategory Where branch ='" + gBranch + "' And Category ='" + mEmpName + "'")
                        End If
                        If mEmpName = "" Then
                            If mEmpId = "" Then
                                mEmpId = GetSnoIncrease("", 6, "EmpCategory", "Cateno", "Branch='" + gBranch + "'")
                            Else
                                mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                            End If
                            mEmpName = .Cells(i, 1)
                            mEmpName = FindValue("Select Category From EmpCategory Where branch ='" + gBranch + "' And Category ='" + mEmpName + "'")
                            If mEmpName = "" Then
                                mEmpName = .Cells(i, 1)
                                If FindValue("Select Category From EmpCategory Where branch ='" + gBranch + "' And Category ='" + mEmpName + "'") <> "" Then
                                    n = i
                                    'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                                Else
                                    UpdateEmployee
                                End If
                            Else
                                n = i
                                'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                            End If
                           ' SetProgress i
                        End If
                    End If
                Next
            End With
                txtExcelFile.Enabled = True
                'WorkBook.Save
                WorkBook.Close
                'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
                'Unload Me
                mstr = "Select Cateno,Category from " + TempTable + " where Branch='" + gBranch + "'"
                
                Rs.CursorLocation = adUseClient
                Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
            
            'for grade
        ElseIf OptGrade.Value = True Then
              
              With wSheet
              iMin = CLng(Val(2))
              iMax = CLng(Val(2000))
              'InitProgress iMin, iMax
              txtExcelFile.Enabled = False
              
              Cnndatabase.Execute "Delete from " + TempTable + ""
              For i = 2 To 2000
                    If .Cells(i, 1) <> "" Then
                        mEmpName = .Cells(i, 1)
                        mEmpName = FindValue("Select name From " + TempTable + " Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                        If mEmpName = "" Then
                            mEmpName = FindValue("Select name From Grade Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                        End If
                        If mEmpName = "" Then
                            If mEmpId = "" Then
                                mEmpId = GetSnoIncrease("", 6, "Grade", "Code", "Branch='" + gBranch + "'")
                            Else
                                mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                            End If
                            mEmpName = .Cells(i, 1)
                            mEmpName = FindValue("Select name From Grade Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                            If mEmpName = "" Then
                                mEmpName = .Cells(i, 1)
                                If FindValue("Select Name From Grade Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'") <> "" Then
                                    n = i
                                    'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                                Else
                                    UpdateEmployee
                                End If
                            Else
                                n = i
                                'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                            End If
                           ' SetProgress i
                        End If
                    End If
                Next
            End With
                txtExcelFile.Enabled = True
                'WorkBook.Save
                WorkBook.Close
                'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
                'Unload Me
                mstr = "Select Code,Name from " + TempTable + " where Branch='" + gBranch + "'"
                
                Rs.CursorLocation = adUseClient
                Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
            
            'for open Leave type
        ElseIf OptLeave.Value = True Then
              
              With wSheet
              iMin = CLng(Val(2))
              iMax = CLng(Val(2000))
              'InitProgress iMin, iMax
              txtExcelFile.Enabled = False
              
              Cnndatabase.Execute "Delete from " + TempTable + ""
              For i = 2 To 2000
                    If .Cells(i, 1) <> "" Then
                        mEmpName = .Cells(i, 1)
                        mEmpName = FindValue("Select Leave From " + TempTable + " Where branch ='" + gBranch + "' And Leave ='" + mEmpName + "'")
                        If mEmpName = "" Then
                            mEmpName = FindValue("Select Leave From Leave Where branch ='" + gBranch + "' And Leave ='" + mEmpName + "'")
                        End If
                        If mEmpName = "" Then
                            If mEmpId = "" Then
                                mEmpId = GetSnoIncrease("", 6, "Leave", "Code", "Branch='" + gBranch + "'")
                            Else
                                mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                            End If
                            mEmpName = .Cells(i, 1)
                            mShort = .Cells(i, 2)
                            mEmpName = FindValue("Select Leave From Leave Where branch ='" + gBranch + "' And Leave ='" + mEmpName + "'")
                            If mEmpName = "" Then
                                mEmpName = .Cells(i, 1)
                                If FindValue("Select Leave From Leave Where branch ='" + gBranch + "' And Leave ='" + mEmpName + "'") <> "" Then
                                    n = i
                                    'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                                Else
                                    UpdateEmployee
                                End If
                            Else
                                n = i
                                'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                            End If
                           ' SetProgress i
                        End If
                    End If
                Next
            End With
                txtExcelFile.Enabled = True
                'WorkBook.Save
                WorkBook.Close
                'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
                'Unload Me
                mstr = "Select Code,Leave,Shortt from " + TempTable + " where Branch='" + gBranch + "'"
                
                Rs.CursorLocation = adUseClient
                Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
            
            'For Loan Type Master
        ElseIf OptLoan.Value = True Then
              
              With wSheet
              iMin = CLng(Val(2))
              iMax = CLng(Val(2000))
              'InitProgress iMin, iMax
              txtExcelFile.Enabled = False
              
              Cnndatabase.Execute "Delete from " + TempTable + ""
              For i = 2 To 2000
                    If .Cells(i, 1) <> "" Then
                        mEmpName = .Cells(i, 1)
                        mEmpName = FindValue("Select LoanType From " + TempTable + " Where branch ='" + gBranch + "' And LoanType ='" + mEmpName + "'")
                        If mEmpName = "" Then
                            mEmpName = FindValue("Select LoanType From Loan Where branch ='" + gBranch + "' And LoanType ='" + mEmpName + "'")
                        End If
                        If mEmpName = "" Then
                            If mEmpId = "" Then
                                mEmpId = GetSnoIncrease("", 6, "Loan", "LnCode", "Branch='" + gBranch + "'")
                            Else
                                mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                            End If
                            mEmpName = .Cells(i, 1)
                            mEmpName = FindValue("Select LoanType From Loan Where branch ='" + gBranch + "' And LoanType ='" + mEmpName + "'")
                            If mEmpName = "" Then
                                mEmpName = .Cells(i, 1)
                                If FindValue("Select LoanType From Loan Where branch ='" + gBranch + "' And LoanType ='" + mEmpName + "'") <> "" Then
                                    n = i
                                    'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                                Else
                                    UpdateEmployee
                                End If
                            Else
                                n = i
                                'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                            End If
                           ' SetProgress i
                        End If
                    End If
                Next
            End With
                txtExcelFile.Enabled = True
                'WorkBook.Save
                WorkBook.Close
                'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
                'Unload Me
                mstr = "Select LnCode,LoanType from " + TempTable + " where Branch='" + gBranch + "'"
                
                Rs.CursorLocation = adUseClient
                Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
            
            'For Place Type Master
        ElseIf OptPlace.Value = True Then
              
              With wSheet
              iMin = CLng(Val(2))
              iMax = CLng(Val(2000))
              'InitProgress iMin, iMax
              txtExcelFile.Enabled = False
              
              Cnndatabase.Execute "Delete from " + TempTable + ""
              For i = 2 To 2000
                    If .Cells(i, 1) <> "" Then
                        mEmpName = .Cells(i, 1)
                        mEmpName = FindValue("Select Description From " + TempTable + " Where branch ='" + gBranch + "' And Description ='" + mEmpName + "'")
                        If mEmpName = "" Then
                        mEmpName = FindValue("Select Description From Place Where branch ='" + gBranch + "' And Description ='" + mEmpName + "'")
                        End If
                        If mEmpName = "" Then
                            If mEmpId = "" Then
                                mEmpId = GetSnoIncrease("", 6, "Place", "Code", "Branch='" + gBranch + "'")
                            Else
                                mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                            End If
                            mEmpName = .Cells(i, 1)
                            mEmpName = FindValue("Select Description From Place Where branch ='" + gBranch + "' And Description ='" + mEmpName + "'")
                            If mEmpName = "" Then
                                mEmpName = .Cells(i, 1)
                                If FindValue("Select Description From Place Where branch ='" + gBranch + "' And Description ='" + mEmpName + "'") <> "" Then
                                    n = i
                                    'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                                Else
                                    UpdateEmployee
                                End If
                            Else
                                n = i
                                'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                            End If
                           ' SetProgress i
                        End If
                    End If
                Next
            End With
                txtExcelFile.Enabled = True
                'WorkBook.Save
                WorkBook.Close
                'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
                'Unload Me
                mstr = "Select Code,Description from " + TempTable + " where Branch='" + gBranch + "'"
                
                Rs.CursorLocation = adUseClient
                Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText

        'For Post/Designation
        ElseIf OptDesignation.Value = True Then
              
              With wSheet
              iMin = CLng(Val(2))
              iMax = CLng(Val(2000))
              'InitProgress iMin, iMax
              txtExcelFile.Enabled = False
              
              Cnndatabase.Execute "Delete from " + TempTable + ""
              For i = 2 To 2000
                    If .Cells(i, 1) <> "" Then
                        mEmpName = .Cells(i, 1)
                        mEmpName = FindValue("Select Name From " + TempTable + " Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                        If mEmpName = "" Then
                            mEmpName = FindValue("Select Name From Post Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                        End If
                        If mEmpName = "" Then
                            If mEmpId = "" Then
                                mEmpId = GetSnoIncrease("", 6, "Post", "Code", "Branch='" + gBranch + "'")
                            Else
                                mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                            End If
                            mEmpName = .Cells(i, 1)
                            mEmpName = FindValue("Select Name From Post Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                            If mEmpName = "" Then
                                mEmpName = .Cells(i, 1)
                                If FindValue("Select Name From Post Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'") <> "" Then
                                    n = i
                                    'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                                Else
                                    UpdateEmployee
                                End If
                            Else
                                n = i
                                'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                            End If
                           ' SetProgress i
                        End If
                    End If
                Next
            End With
                txtExcelFile.Enabled = True
                'WorkBook.Save
                WorkBook.Close
                'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
                'Unload Me
                mstr = "Select Code,Name from " + TempTable + " where Branch='" + gBranch + "'"
                
                Rs.CursorLocation = adUseClient
                Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText

        'For Religion
        ElseIf OptReligion.Value = True Then
              
              With wSheet
              iMin = CLng(Val(2))
              iMax = CLng(Val(2000))
              'InitProgress iMin, iMax
              txtExcelFile.Enabled = False
              
              Cnndatabase.Execute "Delete from " + TempTable + ""
              For i = 2 To 2000
                    If .Cells(i, 1) <> "" Then
                        mEmpName = .Cells(i, 1)
                        mEmpName = FindValue("Select Name From Religion Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                        If mEmpName = "" Then
                            If mEmpId = "" Then
                                mEmpId = GetSnoIncrease("", 6, "Religion", "Code", "Branch='" + gBranch + "'")
                            Else
                                mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                            End If
                            mEmpName = .Cells(i, 1)
                            mEmpName = FindValue("Select Name From Religion Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                            If mEmpName = "" Then
                                mEmpName = .Cells(i, 1)
                                If FindValue("Select Name From Religion Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'") <> "" Then
                                    n = i
                                    'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                                Else
                                    UpdateEmployee
                                End If
                            Else
                                n = i
                                'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                            End If
                           ' SetProgress i
                        End If
                    End If
                Next
            End With
                txtExcelFile.Enabled = True
                'WorkBook.Save
                WorkBook.Close
                'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
                'Unload Me
                mstr = "Select Code,Name from " + TempTable + " where Branch='" + gBranch + "'"
                
                Rs.CursorLocation = adUseClient
                Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        
        ElseIf CmdDept.Value = True Then
              
              With wSheet
              iMin = CLng(Val(2))
              iMax = CLng(Val(2000))
              'InitProgress iMin, iMax
              txtExcelFile.Enabled = False
              
              Cnndatabase.Execute "Delete from " + TempTable + ""
              For i = 2 To 2000
                    If .Cells(i, 1) <> "" Then
                        mEmpName = .Cells(i, 1)
                        mEmpName = FindValue("Select Name From " + TempTable + " Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                        If mEmpName = "" Then
                            mEmpName = FindValue("Select Name From Dept Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                        End If
                        If mEmpName = "" Then
                            If mEmpId = "" Then
                                mEmpId = GetSnoIncrease("", 6, "Dept", "Code", "Branch='" + gBranch + "'")
                            Else
                                mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                            End If
                            mEmpName = .Cells(i, 1)
                            mEmpName = FindValue("Select Name From Dept Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                            If mEmpName = "" Then
                                mEmpName = .Cells(i, 1)
                                If FindValue("Select Name From Dept Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'") <> "" Then
                                    n = i
                                Else
                                    UpdateEmployee
                                End If
                            Else
                                n = i
                                'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                            End If
                           ' SetProgress i
                        End If
                    End If
                Next
            End With
                txtExcelFile.Enabled = True
                'WorkBook.Save
                WorkBook.Close
                'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
                'Unload Me
                mstr = "Select Code,Name from " + TempTable + " where Branch='" + gBranch + "'"
                
                Rs.CursorLocation = adUseClient
                Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        
        'For Shift
        ElseIf OptShift.Value = True Then
              
              With wSheet
              iMin = CLng(Val(2))
              iMax = CLng(Val(2000))
              'InitProgress iMin, iMax
              txtExcelFile.Enabled = False
              
              Cnndatabase.Execute "Delete from " + TempTable + ""
              For i = 2 To 2000
                    If .Cells(i, 1) <> "" Then
                        mEmpName = .Cells(i, 1)
                        mEmpName = FindValue("Select Name From Shift Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                        If mEmpName = "" Then
                            If mEmpId = "" Then
                                mEmpId = GetSnoIncrease("", 6, "Shift", "Code", "Branch='" + gBranch + "'")
                            Else
                                mEmpId = GetSnoIncrease(mEmpId, 6, "", "", "")
                            End If
                            mEmpName = .Cells(i, 1)
                            mEmpName = FindValue("Select Name From Shift Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'")
                            If mEmpName = "" Then
                                mEmpName = .Cells(i, 1)
                                If FindValue("Select Name From Shift Where branch ='" + gBranch + "' And Name ='" + mEmpName + "'") <> "" Then
                                    n = i
                                    'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                                Else
                                    UpdateEmployee
                                End If
                            Else
                                n = i
                                'wSheet.Range("G" + n, "G" + n).Font.color = vbRed
                            End If
                           ' SetProgress i
                        End If
                    End If
                Next
            End With
                txtExcelFile.Enabled = True
                'WorkBook.Save
                WorkBook.Close
                'MsgBox "Succesfully Updated", vbOKOnly + vbInformation
                'Unload Me
                mstr = "Select Code,Name from " + TempTable + " where Branch='" + gBranch + "'"
                
                Rs.CursorLocation = adUseClient
                Rs.Open mstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
            
            'show data in grid
            If Rs.EOF <> True Then
                Set GridData.DataSource = Rs
                'GridData.ColWidth(0) = 0
                'lblEmp.Caption = GridData.Rows - 1
                cmdSave.Enabled = True
                CmdExcel.Enabled = True
            Else
                GridData.Clear
                'lblEmp.Caption = 0
                cmdSave.Enabled = False
                CmdExcel.Enabled = False
            End If
            
            Rs.Close
    Lblmsg.Visible = False
End Sub
Public Function UpdateEmployee()
    Dim rsData As New ADODB.Recordset
    OpenRsAdd rsData, TempTable
    If OptAssets.Value = True Then
        With rsData
            .AddNew
            NullValueCheck rsData
            !Code = mEmpId
            !AssetName = mEmpName
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            '!LastUpdateDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
     ElseIf OptCategory.Value = True Then
        With rsData
            .AddNew
            NullValueCheck rsData
            !cateno = mEmpId
            !Category = mEmpName
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            '!LastUpdateDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
        
     ElseIf OptGrade.Value = True Then
        With rsData
            .AddNew
            NullValueCheck rsData
            !Code = mEmpId
            !Name = mEmpName
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            '!LastUpdateDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = "SUPER"
            !EnteredBy = "SUPER"
            !Gradeno = mEmpId
            !Grade = mEmpName
            .Update
            .Close
        End With
        
     ElseIf OptLeave.Value = True Then
        With rsData
            .AddNew
            NullValueCheck rsData
            !Code = Right(mEmpId, 3)
            !Leave = mEmpName
            !Shortt = mShort
            !Rate = 0
            !WithPay = 0
            !Days = 0
            !FullPay = 1
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            '!LastUpdateDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
     ElseIf OptLoan.Value = True Then
        With rsData
            .AddNew
            NullValueCheck rsData
            !LnCode = mEmpId
            !LoanType = mEmpName
            !PostCode = ""
            !Posted = 0
            !WithInterest = 0
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            '!LastUpdateDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
        
    ElseIf OptPlace.Value = True Then
        With rsData
            .AddNew
            NullValueCheck rsData
            !Code = mEmpId
            !Description = mEmpName
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            '!LastUpdateDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
    ElseIf OptDesignation.Value = True Then
        With rsData
            .AddNew
            NullValueCheck rsData
            !Code = mEmpId
            !Name = mEmpName
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            '!LastUpdateDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
    ElseIf CmdDept.Value = True Then
        With rsData
            .AddNew
            NullValueCheck rsData
            !Code = mEmpId
            !Name = mEmpName
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            '!LastUpdateDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
    ElseIf OptReligion.Value = True Then
        With rsData
            .AddNew
            NullValueCheck rsData
            !Code = mEmpId
            !Name = mEmpName
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            '!LastUpdateDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
    ElseIf OptShift.Value = True Then
        With rsData
            .AddNew
            NullValueCheck rsData
            !Code = mEmpId
            !Name = mEmpName
            !ShiftStart = 0
            !ShiftEnd = 0
            !Branch = gBranch
            !HWSerial = gHWSERial
            !HWSerial2 = gHWSERial
            '!LastUpdateDate = Format(Now, "dd-mmm-yyyy")
            !TouchValue = Format(Now, "yyyymmddhhmmss")
            !Authorise = "A00"
            !AuthIds = "SUPER"
            !EnteredBy = "SUPER"
            .Update
            .Close
        End With
    End If
End Function

Private Sub cmdSave_Click()
    lblMode.Visible = True
    If OptAssets.Value = True Then
        Cnndatabase.Execute "Insert Into AssetEmp  select * from " + TempTable + ""
        OptAssets.Value = False
    ElseIf OptCategory.Value = True Then
        Cnndatabase.Execute "Insert Into EmpCategory  select * from " + TempTable + ""
        OptCategory.Value = False
    ElseIf OptGrade.Value = True Then
        Cnndatabase.Execute "Insert Into Grade select * from " + TempTable + ""
        OptGrade.Value = False
    ElseIf OptLeave.Value = True Then
        Cnndatabase.Execute "Insert Into Leave select * from " + TempTable + ""
        OptLeave.Value = False
    ElseIf OptLoan.Value = True Then
        Cnndatabase.Execute "Insert Into Loan select * from " + TempTable + ""
        OptLoan.Value = False
    ElseIf OptPlace.Value = True Then
        Cnndatabase.Execute "Insert Into Place select * from " + TempTable + ""
        OptPlace.Value = False
    ElseIf OptDesignation.Value = True Then
        Cnndatabase.Execute "Insert Into Post select * from " + TempTable + ""
        OptDesignation.Value = False
    ElseIf OptReligion.Value = True Then
        Cnndatabase.Execute "Insert Into Religion select * from " + TempTable + ""
        OptReligion.Value = False
    ElseIf OptShift.Value = True Then
        Cnndatabase.Execute "Insert Into Shift select * from " + TempTable + ""
        OptShift.Value = False
    ElseIf CmdDept.Value = True Then
        Cnndatabase.Execute "Insert Into Dept select * from " + TempTable + ""
        CmdDept.Value = False
    
    End If
    Cnndatabase.Execute "drop table " + TempTable + ""
    Dim mRec As String
    mRec = GridData.Rows - 1
    
    MsgBox "" + mRec + " Records Updated in " + mMaster + " Master", vbOKOnly + vbInformation, "Payroll"
    cmdSave.Enabled = False
    txtExcelFile.Text = ""
    GridData.Clear
    GridData.Rows = 2
    Lblmsg.Visible = False
    mEmpId = ""
    mEmpName = ""
End Sub

Private Sub Form_Load()
    FrmGeneralSetup.Top = 100
    gBranch = "HO0000"
    Set cnn = Nothing
    cnn.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset, mPwd As String
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", cnn, adOpenStatic, adLockReadOnly, adCmdText
    If rsmain.EOF = False Then
        gDataBase = rsmain.Fields("databasename")
        gDataBaseGen = rsmain.Fields("nTfatset")
        gDataBaseGenStr = rsmain.Fields("nTfatset") + ".dbo."
        msqlserver = rsmain.Fields("servername")
        gSQLServer = msqlserver
        mPwd = IIf(IsNull(rsmain!Password) = True, "", rsmain!Password)
    End If
    rsmain.Close
    'Cnn.Close

                
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password='" & mPwd & "';server=" + msqlserver + ";Initial Catalog=" + gDataBase
    Set Cnndatabase = Nothing
    Cnndatabase.ConnectionString = mconnstr
    Cnndatabase.Open
    Cnndatabase.CommandTimeout = 500
    mMaster = ""
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Post' And Column_Name='Name'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Post Add Name varchar(100)"
              Xmain.gsDbDbf.Execute "Update Post Set Name = Post "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Post' And Column_Name='Code'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Post Add Code varchar(100)"
              Xmain.gsDbDbf.Execute "Update Post Set Code = PostNo "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Grade' And Column_Name='Name'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Grade Add Name varchar(100)"
              Xmain.gsDbDbf.Execute "Update Grade Set Name = Grade "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Grade' And Column_Name='Code'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Grade Add Code varchar(100)"
              Xmain.gsDbDbf.Execute "Update Grade Set Code = GradeNo "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Dept' And Column_Name='Code'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Dept Add Name varchar(100)"
              Xmain.gsDbDbf.Execute "Update Dept Set Name = Dept "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Dept' And Column_Name='Code'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Dept Add Code varchar(100)"
              Xmain.gsDbDbf.Execute "Update Dept Set Code = DeptNo "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Post' And Column_Name='Name'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Post Add Name varchar(100)"
              Xmain.gsDbDbf.Execute "Update Post Set Name = Post "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Grade' And Column_Name='Name'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Grade Add Name varchar(100)"
              Xmain.gsDbDbf.Execute "Update Grade Set Name = Grade "
        End If
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Dept' And Column_Name='Name'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table Dept Add Name varchar(100)"
              Xmain.gsDbDbf.Execute "Update Dept Set Name = Dept "
        End If
        
End Sub
Public Function TempFileCreate(ByVal xbasetable As String, xSqlstr As String)
    TempFileCreate = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
       TempFileCreate = Mid(Rs.Fields("name"), 8, Len(Rs.Fields("name")) - 1)
    End If
    Rs.Close
    If TempFileCreate <> "" Then
        TempFileCreate = "TempOth" + Trim(Str(Val(TempFileCreate) + 1))
    Else
        TempFileCreate = "TempOth10001"
    End If
    Rs.CursorLocation = adUseClient
    If TempFileCreate <> "" Then
        If xSqlstr = "" Then
            Rs.Open "select * into " + TempFileCreate + " from " + xbasetable + " where 1=2", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            Rs.Open "select * into " + TempFileCreate + " from " + xbasetable + " where " + xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    End If
End Function
Public Function tempfiledelete(ByVal xTable As String)
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "select name from sysobjects where name='" + xTable + "'", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
        Rs.Close
        Rs.CursorLocation = adUseClient
        Rs.Open "drop table " + xTable, Cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
    Else
        Rs.Close
    End If
End Function

Public Function FindValue(ByVal mSqlStr As String)
    On Error GoTo mError
    Dim Rs As New ADODB.Recordset
    FindValue = ""
    Rs.CursorLocation = adUseClient
    Rs.Open mSqlStr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    If IsNull(FindValue) = True Then FindValue = ""
    Rs.Close
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 202 Then  'varchar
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
            ElseIf xdatabase.Fields(i).Type = 17 Then 'TinyInt
                xdatabase.Fields(i) = 0
            End If
        End If
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


Public Function TouchValueGet() As Currency
    Dim mstr As String
    TouchValueGet = Val(Format(FindValue("Select getdate()"), "YYYYMMDDHHMM"))
End Function

Public Function GetSnoIncrease(mSno As String, mLength As Integer, Optional mtable As String = "", Optional mField As String = "", Optional mCond As String = "")
    If mtable = "" Then
        mSno = CStr(Val(mSno) + 1)
    Else
        mSno = CStr(Val(FindData(mtable, "IsNull(Max(" + mField + "),0)", mCond)) + 1)
    End If
    If Len(mSno) < mLength Then
        mSno = "1" + Replace(Space(mLength - Len(mSno) - 1), " ", "0") + mSno
    End If
    GetSnoIncrease = mSno
End Function

Private Sub OptAssets_Click()
    LblOpt.Caption = OptAssets.Caption
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AssetEmp' And Column_Name='RecordKey'") <> "" Then
        Xmain.gsDbDbf.Execute "ALTER TABLE AssetEmp DROP COLUMN RecordKey"
    End If
    mMaster = "AssetEmp"
    TempTable = TempFileCreate("AssetEmp", "")
End Sub

Private Sub OptCategory_Click()
    LblOpt.Caption = OptCategory.Caption
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'EmpCategory' And Column_Name='RecordKey'") <> "" Then
        Xmain.gsDbDbf.Execute "ALTER TABLE EmpCategory DROP COLUMN RecordKey"
    End If
    mMaster = "EmpCategory"
    TempTable = TempFileCreate("EmpCategory", "")
End Sub

Private Sub OptDesignation_Click()
    LblOpt.Caption = OptDesignation.Caption
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Post' And Column_Name='RecordKey'") <> "" Then
        Xmain.gsDbDbf.Execute "ALTER TABLE Post DROP COLUMN RecordKey"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Post' And Column_Name='Branch'") = "" Then
        Xmain.gsDbDbf.Execute "ALTER TABLE Post Add Branch Varchar(6)"
    End If
    mMaster = "Post"
    TempTable = TempFileCreate("Post", "")
End Sub

Private Sub OptGrade_Click()
    LblOpt.Caption = OptGrade.Caption
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Grade' And Column_Name='RecordKey'") <> "" Then
        Xmain.gsDbDbf.Execute "ALTER TABLE Grade DROP COLUMN RecordKey"
    End If
    mMaster = "Grade"
    TempTable = TempFileCreate("Grade", "")
End Sub

Private Sub OptLeave_Click()
    LblOpt.Caption = OptLeave.Caption
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Leave' And Column_Name='RecordKey'") <> "" Then
        Xmain.gsDbDbf.Execute "ALTER TABLE Leave DROP COLUMN RecordKey"
    End If
    mMaster = "Leave"
    TempTable = TempFileCreate("Leave", "")
End Sub

Private Sub OptLoan_Click()
    LblOpt.Caption = OptLoan.Caption
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Loan' And Column_Name='RecordKey'") <> "" Then
        Xmain.gsDbDbf.Execute "ALTER TABLE Loan DROP COLUMN RecordKey"
    End If
    mMaster = "Loan"
    TempTable = TempFileCreate("Loan", "")
End Sub

Private Sub OptPlace_Click()
    LblOpt.Caption = OptPlace.Caption
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Place' And Column_Name='RecordKey'") <> "" Then
        Xmain.gsDbDbf.Execute "ALTER TABLE Place DROP COLUMN RecordKey"
    End If
    mMaster = "Place"
    TempTable = TempFileCreate("Place", "")
End Sub

Private Sub OptReligion_Click()
    LblOpt.Caption = OptReligion.Caption
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Religion' And Column_Name='RecordKey'") <> "" Then
        Xmain.gsDbDbf.Execute "ALTER TABLE Religion DROP COLUMN RecordKey"
    End If
    mMaster = "Religion"
    TempTable = TempFileCreate("Religion", "")
End Sub

Private Sub OptShift_Click()
If OptShift.Value = True Then
        LblOpt.Caption = OptShift.Caption
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Shift' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Shift DROP COLUMN RecordKey"
        End If
        mMaster = "Shift"
        TempTable = TempFileCreate("Shift", "")
End If
End Sub

Private Sub txtExcelFile_dblClick()
    If mMaster = "" Then
        MsgBox "Dear User, Please Select Master", vbInformation + vbOKOnly, "Payroll"
        Exit Sub
    Else
        With cmdlExcel
                .InitDir = App.Path
                .ShowOpen
                txtExcelFile.Text = cmdlExcel.FileName
        End With
        CmdRefresh.Enabled = True
    End If
End Sub
Public Function FindData(mtable As String, mField As String, Optional mCond As String = "", Optional mdatatype As String = "T", Optional mSqlStr As String = "", Optional mTSGeneral As Boolean = False)
    If mdatatype = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mtable = "TSGeneral.Dbo." + mtable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(mSqlStr <> "", mSqlStr, "Select " + mField + " from " + mtable + IIf(mCond <> "", " Where " + mCond, "")), Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
End Function

Private Sub InitProgress(ByVal iMin As Long, ByVal iMax As Long)
    ' get progress bar width
   ' m_sWidth = Me.lblBack.Width
    ' save min value for further calculations
    m_iMin = iMin
    ' calculate max counter value
    If iMin = 1 Then
        m_iMaxValue = iMax
    Else
        m_iMaxValue = Abs(iMax - iMin)
        If iMin < 1 Then
            m_iMaxValue = m_iMaxValue + 1
        End If
    End If
    ' set initial counter value
    m_iValue = 1
End Sub

Private Sub XButton1_Click()
    Unload Me
   ' FrmMain.Toolbar1.Visible = True
End Sub
