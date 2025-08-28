VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm Frmmain 
   AutoShowChildren=   0   'False
   BackColor       =   &H00FFFFFF&
   Caption         =   "T.fat ERP"
   ClientHeight    =   7260
   ClientLeft      =   225
   ClientTop       =   255
   ClientWidth     =   9585
   Icon            =   "V.frx":0000
   LinkTopic       =   "MDIForm1"
   ScrollBars      =   0   'False
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin MSComctlLib.StatusBar StatusBar 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   6885
      Width           =   9585
      _ExtentX        =   16907
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   2646
            MinWidth        =   2646
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   44097
            MinWidth        =   44097
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "FrmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    
    
    Option Explicit
    Dim mFormopen As Boolean, mSqlServer As String

Private Sub MDIForm_Activate()
    If mFormopen = False Then
        mFormopen = True
       ' gUser = "kts"
        With FrmPassWord
            .cmdSelect_Click
            '.Show vbModal
            If .Tag = "" Then
                cnnDataBase.Close
                Unload FrmPassWord
                Me.Tag = "CLOSE"
                Unload Me
               Exit Sub
            End If
        End With
        Unload FrmPassWord
        If UCase(gUser) <> "SUPER" Then
            If UserRightSetup() = False Then
                MsgBox gSal + "User Right Not Set", vbOKOnly + vbInformation
                Unload Me
                Exit Sub
            End If
        End If
        
        gSal = "Dear " + gUser + ", "
        
        CheckControlPara
        
        FrmBackScreen.Move 0, 0, Me.Height, Me.Width
        
        FrmBackScreen.Show
        'FrmBackScreen.UpdateGraph
        FrmBackScreen.Enabled = False
        
        DeleteTempFileUnUse
        
        FrmRepCenter.Show
        'FrmOpening.Show
        'FrmKotTouchScreen.Show
    End If
End Sub

Private Sub MDIForm_Load()
    cnnDataBase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    Dim mDataBase As String
    Dim msoftware As String
    Dim mPwd As String
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", cnnDataBase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        gDataBase = rsmain.Fields("databasename")
        gDataBaseGen = rsmain.Fields("nTfatset")
        gDataBaseGenStr = rsmain.Fields("nTfatset") + ".dbo."
        mSqlServer = rsmain.Fields("servername")
        gSQLServer = mSqlServer
        msoftware = rsmain.Fields("software")
        gBranch = rsmain.Fields("branch")
        gHWSerial = rsmain!HWSerial
        'mPwd = IIf(IsNull(rsmain!Password) = True, "", rsmain!Password)
        mPwd = ""
    End If
    rsmain.Close
    gActiveDate = ""
    mFormopen = False
    
    cnnDataBase.Close
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=" + mPwd + ";server=" + mSqlServer + ";Initial Catalog=" + gDataBase
    cnnDataBase.ConnectionString = mconnstr
    cnnDataBase.Open
    cnnDataBase.CommandTimeout = 500
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=" + mPwd + ";server=" + mSqlServer + ";Initial Catalog=" + gDataBaseGen
    cnnGeneral.ConnectionString = mconnstr
    cnnGeneral.Open
    
    gBranchName = "Popular Wheeler"
    
    Dim mCap As String
    If Dir(App.Path + "\TfatModule.Inf") <> "" Then
        mCap = ReadFile(App.Path + "\TfatModule.Inf")
        gSoftwareHeading = mCap
    Else
        mCap = "T.fat "
    End If
    Me.Caption = mCap + " Report Desktop"
 End Sub

Private Sub mnuRepMaintain_Click()
    FrmRepMaintain.Show
End Sub

Private Sub mnuReportCenter_Click()
    FrmRepCenter.Show
End Sub

