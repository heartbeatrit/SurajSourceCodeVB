VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.MDIForm FrmMain 
   AutoShowChildren=   0   'False
   BackColor       =   &H00FFFFFF&
   Caption         =   "T.fat "
   ClientHeight    =   7260
   ClientLeft      =   225
   ClientTop       =   255
   ClientWidth     =   9585
   Icon            =   "FrmMain.frx":0000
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
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
         EndProperty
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
        
        gUser = "Super"
        'With FrmPassWord
        '    .Show vbModal
        '    If .Tag = "" Then
        '        cnnDataBase.Close
        '        Unload FrmPassWord
        '        Me.Tag = "CLOSE"
        '        Unload Me
        '       Exit Sub
        '    End If
        'End With
        'Unload FrmPassWord
        
        If UCase(gUser) <> "SUPER" Then
            If UserRightSetup() = False Then
                MsgBox gSal + "User Right Not Set", vbOKOnly + vbInformation
                Unload Me
                Exit Sub
            End If
        End If
        
        
        'gBranch = "SRPLGK"
        'gBranch = "SRPLGK"
        
        gSal = "Dear " + gUser + ", "
        
        CheckControlPara
        
        FrmBackScreen.Move 0, 0, Me.Height, Me.Width
        
        FrmBackScreen.Show
        'FrmBackScreen.UpdateGraph
        FrmBackScreen.Enabled = False
        
        DeleteTempFileUnUse
        
        'FrmKotTouchScreen.Show
        
        FrmRepCenter.Show
    End If
    Dim mCap As String
    If Dir(App.Path + "\TfatModule.Inf") <> "" Then
        mCap = ReadFile(App.Path + "\TfatModule.Inf")
    End If
    Me.Caption = "T.fat " + mCap + " Report Desktop   "
    
End Sub

Private Sub MDIForm_Load()
    cnnDataBase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    Dim mDataBase As String
    Dim msoftware As String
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
    End If
    rsmain.Close
    gActiveDate = ""
    mFormopen = False
    
    cnnDataBase.Close
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" + mSqlServer + ";Initial Catalog=" + gDataBase
    cnnDataBase.ConnectionString = mconnstr
    cnnDataBase.Open
    cnnDataBase.CommandTimeout = 500
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" + mSqlServer + ";Initial Catalog=" + gDataBaseGen
    cnnGeneral.ConnectionString = mconnstr
    cnnGeneral.Open
    
    gBranchName = "Popular Wheeler"
    
End Sub

Private Sub mnuRepMaintain_Click()
    FrmRepMaintain.Show
End Sub

Private Sub mnuReportCenter_Click()
    FrmRepCenter.Show
End Sub
