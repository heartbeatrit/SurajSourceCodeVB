VERSION 5.00
Begin VB.MDIForm FrmMain 
   AutoShowChildren=   0   'False
   BackColor       =   &H00FFFFFF&
   Caption         =   "T.fat ERP"
   ClientHeight    =   7260
   ClientLeft      =   225
   ClientTop       =   255
   ClientWidth     =   9585
   Icon            =   "FrmMain.frx":0000
   LinkTopic       =   "MDIForm1"
   ScrollBars      =   0   'False
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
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
       'gUser = "Super"
'        With FrmPassWord
'            .Show vbModal
'            If .Tag = "" Then
'                Cnndatabase.Close
'                Unload FrmPassWord
'                Me.Tag = "CLOSE"
'                Unload Me
'               Exit Sub
'            End If
'        End With
'        Unload FrmPassWord
'        If UCase(gUser) <> "SUPER" Then
'            If UserRightSetup() = False Then
'                MsgBox gSal + "User Right Not Set", vbOKOnly + vbInformation
'                Unload Me
'                Exit Sub
'            End If
'        End If
'
'        gSal = "Dear " + gUser + ", "
        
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
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    Dim mDataBase As String
    Dim msoftware As String
    Dim mPWD As String
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        gDataBase = rsmain.Fields("databasename")
        gDataBaseGen = rsmain.Fields("nTfatset")
        gDataBaseGenStr = rsmain.Fields("nTfatset") + ".dbo."
        mSqlServer = rsmain.Fields("servername")
        gSQLServer = mSqlServer
        msoftware = rsmain.Fields("software")
        gBranch = rsmain.Fields("branch")
        gHWSERial = rsmain!HWSerial
        'mPwd = IIf(IsNull(rsmain!Password) = True, "", rsmain!Password)
        mPWD = ""
    End If
    rsmain.Close
    gActiveDate = ""
    mFormopen = False
    
    Cnndatabase.Close
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=" + mPWD + ";server=" + mSqlServer + ";Initial Catalog=" + gDataBase
    Cnndatabase.ConnectionString = mconnstr
    Cnndatabase.Open
    Cnndatabase.CommandTimeout = 500
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=" + mPWD + ";server=" + mSqlServer + ";Initial Catalog=" + gDataBaseGen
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

