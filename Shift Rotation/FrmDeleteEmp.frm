VERSION 5.00
Begin VB.Form FrmDeleteEmp 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Employee Update"
   ClientHeight    =   1365
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6615
   LinkTopic       =   "Form1"
   ScaleHeight     =   1365
   ScaleWidth      =   6615
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   255
      Left            =   5160
      TabIndex        =   5
      Top             =   1680
      Width           =   1095
   End
   Begin VB.TextBox txtIp 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   600
      TabIndex        =   2
      Text            =   "192.168.1.201"
      Top             =   360
      Width           =   2055
   End
   Begin VB.TextBox TxtPort 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   3480
      TabIndex        =   1
      Text            =   "4370"
      Top             =   360
      Width           =   1095
   End
   Begin VB.CommandButton CmdConnect 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Connect"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5160
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   360
      Width           =   1215
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "IP"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   360
      Width           =   375
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Port"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2760
      TabIndex        =   3
      Top             =   360
      Width           =   375
   End
End
Attribute VB_Name = "FrmDeleteEmp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Rs As New zkemkeeper.CZKEM
Public iMachine As Integer
Public mConnect As String
Public Cnndatabase As New ADODB.Connection

Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function

Private Sub CmdConnect_Click()
    Dim am As String
    Dim a As Integer, sPassword As String, sName As String, sEnrollNumber As String, bEnabled As Boolean
    Dim iPrivilege As Integer
    a = TxtPort.Text
    
    
    If CmdConnect.Caption = "Disconnect" Then
        Unload FrmDeleteEmp
        Exit Sub
    End If
    iMachine = 1
    'iPrivilege = 0
    'sPassword = ""
    'sName = ""
    sEnrollNumber = ""
    'bEnabled = False
    
    mConnect = "False"
    mConnect = Rs.Connect_Net(txtIp.Text, a)
    If mConnect = "True" Then
        CmdConnect.Caption = "Disconnect"
    Else
        CmdConnect.Caption = "Connect"
    End If
    
     
    Dim mDataBase As String
    Dim msqlserver As String, mPwd As String
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mDataBase = rsmain.Fields("databasename")
        msqlserver = rsmain.Fields("servername")
         gsHwSerial = rsmain.Fields("hwserial")
        gNature001 = rsmain.Fields("nature001")
        gnTfatSet = rsmain.Fields("ntfatset")
        gDataBaseGen = gnTfatSet
        gDataBaseGenStr = gnTfatSet + ".Dbo."
        ' = rsmain!Branch
    End If
    rsmain.Close
    Cnndatabase.Close
    
    
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + msqlserver + ";Initial Catalog=" + mDataBase + ";Password = " + IIf(Trim(mPwd) <> "", " '" + mPwd + "'", "") + ";"
    Cnndatabase.Open mconnstr
    
    
    Rs.ReadAllUserID (iMachine)
    While Rs.SSR_GetAllUserInfo(iMachine, sEnrollNumber, sName, sPassword, 0, bEnabled)
        Dim Mrs As New ADODB.Recordset
        Mrs.Open "Select * From Employee Where EmpCompid = '" + sEnrollNumber + "' And Status = 'L'", Cnndatabase, adOpenDynamic, adLockReadOnly
        If Mrs.EOF <> True Then
            Dim mStatus As String
            mStatus = Mrs.Fields("Status")
            If mStatus = "L" Then
                If Rs.SSR_DeleteEnrollData(iMachine, sEnrollNumber, 0) Then
                End If
            End If
        End If
    Wend

End Sub

Private Sub Command1_Click()
Dim am As String
    Dim a As Integer, sPassword As String, sName As String, sEnrollNumber As String, bEnabled As Boolean
    Dim iPrivilege As Integer
    a = TxtPort.Text
    
    
    If CmdConnect.Caption = "Disconnect" Then
        Unload FrmAttendance
        Exit Sub
    End If
    iMachine = 1
    'iPrivilege = 0
    'sPassword = ""
    'sName = ""
    sEnrollNumber = ""
    'bEnabled = False
    
    mConnect = "False"
    mConnect = Rs.Connect_Net(txtIp.Text, a)
    If mConnect = "True" Then
        CmdConnect.Caption = "Disconnect"
    Else
        CmdConnect.Caption = "Connect"
    End If
    
     
    Dim mDataBase As String
    Dim msqlserver As String, mPwd As String
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mDataBase = rsmain.Fields("databasename")
        msqlserver = rsmain.Fields("servername")
         gsHwSerial = rsmain.Fields("hwserial")
        gNature001 = rsmain.Fields("nature001")
        gnTfatSet = rsmain.Fields("ntfatset")
        gDataBaseGen = gnTfatSet
        gDataBaseGenStr = gnTfatSet + ".Dbo."
        ' = rsmain!Branch
    End If
    rsmain.Close
    Cnndatabase.Close
    
    
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + msqlserver + ";Initial Catalog=" + mDataBase + ";Password = " + IIf(Trim(mPwd) <> "", " '" + mPwd + "'", "") + ";"
    Cnndatabase.Open mconnstr
    
    
    Rs.ReadAllUserID (iMachine)
    While Rs.SSR_GetAllUserInfo(iMachine, sEnrollNumber, sName, sPassword, 0, bEnabled)
        Dim Mrs As New ADODB.Recordset
        Mrs.Open "Select * From Employee Where EmpCompid = '" + sEnrollNumber + "'", Cnndatabase, adOpenDynamic, adLockReadOnly
        If Mrs.EOF <> True Then
            Dim mStatus As String
            mStatus = Mrs.Fields("Status")
            If mStatus = "L" Then
                If Rs.SSR_DelUserTmpExt(iMachine, sEnrollNumber, 0) Then
                End If
            End If
        End If
    Wend

End Sub
