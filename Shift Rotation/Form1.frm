VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FrmShiftUpdate 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   Caption         =   "Shift Rotation"
   ClientHeight    =   7170
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9840
   BeginProperty Font 
      Name            =   "Trebuchet MS"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7170
   ScaleWidth      =   9840
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00C0FFC0&
      ClipControls    =   0   'False
      Height          =   1335
      Left            =   0
      ScaleHeight     =   1275
      ScaleWidth      =   9915
      TabIndex        =   2
      Top             =   0
      Width           =   9975
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Get Attn Log From Machine "
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   5760
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   120
         Width           =   2055
      End
      Begin VB.CommandButton CmdUpdate 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Update in Tfat"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   8040
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   120
         Width           =   1575
      End
      Begin VB.TextBox txtIp 
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   960
         TabIndex        =   6
         Text            =   "192.168.1.201"
         Top             =   120
         Width           =   2055
      End
      Begin VB.TextBox TxtPort 
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   960
         TabIndex        =   5
         Text            =   "4370"
         Top             =   600
         Width           =   1095
      End
      Begin VB.CommandButton CmdConnect 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Shift Rotation"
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
         Left            =   3600
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   120
         Width           =   1695
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Emp. Update"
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
         Left            =   3600
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   600
         Width           =   1695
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
         TabIndex        =   8
         Top             =   120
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
         Left            =   240
         TabIndex        =   7
         Top             =   600
         Width           =   375
      End
   End
   Begin MSFlexGridLib.MSFlexGrid Grid 
      Height          =   5655
      Left            =   120
      TabIndex        =   1
      Top             =   1440
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   9975
      _Version        =   393216
      BackColorFixed  =   12648384
      AllowUserResizing=   3
      Appearance      =   0
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   10200
      Top             =   -240
   End
   Begin VB.Label lblTZ 
      Caption         =   "Label3"
      Height          =   615
      Left            =   1440
      TabIndex        =   0
      Top             =   -1200
      Visible         =   0   'False
      Width           =   1695
   End
End
Attribute VB_Name = "FrmShiftUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Rs As New zkemkeeper.CZKEM
Public iMachine As Integer
Public mConnect As String
Public Cnndatabase As New ADODB.Connection
'Dim rs_OnAttTransactionEx1 As New zkemkeeper_IZKEMEvents_OnAttTransactionExEventHandler
Private FText As String
Public Event OnChange(ByVal rs_OnHIDNum As Integer)
Dim a As Integer, sPassword As String, sName As String, sEnrollNumber As String, bEnabled As Boolean
    Dim iPrivilege As Integer

Private Sub CmdConnect_Click()
    Dim am As String
    a = TxtPort.Text
    If CmdConnect.Caption = "Disconnect" Then
        Unload FrmShiftUpdate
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
    
     
'    Dim mDataBase As String
'    Dim msqlserver As String, mPwd As String
'    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
'    Dim rsmain As New ADODB.Recordset
'    rsmain.CursorLocation = adUseClient
'    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
'    If rsmain.EOF = False Then
'        mDataBase = rsmain.Fields("databasename")
'        msqlserver = rsmain.Fields("servername")
'         gsHwSerial = rsmain.Fields("hwserial")
'        gNature001 = rsmain.Fields("nature001")
'        gnTfatSet = rsmain.Fields("ntfatset")
'        gDataBaseGen = gnTfatSet
'        gDataBaseGenStr = gnTfatSet + ".Dbo."
'        ' = rsmain!Branch
'    End If
'    rsmain.Close
'    Cnndatabase.Close
'
'
'    Dim mconnstr As String
'    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + msqlserver + ";Initial Catalog=" + mDataBase + ";Password = " + IIf(Trim(mPwd) <> "", " '" + mPwd + "'", "") + ";"
'    Cnndatabase.Open mconnstr
    
    
    Rs.ReadAllUserID (iMachine)
    While Rs.SSR_GetAllUserInfo(iMachine, sEnrollNumber, sName, sPassword, 0, bEnabled)
        'Combo1.AddItem (sEnrollNumber)
        Dim Mrs As New ADODB.Recordset
        Mrs.Open "Select * From Employee Where EmpCompid = '" + sEnrollNumber + "'", Cnndatabase, adOpenDynamic, adLockReadOnly
        If Mrs.EOF <> True Then
            Dim TZ As String, OLDTZ As String, mShift As String
            mShift = Mrs.Fields("Shift")
            OLDTZ = ""
            
            If UCase(FindValue("Select Name from Shift where CODE = '" + mShift + "'")) = "1ST" Then
                If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
                    lblTZ.Caption = OLDTZ
                End If
                
                If Mrs!HrsPerDay = 8 Then
                    If lblTZ.Caption = "0:0:0:0" Then
                        TZ = "0:0:0:0"
                    ElseIf lblTZ.Caption = "1:2:0:1" Then
                        TZ = "3:4:0:0"
                    ElseIf lblTZ.Caption = "3:4:0:1" Then
                        TZ = "1:2:0:1"
                    End If
                Else
                    If lblTZ.Caption = "0:0:0:0" Then
                        TZ = "0:0:0:0"
                    ElseIf lblTZ.Caption = "5:6:0:1" Then
                        TZ = "7:8:0:1"
                    ElseIf lblTZ.Caption = "7:8:0:1" Then
                        TZ = "5:6:0:1"
                    End If
                End If
                
                If Rs.SetUserTZStr(iMachine, sEnrollNumber, TZ) Then
                End If
                Dim Shift As String
                Shift = FindValue("Select Code From Shift where Name = '2nd'")
                Cnndatabase.Execute "Update Employee Set Shift = '" + Shift + "' Where EMpid = '" + Mrs!Empid + "'"
            ElseIf UCase(FindValue("Select Name from Shift where Code = '" + Mrs!Shift + "'")) = "2ND" Then
                If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
                    lblTZ.Caption = OLDTZ
                End If
                
                If Mrs!HrsPerDay = 8 Then
                    If lblTZ.Caption = "0:0:0:0" Then
                        TZ = "0:0:0:0"
                    ElseIf lblTZ.Caption = "1:2:0:1" Then
                        TZ = "3:4:0:0"
                    ElseIf lblTZ.Caption = "3:4:0:1" Then
                        TZ = "1:2:0:1"
                    End If
                Else
                    If lblTZ.Caption = "0:0:0:0" Then
                        TZ = "0:0:0:0"
                    ElseIf lblTZ.Caption = "5:6:0:1" Then
                        TZ = "7:8:0:1"
                    ElseIf lblTZ.Caption = "7:8:0:1" Then
                        TZ = "5:6:0:1"
                    End If
                End If
                
                If Rs.SetUserTZStr(iMachine, sEnrollNumber, TZ) Then
                End If
                'Dim Shift As String
                Shift = FindValue("Select Code From Shift where Name = '1st'")
                Cnndatabase.Execute "Update Employee Set Shift = '" + Shift + "' Where EMpid = '" + Mrs!Empid + "'"
                
            End If
        End If
    Wend
End Sub
Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function

Private Sub CmdUpdate_Click()
    Dim a As Integer, mEmpid As String, TZ As Integer
    For a = 1 To Grid.Rows
        mEmpid = Grid.TextMatrix(a, 1)
        TZ = Grid.TextMatrix(1, 5)
    Next
End Sub

Private Sub Command1_Click()
    Dim am As String
    a = TxtPort.Text
    If Command1.Caption = "Disconnect" Then
        Unload FrmShiftUpdate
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
        Command1.Caption = "Disconnect"
    Else
        Command1.Caption = "Connect"
    End If
    
     
    Dim i As Integer
    i = 0
    
    Grid.Cols = 6
    Grid.TextMatrix(0, 1) = "EmpId"
    Grid.TextMatrix(0, 2) = "Attn Date"
    Grid.TextMatrix(0, 3) = "Time"
    Grid.TextMatrix(0, 4) = "Time"
    Dim idwVerifyMode As Long, idwInOutMode As Long, idwYear As Long, idwMonth As Long, idwDay As Long, idwHour As Long, idwMinute As Long, idwSecond  As Long, idwWorkcode As Long
    If Rs.ReadAllUserID(iMachine) Then
        If Rs.ReadGeneralLogData(iMachine) Then
        
            While Rs.SSR_GetGeneralLogData(iMachine, sEnrollNumber, idwVerifyMode, idwInOutMode, idwYear, idwMonth, idwDay, idwHour, idwMinute, idwSecond, idwWorkcode)
                Dim mDatetime As Date, mTime As String
                If idwDay <> 0 Then mDatetime = Format(CStr(idwYear) + "-" + CStr(idwMonth) + "-" + CStr(idwDay), "DD/MM/YYYY")
                If idwHour <> 0 Then mTime = CStr(idwHour) + ":" + CStr(idwMinute) + ":" + CStr(idwSecond)
                If mDatetime = Format(Now, "DD/MM/YYYY") Then
                    Grid.Rows = Grid.Rows + 1
                    i = i + 1
                    Grid.TextMatrix(i, 1) = sEnrollNumber
                    Grid.TextMatrix(i, 2) = mDatetime
                    Grid.TextMatrix(i, 3) = mTime
                    Grid.TextMatrix(i, 4) = CStr(mDatetime) + " " + CStr(mTime)
                    Dim mTimeZone As Boolean, OLDTZ As String
                    OLDTZ = ""
                    mTimeZone = Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ)
                    
                    Grid.ColWidth(0) = 0
                    Grid.ColWidth(3) = 0
                    Grid.ColWidth(4) = 2500
                    Grid.ColWidth(5) = 0
                    
                    Grid.TextMatrix(i, 5) = OLDTZ
                End If
            Wend
            Grid.Row = Grid.Rows - 1
        End If
    End If
End Sub

Public Function FindValue1(ByVal xSqlstr As String)
    FindValue1 = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue1 = Rs.Fields(0)
    Rs.Close
End Function

Private Sub Command2_Click()
    Dim am As String
    a = TxtPort.Text
    If Command2.Caption = "Disconnect" Then
        Unload FrmShiftUpdate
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
        Command2.Caption = "Disconnect"
    Else
        Command2.Caption = "Connect"
    End If
    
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

Private Sub Form_Load()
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
    End If
    rsmain.Close
    Cnndatabase.Close
    
    
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + msqlserver + ";Initial Catalog=" + mDataBase + ";Password = " + IIf(Trim(mPwd) <> "", " '" + mPwd + "'", "") + ";"
    Cnndatabase.Open mconnstr
    
End Sub
