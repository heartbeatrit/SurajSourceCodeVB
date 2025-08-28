VERSION 5.00
Begin VB.Form FrmAttend 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Attendance Update"
   ClientHeight    =   1650
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7350
   LinkTopic       =   "Form1"
   ScaleHeight     =   1650
   ScaleWidth      =   7350
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Left            =   5760
      TabIndex        =   0
      Top             =   480
      Width           =   1335
   End
   Begin VB.Label LblTZ 
      Caption         =   "Label1"
      Height          =   255
      Left            =   0
      TabIndex        =   1
      Top             =   600
      Width           =   735
   End
End
Attribute VB_Name = "FrmAttend"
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

Private Sub Command1_Click()
        Dim am As String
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
        'Combo1.AddItem (sEnrollNumber)
        Dim Mrs As New ADODB.Recordset
        Mrs.Open "Select * From Employee Where EmpCompid = '" + sEnrollNumber + "'", Cnndatabase, adOpenDynamic, adLockReadOnly
        If Mrs.EOF <> True Then
            Dim TZ As String, OLDTZ As String, mShift As String
            mShift = Mrs.Fields("Shift")
            OLDTZ = ""
            If UCase(FindValue("Select Name from Shift where CODE = '" + mShift + "'")) = "1ST" Then
                If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
                    LblTZ.Caption = OLDTZ
                End If
                If LblTZ.Caption = "0:0:0:0" Then
                    TZ = "0:0:0:0"
                ElseIf LblTZ.Caption = "1:0:0:1" Then
                    TZ = "3:0:0:3"
                ElseIf LblTZ.Caption = "2:0:0:2" Then
                    TZ = "4:0:0:4"
                ElseIf LblTZ.Caption = "3:0:0:3" Then
                    TZ = "1:0:0:1"
                ElseIf LblTZ.Caption = "4:0:0:4" Then
                    TZ = "2:0:0:2"
                End If
                If Rs.SetUserTZStr(iMachine, sEnrollNumber, TZ) Then
                End If
                Dim Shift As String
                Shift = FindValue("Select Code From Shift where Name = '2nd'")
                Cnndatabase.Execute "Update Employee Set Shift = '" + Shift + "' Where EMpid = '" + Mrs!Empid + "'"
            ElseIf UCase(FindValue("Select Name from Shift where Code = '" + Mrs!Shift + "'")) = "2ND" Then
                If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
                    LblTZ.Caption = OLDTZ
                End If
                If LblTZ.Caption = "0.0.0.0" Then
                    TZ = "0.0.0.0"
                ElseIf LblTZ.Caption = "1:0:0:1" Then
                    TZ = "3:0:0:3"
                ElseIf LblTZ.Caption = "2:0:0:2" Then
                    TZ = "4:0:0:4"
                ElseIf LblTZ.Caption = "3:0:0:3" Then
                    TZ = "1.0.0.1"
                ElseIf LblTZ.Caption = "4:0:0:4" Then
                    TZ = "2:0:0:2"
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

Private Sub Form_Load()

End Sub

Private Sub LblTZ_Click()

End Sub
