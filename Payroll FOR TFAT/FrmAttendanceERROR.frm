VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "NewDateC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form frmAttendanceERROR 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   Caption         =   "Missing In Out Time Entry"
   ClientHeight    =   3945
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8295
   Enabled         =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   8295
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox DbcEmp 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      ItemData        =   "FrmAttendanceERROR.frx":0000
      Left            =   2040
      List            =   "FrmAttendanceERROR.frx":000A
      TabIndex        =   0
      Top             =   1200
      Width           =   4575
   End
   Begin VB.ComboBox DbcId 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      ItemData        =   "FrmAttendanceERROR.frx":0017
      Left            =   2040
      List            =   "FrmAttendanceERROR.frx":0021
      TabIndex        =   2
      Top             =   720
      Width           =   1215
   End
   Begin VB.TextBox TxtOutTime 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   5880
      TabIndex        =   5
      Top             =   2760
      Width           =   1215
   End
   Begin VB.TextBox TxtInTime 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   5880
      TabIndex        =   3
      Top             =   2280
      Width           =   1215
   End
   Begin VB.ComboBox cmbmode 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      ItemData        =   "FrmAttendanceERROR.frx":002E
      Left            =   2040
      List            =   "FrmAttendanceERROR.frx":0038
      TabIndex        =   6
      Top             =   3360
      Width           =   1215
   End
   Begin XButtons.XButton cmdRefresh 
      Height          =   390
      Left            =   6900
      TabIndex        =   1
      ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
      Top             =   1200
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   688
      Caption         =   "&Refresh"
      Picture         =   "FrmAttendanceERROR.frx":0045
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1707044
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   6975
      TabIndex        =   13
      Top             =   3360
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmAttendanceERROR.frx":051A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1707044
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   5880
      TabIndex        =   7
      Top             =   3360
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      Caption         =   "&Save"
      Picture         =   "FrmAttendanceERROR.frx":0CD8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1707044
   End
   Begin MSAdodcLib.Adodc datEmp 
      Height          =   315
      Left            =   4680
      Top             =   0
      Visible         =   0   'False
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   4
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Emp"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin NewDateC.NewDate inDate 
      Height          =   330
      Left            =   2040
      TabIndex        =   19
      Top             =   2160
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartDate       =   41498
      LastDate        =   41498
      Text            =   "29/03/03"
   End
   Begin NewDateC.NewDate OutDate 
      Height          =   330
      Left            =   2040
      TabIndex        =   20
      Top             =   2640
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartDate       =   41498
      LastDate        =   41498
      Text            =   "29/03/03"
   End
   Begin NewDateC.NewDate txtDate 
      Height          =   330
      Left            =   2040
      TabIndex        =   21
      Top             =   240
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartDate       =   41498
      LastDate        =   41498
      Text            =   "29/03/03"
   End
   Begin VB.Label lblcompid 
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3600
      TabIndex        =   4
      Top             =   720
      Width           =   1695
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Out Date "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   6
      Left            =   240
      TabIndex        =   18
      Top             =   2760
      Width           =   780
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "In Date "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   5
      Left            =   240
      TabIndex        =   17
      Top             =   2280
      Width           =   630
   End
   Begin VB.Label LblMode 
      BackStyle       =   0  'Transparent
      Caption         =   "."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2040
      TabIndex        =   16
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mode                   :  "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   4
      Left            =   240
      TabIndex        =   15
      Top             =   1800
      Width           =   1455
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Attendance Mode  "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   3
      Left            =   240
      TabIndex        =   14
      Top             =   3360
      Width           =   1575
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Out Time            :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   2
      Left            =   4080
      TabIndex        =   12
      Top             =   2760
      Width           =   1350
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "In Time               :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   0
      Left            =   4080
      TabIndex        =   11
      Top             =   2280
      Width           =   1335
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Attendance Date :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   17
      Left            =   240
      TabIndex        =   10
      Top             =   285
      Width           =   1500
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Employee ID"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   1
      Left            =   240
      TabIndex        =   9
      Top             =   735
      Width           =   1035
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Name"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   41
      Left            =   255
      TabIndex        =   8
      Top             =   1230
      Width           =   495
   End
End
Attribute VB_Name = "frmAttendanceERROR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
   Dim mconnstr As String, mTargetUser
Dim mPassword As String, gBranch As String
Dim mTargetpassword As String
Dim rsmain As New ADODB.Recordset
Dim mserver  As String
Dim mNature001 As String
Dim mnTfatset As String
Dim gActivedate As String
Dim mTargetserver As String
Dim mTargetNature001 As String
Dim mTargetnTfatset As String
Dim Cnndatabase As New ADODB.Connection
Dim CnndatabaseTarget As New ADODB.Connection
Dim rsFind As New ADODB.Recordset
Dim mBranch As String, mGroup As String
Public rs As New ADODB.Recordset
Dim mDateFrom As String, mDateto As String
Public mEmpidUpdate As String
Private Sub cmdCancel_Click()
    
    Unload Me
End Sub

Public Sub cmdRefresh_Click()
    Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    Set Cnndatabase = Nothing
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mserver = rsmain.Fields("servername")
        mNature001 = rsmain.Fields("Nature001")
        mnTfatset = rsmain.Fields("nTfatset")
        mTargetserver = rsmain.Fields("TargetServer")
        mTargetNature001 = rsmain.Fields("TargetNature001")
        'mTargetnTfatset = rsmain.Fields("Targetntfatset")
        mTargetpassword = rsmain.Fields("TargetPassword")
        'mPassword = rsmain.Fields("Password")
        mTargetUser = rsmain.Fields("TargetUser")
        gBranch = rsmain.Fields("Branch")
    End If
    
    Cnndatabase.Close
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + mserver + ";Initial Catalog=" + mNature001
    Cnndatabase.CommandTimeout = 0
    Cnndatabase.ConnectionString = mconnstr
    Cnndatabase.Open
    
    
    DbcEmp.Refresh
    DbcId.Refresh
    
    Dim msql As String
    txtDate.StartDate = Format(Now, "dd-mmm-yyyy")
    txtDate.Text = Format(txtDate.StartDate, "dd-mmm-yyyy")
    
    Dim rsAtten As New ADODB.Recordset, MCompid As String
    cmdSave.Enabled = True
    cmbmode.Text = ""
    lblMode.Caption = "."
    TxtInTime.Text = ""
    TxtOutTime.Text = ""
    inDate.Text = ""
    OutDate.Text = ""
    'CmbModeOut.Text = ""
    'cmbmodeIn.Visible = True
    'CmbModeOut.Visible = True
    Dim mEmpcompid As String
    MCompid = FindValue("Select Isnull(Code,'') from Addon@E Where Code = '" + mEmpidUpdate + "'")
   ' mCompid = "100004"
   If MCompid = "" Then MCompid = mEmpidUpdate
    'mCompid = FindValue("Select Isnull(empid,'') from Employee Where EmpCompId = '" + dbcID.Text + "'")
    If FindValue("Select Empid from InOutDetails Where EmpId = '" & MCompid & "' And ADate = '" & Format(txtDate.Text, "dd-mmm-yyyy") & "' ") <> "" Then
         rsAtten.Open "Select Left(Convert(varchar(10),InTime,114),5) as InTime,Left(Convert(varchar(10),OutTime,114),5) as OutTime,Convert(varchar(10),InTime,103) as InDate,Convert(varchar(10),OutTime,103) as OutDate from inOutdetails Where EmpId = '" & MCompid & "' And ADate =  '" & Format(txtDate.Text, "dd-mmm-yyyy") & "'", Cnndatabase, adOpenDynamic, adLockReadOnly
         If rsAtten.EOF <> True Then
            Do While rsAtten.EOF <> True
                If rsAtten.Fields("InTime") = "00:00" Then
                    TxtInTime.Text = ""
                    inDate.Text = rsAtten.Fields("OutDate")
                Else
                    
                    'TxtInTime.Text = rsAtten.Fields("InTime")
                    TxtInTime.Text = IIf(IsNull(rsAtten.Fields("InTime")) = True, "", rsAtten.Fields("InTime"))
                    'inDate.Text = rsAtten.Fields("INDate")
                    inDate.Text = IIf(IsNull(rsAtten.Fields("inDate")) = True, rsAtten.Fields("OutDate"), rsAtten.Fields("inDate"))
                End If
                If rsAtten.Fields("OutTime") = "00:00" Then
                    TxtOutTime.Text = ""
                    OutDate.Text = rsAtten.Fields("INDate")
                Else
                    TxtOutTime.Text = IIf(IsNull(rsAtten.Fields("OutTime")) = True, "", rsAtten.Fields("OutTime"))
                    OutDate.Text = IIf(IsNull(rsAtten.Fields("OutDate")) = True, rsAtten.Fields("INDate"), rsAtten.Fields("OutDate"))
                End If
                
                lblMode.Caption = IIf(rsAtten!InTime <> "", "IN", "OUT")
                
                If TxtInTime.Text <> "" Then
                    TxtInTime.Enabled = False
                    inDate.Enabled = False
                Else
                    TxtInTime.Enabled = True
                    inDate.Enabled = True
                End If
                If TxtOutTime.Text <> "" Then
                    TxtOutTime.Enabled = False
                    OutDate.Enabled = False
                Else
                    TxtOutTime.Enabled = True
                    OutDate.Enabled = True
                End If
                If TxtInTime.Text = "" Then
                    cmbmode.Text = "IN"
                    cmbmode.Enabled = False
                Else
                    cmbmode.Text = "OUT"
                    cmbmode.Enabled = False
                End If
                If TxtInTime.Text <> "" And TxtOutTime.Text <> "" Then
                    Cnndatabase.Close
                    Me.Hide
                    Me.Tag = "OK"
                    Exit Sub
                End If
                rsAtten.MoveNext
            Loop
         End If
         rsAtten.Close
    End If
End Sub

Private Sub cmdSave_Click()
    If TxtInTime.Text = "" Then
        MsgBox "Can't Save,In time is blank", vbOKOnly + vbInformation
        Exit Sub
    End If
    If TxtOutTime.Text = "" Then
        MsgBox "Can't Save,Out time is blank", vbOKOnly + vbInformation
        Exit Sub
    End If
   ' If Format(InDate.Text, "dd-mmm-yyyy") > Format(OutDate.Text) Then
   '     MsgBox "In Date not allowed grater than out time", vbOKOnly + vbInformation
   '     Exit Sub
   ' End If
   
   Dim MCompid As String
    MCompid = FindValue("Select Isnull(Code,'') from Addon@E Where Code = '" + DbcId.Text + "'")
    
   
   If FindValue("Select Isnull(Empid,'') from Monthly Where Empid = '" + MCompid + "' And Month(Mondate) = '" & Month(txtDate.Text) & "'  And Year(Mondate) = '" & Year(txtDate.Text) & "'") <> "" Then
        MsgBox "Can't Save, Salary Already Generated", vbOKOnly + vbInformation
        Exit Sub
    End If
   
   Dim mTime2 As String, mTime1 As String
   mTime2 = Format(inDate.Text + " " + TxtInTime.Text, "yyyy-mm-dd HH:MM")
   mTime1 = Format(OutDate.Text + " " + TxtOutTime.Text, "yyyy-mm-dd HH:MM")
    If mTime2 > mTime1 Then
        MsgBox "In Date not allowed grater than out time", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim mTime As String
    If UCase(cmbmode.Text) = "IN" Then
        mTime = OutDate.Text + " " + TxtInTime.Text
        Cnndatabase.Execute "Update InOutDetails Set InTime = ' " & Format(mTime, "dd-mmm-yyyy HH:mm:ss") & "', UpdateIn = 1  Where Empid = '" + MCompid + "' And  ADate = '" + Format(txtDate.Text, "dd-mmm-yyyy") + "' And Locked = 0 "
    Else
        mTime = OutDate.Text + " " + TxtOutTime.Text
        Cnndatabase.Execute "Update InOutDetails Set OutTime = ' " & Format(mTime, "dd-mmm-yyyy HH:mm:ss") & "', UpdateOut = 1  Where Empid = '" + MCompid + "' And  ADate = '" + Format(txtDate.Text, "dd-mmm-yyyy") + "' And Locked = 0"
    End If
    MsgBox "Attendance Updated successfully", vbOKOnly, "TFat PayRoll"
    Cnndatabase.Close
    Me.Tag = "Ok"
    Me.Hide
End Sub



Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    On Error Resume Next
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        'Debug.Print CStr(xdatabase.Fields(i).Type) + "  " + xdatabase.Fields(i).Name
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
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


Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rs.RecordCount > 0 Then FindValue = rs.Fields(0)
    rs.Close
End Function

Private Sub Form_Load()
    Me.Top = 100
    Me.Left = 100
End Sub
