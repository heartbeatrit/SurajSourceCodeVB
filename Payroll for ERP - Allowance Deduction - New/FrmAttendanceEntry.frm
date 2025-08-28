VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "newdatec.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form frmAttendanceEntry 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   Caption         =   " In Out Time Entry"
   ClientHeight    =   3810
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8295
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3810
   ScaleWidth      =   8295
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox LblMode 
      BackColor       =   &H00FFFFFF&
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
      ItemData        =   "FrmAttendanceEntry.frx":0000
      Left            =   2040
      List            =   "FrmAttendanceEntry.frx":0007
      TabIndex        =   5
      Top             =   1800
      Width           =   1215
   End
   Begin VB.TextBox TxtOutTime 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Left            =   3960
      TabIndex        =   9
      Top             =   2760
      Width           =   1215
   End
   Begin VB.TextBox TxtInTime 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Left            =   3960
      TabIndex        =   7
      Top             =   2280
      Width           =   1215
   End
   Begin VB.ComboBox cmbmode 
      BackColor       =   &H00FFFFFF&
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
      ItemData        =   "FrmAttendanceEntry.frx":000F
      Left            =   2040
      List            =   "FrmAttendanceEntry.frx":0016
      TabIndex        =   10
      Top             =   3240
      Width           =   1215
   End
   Begin XButtons.XButton cmdRefresh 
      Height          =   390
      Left            =   6900
      TabIndex        =   4
      ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
      Top             =   1200
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   688
      Caption         =   "&Refresh"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   9111330
   End
   Begin MSDataListLib.DataCombo dbcID 
      Bindings        =   "FrmAttendanceEntry.frx":001F
      Height          =   345
      Left            =   2055
      TabIndex        =   1
      Top             =   735
      Width           =   1680
      _ExtentX        =   2963
      _ExtentY        =   609
      _Version        =   393216
      MatchEntry      =   -1  'True
      Appearance      =   0
      Style           =   2
      BackColor       =   16777215
      ListField       =   "EmpCompID"
      BoundColumn     =   "EmpID"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSDataListLib.DataCombo dbcEmp 
      Bindings        =   "FrmAttendanceEntry.frx":0034
      Height          =   345
      Left            =   2055
      TabIndex        =   2
      Top             =   1230
      Width           =   4680
      _ExtentX        =   8255
      _ExtentY        =   609
      _Version        =   393216
      MatchEntry      =   -1  'True
      Appearance      =   0
      Style           =   2
      BackColor       =   16777215
      ListField       =   "Name"
      BoundColumn     =   "EmpID"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin NewDateC.NewDate txtDate 
      Height          =   330
      Left            =   2055
      TabIndex        =   0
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
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   6975
      TabIndex        =   16
      Top             =   3120
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmAttendanceEntry.frx":0049
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   9111330
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   5880
      TabIndex        =   11
      Top             =   3120
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      Caption         =   "&Save"
      Picture         =   "FrmAttendanceEntry.frx":0807
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   9111330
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
   Begin NewDateC.NewDate InDate 
      Height          =   330
      Left            =   2040
      TabIndex        =   6
      Top             =   2280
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
      TabIndex        =   8
      Top             =   2760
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
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "In Mode                   :  "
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
      TabIndex        =   18
      Top             =   1800
      Width           =   1650
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Out Mode  "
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
      TabIndex        =   17
      Top             =   3240
      Width           =   900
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
      Left            =   240
      TabIndex        =   15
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
      Left            =   240
      TabIndex        =   14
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
      TabIndex        =   13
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
      TabIndex        =   12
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
      TabIndex        =   3
      Top             =   1230
      Width           =   495
   End
End
Attribute VB_Name = "frmAttendanceEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdRefresh_Click()
    Dim rsAtten As New ADODB.Recordset, MCompid As String
    cmdSave.Enabled = True
    cmbmode.Text = ""
    TxtInTime.Text = ""
    TxtOutTime.Text = ""
    TxtInTime.Enabled = True
    TxtOutTime.Enabled = True
    TxtInTime.Locked = False
    TxtOutTime.Locked = False
    InDate.Text = ""
    OutDate.Text = ""
    'LblMode = "."
    'CmbModeOut.Text = ""
    'cmbmodeIn.Visible = True
    'CmbModeOut.Visible = True
    Dim mEmpcompid As String
    'MCompid = FindValue("Select Isnull(Code,'') from Addon@E Where Code = '" + DbcId.Text + "'")
    MCompid = dbcID.Text
    If FindValue("Select Empid from InOutDetails Where EmpId = '" & MCompid & "' And ADate = '" & Format(txtDate.Text, "dd-mmm-yyyy") & "' ") <> "" Then
         rsAtten.Open "Select Left(Convert(varchar(10),InTime,114),5) as InTime,Left(Convert(varchar(10),OutTime,114),5) as OutTime,Convert(varchar(10),InTime,103) as InDate,Convert(varchar(10),OutTime,103) as OutDate from inOutdetails Where EmpId = '" & MCompid & "' And ADate =  '" & Format(txtDate.Text, "dd-mmm-yyyy") & "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
         If rsAtten.EOF <> True Then
            Do While rsAtten.EOF <> True
                If rsAtten.Fields("InTime") = "00:00" Then
                    TxtInTime.Text = ""
                    InDate.Text = ""
                Else
                    TxtInTime.Text = rsAtten.Fields("InTime")
                    InDate.Text = rsAtten.Fields("INDate")
                    lblMode.Text = "IN"
                End If
                If rsAtten.Fields("OutTime") = "00:00" Then
                    TxtOutTime.Text = ""
                    OutDate.Text = ""
                Else
                    TxtOutTime.Text = rsAtten.Fields("OutTime")
                    OutDate.Text = rsAtten.Fields("OutDate")
                    cmbmode.Text = "OUT"
                End If
                
                'LblMode.Caption = IIf(rsAtten!InTime <> "", "IN", "OUT")
                
                If TxtInTime.Text <> "" Then
                    TxtInTime.Enabled = False
                    InDate.Enabled = False
                Else
                    TxtInTime.Enabled = True
                    InDate.Enabled = True
                End If
                If TxtOutTime.Text <> "" Then
                    TxtOutTime.Enabled = False
                    OutDate.Enabled = False
                Else
                    TxtOutTime.Enabled = True
                    OutDate.Enabled = True
                End If
                
                rsAtten.MoveNext
            Loop
         End If
         rsAtten.Close
    End If
    If TxtInTime.Text <> "" And TxtOutTime.Text <> "" And Val(TxtInTime.Text) <> 0 And Val(TxtOutTime.Text) <> 0 Then
        MsgBox "In and Out time is there", vbOKOnly + vbInformation
        cmdSave.Enabled = False
    End If
End Sub

Private Sub cmdSave_Click()
    Dim mEmp As String
    mEmp = dbcID.Text
    Dim mTime2 As String, mTime1 As String
    mTime2 = Format(InDate.Text + " " + TxtInTime.Text, "yyyy-mm-dd HH:MM")
    mTime1 = Format(OutDate.Text + " " + TxtOutTime.Text, "yyyy-mm-dd HH:MM")
    If mTime2 > mTime1 Then
        MsgBox "In Date not allowed grater than out time", vbOKOnly + vbInformation
        Exit Sub
    End If
   
    If FindValue("Select Isnull(Empid,'') from InOutDetails Where Empid = '" + mEmp + "' And Month(Adate) = '" & Month(txtDate.Text) & "' And Day(Adate)='" & Day(txtDate.Text) & "' And Year(Adate) = '" & Year(txtDate.Text) & "'") <> "" Then
        MsgBox "Can't Save, Attendance found of this date", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If TxtInTime.Text = "" Then
        MsgBox "Can't Save,In time is blank", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If TxtOutTime.Text = "" Then
        MsgBox "Can't Save,Out time is blank", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim rsAtten As New ADODB.Recordset
        OpenRsAdd rsAtten, "Inoutdetails"
            With rsAtten
                .AddNew
                NullValueCheck rsAtten
                '!Empid = FindValue("Select Isnull(Code,'') from Addon@E Where F008 = '" + DbcId.Text + "'")
                !InTime = InDate.Text + " " + TxtInTime.Text
                !Outtime = OutDate.Text + " " + TxtOutTime.Text
                !ADate = Format(txtDate.Text, "dd-mmm-yyyy")
                !TouchValue = Val(Format(Now, "YYYYMMDDHHMM"))
                !AuthIds = gUser
                !Empid = dbcID.Text
                '!Adate = Format(mProcessDate, "dd-mmm-yyyy")
                .Update
                'Next
            End With
        rsAtten.Close
    MsgBox "Attendance Updated successfully", vbOKOnly, "TFat PayRoll"
    Unload Me
End Sub

Private Sub dbcEmp_Click(Area As Integer)
    dbcID.BoundText = dbcEmp.BoundText
End Sub

Private Sub dbcID_Click(Area As Integer)
    dbcEmp.BoundText = dbcID.BoundText
End Sub

Private Sub Form_Load()
   ' Set Cnndatabase = Nothing
    Me.Left = 3500
    Me.Top = 2500
    
    Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    dbcEmp.Refresh
    dbcID.Refresh
    
    
   Dim Cnndatabase As New ADODB.Connection
    Dim rsmain As New ADODB.Recordset
    Dim mserver As String, mNature001 As String, mnTfatset As String, mPassword As String, gBranch As String
    'Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    'Set Cnndatabase = Nothing
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mserver = rsmain.Fields("servername")
        mNature001 = rsmain.Fields("Nature001")
        mnTfatset = rsmain.Fields("nTfatset")
        mPassword = IIf(IsNull(rsmain.Fields("Password")) = True, "", rsmain.Fields("Password"))
        gBranch = rsmain.Fields("Branch")
    End If

    Cnndatabase.Close
    Dim mconnstr1 As String
    mconnstr1 = "Provider=SQLOLEDB.1;User Id=sa;server=" + mserver + ";Initial Catalog=" + mNature001
    
    
    Dim msql As String
    TxtInTime.Enabled = True
    TxtOutTime.Enabled = True
    TxtInTime.Locked = False
    TxtOutTime.Locked = False
    txtDate.Text = ""
    txtDate.StartDate = Format(Now, "dd-mmm-yyyy")
    txtDate.Text = Format(txtDate.StartDate, "dd-mmm-yyyy")
    mDate = Format(txtDate.Text, "dd-mmm-yyyy")
    msql = "Select Empid,EName+' '+ Efname + ' ' +esname as Name, Branch,empid as EmpCompID "
    msql = msql & " from Employee Where Left(Authorise,1)='A' And DOJ <= '" + MMddYY(CDate(mDate)) + "' And Status = 'W'"
    msql = msql & " order by Name;"
    
    
    datEmp.ConnectionString = mconnstr1
    datEmp.RecordSource = msql
    datEmp.Refresh
    Set datEmp.Recordset.ActiveConnection = Nothing
    rsEply.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If datEmp.Recordset.RecordCount > 0 Then
       Do While Not datEmp.Recordset.EOF
          If datEmp.Recordset!Branch <> Xmain.gsCurBranch Then
             If rsEply.RecordCount > 0 Then
                rsEply.MoveFirst
                rsEply.Find "EmpId = '" & datEmp.Recordset!Empid & "'"
                If rsEply.EOF = False Then
                Else
                   '''jjjdatEmp.Recordset.Delete
                End If
             Else
                '''jjjdatEmp.Recordset.Delete
             End If
          End If
          If Not datEmp.Recordset.EOF Then datEmp.Recordset.MoveNext
       Loop
    End If
    '
    If rsEply.State = adStateOpen Then rsEply.Close
    lblMode.Text = "IN"
    cmbmode.Text = "OUT"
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

