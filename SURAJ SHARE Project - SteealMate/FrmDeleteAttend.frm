VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "NewDateC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmDeleteAttend 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6975
   ClientLeft      =   75
   ClientTop       =   120
   ClientWidth     =   10185
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6975
   ScaleWidth      =   10185
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   10545
      TabIndex        =   9
      Top             =   0
      Width           =   10575
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   9720
         TabIndex        =   10
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmDeleteAttend.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1443592
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Attendance Delete Entry"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   240
         TabIndex        =   11
         Top             =   105
         Width           =   4215
      End
   End
   Begin MSDataListLib.DataCombo dbcID1 
      Bindings        =   "FrmDeleteAttend.frx":07BE
      Height          =   345
      Left            =   1935
      TabIndex        =   0
      Top             =   1335
      Width           =   1680
      _ExtentX        =   2963
      _ExtentY        =   609
      _Version        =   393216
      MatchEntry      =   -1  'True
      Appearance      =   0
      Style           =   2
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
   Begin MSDataListLib.DataCombo dbcEmp1 
      Bindings        =   "FrmDeleteAttend.frx":07D3
      Height          =   345
      Left            =   4455
      TabIndex        =   1
      Top             =   1335
      Width           =   4680
      _ExtentX        =   8255
      _ExtentY        =   609
      _Version        =   393216
      MatchEntry      =   -1  'True
      Appearance      =   0
      Style           =   2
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
      Left            =   1935
      TabIndex        =   4
      Top             =   840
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
   Begin MSAdodcLib.Adodc datEmp 
      Height          =   315
      Left            =   6600
      Top             =   -360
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   3975
      Left            =   240
      TabIndex        =   6
      Top             =   2280
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   7011
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   200
      BackColorFixed  =   12648447
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin NewDateC.NewDate txtDateto 
      Height          =   330
      Left            =   4440
      TabIndex        =   7
      Top             =   840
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
   Begin VB.PictureBox Picture2 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   10635
      TabIndex        =   12
      Top             =   6480
      Width           =   10695
      Begin XButtons.XButton cmdRefresh 
         Height          =   465
         Left            =   0
         TabIndex        =   13
         ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
         Top             =   0
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Refresh"
         Picture         =   "FrmDeleteAttend.frx":07E8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1967866
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   9075
         TabIndex        =   14
         Top             =   0
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmDeleteAttend.frx":0CBD
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1967866
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   7980
         TabIndex        =   15
         Top             =   0
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "FrmDeleteAttend.frx":147B
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1967866
      End
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "To : "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   0
      Left            =   3840
      TabIndex        =   8
      Top             =   840
      Width           =   345
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Attend. Date From :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   17
      Left            =   240
      TabIndex        =   5
      Top             =   840
      Width           =   1575
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Employee ID"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Index           =   1
      Left            =   240
      TabIndex        =   3
      Top             =   1335
      Width           =   1005
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Name"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Index           =   41
      Left            =   3855
      TabIndex        =   2
      Top             =   1335
      Width           =   465
   End
End
Attribute VB_Name = "FrmDeleteAttend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
    Dim mRow As Integer, mcol As Integer
    Dim i As Integer
    For i = 1 To GridData.Rows - 1
         GridData.Col = 1
         GridData.Row = i
         If GridData.CellBackColor = vbGreen Then
             If FindValue("Select Isnull(EMPID,'') From HourlyAtten Where Empid = '" + GridData.TextMatrix(i, 2) + "' And ADate = '" + Format(GridData.TextMatrix(i, 4), "dd-mmm-yyyy") + "'") = "" Then
                Xmain.gsDbDbf.Execute "Delete From InoutDetails  Where Empid = '" + GridData.TextMatrix(i, 2) + "' And ADate = '" + Format(GridData.TextMatrix(i, 4), "dd-mmm-yyyy") + "'"
             ElseIf FindValue("Select Isnull(EMPID,'') From HourlyAtten Where Empid = '" + GridData.TextMatrix(i, 2) + "' And ADate = '" + Format(GridData.TextMatrix(i, 4), "dd-mmm-yyyy") + "'") <> "" Then
                Xmain.gsDbDbf.Execute "Delete From HourlyAtten  Where Empid = '" + GridData.TextMatrix(i, 2) + "' And ADate = '" + Format(GridData.TextMatrix(i, 4), "dd-mmm-yyyy") + "'"
                Xmain.gsDbDbf.Execute "Delete From InoutDetails  Where Empid = '" + GridData.TextMatrix(i, 2) + "' And ADate = '" + Format(GridData.TextMatrix(i, 4), "dd-mmm-yyyy") + "'"
             End If
         End If
    Next
    cmdRefresh_Click
End Sub
Private Sub cmdRefresh_Click()
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut'") <> "" Then
            Xmain.gsDbDbf.Execute "Drop Table TempInOut"
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut2'") <> "" Then
            Xmain.gsDbDbf.Execute "Drop Table TempInOut2"
    End If
    'msqlstr = "Select Empid,(Select Name From Employee Where Empid = InoutDetails.Empid) as Name,Adate,"
    'msqlstr = msqlstr + "  Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
    'msqlstr = msqlstr + "  Cast(Abs(DATEDIFF(SECOND,Intime,Outtime)/60/60%24) as Float) Else '' end) as HH,"
    'msqlstr = msqlstr + "  Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
    'msqlstr = msqlstr + "  Cast(Abs(DATEDIFF(SECOND,INTime,OutTime)/60%60) as Float) Else '' end) as MM,"
    'msqlstr = msqlstr + "  Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
    'msqlstr = msqlstr + "  Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,"
    'msqlstr = msqlstr + "  InTime , OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3"
    'msqlstr = msqlstr + "  Into TempInOut From INoutdetails Where ADate = '" + Format(txtDate.Text, "dd-mmm-yyyy") + "' Order by InTime"
    
    mSqlStr = " Select Empid,(Select Name From Employee Where Empid = InoutDetails.Empid) as Name,Adate,  "
    mSqlStr = mSqlStr + " Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' "
    mSqlStr = mSqlStr + " then  Cast(Case When Abs(DATEDIFF(hh,Intime,Outtime))>= 24 Then Abs(DATEDIFF(hh,Intime,Outtime))-1 Else "
    mSqlStr = mSqlStr + " Abs(DATEDIFF(hh,Intime,Outtime)) End as Float) Else '' end) as HH, Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000'"
    mSqlStr = mSqlStr + "   then  Cast(Abs(DATEDIFF(SECOND,INTime,OutTime)/60%60) as Float) Else '' end) as MM,  "
    mSqlStr = mSqlStr + "   Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
    mSqlStr = mSqlStr + "     Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,  InTime ,     OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3    Into TempInOut    From INoutdetails Where ADate between   '" + Format(txtDate.Text, "dd-mmm-yyyy") + "'  and  '" + Format(txtDateto.Text, "dd-mmm-yyyy") + "' And Empid IN (select Code From Addon@E Where F008 = '" + dbcID.Text + "') Order by InTime"

    Xmain.gsDbDbf.Execute mSqlStr
    
    mSqlStr = " Select Empid,Name,Convert(varchar(10),ADate,103) as AttendanceDate, Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
    mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)>11.50 Then 12 Else "
    mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
    mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money) End as Worked,  Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
    mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)<=14 Then 0 Else "
    mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
    mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money)-12 End as OTHours,   0 as Day,InTime,OutTime into Tempinout2 from TempInOut"
    
    Xmain.gsDbDbf.Execute mSqlStr
    
   mSqlStr = "Alter table TempInout2 add Srno Int identity "
   Xmain.gsDbDbf.Execute mSqlStr
   
   mSqlStr = "Select SrNo,Empid,Name,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours,DAY,InTime,OutTime,(Select Top 1 F008 From Addon@E Where Code = TempInOut2.empid) as CompId,(Select Top 1 EmpCompid From Employee Where Empid = TempInOut2.empid) as SmartCardId  from Tempinout2 order by Srno"
   
   
   Dim rsstk As New ADODB.Recordset
   Set rsstk = Nothing
   rsstk.CursorLocation = adUseClient
   rsstk.Open mSqlStr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
   If rsstk.EOF <> True Then
        Set GridData.DataSource = rsstk
        GridData.ColWidth(0) = 0
        GridData.ColWidth(1) = 500
        GridData.ColWidth(2) = 1000
        GridData.ColWidth(3) = 2200
        GridData.ColWidth(4) = 1500
        GridData.ColWidth(5) = 900
        GridData.ColWidth(6) = 900
        GridData.ColWidth(7) = 900
        GridData.ColWidth(8) = 900
        GridData.ColWidth(9) = 2200
        GridData.ColWidth(10) = 2200
   Else
        MsgBox "Data not found", vbOKOnly + vbInformation
   End If
   
   Dim i As Integer, mRow As Integer, mcol As Integer
   If rsstk.EOF <> True Then
   For i = 1 To GridData.Rows - 1
        If GridData.TextMatrix(i, 10) = "1900-01-01 00:00:00" Then
            mRow = i
            mcol = 10
            GridData.Row = mRow
            GridData.Col = mcol
            GridData.CellBackColor = vbRed
        End If
        If GridData.TextMatrix(i, 9) = "1900-01-01 00:00:00" Then
            mRow = i
            mcol = 9
            GridData.Row = mRow
            GridData.Col = mcol
            GridData.CellBackColor = vbRed
        End If
   Next
   End If
   rsstk.Close
    
End Sub

Private Sub dbcEmp_Click(Area As Integer)
    dbcID.BoundText = dbcEmp.BoundText
End Sub

Private Sub dbcID_Click(Area As Integer)
    dbcEmp.BoundText = dbcID.BoundText
End Sub

Private Sub Form_Load()
    Set Cnndatabase = Nothing
    Me.Left = 3500
    Me.Top = 2500
    
    Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    dbcEmp.Refresh
    dbcID.Refresh
'    Set Cnndatabase = Nothing
'    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
'    rsmain.CursorLocation = adUseClient
'    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
'    If rsmain.EOF = False Then
'        mserver = rsmain.Fields("servername")
'        mNature001 = rsmain.Fields("Nature001")
'        mnTfatset = rsmain.Fields("nTfatset")
'        mTargetserver = rsmain.Fields("TargetServer")
'        mTargetNature001 = rsmain.Fields("TargetNature001")
'        mTargetnTfatset = rsmain.Fields("Targetntfatset")
'        mTargetpassword = rsmain.Fields("TargetPassword")
'        mPassword = rsmain.Fields("Password")
'        mTargetUser = rsmain.Fields("TargetUser")
'        gBranch = rsmain.Fields("Branch")
'    End If
'
'    Cnndatabase.Close
'
'    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + mserver + ";Initial Catalog=" + mNature001
'    Cnndatabase.CommandTimeout = 0
'    Cnndatabase.ConnectionString = mconnstr
'    Cnndatabase.Open
    Dim msql As String
    txtDate.Text = ""
    txtDate.StartDate = Format(Now, "dd-mmm-yyyy")
    txtDate.Text = Format(txtDate.StartDate, "dd-mmm-yyyy")
    txtDateto.Text = ""
    txtDateto.StartDate = Format(Now, "dd-mmm-yyyy")
    txtDateto.Text = Format(txtDateto.StartDate, "dd-mmm-yyyy")
    
    mDate = Format(txtDate.Text, "dd-mmm-yyyy")
    msql = "Select Empid,Name, Branch,(Select Top 1 F008 From Addon@E Where Code = Employee.Empid) as  EmpCompID "
    msql = msql & " from Employee Where Left(Authorise,1)='A' And DOJ <= '" + MMddYY(CDate(mDate)) + "' And Status = 'W'"
    msql = msql & " order by Name;"
    
    datEmp.ConnectionString = Xmain.gsDbDbf.ConnectionString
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

Private Sub GridData_DblClick()
    Dim mRow As Integer, mcol As Integer
    mRow = GridData.RowSel
    mcol = GridData.ColSel
    GridData.Col = mcol
    GridData.Row = mRow
    If GridData.CellBackColor = vbWhite Then
       Dim i As Integer
       For i = 0 To GridData.Cols - 1
            GridData.Row = mRow
            GridData.Col = i
            GridData.CellBackColor = vbGreen
       Next
    Else
       For i = 0 To GridData.Cols - 1
            GridData.Row = mRow
            GridData.Col = i
            GridData.CellBackColor = vbWhite
       Next
    End If
End Sub
