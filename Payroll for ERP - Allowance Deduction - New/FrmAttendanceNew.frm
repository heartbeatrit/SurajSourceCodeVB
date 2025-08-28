VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{143BC727-C2E3-11D3-8405-008048CACFAA}#1.1#0"; "Etched.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmAttendanceNew 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3600
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   7380
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Trebuchet MS"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   7380
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   17
      Top             =   3225
      Width           =   7380
      _ExtentX        =   13018
      _ExtentY        =   661
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   5292
            MinWidth        =   5292
            Text            =   ""
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   ""
         EndProperty
      EndProperty
   End
   Begin VB.TextBox TxtYear 
      Appearance      =   0  'Flat
      Height          =   390
      Left            =   3360
      TabIndex        =   15
      Top             =   1800
      Width           =   1215
   End
   Begin VB.TextBox TxtMonth 
      Appearance      =   0  'Flat
      Height          =   390
      Left            =   1440
      TabIndex        =   14
      Top             =   1800
      Width           =   735
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   -240
      ScaleHeight     =   525
      ScaleWidth      =   8985
      TabIndex        =   8
      Top             =   0
      Width           =   9015
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   7080
         TabIndex        =   9
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmAttendanceNew.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   397328
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Hours  Update"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   360
         TabIndex        =   10
         Top             =   105
         Width           =   4215
      End
   End
   Begin VB.TextBox Txtserver 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   720
      Width           =   1815
   End
   Begin VB.TextBox TxtDatabase 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   1200
      Width           =   1815
   End
   Begin VB.TextBox TxtTargetServer 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   5040
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   720
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox TxtTargetDatabase 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   5040
      Locked          =   -1  'True
      TabIndex        =   0
      Top             =   1200
      Visible         =   0   'False
      Width           =   1935
   End
   Begin Etched.EtchedLine EtchedLine1 
      Height          =   30
      Index           =   0
      Left            =   0
      TabIndex        =   11
      Top             =   2520
      Width           =   7785
      _ExtentX        =   13732
      _ExtentY        =   53
   End
   Begin XButtons.XButton cmdUpdate 
      Height          =   465
      Left            =   5280
      TabIndex        =   16
      Top             =   2640
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Update Data"
      Picture         =   "FrmAttendanceNew.frx":07BE
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Segoe UI"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1183690
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Year"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2520
      TabIndex        =   13
      Top             =   1800
      Width           =   495
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Month"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   1800
      Width           =   615
   End
   Begin VB.Label lblserver 
      BackStyle       =   0  'Transparent
      Caption         =   "Server Name"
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
      Left            =   120
      TabIndex        =   7
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Database "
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
      Left            =   120
      TabIndex        =   6
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Target Server"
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
      Left            =   3360
      TabIndex        =   5
      Top             =   720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Target Database"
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
      Left            =   3360
      TabIndex        =   4
      Top             =   1200
      Visible         =   0   'False
      Width           =   1575
   End
End
Attribute VB_Name = "FrmAttendanceNew"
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
Public Rs As New ADODB.Recordset
Dim mDateFrom As String, mDateto As String
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub CmdUpdate_Click()
    Dim rsstk As New ADODB.Recordset
    Dim mDate As String, mDateto As String
    Dim mYear As String, mMonth As String
     Dim rsAtten As New ADODB.Recordset
    Dim mSqlStr As String
    Dim mRitesh As New ADODB.Recordset
    'Dim rsstk As New ADODB.Recordset
    
    mRitesh.Open "Select Distinct EmpId From InOutDetails I Where Month(I.Adate) = '" + txtMonth.Text + "'  And  Year(I.Adate) = '" + txtYear.Text + "'", Cnndatabase, adOpenDynamic, adLockReadOnly
        If mRitesh.EOF <> True Then
        Do While mRitesh.EOF <> True
            If FindValue("Select Empid From Monthly Where Month(Mondate) ='" + txtMonth.Text + "' And Year(mondate) = '" + txtYear.Text + "' And Empid = '" + mRitesh!Empid + "'") = "" Then
                If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOUt'") <> "" Then
                    Xmain.gsDbDbf.Execute "Drop Table TempInout"
                End If
                If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInout1'") <> "" Then
                    Xmain.gsDbDbf.Execute "Drop Table TempInout1"
                End If
                If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInout2'") <> "" Then
                    Xmain.gsDbDbf.Execute "Drop Table TempInout2"
                End If

'               msqlstr = "Select * into tmpdata From (Select row_number() OVER (ORDER BY I.Empid,I.InOuttime) as SrNo," _
'                    & " Convert(varchar(10),I.ProcessDate,103) as ADate,I.EmpID,I.InOutTime  as InTime," _
'                    & " '' as OutTime,(Select Shift From Employee Where EmpID = i.EmpID) as Shift " _
'                    & " from HoursFromMapping I Where I.Inoutflag = 'IN' " _
'                    & " And Month(I.ProcessDate) = '" + TxtMonth.Text + "'  And  Year(I.ProcessDate) = '" + TxtYear.Text + " '  And I.EMpid = '" + mRitesh.Fields(0) + "'" _
'                    & " Union all Select row_number() OVER (ORDER BY I.Empid,I.InOuttime) as SrNo,Convert(varchar(10),I.Processdate,103) as ADate,I.EmpID,''  as InTime," _
'                    & " I.InOutTime as OutTime,(Select Shift From Employee Where EmpID = i.EmpID) as Shift " _
'                    & " from HoursFromMapping I Where I.Inoutflag = 'OUT' " _
'                    & " And Month(I.ProcessDate) = '" + TxtMonth.Text + "'  And  Year(I.ProcessDate) = '" + TxtYear.Text + "' And I.EMpid = '" + mRitesh.Fields(0) + "') as a"
'
'            Xmain.gsDbDbf.Execute msqlstr
'
'            msqlstr = "Select Srno,Adate,Empid,Case When InTIME ='1900-01-01 00:00:00.000' then "
'            msqlstr = msqlstr + "OutTime Else InTIME End as Time,Case When InTIME ='1900-01-01 00:00:00.000' then 'Out' Else 'In' End as Mode,Shift"
'            msqlstr = msqlstr + " Into TmpData1 from tmpdata Order By Adate,Empid,tmpdata.InTime,tmpdata.OutTime"
'
'            Xmain.gsDbDbf.Execute msqlstr
'
'        msqlstr = " Select T.Empid,T.Time as InTime,T1.Time as OutTime,T.Adate,T.Shift,Cast(Abs(DATEDIFF(SECOND,t.time,t1.time)/60/60%24) as Varchar(10)) + '.' + Case When Len (cast(Cast(Abs(DATEDIFF(SECOND,t.time,t1.time)/60%60) as Float) as Varchar(10)))=1 then" _
'                & " '0'+ Cast(Cast(Abs(DATEDIFF(SECOND,t.time,t1.time)/60%60) as Float) as Varchar(10)) else cast(Cast(Abs(DATEDIFF(SECOND,t.time,t1.time)/60%60) as Float) as Varchar(10)) end as Diff, " _
'                & " Cast(DATEADD(s,-1,DATEADD(mm, DATEDIFF(m,0,T.Time )+1,0)) as DateTime) as MonDate Into TmpData2 from TmpData1 T Inner Join Tmpdata1 t1 on t1.Empid = t.Empid and t.Adate = t1.Adate " _
'                & " where T.Mode = 'IN'  And t1.Mode ='Out'"
'
'       Xmain.gsDbDbf.Execute msqlstr
'
'
'        msqlstr = " Select Empid, Convert(varchar(10),InTime,114)  as InTime, "
'        msqlstr = msqlstr + "   Convert(varchar(10),OutTime,114)  as OutTime, Case When Left(Cast(Right(case when cast(DIff As Money) > 11 then 12"
'        msqlstr = msqlstr + "      else cast(Diff as Money) End,2) as Money),1)>5 then  ROUND(case when cast(DIff As Money) > 11 then 12 else cast(Diff as Money) End,0)"
'        msqlstr = msqlstr + "       Else  Round(case when cast(DIff As Money) > 11 then 12 else cast(Diff as Money) End,2) End as Worked,"
'        msqlstr = msqlstr + "       Case When Left(Cast(Right(case when cast(DIff As Money) <= 14 then 0 else cast(Diff as Money)-12 End,2) as Money),1)>5"
'        msqlstr = msqlstr + "        then Round(case when cast(DIff As Money) <= 14 then 0 else cast(Diff as Money)-12 End,0) else"
'        msqlstr = msqlstr + "         Round(case when cast(DIff As Money) <= 14 then 0 else cast(Diff as Money)-12 End,2) End  as Ot1,Adate,Shift,MonDate From TMpData2"
        
        mSqlStr = " Select Empid,(Select eName From Employee Where Empid = InoutDetails.Empid) as Name,Adate,  "
        mSqlStr = mSqlStr + " Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' "
        mSqlStr = mSqlStr + " then  Cast(Case When Abs(DATEDIFF(hh,Intime,Outtime))>= 24 Then Abs(DATEDIFF(hh,Intime,Outtime))-1 Else "
        mSqlStr = mSqlStr + " Abs(DATEDIFF(hh,Intime,Outtime)) End as Float) Else '' end) as HH, Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000'"
        mSqlStr = mSqlStr + "   then  Cast(Abs(DATEDIFF(SECOND,INTime,OutTime)/60%60) as Float) Else '' end) as MM,  "
        mSqlStr = mSqlStr + "   Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
        mSqlStr = mSqlStr + "     Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,  InTime ,     OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3  Into TempInOut  From INoutdetails Where MOnth(ADate) =  '" + txtMonth.Text + "' And Year(Adate) = '" + txtYear.Text + "' And EMpid = '" + mRitesh!Empid + "' "

        Xmain.gsDbDbf.Execute mSqlStr
    
        mSqlStr = " Select Empid,Name,Convert(varchar(10),ADate,103) as AttendanceDate, Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
        mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)>11.50 Then 12 Else "
        mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
        mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money) End as Worked,  Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
        mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)<=14 Then 0 Else "
        mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
        mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money)-12 End as OTHours,   0 as Day,InTime,OutTime into Tempinout2 from TempInOut Where HH+mm+SS<>0"
    
        Xmain.gsDbDbf.Execute mSqlStr
    
        mSqlStr = "Select Cast(DATEADD(s,-1,DATEADD(mm, DATEDIFF(m,0,TempINOut2.INTime )+1,0)) as DateTime) as MonDate,'' as Shift,Empid,Name,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours, " _
                & " Case When Worked<5 then 0 Else (Case When Worked>=5 And Worked<=7 then 0.5 Else " _
                & " (case When Worked>7 then 1 else 0 End) End) End as Days," _
                & " InTime,OutTime from Tempinout2 "
   
        rsstk.Open mSqlStr, Cnndatabase, adOpenDynamic, adLockReadOnly
            If rsstk.EOF <> True Then
                
                rsstk.MoveFirst
                Do While rsstk.EOF <> True
                            StatusBar1.SimpleText = "Update data for " + rsstk!Empid + "...."
                            Xmain.gsDbDbf.Execute "Delete From HourlyAtten Where Empid = '" + rsstk!Empid + "' and  Month(Adate) = '" + txtMonth.Text + "' And Year(Adate) = '" + txtYear.Text + "' and Adate ='" + Format(rsstk!Attendancedate, "dd-mmm-yyyy") + "'"
                            'If FindValue("Select isnull(Empid,'') From HourlyAtten Where Empid = '" + rsstk!Empid + "' and  Month(Adate) = '" + TxtMonth.Text + "' And Year(Adate) = '" + TxtYear.Text + "' and Adate ='" + Format(rsstk!Attendancedate, "dd-mmm-yyyy") + "'") = "" Then
                                OpenRsAdd rsAtten, "HourlyAtten"
                                With rsAtten
                                    .AddNew
                                    NullValueCheck rsAtten
                                    !Empid = rsstk!Empid
                                    !ADate = Format(rsstk!Attendancedate, "dd-mmm-yyyy")
                                    !Empin = Replace(Left(Right(Format(rsstk!InTime, "hh:mm"), 11), 5), ":", ".")
                                    !EmpOut = Replace(Left(Right(Format(rsstk!OutTime, "hh:mm"), 11), 5), ":", ".")
                                    !Shift = Val(rsstk!Shift)
                                    !OT1 = rsstk!OThours
                                    !OThours = rsstk!OThours
                                    !Regular = rsstk!reghrs
                                    !Worked = !Regular + !OT1
                                    !mondate = Format(rsstk!mondate, "dd-mmm-yyyy")
                                    !TouchValue = mTouchValue
                                    !Authorise = "A00"
                                    !Branch = "HO"
                                    !Authids = "Super"
                                    !HwSerial = "ST518"
                                    !Days = rsstk!Days
                                    .Update
                                End With
                                rsAtten.Close
                            'End If
                     'End If
                     Xmain.gsDbDbf.Execute "Update InOutDetails Set Locked = 1 Where ADate = '" + Format(rsstk!Attendancedate, "dd-mmm-yyyy") + "' And Empid = '" + rsstk!Empid + "'"
                    rsstk.MoveNext
                Loop
            End If
        'Unload Me
         rsstk.Close
         End If
        mRitesh.MoveNext
    Loop
    End If
   mRitesh.Close
   MsgBox "Attendance Updated successfully", vbOKOnly, "TFat PayRoll"
End Sub
Private Sub Form_Load()
    Set Cnndatabase = Nothing
    Me.Left = 3500
    Me.Top = 2500
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mserver = rsmain.Fields("servername")
        mNature001 = rsmain.Fields("nature001")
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
    
    'mconnstr = "Provider=SQLOLEDB.1;User Id=" + mTargetUser + ";Password=" + mTargetpassword + ";server=" + mTargetserver + ";Initial Catalog=" + mTargetNature001
    'CnndatabaseTarget.CommandTimeout = 0
    'CnndatabaseTarget.ConnectionString = mconnstr
    'CnndatabaseTarget.Open

    'DtpDate.Value = Now
    'DtpDateto.Value = Now
    Txtserver.Text = mserver
    TxtDatabase.Text = mNature001
    'TxtTargetServer.Text = mTargetserver
    'TxtTargetDatabase.Text = mTargetNature001
End Sub
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
End Function
Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), CnndatabaseTarget, adOpenStatic, adLockReadOnly, adCmdText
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
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function

Private Sub txtExcelFile_Change()

End Sub

Private Sub txtExcelFile_dblClick()
    With cmdlExcel
        .InitDir = App.Path
        .ShowOpen
        txtExcelFile.Text = cmdlExcel.FileName
    End With
End Sub
