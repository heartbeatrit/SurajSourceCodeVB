VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{143BC727-C2E3-11D3-8405-008048CACFAA}#1.1#0"; "Etched.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmAttendanceNew 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4155
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   7740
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
   ScaleHeight     =   4155
   ScaleWidth      =   7740
   Begin VB.ComboBox CmbLocation 
      BackColor       =   &H00C0E0FF&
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
      ItemData        =   "FrmAttendanceNew.frx":0000
      Left            =   1440
      List            =   "FrmAttendanceNew.frx":000A
      TabIndex        =   18
      Top             =   2520
      Width           =   3015
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   17
      Top             =   3780
      Width           =   7740
      _ExtentX        =   13653
      _ExtentY        =   661
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.TextBox TxtYear 
      Appearance      =   0  'Flat
      Height          =   390
      Left            =   3360
      TabIndex        =   16
      Top             =   1920
      Width           =   1215
   End
   Begin VB.TextBox TxtMonth 
      Appearance      =   0  'Flat
      Height          =   390
      Left            =   1440
      TabIndex        =   15
      Top             =   1920
      Width           =   735
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   -240
      ScaleHeight     =   525
      ScaleWidth      =   8985
      TabIndex        =   9
      Top             =   0
      Width           =   9015
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   7440
         TabIndex        =   10
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmAttendanceNew.frx":0017
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   527260
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Attendance Update"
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
         TabIndex        =   11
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
      TabIndex        =   4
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
      TabIndex        =   3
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
      TabIndex        =   2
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
      TabIndex        =   1
      Top             =   1200
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.CommandButton CmdUpdate 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Update Data"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5880
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3120
      Width           =   1575
   End
   Begin Etched.EtchedLine EtchedLine1 
      Height          =   30
      Index           =   0
      Left            =   0
      TabIndex        =   12
      Top             =   3000
      Width           =   7785
      _ExtentX        =   13732
      _ExtentY        =   53
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Location"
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
      TabIndex        =   19
      Top             =   2520
      Width           =   855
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
      TabIndex        =   14
      Top             =   1920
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
      TabIndex        =   13
      Top             =   1920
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
      TabIndex        =   8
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
      TabIndex        =   7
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
      TabIndex        =   6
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
      TabIndex        =   5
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
    If CmbLocation.Text = "" Then CmbLocation.SetFocus
       mRitesh.Open "Select Distinct I.EmpId From InOutDetails I Inner Join Employee on I.Empid = Employee.Empid Inner join Addon@E On Employee.Empid=Addon@E.Code  Where Month(I.Adate) = '" + TxtMonth.Text + "'  And  Year(I.Adate) = '" + TxtYear.Text + "' and F007 ='" + CmbLocation.Text + "'", Cnndatabase, adOpenDynamic, adLockReadOnly
        If mRitesh.EOF <> True Then
        Do While mRitesh.EOF <> True
            'If FindValue("Select Empid From Monthly Where Month(Mondate) ='" + TxtMonth.Text + "' And Year(mondate) = '" + TxtYear.Text + "' And Empid = '" + mRitesh!Empid + "'") = "" Then
                If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOUt'") <> "" Then
                    Cnndatabase.Execute "Drop Table TempInout"
                End If
                If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInout1'") <> "" Then
                    Cnndatabase.Execute "Drop Table TempInout1"
                End If
                If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInout2'") <> "" Then
                    Cnndatabase.Execute "Drop Table TempInout2"
                End If
     
                mSqlStr = " Select Empid,(Select Name From Employee Where Empid = InoutDetails.Empid) as Name,Adate,  "
                mSqlStr = mSqlStr + " Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' "
                mSqlStr = mSqlStr + " then  Cast(Case When Abs(DATEDIFF(hh,Intime,Outtime))>= 24 Then Abs(DATEDIFF(hh,Intime,Outtime))-1 Else "
                mSqlStr = mSqlStr + " Abs(DATEDIFF(hh,Intime,Outtime)) End as Float) Else '' end) as HH, Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000'"
                mSqlStr = mSqlStr + "   then  Cast(Abs(DATEDIFF(SECOND,INTime,OutTime)/60%60) as Float) Else '' end) as MM,  "
                mSqlStr = mSqlStr + "   Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
                mSqlStr = mSqlStr + "     Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,  InTime ,     OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3,Isnull((Select Hrsperday From Employee Where Empid = inoutDetails.Empid),0) as THrs,Rate   Into TempInOut  From INoutdetails Where MOnth(ADate) =  '" + TxtMonth.Text + "' And Year(Adate) = '" + TxtYear.Text + "' And EMpid = '" + mRitesh!Empid + "' "
        
                Cnndatabase.Execute mSqlStr
            
                mSqlStr = " Select Empid,Name,Convert(varchar(10),ADate,103) as AttendanceDate, Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
                mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)>7.50 Then 8 Else "
                mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0' + HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
                mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money) End as Worked,  Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
                mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)<=10 Then 0 Else "
                mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0' + HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
                mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money)-8 End as OTHours,   0 as Day,InTime,OutTime,(select Hrsperday From Employee Where Empid = TempInOut.Empid) as Thrs,Rate into Tempinout2 from TempInOut Where HH+mm+SS<>0"
            
                Cnndatabase.Execute mSqlStr
            
                mSqlStr = "Select Cast(DATEADD(s,-1,DATEADD(mm, DATEDIFF(m,0,TempINOut2.InTime )+1,0)) as DateTime) as MonDate,(Select Shift From Employee Where Empid = TempInout2.Empid) as Shift,Empid,Name,Attendancedate,Worked as RegHrs,OtHours,Worked+Othours as TotalHours,Case When Worked>=6 Then 1 else 0 End as DAYs,InTime,OutTime,Rate from Tempinout2 Where Empid not in (Select empid From Monthly Where Month(Mondate) = '" + TxtMonth.Text + "' and year(MOndate)='" + TxtYear.Text + "') "
        
        rsstk.Open mSqlStr, Cnndatabase, adOpenDynamic, adLockReadOnly
            If rsstk.EOF <> True Then
                rsstk.MoveFirst
                Do While rsstk.EOF <> True
                            StatusBar1.SimpleText = "Update data for " + rsstk!Empid + "...."
                            If FindValue("Select Empid From HourlyAtten Where Empid = '" + rsstk!Empid + "' and  Month(Adate) = '" + TxtMonth.Text + "' And Year(Adate) = '" + TxtYear.Text + "' and Adate = '" + Format(rsstk!Attendancedate, "dd-mmm-yyyy") + "'") <> "" Then
                                    Cnndatabase.Execute "Delete From HourlyAtten Where Empid = '" + rsstk!Empid + "' and  Month(Adate) = '" + TxtMonth.Text + "' And Year(Adate) = '" + TxtYear.Text + "' and Adate = '" + Format(rsstk!Attendancedate, "dd-mmm-yyyy") + "'"
                            End If
                            OpenRsAdd rsAtten, "HourlyAtten"
                            With rsAtten
                                .AddNew
                                NullValueCheck rsAtten
                                !Empid = rsstk!Empid
                                !ADate = Format(rsstk!Attendancedate, "dd-mmm-yyyy")
                                !Empin = Replace(Left(Right(Format(rsstk!InTime, "hh:mm"), 11), 5), ":", ".")
                                !EmpOut = Replace(Left(Right(Format(rsstk!Outtime, "hh:mm"), 11), 5), ":", ".")
                                !Shift = Val(rsstk!Shift)
                                !OT1 = rsstk!OThours
                                !OThours = rsstk!OThours
                                !Regular = rsstk!reghrs
                                !Worked = !Regular + !OT1
                                !mondate = Format(rsstk!mondate, "dd-mmm-yyyy")
                                !TouchValue = mtouchvalue
                                !Authorise = "A00"
                                !Branch = "HO0000"
                                !AuthIds = "Super"
                                !HWSerial = "ST518"
                                !Days = rsstk!Days
                                !Rate = rsstk!Rate
                                .Update
                            End With
                            rsAtten.Close
                            
                            If FindValue("Select isnull(Empid,'') From DailyAtten Where Branch = 'HO0000' And  Empid = '" + rsstk!Empid + "' and  mondate = '" + Format(rsstk!mondate, "DD-MMM-YYYY") + "'") <> "" Then
                                 Dim mDay As String
                                 mDay = Day(rsstk!Attendancedate)
                                 If FindValue("Select isnull(Empid,'') From DailyAtten Where Branch = 'HO0000' And  Empid = '" + rsstk!Empid + "' and  mondate = '" + Format(rsstk!mondate, "DD-MMM-YYYY") + "' and Day" & mDay & "<>'' ") = "" Then
                                     If Val(rsstk!Days) = 0 Then
                                         Xmain.gsDbDbf.Execute "Update DailyAtten Set Day" & mDay & " ='A',Touchvalue = '" + Format(Now, "yyyymmddhhmmss") + "' Where Branch = 'HO0000' And EMpid = '" + rsstk!Empid + "' And Mondate ='" + Format(rsstk!mondate, "DD-MMM-YYYY") + "'"
                                     Else
                                         Xmain.gsDbDbf.Execute "Update DailyAtten Set Day" & mDay & " ='P',Touchvalue = '" + Format(Now, "yyyymmddhhmmss") + "' Where Branch = 'HO0000' And EMpid = '" + rsstk!Empid + "' And Mondate ='" + Format(rsstk!mondate, "DD-MMM-YYYY") + "'"
                                     End If
                                 End If
                             Else
                                 mDay = Day(rsstk!Attendancedate)
                                 OpenRsAdd rsAtten, "DailyAtten"
                                  With rsAtten
                                      .AddNew
                                      NullValueCheck rsAtten
                                      !Empid = rsstk!Empid
                                      !mondate = Format(rsstk!mondate, "dd-mmm-yyyy")
                                      !TouchValue = Format(Now, "yyyymmddhhmmss")
                                      !MonthYr = Right(Format(rsstk!mondate, "dd-mmm-yyyy"), 8)
                                      !Authorise = "A00"
                                      !Branch = "HO0000"
                                      If Val(rsstk!Days) = 0 Then
                                         rsAtten.Fields("Day" & mDay & "") = "A"
                                      Else
                                         rsAtten.Fields("Day" & mDay & "") = "P"
                                      End If
                                      !AuthIds = gUser
                                      !HWSerial = gHWSerial
                                      !HWSerial2 = gHWSerial
                                      .Update
                                  End With
                                  rsAtten.Close
                             End If
                     Cnndatabase.Execute "Update InOutDetails Set Locked = 1 Where ADate = '" + Format(rsstk!Attendancedate, "dd-mmm-yyyy") + "' And Empid = '" + rsstk!Empid + "'"
                    rsstk.MoveNext
                Loop
            End If
        'Unload Me
         rsstk.Close
         'End If
        mRitesh.MoveNext
    Loop
    End If
   mRitesh.Close
   MsgBox "Attendance Updated successfully", vbOKOnly, "Tfat PayRoll"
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
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'HourlyAtten' And Column_Name='Rate'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE HourlyAtten Add Rate varchar(10)"
            Xmain.gsDbDbf.Execute "Update HourlyAtten set Rate =''"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'InOutDetails' And Column_Name='Rate'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE inoutdetails Add Rate varchar(10)"
            Xmain.gsDbDbf.Execute "Update inoutdetails set Rate =''"
    End If
    Dim rsFind As New ADODB.Recordset
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F007' order by DFT", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        CmbLocation.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbLocation.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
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
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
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

Private Sub txtExcelFile_DblClick()
    With cmdlExcel
        .InitDir = App.Path
        .ShowOpen
        txtExcelFile.Text = cmdlExcel.FileName
    End With
End Sub
