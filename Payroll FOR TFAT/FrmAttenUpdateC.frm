VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "NewDateC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmAttenUpdateC 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   Caption         =   "Canteen Attendance"
   ClientHeight    =   7125
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9555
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
   MDIChild        =   -1  'True
   ScaleHeight     =   7125
   ScaleWidth      =   9555
   WindowState     =   2  'Maximized
   Begin VB.CheckBox ChkLocation 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Location"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Left            =   7440
      TabIndex        =   3
      Top             =   840
      Width           =   1095
   End
   Begin VB.ComboBox CmbLocation 
      BackColor       =   &H00C0E0FF&
      Enabled         =   0   'False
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
      ItemData        =   "FrmAttenUpdateC.frx":0000
      Left            =   8640
      List            =   "FrmAttenUpdateC.frx":000A
      TabIndex        =   4
      Top             =   840
      Width           =   3015
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   5055
      Left            =   120
      TabIndex        =   20
      Top             =   2160
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   8916
      _Version        =   393216
      BackColor       =   16761024
      RowHeightMin    =   400
      BackColorFixed  =   12648447
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.ComboBox cmbmode 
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
      ItemData        =   "FrmAttenUpdateC.frx":0017
      Left            =   2040
      List            =   "FrmAttenUpdateC.frx":0021
      TabIndex        =   1
      Top             =   720
      Width           =   1215
   End
   Begin VB.TextBox txtExcelFile 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2040
      TabIndex        =   0
      ToolTipText     =   "Click here to fetch excel file"
      Top             =   240
      Width           =   4695
   End
   Begin VB.TextBox TxtYear 
      Appearance      =   0  'Flat
      Height          =   390
      Left            =   5040
      TabIndex        =   17
      Top             =   8880
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TxtMonth 
      Appearance      =   0  'Flat
      Height          =   390
      Left            =   3360
      TabIndex        =   16
      Top             =   8400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox TxtDateold 
      Appearance      =   0  'Flat
      Height          =   390
      Left            =   1440
      TabIndex        =   15
      Top             =   8400
      Visible         =   0   'False
      Width           =   735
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
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   -1800
      Visible         =   0   'False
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
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   6
      Top             =   -1320
      Visible         =   0   'False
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
      Left            =   5640
      Locked          =   -1  'True
      TabIndex        =   5
      Top             =   -1800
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
      Left            =   5640
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   -1320
      Visible         =   0   'False
      Width           =   1935
   End
   Begin MSComDlg.CommonDialog cmdlExcel 
      Left            =   5400
      Top             =   6960
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Select Excel (xls) file "
      FileName        =   "*.txt"
      Filter          =   "*.xls"
   End
   Begin XButtons.XButton cmdUpdate 
      Height          =   510
      Left            =   5640
      TabIndex        =   22
      Top             =   720
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   900
      ForeColor       =   0
      Caption         =   "&Update "
      Picture         =   "FrmAttenUpdateC.frx":002E
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   264570
   End
   Begin XButtons.XButton Command1 
      Height          =   630
      Left            =   8640
      TabIndex        =   23
      Top             =   1440
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1111
      ForeColor       =   0
      Caption         =   "&Report"
      Picture         =   "FrmAttenUpdateC.frx":0908
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   264570
   End
   Begin XButtons.XButton CmdError 
      Height          =   630
      Left            =   10080
      TabIndex        =   24
      Top             =   1440
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1111
      ForeColor       =   0
      Caption         =   "&Error Report"
      Picture         =   "FrmAttenUpdateC.frx":19B2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   264570
   End
   Begin XButtons.XButton Command2 
      Height          =   630
      Left            =   11520
      TabIndex        =   25
      Top             =   1440
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1111
      ForeColor       =   0
      Caption         =   "Transfer"
      Picture         =   "FrmAttenUpdateC.frx":268C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   264570
   End
   Begin NewDateC.NewDate txtDate 
      Height          =   330
      Left            =   8760
      TabIndex        =   26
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
   Begin NewDateC.NewDate TXTDATETO 
      Height          =   330
      Left            =   11160
      TabIndex        =   27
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
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CANTEEN Update"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   1
      Left            =   240
      TabIndex        =   28
      Top             =   1440
      Width           =   1560
   End
   Begin VB.Line Line1 
      X1              =   7320
      X2              =   7320
      Y1              =   0
      Y2              =   2160
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "To :"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   0
      Left            =   10560
      TabIndex        =   21
      Top             =   240
      Width           =   360
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Attendance Mode  "
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Index           =   3
      Left            =   240
      TabIndex        =   18
      Top             =   720
      Width           =   1710
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&From Date :"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   17
      Left            =   7440
      TabIndex        =   19
      Top             =   240
      Width           =   1080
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
      Left            =   4440
      TabIndex        =   14
      Top             =   8400
      Visible         =   0   'False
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
      Left            =   2520
      TabIndex        =   13
      Top             =   8400
      Visible         =   0   'False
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
      TabIndex        =   12
      Top             =   -1800
      Visible         =   0   'False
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
      TabIndex        =   11
      Top             =   -1320
      Visible         =   0   'False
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
      Left            =   3960
      TabIndex        =   10
      Top             =   -1800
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
      Left            =   3960
      TabIndex        =   9
      Top             =   -1320
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Select File   :"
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
      Left            =   240
      TabIndex        =   8
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "FrmAttenUpdateC"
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

Private Sub ChkLocation_Click()
    If ChkLocation.Value = 1 Then
        CmbLocation.Enabled = True
    Else
        CmbLocation.Enabled = False
    End If
End Sub

Private Sub CmdError_Click()
   If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut'") <> "" Then
           Cnndatabase.Execute "Drop Table TempInOut"
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut2'") <> "" Then
           Cnndatabase.Execute "Drop Table TempInOut2"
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
    mSqlStr = " Select Empid,(Select HrsPerDay From Employee Where Empid = InoutDetails.Empid) as Thrs,(Select Name From Employee Where Empid = InoutDetails.Empid) as Name,Adate,  "
    mSqlStr = mSqlStr + " Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' "
    mSqlStr = mSqlStr + " then  Cast(Case When Abs(DATEDIFF(hh,Intime,Outtime))>= 24 Then Abs(DATEDIFF(hh,Intime,Outtime))-1 Else "
    mSqlStr = mSqlStr + " Abs(DATEDIFF(hh,Intime,Outtime)) End as Float) Else '' end) as HH, Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000'"
    mSqlStr = mSqlStr + "   then  Cast(Abs(DATEDIFF(SECOND,INTime,OutTime)/60%60) as Float) Else '' end) as MM,  "
    mSqlStr = mSqlStr + "   Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
    mSqlStr = mSqlStr + "     Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,  InTime ,     OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3    Into TempInOut    From CanteenInOutDetails Where ADate between   '" + Format(txtDate.Text, "dd-mmm-yyyy") + "'  and  '" + Format(TXTDATETO.Text, "dd-mmm-yyyy") + "'  Order by InTime"

    Cnndatabase.Execute mSqlStr
    
    mSqlStr = " Select Empid,Name,Convert(varchar(10),ADate,103) as AttendanceDate, Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
    mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)>11.50 Then 12 Else "
    mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
    mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money) End as Worked,  Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
    mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)<=14 Then 0 Else "
    mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
    mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money)-12 End as OTHours,   0 as Day,InTime,OutTime,thrs into Tempinout2 from TempInOut"
    
    Cnndatabase.Execute mSqlStr
    
    If ChkLocation.Value = 1 Then
        mSqlStr = "Select ROW_NUMBER ( ) OVER (Order By Empid,InTime) as SrNo,Empid,Name,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours,DAY,InTime,OutTime,(Select Top 1 F008 From Addon@E Where Code = TempInOut2.empid) as CompId,(Select Top 1 EmpCompid From Employee Where Empid = TempInOut2.empid) as SmartCardId from Tempinout2 Where (Select Top 1 F007 From Addon@E Where Code = TempInOut2.empid)  = '" + CmbLocation.Text + "' And InTime ='1900-01-01 00:00:00.000' Or OutTime = '1900-01-01 00:00:00.000' order by Empid,intime"
    Else
        mSqlStr = "Select ROW_NUMBER ( ) OVER (Order By Empid,InTime) as SrNo,Empid,Name,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours,DAY,InTime,OutTime,(Select Top 1 F008 From Addon@E Where Code = TempInOut2.empid) as CompId,(Select Top 1 EmpCompid From Employee Where Empid = TempInOut2.empid) as SmartCardId from Tempinout2 Where InTime ='1900-01-01 00:00:00.000' Or OutTime = '1900-01-01 00:00:00.000'  order by Empid,intime"
    End If
   Dim rsstk As New ADODB.Recordset
   Set rsstk = Nothing
   rsstk.CursorLocation = adUseClient
   rsstk.Open mSqlStr, Cnndatabase, adOpenDynamic, adLockReadOnly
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
        GridData.ColWidth(11) = 2200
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

Private Sub CmdUpdate_Click()
    Dim rsstk As New ADODB.Recordset
    Dim mDate As String, mDateto As String
    Dim mYear As String, mMonth As String
    
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AttenTemp'") <> "" Then
            Cnndatabase.Execute "Drop Table Attentemp"
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempAtten1'") <> "" Then
            Cnndatabase.Execute "Drop Table TempAtten1"
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AttenTemp'") = "" Then
            Cnndatabase.Execute "CREATE TABLE [dbo].[AttenTemp](   [Srno] [varchar](50) NOT NULL,   [Cardid] [varchar](200) NULL,   [Empid] [varchar](50) NULL,   [Name] [varchar](254) NULL,   [Date] [Varchar](50) NULL,   [Time] [varchar](50) NULL,   [terminal] [Text] NULL,   [InOut] [Varchar](50) NULL,   [Door] [Varchar](100) NULL)"
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempAtten2'") <> "" Then
            Cnndatabase.Execute "Drop Table TempAtten2"
    End If
'    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'InOutDetails'") = "" Then
'            mSqlStr = "Create Table InOutDetails (ADate  Datetime ,Empid  Varchar(100),InTime  Datetime,InTime1  datetime,InTime2  Datetime,InTime3 Datetime,InTime4 DateTime,"
'            mSqlStr = mSqlStr + " OutTime  DateTime,OutTime1  DateTime,OutTime2  DateTime,OutTime3  DateTime,OutTime4  DateTime,"
'            mSqlStr = mSqlStr + " Updated  Bit,Locked  Bit,HwSerial  Varchar(50),HWserial2  Varchar(50),Authids Varchar(50),EnteredBy Varchar(50),Updatein Bit,UpdateOut Bit)"
'            Cnndatabase.Execute mSqlStr
'    End If
'
    Dim mPath As String
    mPath = txtExcelFile.Text
    mSqlStr = " bulk insert [dbo].[AttenTemp] from '" + mPath + "' with (fieldterminator = ',', rowterminator = '\n') "
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Select Substring(Srno,2,LEN(Srno)-2) as Srno,Substring(Cardid,2,len(Cardid)-2) as CardId," _
        & "  '      ' as Empid,'' as Name,Convert(DateTime,SubString(rTrim(ltrim(SubString(date,2,Len(Date)-2))),4,2)+'/'+Left(rTrim(ltrim(SubString(date,2,Len(Date)-2))),2)+'/'+Right(rTrim(ltrim(SubString(date,2,Len(Date)-2))),4),103) as Date, " _
        & "   Substring(Time,2,LEN(Time)-2) as Time,Substring(Terminal,2,LEN(cast(Terminal as Varchar))-2) as Terminal," _
        & "  Substring(Inout,2,LEN(InOut)-2) as InOut,Substring(Door,2,LEN(Door)-2) as Door" _
        & " into TempAtten1 from AttenTemp where Door not like '%Door%'"
    
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update tempatten1 set Empid =  (Select Empid From Employee Where Empcompid = TempAtten1.cardId)," _
        & " InOut = Case when Terminal like '%IN%' then 'IN' Else 'OUT' End" _
        & " Where (Select Empid From Employee Where Empcompid = TempAtten1.cARDId) is not null"
    Cnndatabase.Execute mSqlStr
    
    If UCase(FindValue("Select Distinct InOut From TempAtten1  where  (Select Empid From Employee Where Empcompid = TempAtten1.cARDId) is not null ")) <> UCase(cmbmode.Text) Then
        MsgBox "Attendance mode not match, please change Mode", vbOKOnly + vbCritical
        Cnndatabase.Execute "Drop table TempAtten1"
        Cnndatabase.Execute "Drop table AttenTemp"
        Exit Sub
    End If
    
    'If UCase(FindValue("Select Distinct InOut From TempAtten1 where (Select Empid From Employee Where Empcompid = TempAtten1.cARDId) is not null And Inout = 'IN'")) <> "IN" Or UCase(FindValue("Select Distinct InOut From TempAtten1 where (Select Empid From Employee Where Empcompid = TempAtten1.cARDId) is not null And Inout = 'OUT'")) <> "OUT" Then
    '    MsgBox "No data found", vbOKOnly + vbInformation
    '    Exit Sub
    'End If
    
    'Dim ABC As New ADODB.Recordset
    'ABC.Open "Select Distinct convert(Datetime,Convert(Varchar(10),Date,103),103) From TempAtten1  where (select Empid From Employee Where Empcompid = TempAtten1.cARDId) is not null And Inout='OUT'", CnnDataBase, adOpenDynamic, adLockReadOnly
    'If ABC.EOF <> True Then
    '    Do While ABC.EOF <> True
    '        If DateDiff("d", Format(ABC.Fields(0), "dd-mmm-yyyy"), Format(txtDate.Text, "dd-mmm-yyyy")) <> 0 Then
    '            MsgBox "Attendance date not match with selected process date", vbOKOnly + vbCritical
    '            CnnDataBase.Execute "Drop table TempAtten1"
    '            sCnnDataBase.Execute "Drop table AttenTemp"
    '            Exit Sub
    '        End If
    '        ABC.MoveNext
    '    Loop
    'End If
    'ABC.Close
'    If DateDiff("d", Format(FindValue("Select Distinct Date From TempAtten1  where (Select Empid From Employee Where Empcompid = TempAtten1.cARDId) is not null "), "dd-mmm-yyyy"), Format(txtDate.Text, "dd-mmm-yyyy")) > 2 Or DateDiff("d", Format(FindValue("Select Distinct Date From TempAtten1  where (Select Empid From Employee Where Empcompid = TempAtten1.cARDId) is not null "), "dd-mmm-yyyy"), Format(txtDate.Text, "dd-mmm-yyyy")) > -2 Then
'        MsgBox "ProcessDate not match with text file", vbOKOnly + vbInformation
'        CnnDataBase.Execute "Drop table TempAtten1"
'        CnnDataBase.Execute "Drop table AttenTemp"
'        Exit Sub
'    End If
'
    Set rsstk = Nothing
    rsstk.CursorLocation = adUseClient
    
    'msqlstr = "Select Empid,Inout as Inoutflag,CAST(date as Datetime)+Time as Inouttime," _
    '          & "  Case When Inout = 'Out' Then ''  Else CAST(date as Datetime)+Time End as Intime, " _
    '          & "  Case When Inout = 'IN' Then '' Else CAST(date as Datetime)+Time End as Outtime, " _
    '          & "  CAST(Date as Datetime) as processdate,'0' as Touchvalue,'Super',getdate() as LastUpdateDate, " _
    '          & "  'A00','Super','ST518','ST518' from TempAtten1  where Empid <>'' Order By Empid,InOutTime"
    
    mSqlStr = "Select Empid,Inout as Inoutflag,convert(Datetime,Convert(Varchar(10),Date,103),103) as Attendancedate," _
        & " Case When Inout = 'Out' Then ''  Else convert(Datetime,Convert(Varchar(10),Date,103),103)  + Time End as Intime," _
        & " Case When Inout = 'IN' Then '' Else convert(Datetime,Convert(Varchar(10),Date,103),103)  + Time End as Outtime," _
        & " CAST(date as Datetime) as Processdate,'0' as Touchvalue,'Super' as Authids,getdate() as LastUpdateDate," _
        & " 'A00' as Authorise,'Super' as EnteredBY,'ST518' as HWSerial,'ST518' as HwSerial2, " _
        & " Cast(0 as Bit) as Updated,Cast(0 as Bit) as Locked,Isnull((select HrsperDay From Employee Where empid = TempAtten1.Empid),0) as THrs into TempAtten2 from TempAtten1" _
        & " Where Empid <>'' "
        
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Select * from TempAtten2 Order By Empid,InTime,OutTime"
    
    OpenRsView rsstk, "", "", "", mSqlStr, "", ""
    
    If rsstk.EOF <> True Then
        'rsstk.MoveFirst
        Do While rsstk.EOF <> True
            Dim rsAtten As New ADODB.Recordset, mProcessDate As String
            Dim MCompid As String, mOldEmpid As String, mTime As String, mTime1 As String
            Dim mRate As String
            
            mRate = FindValue("Select Employee.RateHour From employee Where Empid = '" + rsstk!Empid + "'")
             
             If UCase(rsstk.Fields("InoutFlag")) = "OUT" Then
                    'mTime = Right(rsstk!OutTime, 11)
                    'mTime = Format(mTime, "HH:mm")
                    'mTime = Replace(mTime, ":", ".")
                    mTime = Format(rsstk!Outtime, "yyyy-mm-dd HH:MM")
                    mTime1 = Format(Format(rsstk!Outtime, "dd-mmm-yyyy") + " 09.30", "YYYY-mm-dd HH:MM")
                    
                    If mTime <= mTime1 Then
                        mProcessDate = DateAdd("d", -1, rsstk!Processdate)
                    Else
                        mProcessDate = Format(rsstk!Processdate, "dd-mmm-yyyy")
                    End If
                    
                    Dim mTimeCheck As String
                    mTimeCheck = FindValue("Select INTime From CanteenInOutDetails Where  EmpId = '" + rsstk!Empid + "' And ADate = '" & Format(mProcessDate, "dd-mmm-yyyy") & "'")
                    If Format(mTimeCheck, "yyyy-mm-dd HH:MM") > Format(rsstk!Outtime, "yyyy-mm-dd hh:mm") Then
                        mProcessDate = DateAdd("d", -1, mProcessDate)
                    End If
                    'CnnDataBase.Execute "Update TempAtten2 Set ProcessDate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "',AttendanceDate ='" + Format(mProcessDate, "dd-mmm-yyyy") + "' Where Empid = '" + rsstk!Empid + "' And OutTime = '" + Format(rsstk!OutTime, "yyyy-mm-dd hh:mm") + "' "
             Else
                    mProcessDate = Format(rsstk!Processdate, "dd-mmm-yyyy")
             End If
             If FindValue("Select UpdateIN from CanteenInOutDetails Where EmpId = '" + rsstk!Empid + "' And ADate = '" & Format(mProcessDate, "dd-mmm-yyyy") & "'") = True And UCase(rsstk!Inoutflag) = "OUT" And FindValue("Select Locked from CanteenInOutDetails Where EmpId = '" + rsstk!Empid + "' And ADate = '" & Format(mProcessDate, "dd-mmm-yyyy") & "'") = False Then
                        Dim b As Integer
                        b = FindValue("Select Count(*) From CanteenInOutDetails Where EMpid = '" + rsstk!Empid + "' And Adate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'")
                        If b > 1 Then
                            For A = 1 To b
                                If A = 1 Then
                                    Cnndatabase.Execute "Update CanteenInOutDetails Set UpdateOut = 1 ,OutTime ='" & Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss") & "'  Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                                ElseIf A = 2 Then
                                    rsstk.MoveNext
                                    Cnndatabase.Execute "Update CanteenInOutDetails Set OutTime1 = '" & Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss") & "'  Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                                ElseIf A = 3 Then
                                    rsstk.MoveNext
                                    Cnndatabase.Execute "Update CanteenInOutDetails Set OutTime2 = '" & Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss") & "'  Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                                ElseIf A = 4 Then
                                    rsstk.MoveNext
                                    Cnndatabase.Execute "Update CanteenInOutDetails Set OutTime3 = '" & Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss") & "'  Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                                Else
                                    Cnndatabase.Execute "Update CanteenInOutDetails Set OutTime4 ='" & Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss") & "'  Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                                End If
                            Next
                        Else
                            Cnndatabase.Execute "Update CanteenInOutDetails Set UpdateOut = 1 ,OutTime ='" & Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss") & "'  Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                            A = 1
                        End If
            ElseIf FindValue("Select UpdateOut from CanteenInOutDetails Where EmpId = '" + rsstk!Empid + "' And ADate = '" & Format(mProcessDate, "dd-mmm-yyyy") & "'") = True And UCase(rsstk!Inoutflag) = "IN" And FindValue("Select Locked from CanteenInOutDetails Where EmpId = '" + rsstk!Empid + "' And ADate = '" & Format(mProcessDate, "dd-mmm-yyyy") & "'") = False Then
                        b = FindValue("Select Count(*) From CanteenInOutDetails Where EMpid = '" + rsstk!Empid + "' And Adate ='" + Format(mProcessDate, "dd-mmm-yyyy") + "'")
                     If b > 1 Then
                        For A = 1 To b
                            'mTimeCheck = FindValue("Select OutTime From InOutdetails Where  EmpId = '" + rsstk!EmpID + "' And ADate = '" & Format(mProcessDate, "dd-mmm-yyyy") & "'")
                            '    If Format(mTimeCheck, "yyyy-mm-dd HH:MM") > Format(rsstk!Intime, "yyyy-mm-dd hh:mm") Then
                            '        mProcessDate = DateAdd("d", -1, rsstk!ProcessDate)
                            '    Else
                            '        mProcessDate = Format(rsstk!ProcessDate, "dd-mmm-yyyy")
                            '    End If
                            If A = 1 Then
                                Cnndatabase.Execute "Update CanteenInOutDetails Set Updatein = 1 ,INTime ='" & Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss") & "' Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                            ElseIf A = 2 Then
                                rsstk.MoveNext
                                Cnndatabase.Execute "Update CanteenInOutDetails Set INTime1 ='" & Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss") & "'  Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                            ElseIf A = 3 Then
                                rsstk.MoveNext
                                Cnndatabase.Execute "Update CanteenInOutDetails Set InTime2 = '" & Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss") & "' Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                            ElseIf A = 4 Then
                                rsstk.MoveNext
                                Cnndatabase.Execute "Update CanteenInOutDetails Set InTime3 = '" & Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss") & "'  Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                            Else
                                Cnndatabase.Execute "Update CanteenInOutDetails Set INTime4 = '" & Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss") & "'  Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                            End If
                        Next
                     Else
                         Cnndatabase.Execute "Update CanteenInOutDetails Set Updatein = 1 ,INTime ='" & Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss") & "'  Where ADate  = '" & Format(mProcessDate, "dd-mmm-yyyy") & "' And Empid = '" + rsstk!Empid + "'"
                         A = 1
                     End If
            Else
            Dim mOlddate As String
               'If (mOlddate = "" And mOldEmpid = "") Or (mOlddate <> Format(mProcessDate, "dd-mmm-yyyy")) Then
                 If FindValue("Select Empid from CanteenInOutDetails Where EmpId = '" + rsstk!Empid + "' And InTime = '" + Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss") + "' And InTime <>'01-Jan-1900'") = "" And FindValue("Select Empid from CanteenInOutDetails Where EmpId = '" + rsstk!Empid + "' And OutTime = '" + Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss") + "' And OutTime <>'01-Jan-1900'") = "" Then
                   If FindValue("Select Locked from CanteenInOutDetails Where EmpId = '" + rsstk!Empid + "' And ADate = '" & Format(mProcessDate, "dd-mmm-yyyy") & "'") = False Or FindValue("Select Locked from CanteenInOutDetails Where EmpId = '" + rsstk!Empid + "' And ADate = '" & Format(mProcessDate, "dd-mmm-yyyy") & "'") = "" Then
                   If FindValue("Select Empid from CanteenInOutDetails Where EmpId = '" + rsstk!Empid + "' And ADate = '" & Format(mProcessDate, "dd-mmm-yyyy") & "'") = "" Then
                       OpenRsAdd rsAtten, "CanteenInOutDetails"
                       With rsAtten
                           .AddNew
                           NullValueCheck rsAtten
                           !Empid = rsstk!Empid
                           !ADate = Format(mProcessDate, "dd-mmm-yyyy")
                           If UCase(rsstk!Inoutflag) = "IN" Then
                                !UpdateIn = 1
                                !UpdateOut = 0
                           Else
                                !UpdateOut = 1
                                !UpdateIn = 0
                           End If
                           b = FindValue("Select Count(*) From TempAtten2 Where EMpid = '" + rsstk!Empid + "' And Processdate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'")
                           If b > 1 Then
                               For A = 1 To b
                                   If UCase(rsstk!Inoutflag) = "IN" Then
                                       If FindValue("Select Empid From CanteenInOutDetails Where Empid = '" + rsstk!Empid + "' And ADate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'") <> "" Then
                                           If FindValue("Select InTime From CanteenInOutDetails Where Empid = '" + rsstk!Empid + "' And ADate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'") = "" Then
                                               !InTime = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf FindValue("Select InTime1 From CanteenInOutDetails Where Empid = '" + rsstk!Empid + "' And ADate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'") = "" Then
                                               !intime1 = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf FindValue("Select InTime2 From CanteenInOutDetails Where Empid = '" + rsstk!Empid + "' And ADate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'") = "" Then
                                               !InTime2 = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf FindValue("Select InTime3 From CanteenInOutDetails Where Empid = '" + rsstk!Empid + "' And ADate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'") = "" Then
                                               !InTime3 = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                                           Else
                                               !InTIme4 = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                                           End If
                                       Else
                                           If A = 1 Then
                                               !InTime = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf A = 2 Then
                                               'rsstk.MoveNext
                                               !intime1 = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf A = 3 Then
                                               'rsstk.MoveNext
                                               !InTime2 = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf A = 4 Then
                                               'rsstk.MoveNext
                                               !InTime3 = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                                           Else
                                               !InTIme4 = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                                           End If
                                       End If
                                   Else
                                       If FindValue("Select Empid From CanteenInOutDetails Where Empid = '" + rsstk!Empid + "' And ADate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'") <> "" Then
                                           If FindValue("Select OutTime From CanteenInOutDetails Where Empid = '" + rsstk!Empid + "' And ADate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'") = "" Then
                                               !Outtime = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf FindValue("Select OutTime1 From CanteenInOutDetails Where Empid = '" + rsstk!Empid + "' And ADate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'") = "" Then
                                               !outtime1 = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf FindValue("Select OutTime2 From CanteenInOutDetails Where Empid = '" + rsstk!Empid + "' And ADate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'") = "" Then
                                               !OutTime2 = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf FindValue("Select OutTime3 From CanteenInOutDetails Where Empid = '" + rsstk!Empid + "' And ADate = '" + Format(mProcessDate, "dd-mmm-yyyy") + "'") = "" Then
                                               !OutTime3 = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                                           Else
                                               !OutTIme4 = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                                           End If
                                       Else
                                           If A = 1 Then
                                               !Outtime = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf A = 2 Then
                                              ' rsstk.MoveNext
                                               !outtime1 = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf A = 3 Then
                                               'rsstk.MoveNext
                                               !OutTime2 = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                                           ElseIf A = 4 Then
                                               'rsstk.MoveNext
                                               !OutTime3 = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                                           Else
                                               !OutTIme4 = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                                           End If
                                       End If
                                   End If
                               Next
                           Else
                               If UCase(rsstk!Inoutflag) = "IN" Then
                                   !InTime = Format(rsstk!InTime, "dd-mmm-yyyy HH:mm:ss")
                               Else
                                   !Outtime = Format(rsstk!Outtime, "dd-mmm-yyyy HH:mm:ss")
                               End If
                           End If
                           '!TouchValue = Format(Now, "ddmmyyyyhhmmss")
                           '!lastupdatedate = Format(rsstk!lastupdatedate, "dd-mmm-yyyy")
                           '!Authorise = "A00"
                           !AuthIds = "Super"
                           !Rate = CStr(mRate)
                           'If mOlddate = "" And Format(mOlddate, "dd-mmm-yyyy") <> Format(mProcessDate, "dd-mmm-yyyy") Then
                           '     mOldEmpid = rsstk!Empid
                           '     mOlddate = mProcessDate
                           'End If
                           .Update
                       End With
                       rsAtten.Close
                 Else
                   A = 1
                 End If
                 End If
              'End If
            End If
        End If
     'End If
     rsstk.MoveNext
        Loop
    End If
rsstk.Close
   
'    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut'") <> "" Then
'           CnnDataBase.Execute "Drop Table TempInOut"
'    End If
'    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut2'") <> "" Then
'           CnnDataBase.Execute "Drop Table TempInOut2"
'    End If
'    'msqlstr = "Select Empid,(Select Name From Employee Where Empid = InoutDetails.Empid) as Name,Adate,"
'    'msqlstr = msqlstr + "  Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
'    'msqlstr = msqlstr + "  Cast(Abs(DATEDIFF(SECOND,Intime,Outtime)/60/60%24) as Float) Else '' end) as HH,"
'    'msqlstr = msqlstr + "  Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
'    'msqlstr = msqlstr + "  Cast(Abs(DATEDIFF(SECOND,INTime,OutTime)/60%60) as Float) Else '' end) as MM,"
'    'msqlstr = msqlstr + "  Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
'    'msqlstr = msqlstr + "  Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,"
'    'msqlstr = msqlstr + "  InTime , OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3"
'    'msqlstr = msqlstr + "  Into TempInOut From INoutdetails Where ADate = '" + Format(txtDate.Text, "dd-mmm-yyyy") + "' Order by InTime"
'    msqlstr = " Select Empid,(Select Name From Employee Where Empid = InoutDetails.Empid) as Name,Adate,  "
'    msqlstr = msqlstr + " Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' "
'    msqlstr = msqlstr + " then  Cast(Case When Abs(DATEDIFF(hh,Intime,Outtime))>= 24 Then Abs(DATEDIFF(hh,Intime,Outtime))-1 Else "
'    msqlstr = msqlstr + " Abs(DATEDIFF(hh,Intime,Outtime)) End as Float) Else '' end) as HH, Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000'"
'    msqlstr = msqlstr + "   then  Cast(Abs(DATEDIFF(SECOND,INTime,OutTime)/60%60) as Float) Else '' end) as MM,  "
'    msqlstr = msqlstr + "   Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
'    msqlstr = msqlstr + "     Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,  InTime ,     OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3    Into TempInOut    From INoutdetails Where ADate =  '" + Format(txtDate.Text, "dd-mmm-yyyy") + "'  Order by InTime"
'
'    CnnDataBase.Execute msqlstr
'
'    msqlstr = " Select Empid,Name,Convert(varchar(10),ADate,103) as AttendanceDate, Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
'    msqlstr = msqlstr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)>11.50 Then 12 Else "
'    msqlstr = msqlstr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
'    msqlstr = msqlstr + " else MM  End as Varchar(10)),':','.') as Money) End as Worked,  Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
'    msqlstr = msqlstr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)<=14 Then 0 Else "
'    msqlstr = msqlstr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
'    msqlstr = msqlstr + " else MM  End as Varchar(10)),':','.') as Money)-12 End as OTHours,   0 as Day,InTime,OutTime into Tempinout2 from TempInOut"
'
'    CnnDataBase.Execute msqlstr
'
'    msqlstr = "Select Empid,Name,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours,DAY,InTime,OutTime,(Select Top 1 f008 From Addon@E Where Code = TempinOut2.empid) as CompId from Tempinout2 order by intime"
'
'    Set rsstk = Nothing
'
'    rsstk.CursorLocation = adUseClient
'    rsstk.Open msqlstr, CnnDataBase, adOpenDynamic, adLockReadOnly
'    If rsstk.EOF <> True Then
'        Set GridData.DataSource = rsstk
'        GridData.ColWidth(0) = 0
'        GridData.ColWidth(1) = 1000
'        GridData.ColWidth(2) = 2200
'        GridData.ColWidth(3) = 1500
'        GridData.ColWidth(4) = 900
'        GridData.ColWidth(5) = 900
'        GridData.ColWidth(6) = 900
'        GridData.ColWidth(7) = 900
'        GridData.ColWidth(8) = 2200
'        GridData.ColWidth(9) = 2200
'   End If
'   rsstk.Close
'   Dim i As Integer, mRow As Integer, mCol As Integer
'   GridData.Cols = 11
'   For i = 1 To GridData.Rows - 1
'        If GridData.TextMatrix(i, 9) = "1900-01-01 00:00:00" Then
'            mRow = i
'            mCol = 9
'            GridData.Row = mRow
'            GridData.Col = mCol
'            GridData.CellBackColor = vbRed
'        End If
'        If GridData.TextMatrix(i, 8) = "1900-01-01 00:00:00" Then
'            mRow = i
'            mCol = 8
'            GridData.Row = mRow
'            GridData.Col = mCol
'            GridData.CellBackColor = vbRed
'        End If
'   Next
'
   MsgBox "Attendance Updated successfully", vbOKOnly, "TFat PayRoll"
   txtExcelFile.Text = ""
End Sub

Private Sub Command1_Click()
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut'") <> "" Then
           Cnndatabase.Execute "Drop Table TempInOut"
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut2'") <> "" Then
           Cnndatabase.Execute "Drop Table TempInOut2"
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
    mSqlStr = mSqlStr + "     Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,  InTime ,     OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3    Into TempInOut    From CanteenInOutDetails Where ADate between   '" + Format(txtDate.Text, "dd-mmm-yyyy") + "'  and  '" + Format(TXTDATETO.Text, "dd-mmm-yyyy") + "'  Order by InTime"

    Cnndatabase.Execute mSqlStr
    
    mSqlStr = " Select Empid,Name,Convert(varchar(10),ADate,103) as AttendanceDate, Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
    mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)>11.50 Then 12 Else "
    mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
    mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money) End as Worked,  Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
    mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)<=14 Then 0 Else "
    mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
    mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money)-12 End as OTHours,   0 as Day,InTime,OutTime,(Select HrsPerday From Employee Where Empid = TempINout.Empid) as Thrs into Tempinout2 from TempInOut"
    
   Cnndatabase.Execute mSqlStr
    
   If ChkLocation.Value = 1 Then
        mSqlStr = "Select ROW_NUMBER ( ) OVER (Order By Empid,Attendancedate) as SrNo,Empid,Name,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours,DAY,InTime,OutTime,(Select Top 1 F008 From Addon@E Where Code = TempInOut2.empid) as CompId,(Select Top 1 EmpCompid From Employee Where Empid = TempInOut2.empid) as SmartCardId,(Select Top 1 F007 From Addon@E Where Code = TempInOut2.empid) as Location  from Tempinout2 Where (Select Top 1 F007 From Addon@E Where Code = TempInOut2.empid) = '" + CmbLocation.Text + "'  order by Empid,Attendancedate"
   Else
        mSqlStr = "Select ROW_NUMBER ( ) OVER (Order By Empid,Attendancedate) as SrNo,Empid,Name,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours,DAY,InTime,OutTime,(Select Top 1 F008 From Addon@E Where Code = TempInOut2.empid) as CompId,(Select Top 1 EmpCompid From Employee Where Empid = TempInOut2.empid) as SmartCardId,(Select Top 1 F007 From Addon@E Where Code = TempInOut2.empid) as Location  from Tempinout2 Order by Empid,Attendancedate"
   End If
   
   Dim rsstk As New ADODB.Recordset
   Set rsstk = Nothing
   rsstk.CursorLocation = adUseClient
   rsstk.Open mSqlStr, Cnndatabase, adOpenDynamic, adLockReadOnly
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
        GridData.ColWidth(11) = 2200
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

Private Sub Command2_Click()
    Dim Excel As Excel.Application, WorkBook As WorkBook, wSheet As Worksheet, mFactor As Currency, mRow As Integer, mcol As Integer
    
    Set Excel = New Excel.Application
    Set WorkBook = Excel.Workbooks.Add
    Set wSheet = WorkBook.ActiveSheet
    With wSheet.Rows
        'Report Heading
        mRow = 1
        '.Cells(2, 1) = Griddata.TextMatrix(1, 0)
        .Cells(3, 1) = GridData.TextMatrix(1, 0)
        .Cells(4, 1) = GridData.TextMatrix(1, 0)
        .Cells(5, 1) = GridData.TextMatrix(1, 0)
        '.Cells(6, 1) = Griddata.TextMatrix(1, 0)
        '.Cells(7, 1) = Griddata.TextMatrix(1, 0)
        
'        .Cells(2, 1).HorizontalAlignment = xlCenter
'        .Cells(3, 1).HorizontalAlignment = xlCenter
'        .Cells(4, 1).HorizontalAlignment = xlCenter
'        .Cells(5, 1).HorizontalAlignment = xlCenter
'        .Cells(6, 1).HorizontalAlignment = xlCenter
'
''        .Cells(2, 1).VerticalAlignment = xlCenter
'        .Cells(3, 1).VerticalAlignment = xlCenter
'        .Cells(4, 1).VerticalAlignment = xlCenter
'        .Cells(5, 1).VerticalAlignment = xlCenter
'        .Cells(6, 1).VerticalAlignment = xlCenter
'
        .Font.Name = GridData.Font.Name
        .Font.Size = GridData.Font.Size
        Dim n As Integer, i As Integer
        For i = 0 To GridData.Rows - 1
            mcol = 0
            For n = GridData.FixedCols To GridData.Cols - 1
                .Cells(mRow, n) = GridData.TextMatrix(i, n)
            Next
            mRow = mRow + 1
        Next
        wSheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True

End Sub

Private Sub Form_Load()
    'Me.Height = Screen.Height - 500
    'Me.Width = Screen.Width - 500
    'EtchedLine1(0).Width = Me.Width
    GridData.Width = Screen.Width - 500
    GridData.Height = Screen.Height / 2 + 1000
    Me.Top = 100
    Me.Left = 100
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
    
    
    
    
    'mconnstr = "Provider=SQLOLEDB.1;User Id=" + mTargetUser + ";Password=" + mTargetpassword + ";server=" + mTargetserver + ";Initial Catalog=" + mTargetNature001
    'CnndatabaseTarget.CommandTimeout = 0
    'CnndatabaseTarget.ConnectionString = mconnstr
    'CnndatabaseTarget.Open

    'DtpDate.Value = Now
    'DtpDateto.Value = Now
    Txtserver.Text = mserver
    TxtDatabase.Text = mNature001
    txtDate.Text = Now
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
    
'    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'InOutDetails' And Column_Name='Rate'") = "" Then
'            Xmain.gsDbDbf.Execute "ALTER TABLE inoutdetails Add Rate varchar(10)"
'            Xmain.gsDbDbf.Execute "Update inoutdetails set Rate =''"
'    End If
    
    Dim mSqlStr As String
    If FindValue("Select isnull(Name,'') from Sysobjects Where name = 'CanteenInOutDetails'") = "" Then
        mSqlStr = "Select * Into CanteenInOutDetails From InOutDetails Where 1=2"
        Xmain.gsDbDbf.Execute mSqlStr
    End If
    
    
    'TxtTargetServer.Text = mTargetserver
    'TxtTargetDatabase.Text = mTargetNature001
End Sub
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
End Function
Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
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
Private Sub GridData_DblClick()
    Dim mRow As Integer, mcol As Integer
    mRow = GridData.RowSel
    mcol = GridData.ColSel
    If mcol = 10 Or mcol = 9 Then
        If GridData.CellBackColor = vbRed Then
            With frmAttendanceERRORC
                 .mEmpidUpdate = GridData.TextMatrix(mRow, 2)
                 .DbcId.Text = GridData.TextMatrix(mRow, 2)
                 .DbcEmp.Text = GridData.TextMatrix(mRow, 3)
                 .txtDate.Text = GridData.TextMatrix(mRow, 4)
                 .lblcompid.Caption = GridData.TextMatrix(mRow, 11)
                 .DbcEmp.Enabled = False
                 .DbcId.Enabled = False
                 .cmdRefresh_Click
                 .Enabled = True
                 .Tag = ""
                 .Show vbModal
                 If frmAttendanceERRORC.Tag <> "" Then
                    CmdError_Click
                 End If
            End With
            Unload frmAttendanceERRORC
         End If
    End If
End Sub

Private Sub txtExcelFile_DblClick()
    With cmdlExcel
        .InitDir = App.Path
        .ShowOpen
        txtExcelFile.Text = cmdlExcel.FileName
    End With
End Sub
