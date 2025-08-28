VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmFUpdate 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Future Stock Update"
   ClientHeight    =   9315
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15345
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   9315
   ScaleWidth      =   15345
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
      TabIndex        =   14
      Top             =   -1440
      Visible         =   0   'False
      Width           =   1935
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
      TabIndex        =   13
      Top             =   -1920
      Visible         =   0   'False
      Width           =   1935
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
      TabIndex        =   12
      Top             =   -1440
      Visible         =   0   'False
      Width           =   1815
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
      TabIndex        =   11
      Top             =   -1920
      Visible         =   0   'False
      Width           =   1815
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
      Left            =   1440
      TabIndex        =   10
      ToolTipText     =   "Click here to fetch excel file"
      Top             =   120
      Width           =   4695
   End
   Begin VB.ComboBox Cmbparty 
      Height          =   315
      Left            =   1440
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   600
      Width           =   6255
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   9720
      ScaleHeight     =   495
      ScaleWidth      =   3855
      TabIndex        =   4
      Top             =   600
      Width           =   3855
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   2475
         TabIndex        =   5
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmFUpdate.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   330384
      End
      Begin XButtons.XButton cmdSavePurch 
         Height          =   465
         Left            =   1440
         TabIndex        =   6
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmFUpdate.frx":07BE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   330384
      End
      Begin XButtons.XButton cmdExcelpurch 
         Height          =   465
         Left            =   240
         TabIndex        =   7
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "   Transfer"
         TextJustify     =   0
         Picture         =   "FrmFUpdate.frx":0D10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   330384
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   9720
      ScaleHeight     =   495
      ScaleWidth      =   3855
      TabIndex        =   0
      Top             =   5280
      Width           =   3855
      Begin XButtons.XButton XButton1 
         Height          =   465
         Left            =   2475
         TabIndex        =   1
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmFUpdate.frx":11DD
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   527084
      End
      Begin XButtons.XButton CmdSaveSales 
         Height          =   465
         Left            =   1440
         TabIndex        =   2
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmFUpdate.frx":199B
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   527084
      End
      Begin XButtons.XButton CmdExcelSales 
         Height          =   465
         Left            =   240
         TabIndex        =   3
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "   Transfer"
         TextJustify     =   0
         Picture         =   "FrmFUpdate.frx":1EED
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   527084
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   3855
      Left            =   120
      TabIndex        =   9
      Top             =   1320
      Width           =   19815
      _ExtentX        =   34951
      _ExtentY        =   6800
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   12648384
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSComDlg.CommonDialog cmdlExcel 
      Left            =   5400
      Top             =   6840
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Select Excel (xls) file "
      FileName        =   "*.txt"
      Filter          =   "*.xls"
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridSales 
      Height          =   3615
      Left            =   120
      TabIndex        =   15
      Top             =   5880
      Width           =   19815
      _ExtentX        =   34951
      _ExtentY        =   6376
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   8421631
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton cmdRefresh 
      Height          =   465
      Left            =   7920
      TabIndex        =   24
      ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
      Top             =   480
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Update"
      Picture         =   "FrmFUpdate.frx":23BA
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   330388
   End
   Begin MSComCtl2.DTPicker DocDate 
      Height          =   375
      Left            =   4200
      TabIndex        =   25
      Top             =   120
      Visible         =   0   'False
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   208338945
      CurrentDate     =   42390
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Date "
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
      Left            =   10080
      TabIndex        =   26
      Top             =   120
      Visible         =   0   'False
      Width           =   615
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
      TabIndex        =   23
      Top             =   120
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
      TabIndex        =   22
      Top             =   -1440
      Visible         =   0   'False
      Width           =   1575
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
      TabIndex        =   21
      Top             =   -1920
      Visible         =   0   'False
      Width           =   1335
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
      TabIndex        =   20
      Top             =   -1440
      Visible         =   0   'False
      Width           =   1215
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
      TabIndex        =   19
      Top             =   -1920
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Party"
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
      TabIndex        =   18
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Purchase"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   240
      TabIndex        =   17
      Top             =   1080
      Width           =   1335
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Sales"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   5520
      Width           =   1335
   End
End
Attribute VB_Name = "FrmFUpdate"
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
    mSqlStr = mSqlStr + "     Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,  InTime ,     OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3    Into TempInOut    From INoutdetails Where ADate between   '" + Format(txtDate.Text, "dd-mmm-yyyy") + "'  and  '" + Format(txtDateto.Text, "dd-mmm-yyyy") + "'  Order by InTime"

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

Private Sub cmdExcelpurch_Click()
            Dim Excel As Excel.Application, WorkBook As WorkBook, wSheet As Worksheet, mFactor As Currency, mRow As Integer, mcol As Integer
On Error Resume Next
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

Private Sub CmdExcelSales_Click()
Dim Excel As Excel.Application, WorkBook As WorkBook, wSheet As Worksheet, mFactor As Currency, mRow As Integer, mcol As Integer
On Error Resume Next
    Set Excel = New Excel.Application
    Set WorkBook = Excel.Workbooks.Add
    Set wSheet = WorkBook.ActiveSheet
    With wSheet.Rows
        mRow = 1
        .Cells(3, 1) = GridSales.TextMatrix(1, 0)
        .Cells(4, 1) = GridSales.TextMatrix(1, 0)
        .Cells(5, 1) = GridSales.TextMatrix(1, 0)
        .Font.Name = GridSales.Font.Name
        .Font.Size = GridSales.Font.Size
        Dim n As Integer, i As Integer
        For i = 0 To GridSales.Rows - 1
            mcol = 0
            For n = GridSales.FixedCols To GridSales.Cols - 1
                .Cells(mRow, n) = GridSales.TextMatrix(i, n)
            Next
            mRow = mRow + 1
        Next
        wSheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True
    

End Sub

Private Sub cmdRefresh_Click()
    If Cmbparty.Text = "" Then
        MsgBox "Party not seleceted", vbOKOnly + vbInformation
        Cmbparty.SetFocus
        Exit Sub
    End If
    Dim rsstk As New ADODB.Recordset
    Dim mDate As String, mDateto As String
    Dim mYear As String, mMonth As String
    
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AttenTempNew'") <> "" Then
            Cnndatabase.Execute "Drop Table AttentempNew"
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AttenTempNew'") = "" Then
            Cnndatabase.Execute "CREATE TABLE [dbo].[AttenTempNew] (A varchar(50),  B varchar(50),C varchar(50),  SCRCODE varchar(100),D varchar(100),e varchar(50),f varchar(50)," _
            & " scrName varchar(254),h varchar(50), i varchar(50),  j varchar(50),  k varchar(50),  l varchar(50),     TYPE varchar(50),    QTY money, RATE money,   m varchar(50),   n varchar(50),   o varchar(50),   p varchar(50),   q  varchar(50),   DOCDATE datetime, ENTTIME datetime , r varchar(50),   s varchar(50)) "
    End If
    
    'a       ,b, c,      code ,          d, e          ,f ,   g                     ,h ,i, j,   k,   ,l ,s/p, qty   , rate       ,m, n,        , o         ,p    ,  q    ,  docdate           ,r                     s,    t
    'C = Type of Trade , D = Expiry Date , E = Option, f CEPE
    'F004              , F005            , F006
    
    Dim mPath As String
    mPath = txtExcelFile.Text
    mSqlStr = " bulk insert [dbo].[AttenTempNew] from '" + mPath + "' with (fieldterminator = ',', rowterminator = '\n') "
    
     'bulk insert [dbo].[AttenTemp] from 'E:\01.07.2016\TR01072016SEPL.TXT' with (fieldterminator = '|', rowterminator = '\n')
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = " Update AttenTempNew Set Rate =convert(decimal(20,4 ), Rate)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = " Alter Table AttenTempNew Add Amt Money "
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update AttenTempNew Set Amt =convert(decimal(20,4 ), Qty*Rate)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Alter Table AttenTempNew Add Brokrage Money"
    Cnndatabase.Execute mSqlStr
    
    Cnndatabase.Execute "update AttenTempNew set Type = case when type ='1' then 'B' else 'S' End "
    'Remove Brokrage as per discuss with mihir on 06122022
    
    
'    mSqlStr = "Update AttenTempNew Set Brokrage =convert(decimal(20,4 ), Rate*0.005/100) Where Type = 'B' "
'    Cnndatabase.Execute mSqlStr
'
'    mSqlStr = "Update AttenTempNew Set Brokrage =convert(decimal(20,4 ), Rate*0.005/100) Where Type = 'S' "
'    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update AttenTempNew Set Brokrage =0"
    Cnndatabase.Execute mSqlStr
    
    
'    mSqlStr = "Update AttenTempNew Set Brokrage = convert(decimal(20,4 ), 0.0050) Where Type = 'B' and scrcode  in (select scrcode from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'S'  And scrcode = AttenTempNew.scrcode)  And Qty in  (Select Qty from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'S'  And scrcode = AttenTempNew.scrcode)"
'    Cnndatabase.Execute mSqlStr
'
'    mSqlStr = "Update AttenTempNew Set Brokrage =convert(decimal(20,4 ), 0.0050) Where Type = 'S' and scrcode  in (select scrcode from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'B'  And scrcode = AttenTempNew.scrcode) And Qty in  (Select Qty from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'B'  And scrcode = AttenTempNew.scrcode)"
'    Cnndatabase.Execute mSqlStr
'
'    mSqlStr = "Update AttenTempNew Set Brokrage =convert(decimal(20,4 ), 0.0050) Where Type = 'S' and scrcode  in (select scrcode from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'B'  And scrcode = AttenTempNew.scrcode) And Qty in  (Select Qty from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'B'  And scrcode = AttenTempNew.scrcode)"
'    Cnndatabase.Execute mSqlStr
'
'    mSqlStr = "Update AttenTempNew Set Brokrage = convert(decimal(20,4 ), Rate*0.0004) Where Type = 'B' and scrcode  in (select scrcode from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'S'  And scrcode = AttenTempNew.scrcode)  And Qty not in  (Select Qty from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'S'  And scrcode = AttenTempNew.scrcode)"
'    Cnndatabase.Execute mSqlStr
'
'    mSqlStr = "Update AttenTempNew Set Brokrage = Brokrage + convert(decimal(20,4 ), 0.0050) Where Type = 'B' and scrcode  in (select scrcode from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'S'  And scrcode = AttenTempNew.scrcode)  And Qty not in  (Select Qty from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'S'  And scrcode = AttenTempNew.scrcode)"
'    Cnndatabase.Execute mSqlStr
'
'    mSqlStr = "Update AttenTempNew Set Brokrage =convert(decimal(20,4 ), Rate*0.0004) Where Type = 'S' and scrcode  in (select scrcode from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'B'  And scrcode = AttenTempNew.scrcode) And Qty not in  (Select Qty from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'B'  And scrcode = AttenTempNew.scrcode)"
'    Cnndatabase.Execute mSqlStr
'
'    mSqlStr = "Update AttenTempNew Set Brokrage =convert(decimal(20,4 ), 0.0050) Where Type = 'S' and scrcode  in (select scrcode from AttenTempNew a where docdate = AttenTempNew.docdate and type = 'B'  And scrcode = AttenTempNew.scrcode) "
'    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Alter Table AttenTempNew Add BrokrageRate Money"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update AttenTempNew Set BrokrageRate =convert(decimal(20,4 ), Rate+Brokrage) Where Type = 'B'  "
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update AttenTempNew Set BrokrageRate =convert(decimal(20,4 ), Rate-Brokrage) Where Type = 'S'"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Alter Table AttenTempNew Add BrokrageAmt Money"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update AttenTempNew Set BrokrageAmt =convert(decimal(10,2 ), Qty*BrokrageRate)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update AttenTempNew Set ScrCode = ltrim(rtrim(scrcode))+'CE' Where F='CE'"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update AttenTempNew Set ScrCode = ltrim(rtrim(scrcode))+'PE' Where F='PE'"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update AttenTempNew Set ScrCode = ltrim(rtrim(scrcode))+'FUT' Where F=''"
    Cnndatabase.Execute mSqlStr
    
    GridData.Clear
    GridData.Cols = 19
    GridSales.Clear
    GridSales.Cols = 19
    
    Dim mRs As New ADODB.Recordset
    mSqlStr = "Select * from AttenTempNew Where Type = 'B' Order By scrcode "
    mRs.Open mSqlStr, Cnndatabase, adOpenForwardOnly, adLockBatchOptimistic
    If mRs.EOF <> True Then
    Dim i As Integer
    i = 0
        GridData.TextMatrix(i, 1) = "Scr Code"
        GridData.TextMatrix(i, 2) = "Scr Name"
        GridData.TextMatrix(i, 3) = "Trade No"
        GridData.TextMatrix(i, 4) = "Rate "
        GridData.TextMatrix(i, 5) = "Qty "
        GridData.TextMatrix(i, 6) = "Type of Trade"
        GridData.TextMatrix(i, 7) = "Expiry Date"
        GridData.TextMatrix(i, 8) = "Time"
        GridData.TextMatrix(i, 9) = "Docdate"
        GridData.TextMatrix(i, 10) = "Comp Code"
        GridData.TextMatrix(i, 11) = "Type"
        GridData.TextMatrix(i, 12) = ""
        GridData.TextMatrix(i, 13) = "Option"
        GridData.TextMatrix(i, 14) = "Value (without Brokrage)"
        GridData.TextMatrix(i, 15) = "Brokrage"
        GridData.TextMatrix(i, 16) = "Net Rate"
        GridData.TextMatrix(i, 17) = "Value (with Brokrage)"
        GridData.TextMatrix(i, 18) = "CE/PE"
         
        i = 1
        Dim mIName As String, mTotalrate As Double, mtotqty As Double, mTotalval As Double, mNetrate As Double, mValueBR As Double
        Do While mRs.EOF <> True
            If mIName <> "" And mIName <> mRs!Scrcode Then
                
                GridData.TextMatrix(i, 4) = FormatNumber(mTotalrate, 4)
                GridData.TextMatrix(i, 5) = FormatNumber(mtotqty, 4)
                GridData.TextMatrix(i, 14) = FormatNumber(mTotalval, 4)
                GridData.TextMatrix(i, 16) = FormatNumber(mNetrate, 4)
                GridData.TextMatrix(i, 17) = FormatNumber(mValueBR, 2)
                GridData.TextMatrix(i, 1) = mIName
                GridData.TextMatrix(i, 9) = Format(GridData.TextMatrix(i - 1, 9), "DD-MMM-YYYY")
                GridData.Col = 1
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 9
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 4
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 5
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 14
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 16
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 17
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                
                mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0
                
                i = i + 1
                GridData.Rows = GridData.Rows + 1
                
                GridData.TextMatrix(i, 1) = mRs!Scrcode
                GridData.TextMatrix(i, 2) = mRs!ScrName
                GridData.TextMatrix(i, 3) = ""
                GridData.TextMatrix(i, 4) = FormatNumber(mRs!Rate, 4)
                GridData.TextMatrix(i, 5) = mRs!Qty
                GridData.TextMatrix(i, 6) = mRs!c
                GridData.TextMatrix(i, 7) = mRs!d
                GridData.TextMatrix(i, 8) = mRs!enttime
                GridData.TextMatrix(i, 9) = Format(mRs!DocDate, "DD-MMM-YYYY")
                GridData.TextMatrix(i, 10) = ""
                GridData.TextMatrix(i, 11) = mRs!Type
                GridData.TextMatrix(i, 12) = ""
                GridData.TextMatrix(i, 13) = mRs!e
                GridData.TextMatrix(i, 14) = FormatNumber(mRs!Amt, 4)
                GridData.TextMatrix(i, 15) = FormatNumber(mRs!brokrage, 4)
                GridData.TextMatrix(i, 16) = FormatNumber(mRs!Brokragerate, 4)
                GridData.TextMatrix(i, 17) = FormatNumber(mRs!brokrageamt, 2)
                GridData.TextMatrix(i, 18) = mRs!F
                mTotalrate = FormatNumber(mRs!Rate, 4): mtotqty = FormatNumber(mRs!Qty, 4): mTotalval = FormatNumber(mRs!Amt, 4): mNetrate = FormatNumber(mRs!Brokragerate, 4): mValueBR = FormatNumber(mRs!brokrageamt, 2)
                mIName = GridData.TextMatrix(i, 1)
            Else
                GridData.TextMatrix(i, 1) = mRs!Scrcode
                
                GridData.TextMatrix(i, 2) = mRs!ScrName
                GridData.TextMatrix(i, 3) = ""
                GridData.TextMatrix(i, 4) = FormatNumber(mRs!Rate, 4)
                GridData.TextMatrix(i, 5) = mRs!Qty
                GridData.TextMatrix(i, 6) = mRs!c
                GridData.TextMatrix(i, 7) = mRs!d
                GridData.TextMatrix(i, 8) = mRs!enttime
                GridData.TextMatrix(i, 9) = Format(mRs!DocDate, "DD-MMM-YYYY")
                GridData.TextMatrix(i, 10) = ""
                GridData.TextMatrix(i, 11) = mRs!Type
                GridData.TextMatrix(i, 12) = ""
                GridData.TextMatrix(i, 13) = mRs!e
                GridData.TextMatrix(i, 14) = FormatNumber(mRs!Amt, 4)
                GridData.TextMatrix(i, 15) = FormatNumber(mRs!brokrage, 4)
                GridData.TextMatrix(i, 16) = FormatNumber(mRs!Brokragerate, 4)
                GridData.TextMatrix(i, 17) = FormatNumber(mRs!brokrageamt, 2)
                GridData.TextMatrix(i, 18) = mRs!F
                mIName = GridData.TextMatrix(i, 1)
                mTotalrate = mTotalrate + FormatNumber(mRs!Rate, 4)
                mtotqty = mtotqty + FormatNumber(mRs!Qty, 4)
                mTotalval = mTotalval + FormatNumber(mRs!Amt, 4)
                mNetrate = mNetrate + FormatNumber(mRs!Brokragerate, 4)
                mValueBR = mValueBR + FormatNumber(mRs!brokrageamt, 2)
            End If
            i = i + 1
            GridData.Rows = GridData.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    GridData.ColWidth(0) = 0
    Dim n As Integer
    mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0: mIName = ""
   
    For n = 1 To GridData.Rows - 1
        GridData.Col = 4
        GridData.Row = n
        If GridData.CellBackColor = &HC0C0C0 Then
                mTotalrate = mTotalrate + FormatNumber(GridData.TextMatrix(n, 4), 4)
                mtotqty = mtotqty + FormatNumber(GridData.TextMatrix(n, 5), 4)
                mTotalval = mTotalval + FormatNumber(GridData.TextMatrix(n, 14), 4)
                mNetrate = mNetrate + FormatNumber(GridData.TextMatrix(n, 16), 4)
                mValueBR = mValueBR + FormatNumber(GridData.TextMatrix(n, 17), 2)
        End If
    Next
                GridData.TextMatrix(i, 1) = "TOTAL"
                GridData.TextMatrix(i, 4) = FormatNumber(mTotalrate, 4)
                GridData.TextMatrix(i, 5) = FormatNumber(mtotqty, 4)
                GridData.TextMatrix(i, 14) = FormatNumber(mTotalval, 4)
                GridData.TextMatrix(i, 16) = FormatNumber(mNetrate, 4)
                GridData.TextMatrix(i, 17) = FormatNumber(mValueBR, 2)
                GridData.Col = 1
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 9
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 4
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 5
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 14
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 16
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 17
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
    
   n = 0
   mSqlStr = "Select * from AttenTempNew Where Type = 'S' Order By ScrName "
   mRs.Open mSqlStr, Cnndatabase, adOpenForwardOnly, adLockBatchOptimistic
    
   GridSales.ColWidth(0) = 0
    
   'mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0: mIName = ""
   GridSales.Cols = 19
   'If GridSales.Rows >= 2 And GridSales.TextMatrix(1, 1) <> "" Then
     If mRs.EOF <> True Then
         i = 0
         GridSales.Cols = 19
         GridSales.TextMatrix(i, 1) = "Scr Code"
         GridSales.TextMatrix(i, 2) = "Scr Name"
         GridSales.TextMatrix(i, 3) = "Trade No"
         GridSales.TextMatrix(i, 4) = "Rate "
         GridSales.TextMatrix(i, 5) = "Qty "
         GridSales.TextMatrix(i, 6) = "Type of Trade"
         GridSales.TextMatrix(i, 7) = "Expiry"
         GridSales.TextMatrix(i, 8) = "Time"
         GridSales.TextMatrix(i, 9) = "Docdate"
         GridSales.TextMatrix(i, 10) = "Comp Code"
         GridSales.TextMatrix(i, 11) = "Type"
         GridSales.TextMatrix(i, 12) = ""
         GridSales.TextMatrix(i, 13) = "Option"
         GridSales.TextMatrix(i, 14) = "Value (without Brokrage)"
         GridSales.TextMatrix(i, 15) = "Brokrage"
         GridSales.TextMatrix(i, 16) = "Net Rate"
         GridSales.TextMatrix(i, 17) = "Value (with Brokrage)"
         GridSales.TextMatrix(i, 18) = "CE/PE"
     
     i = 1
     mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0: mIName = ""
    Do While mRs.EOF <> True
             If mIName <> "" And mIName <> mRs!Scrcode Then
                 
                 GridSales.TextMatrix(i, 4) = FormatNumber(mTotalrate, 4)
                 GridSales.TextMatrix(i, 5) = FormatNumber(mtotqty, 4)
                 GridSales.TextMatrix(i, 14) = FormatNumber(mTotalval, 4)
                 GridSales.TextMatrix(i, 16) = FormatNumber(mNetrate, 4)
                 GridSales.TextMatrix(i, 17) = FormatNumber(mValueBR, 2)
                 GridSales.TextMatrix(i, 1) = mIName
                 GridSales.TextMatrix(i, 9) = Format(GridSales.TextMatrix(i - 1, 9), "DD-MMM-YYYY")
                 GridSales.Col = 1
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 9
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 4
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 5
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 14
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 16
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 17
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 
                 mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0
                 
                 i = i + 1
                 GridSales.Rows = GridSales.Rows + 1
                 GridSales.TextMatrix(i, 1) = mRs!Scrcode
                 GridSales.TextMatrix(i, 2) = mRs!ScrName
                 GridSales.TextMatrix(i, 3) = ""
                 GridSales.TextMatrix(i, 4) = FormatNumber(mRs!Rate, 4)
                 GridSales.TextMatrix(i, 5) = mRs!Qty
                 GridSales.TextMatrix(i, 6) = mRs!c
                 GridSales.TextMatrix(i, 7) = mRs!d
                 GridSales.TextMatrix(i, 8) = mRs!enttime
                 GridSales.TextMatrix(i, 9) = Format(mRs!DocDate, "DD-MMM-YYYY")
                 GridSales.TextMatrix(i, 10) = ""
                 GridSales.TextMatrix(i, 11) = mRs!Type
                 GridSales.TextMatrix(i, 12) = ""
                 GridSales.TextMatrix(i, 13) = mRs!e
                 GridSales.TextMatrix(i, 14) = FormatNumber(mRs!Amt, 4)
                 GridSales.TextMatrix(i, 15) = FormatNumber(mRs!brokrage, 4)
                 GridSales.TextMatrix(i, 16) = FormatNumber(mRs!Brokragerate, 4)
                 GridSales.TextMatrix(i, 17) = FormatNumber(mRs!brokrageamt, 2)
                 GridSales.TextMatrix(i, 18) = mRs!F
                 mTotalrate = FormatNumber(mRs!Rate, 4): mtotqty = FormatNumber(mRs!Qty, 4): mTotalval = FormatNumber(mRs!Amt, 4): mNetrate = FormatNumber(mRs!Brokragerate, 4): mValueBR = FormatNumber(mRs!brokrageamt, 2)
                 mIName = mRs!Scrcode
             Else
                 GridSales.TextMatrix(i, 1) = mRs!Scrcode
                 GridSales.TextMatrix(i, 2) = mRs!ScrName
                 GridSales.TextMatrix(i, 3) = ""
                 GridSales.TextMatrix(i, 4) = FormatNumber(mRs!Rate, 4)
                 GridSales.TextMatrix(i, 5) = mRs!Qty
                 GridSales.TextMatrix(i, 6) = mRs!c
                 GridSales.TextMatrix(i, 7) = mRs!d
                 GridSales.TextMatrix(i, 8) = mRs!enttime
                 GridSales.TextMatrix(i, 9) = Format(mRs!DocDate, "DD-MMM-YYYY")
                 GridSales.TextMatrix(i, 10) = ""
                 GridSales.TextMatrix(i, 11) = mRs!Type
                 GridSales.TextMatrix(i, 12) = ""
                 GridSales.TextMatrix(i, 13) = mRs!e
                 GridSales.TextMatrix(i, 14) = FormatNumber(mRs!Amt, 4)
                 GridSales.TextMatrix(i, 15) = FormatNumber(mRs!brokrage, 4)
                 GridSales.TextMatrix(i, 16) = FormatNumber(mRs!Brokragerate, 4)
                 GridSales.TextMatrix(i, 17) = FormatNumber(mRs!brokrageamt, 2)
                 GridSales.TextMatrix(i, 18) = mRs!F
                 mIName = mRs!Scrcode
                 mTotalrate = mTotalrate + FormatNumber(mRs!Rate, 4)
                 mtotqty = mtotqty + FormatNumber(mRs!Qty, 4)
                 mTotalval = mTotalval + FormatNumber(mRs!Amt, 4)
                 mNetrate = mNetrate + FormatNumber(mRs!Brokragerate, 4)
                 mValueBR = mValueBR + FormatNumber(mRs!brokrageamt, 2)
             End If
             i = i + 1
             GridSales.Rows = GridSales.Rows + 1
             mRs.MoveNext
         Loop
     End If
     mRs.Close
    'End If
    
    GridSales.ColWidth(0) = 0
    
    mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0: mIName = ""
    GridSales.Cols = 19
    If GridSales.Rows >= 2 And GridSales.TextMatrix(1, 1) <> "" Then
    
    For n = 1 To GridSales.Rows - 1
        GridSales.Col = 4
        GridSales.Row = n
        If GridSales.CellBackColor = &HC0C0C0 Then
                mTotalrate = mTotalrate + FormatNumber(GridSales.TextMatrix(n, 4), 4)
                mtotqty = mtotqty + FormatNumber(GridSales.TextMatrix(n, 5), 4)
                mTotalval = mTotalval + FormatNumber(GridSales.TextMatrix(n, 14), 4)
                mNetrate = mNetrate + FormatNumber(GridSales.TextMatrix(n, 16), 4)
                mValueBR = mValueBR + FormatNumber(GridSales.TextMatrix(n, 17), 2)
        End If
    Next
                GridSales.TextMatrix(i, 1) = "TOTAL"
                GridSales.TextMatrix(i, 4) = FormatNumber(mTotalrate, 4)
                GridSales.TextMatrix(i, 5) = FormatNumber(mtotqty, 4)
                GridSales.TextMatrix(i, 14) = FormatNumber(mTotalval, 4)
                GridSales.TextMatrix(i, 16) = FormatNumber(mNetrate, 4)
                GridSales.TextMatrix(i, 17) = FormatNumber(mValueBR, 2)
                GridSales.Col = 1
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 9
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 4
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 5
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 14
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 16
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 17
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                
  End If
    For i = 1 To GridData.Cols - 1
        GridData.ColWidth(i) = 1300
    Next
    For i = 1 To GridSales.Cols - 1
        GridSales.ColWidth(i) = 1300
    Next

End Sub

Private Sub cmdSavePurch_Click()
    If Cmbparty.Text = "" Then
        MsgBox "Party not seleceted", vbOKOnly + vbInformation
        Cmbparty.SetFocus
        Exit Sub
    End If
    If GridData.Rows = 2 And GridData.TextMatrix(1, 1) = "" Then
        MsgBox "Nothing to save", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim i As Integer
    Dim mSrl As String
    Dim mPrefix As String, mpartycode As String
    Dim mDocDate As String, mSno As String
    mPrefix = GetPrefix(FindValue("Select distinct Docdate from AttentempNew"))
    mDocDate = Format(FindValue("Select distinct Docdate from AttentempNew"), "DD-MMM-YYYY")
    mpartycode = FindValue("select Code from Master where branch ='" + FrmPassWord.gBranch + "' And Name = '" + Cmbparty.Text + "'")
    mSno = ""
    Dim mType As String
    mType = "FOP"
    
    mSrl = FindValue("Select  Replace(space(6-len(isnull(max(srl),0)+1)),' ','0')+ cast(isnull(max(srl),0)+1 as varchar)  From Purchase Where Subtype ='RP' And Type ='" + mType + "' And Prefix = '" + mPrefix + "' And Branch ='" + FrmPassWord.gBranch + "'")
    
    Cnndatabase.BeginTrans
    Dim rsStock As New ADODB.Recordset, rsPurch As New ADODB.Recordset, rsLedger As New ADODB.Recordset, rsOutStanding As New ADODB.Recordset
    If FindValue("Select isnull(Srl,'') From Stock where branch ='" + FrmPassWord.gBranch + "' And Type = '" + mType + "' And Prefix = '" + mPrefix + "' And Docdate = '" + mDocDate + "' And Party = '" + mpartycode + "' and Process='NSE' ") = "" Then
        For i = 1 To GridData.Rows - 1
            GridData.Col = 4
            GridData.Row = i
            If GridData.CellBackColor <> &HC0C0C0 Then
                If GridData.TextMatrix(i, 1) <> "" Then
                    If FindValue("select isnull(Code,'') From Itemmaster where code = '" + Trim(GridData.TextMatrix(i, 1)) + "'") <> "" Then
                            OpenRsAdd rsStock, "Stock"
                            With rsStock
                                rsStock.AddNew
                                NullValueCheck rsStock
                                !Code = Trim(GridData.TextMatrix(i, 1))
                                
                                !BillDate = Format(GridData.TextMatrix(i, 9), "DD-MMM-YYYY")
                                !DocDate = Format(GridData.TextMatrix(i, 9), "DD-MMM-YYYY")
                                !Rate = FormatNumber(GridData.TextMatrix(i, 16), 4)
                                !Qty = FormatNumber(GridData.TextMatrix(i, 5), 4)
                                !Pending = FormatNumber(!Qty, 4)
                                !Amt = FormatNumber(GridData.TextMatrix(i, 17), 4)
                                !Authorise = "A00"
                                !Branch = FrmPassWord.gBranch
                                !CurrRate = 1
                                !CurrName = "INR"
                                !maintype = "PR"
                                !SubType = "RP"
                                !Type = mType
                                !Prefix = GetPrefix(Format(GridData.TextMatrix(i, 9), "DD-MMM-YYYY"))
                                !Newratelink = FormatNumber(GridData.TextMatrix(i, 15), 4)
                                !Notinstock = 0
                                !Party = mpartycode
                                !PerUnit = "Pcs"
                                !pQty = FormatNumber(!Qty, 4)
                                !RatePer = 1
                               mSno = GetSnoIncrease(mSno, 5)
                                !Sno = mSno
                                !Srl = mSrl
                                !Store = "100000"
                                !Unit = "Pcs"
                                !zQty = FormatNumber(!Qty, 4)
                                !Hwserial = "IN459"
                                !HwSerial2 = "IN459"
                                !TouchValue = Format(Now, "yyyymmddhhmm")
                                !Process = "NSE"
                                Dim mstore As String
                                If GridData.TextMatrix(i, 18) = "CE" Then
                                    mstore = FindValue("Select isnull(Code,'') From Stores Where Branch='" + FrmPassWord.gBranch + "' and Name ='CE'")
                                ElseIf GridData.TextMatrix(i, 18) = "PE" Then
                                    mstore = FindValue("Select isnull(Code,'') From Stores Where Branch='" + FrmPassWord.gBranch + "' and Name ='PE'")
                                Else
                                    mstore = FindValue("Select isnull(Code,'') From Stores Where Branch='" + FrmPassWord.gBranch + "' and Name ='FO'")
                                End If
                                !Store = mstore
                                .Update
                                .Close
                            End With
                            
                            OpenRsAdd rsStock, "Addon@D"
                            With rsStock
                                rsStock.AddNew
                                NullValueCheck rsStock
                                !Code = Trim(GridData.TextMatrix(i, 1))
                                !DocDate = Format(GridData.TextMatrix(i, 9), "DD-MMM-YYYY")
                                !Prefix = GetPrefix(Format(GridData.TextMatrix(i, 9), "DD-MMM-YYYY"))
                                !Authorise = "A00"
                                !Branch = FrmPassWord.gBranch
                                !Type = mType
                                !Sno = mSno
                                !Srl = mSrl
                                !Hwserial = "IN459"
                                !HwSerial2 = "IN459"
                                !TouchValue = Format(Now, "yyyymmddhhmm")
                                !Authids = FrmPassWord.gUser
                                !CheckedAddons = ""
                                !EnteredBy = FrmPassWord.gUser
                                !F001 = ""
                                !F002 = ""
                                !f003 = ""
                                !F004 = GridData.TextMatrix(i, 6)
                                !F005 = GridData.TextMatrix(i, 7)
                                !F006 = GridData.TextMatrix(i, 13)
                                !F007 = GridData.TextMatrix(i, 18)
                                .Update
                                .Close
                            End With
                    End If
                End If
            End If
        Next
    End If
    
    OpenRsView rsStock, "Stock", "Branch ='" + FrmPassWord.gBranch + "' And Type= '" + mType + "' And Prefix ='" + mPrefix + "' And Srl = '" + mSrl + "'", "Branch,Prefix,SubType,Type,Srl,Docdate,Sum(Qty) as Qty,Sum(Amt) as Value", "", "", "Branch,Prefix,SubType,Type,Srl,Docdate"
    If rsStock.EOF <> True Then
        Do While rsStock.EOF <> True
              OpenRsAdd rsPurch, "Purchase"
                    With rsPurch
                        rsPurch.AddNew
                        NullValueCheck rsPurch
                         !Branch = rsStock!Branch
                         !Srl = rsStock!Srl
                         !Prefix = rsStock!Prefix
                         !Type = rsStock!Type
                         !CurrRate = 1
                         !CurrName = "INR"
                         !maintype = "PR"
                         !SubType = "RP"
                         !DocDate = Format(rsStock!DocDate, "DD-MMM-YYYY")
                         !BillDate = !DocDate
                         !Qty = FormatNumber(rsStock!Qty, 4)
                         !Amt1 = FormatNumber(rsStock!Value, 4)
                         !Amt = FormatNumber(rsStock!Value, 4)
                         !Code = mpartycode
                         !Authorise = "A00"
                         !Hwserial = "IN459"
                         !HwSerial2 = "IN459"
                         !TouchValue = Format(Now, "yyyymmddhhmm")
                        .Update
                        .Close
                    End With
              
                OpenRsAdd rsOutStanding, "Outstanding", ""
                With rsOutStanding
                    .AddNew
                    NullValueCheck rsOutStanding
                    !maintype = "PR"
                    !SubType = "RP"
                    !Type = rsStock!Type
                    !Srl = rsStock!Srl
                    !Prefix = rsStock!Prefix
                    !Sno = "00001"
                    !aType = rsStock!Type
                    !aSerial = rsStock!Srl
                    !aPrefix = rsStock!Prefix
                    !aSno = "00001"
                    !Flag = "C"
                    !DocDate = rsStock!DocDate
                    !Amount = rsStock!Value
                    !Pending = rsStock!Value
                    !Branch = FrmPassWord.gBranch
                    !Code = mpartycode
                    !Authids = "SUPER"
                    !Broker = "100000"
                    !CurrName = "INR"
                    !CurrRate = 1
                    !ChlnDate = !DocDate
                    !Authorise = "A00"
                    !Hwserial = "IN459"
                    !HwSerial2 = "IN459"
                    .Update
                    .Close
                End With
               
              
              
              Dim mAltCode As String
              mAltCode = FindValue("Select isnull(Constant,'') From DocTypes Where Branch = '" + FrmPassWord.gBranch + "' And Code =  '" + mType + "'")
              
              If mAltCode = "" Then mAltCode = "006101002"
                        
                        
              Dim n As Integer
              For n = 0 To 1
                    OpenRsAdd rsPurch, "Ledger"
                    With rsPurch
                        rsPurch.AddNew
                        NullValueCheck rsPurch
                         !Branch = rsStock!Branch
                         !Srl = rsStock!Srl
                         !Prefix = rsStock!Prefix
                         !Type = rsStock!Type
                         !CurrRate = 1
                         !CurrName = "INR"
                         !maintype = "PR"
                         !SubType = "RP"
                         !DocDate = Format(rsStock!DocDate, "DD-MMM-YYYY")
                         If n = 0 Then
                            !Code = mpartycode
                            !AltCode = mAltCode
                            !Credit = rsStock!Value
                            !Debit = 0
                            !Sno = "00001"
                         Else
                            !Code = mAltCode
                            !AltCode = mpartycode
                            !Debit = rsStock!Value
                            !Credit = 0
                            !Sno = "00002"
                         End If
                         !Authorise = "A00"
                         !Hwserial = "IN459"
                         !HwSerial2 = "IN459"
                         .Update
                         .Close
                    End With
              Next
             'rsPurch.Close
                  
            rsStock.MoveNext
        Loop
    End If
    rsStock.Close
    'rsPurch.Close
   Cnndatabase.CommitTrans
    GridData.Clear
    GridData.Rows = 2
    MsgBox "Updated Successfully", vbOKOnly + vbInformation
End Sub

Private Sub CmdSaveSales_Click()
    If Cmbparty.Text = "" Then
        MsgBox "Party not seleceted", vbOKOnly + vbInformation
        Cmbparty.SetFocus
        Exit Sub
    End If
    If GridSales.Rows = 2 And GridSales.TextMatrix(1, 1) = "" Then
        MsgBox "Nothing to save", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim i As Integer
    Dim mSrl As String
    Dim mPrefix As String, mpartycode As String
    Dim mDocDate As String, mSno As String
    mPrefix = GetPrefix(FindValue("Select distinct Docdate from AttentempNew"))
    mDocDate = Format(FindValue("Select distinct Docdate from AttentempNew"), "DD-MMM-YYYY")
    mpartycode = FindValue("Select Code from Master where branch ='" + FrmPassWord.gBranch + "' And Name = '" + Cmbparty.Text + "'")
    mSno = ""
    Dim mType As String
    
    mType = "FOS"
    
    mSrl = FindValue("Select  Replace(space(6-len(isnull(max(srl),0)+1)),' ','0')+ cast(isnull(max(srl),0)+1 as varchar)  From Sales Where Subtype ='RS' And Type = '" + mType + "' And Prefix = '" + mPrefix + "' And Branch ='" + FrmPassWord.gBranch + "'")
    Cnndatabase.BeginTrans
    Dim rsStock As New ADODB.Recordset, rsPurch As New ADODB.Recordset, rsLedger As New ADODB.Recordset, rsOutStanding As New ADODB.Recordset
    If FindValue("Select isnull(Srl,'') From Stock where branch ='" + FrmPassWord.gBranch + "' And Type =  '" + mType + "' And Prefix = '" + mPrefix + "' And Docdate = '" + mDocDate + "' And Party = '" + mpartycode + "' and Process = 'NSE' ") = "" Then
        For i = 1 To GridSales.Rows - 1
            GridSales.Col = 4
            GridSales.Row = i
            If GridSales.CellBackColor <> &HC0C0C0 Then
                If GridSales.TextMatrix(i, 1) <> "" Then
                    If FindValue("select isnull(Code,'') From Itemmaster where code = '" + GridSales.TextMatrix(i, 1) + "'") <> "" Then
                            OpenRsAdd rsStock, "Stock"
                            With rsStock
                                rsStock.AddNew
                                NullValueCheck rsStock
                                !Code = Trim(GridSales.TextMatrix(i, 1))
                                !BillDate = Format(GridSales.TextMatrix(i, 9), "DD-MMM-YYYY")
                                !DocDate = Format(GridSales.TextMatrix(i, 9), "DD-MMM-YYYY")
                                !Rate = FormatNumber(GridSales.TextMatrix(i, 16), 4)
                                !Qty = FormatNumber(GridSales.TextMatrix(i, 5), 4) * -1
                                !Pending = FormatNumber(!Qty, 4)
                                !Amt = FormatNumber(GridSales.TextMatrix(i, 17), 4) * -1
                                !Authorise = "A00"
                                !Branch = FrmPassWord.gBranch
                                !CurrRate = 1
                                !CurrName = "INR"
                                !maintype = "SL"
                                !SubType = "RS"
                                !Type = mType
                                !Prefix = GetPrefix(Format(GridSales.TextMatrix(i, 9), "DD-MMM-YYYY"))
                                !Newratelink = FormatNumber(GridSales.TextMatrix(i, 15), 4)
                                !Notinstock = 0
                                !Party = mpartycode
                                !PerUnit = "Pcs"
                                !pQty = FormatNumber(!Qty, 4) * -1
                                !RatePer = 1
                                mSno = GetSnoIncrease(mSno, 5)
                                !Sno = mSno
                                !Srl = mSrl
                                !Store = "100000"
                                !Unit = "Pcs"
                                !zQty = FormatNumber(!pQty, 4)
                                !Hwserial = "IN459"
                                !HwSerial2 = "IN459"
                                !TouchValue = Format(Now, "yyyymmddhhmm")
                                !Process = "NSE"
                                Dim mstore As String
                                mstore = FindValue("Select isnull(Code,'') From Stores Where Branch='" + FrmPassWord.gBranch + "' and Name ='FO'")
                                !Store = mstore
                                .Update
                                .Close
                            End With
                            
                             OpenRsAdd rsStock, "Addon@D"
                            With rsStock
                                rsStock.AddNew
                                NullValueCheck rsStock
                                !Code = Trim(GridSales.TextMatrix(i, 1))
                                !DocDate = Format(GridSales.TextMatrix(i, 9), "DD-MMM-YYYY")
                                !Prefix = GetPrefix(Format(GridSales.TextMatrix(i, 9), "DD-MMM-YYYY"))
                                !Authorise = "A00"
                                !Branch = FrmPassWord.gBranch
                                !Type = mType
                                !Sno = mSno
                                !Srl = mSrl
                                !Hwserial = "IN459"
                                !HwSerial2 = "IN459"
                                !TouchValue = Format(Now, "yyyymmddhhmm")
                                !Authids = FrmPassWord.gUser
                                !CheckedAddons = ""
                                !EnteredBy = FrmPassWord.gUser
                                !F001 = ""
                                !F002 = ""
                                !f003 = ""
                                !F004 = GridSales.TextMatrix(i, 6)
                                !F005 = GridSales.TextMatrix(i, 7)
                                !F006 = GridSales.TextMatrix(i, 13)
                                !F007 = GridSales.TextMatrix(i, 18)
                                .Update
                                .Close
                            End With
                    End If
                End If
            End If
        Next
    End If
    
    OpenRsView rsStock, "Stock", "Branch ='" + FrmPassWord.gBranch + "' And Type= '" + mType + "' And Prefix ='" + mPrefix + "' And Srl = '" + mSrl + "'", "Branch,Prefix,SubType,Type,Srl,Docdate,Sum(abs(Qty)) as Qty,Sum(abs(Amt)) as Value", "", "", " Branch,Prefix,SubType,Type,Srl,Docdate "
    If rsStock.EOF <> True Then
        Do While rsStock.EOF <> True
              OpenRsAdd rsPurch, "Sales"
                    With rsPurch
                        rsPurch.AddNew
                        NullValueCheck rsPurch
                         !Branch = rsStock!Branch
                         !Srl = rsStock!Srl
                         !Prefix = rsStock!Prefix
                         !Type = rsStock!Type
                         !CurrRate = 1
                         !CurrName = "INR"
                         !maintype = "SL"
                         !SubType = "RS"
                         !DocDate = Format(rsStock!DocDate, "DD-MMM-YYYY")
                        ' !BillDate = !DocDate
                         !Qty = FormatNumber(rsStock!Qty, 4) * -1
                         !Amt1 = FormatNumber(rsStock!Value, 4)
                         !Amt = FormatNumber(rsStock!Value, 4)
                         !Code = mpartycode
                         !Authorise = "A00"
                         !Hwserial = "IN459"
                         !HwSerial2 = "IN459"
                         !TouchValue = Format(Now, "yyyymmddhhmm")
                        .Update
                        .Close
                    End With
                    
                OpenRsAdd rsOutStanding, "Outstanding", ""
                With rsOutStanding
                    .AddNew
                    NullValueCheck rsOutStanding
                    !maintype = "SL"
                    !SubType = "RS"
                    !Type = rsStock!Type
                    !Srl = rsStock!Srl
                    !Prefix = rsStock!Prefix
                    !Sno = "00001"
                    !aType = rsStock!Type
                    !aSerial = rsStock!Srl
                    !aPrefix = rsStock!Prefix
                    !aSno = "00001"
                    !Flag = "D"
                    !DocDate = rsStock!DocDate
                    !Amount = rsStock!Value
                    !Pending = rsStock!Value
                    !Branch = FrmPassWord.gBranch
                    !Code = mpartycode
                    !Authids = "SUPER"
                    !Broker = "100000"
                    !CurrName = "INR"
                    !CurrRate = 1
                    !ChlnDate = !DocDate
                    !Authorise = "A00"
                    !Hwserial = "IN459"
                    !HwSerial2 = "IN459"
                    .Update
                    .Close
                End With
               
              Dim mAltCode As String
              mAltCode = FindValue("Select isnull(Constant,'') From DocTypes Where Branch = '" + FrmPassWord.gBranch + "' And Code =  '" + mType + "'")
              
              If mAltCode = "" Then mAltCode = "006101035"
                        
              Dim n As Integer
              For n = 0 To 1
                    OpenRsAdd rsPurch, "Ledger"
                    With rsPurch
                        rsPurch.AddNew
                        NullValueCheck rsPurch
                         !Branch = rsStock!Branch
                         !Srl = rsStock!Srl
                         !Prefix = rsStock!Prefix
                         !Type = rsStock!Type
                         !CurrRate = 1
                         !CurrName = "INR"
                         !maintype = "SL"
                         !SubType = "RS"
                         !DocDate = Format(rsStock!DocDate, "DD-MMM-YYYY")
                         If n = 0 Then
                            !Code = mpartycode
                            !AltCode = mAltCode
                            !Credit = 0
                            !Debit = rsStock!Value
                            !Sno = "00001"
                         Else
                            !Code = mAltCode
                            !AltCode = mpartycode
                            !Debit = 0
                            !Credit = rsStock!Value
                            !Sno = "00002"
                         End If
                         !Authorise = "A00"
                         !Hwserial = "IN459"
                         !HwSerial2 = "IN459"
                         .Update
                         .Close
                    End With
              Next
            rsStock.MoveNext
        Loop
    End If
    rsStock.Close
    Cnndatabase.CommitTrans
    GridSales.Clear
    GridSales.Rows = 2
    
    MsgBox "Updated Successfully", vbOKOnly + vbInformation
End Sub

Private Sub CmdUpdate_Click()
    If Cmbparty.Text = "" Then
        MsgBox "Party not seleceted", vbOKOnly + vbInformation
        Cmbparty.SetFocus
        Exit Sub
    End If
    Dim rsstk As New ADODB.Recordset
    Dim mDate As String, mDateto As String
    Dim mYear As String, mMonth As String
    
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AttenTemp123'") <> "" Then
            Cnndatabase.Execute "Drop Table Attentemp123"
    End If
    
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'AttenTemp123'") = "" Then
            Cnndatabase.Execute "CREATE TABLE [dbo].[AttenTemp123] (NSE varchar(10),NSEEQ varchar(100),ScrCode varchar(100),EQ varchar(10),Tr Varchar(10),tr1 varchar(10),tr2 varchar(10),margin varchar(15),type varchar(10),RL varchar(10),Qty Money,Rate Money,C varchar(10),D varchar(10),E varchar(10),f varchar(10),CompCode varchar(10)) "
    End If
    
    
    Dim mPath As String
    mPath = txtExcelFile.Text
    mSqlStr = " bulk insert [dbo].[attentemp123] from '" + mPath + "' with (fieldterminator = ',', rowterminator = '\n') "
     'bulk insert [dbo].[attentemp123] from 'E:\01.07.2016\TR01072016SEPL.TXT' with (fieldterminator = '|', rowterminator = '\n')
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = " Update attentemp123 Set Rate =convert(decimal(20,4 ), Rate)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = " Alter Table attentemp123 Add Amt Money "
    Cnndatabase.Execute mSqlStr
    mSqlStr = "Update attentemp123 Set Amt =convert(decimal(20,4 ), Qty*Rate)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = " Alter Table attentemp123 Add Docdate datetime "
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Alter Table attentemp123 Add Brokrage Money"
    Cnndatabase.Execute mSqlStr
    
    Cnndatabase.Execute "Update attentemp123 set docdate = '" + Format(DocDate.Value, "DD-MMM-YYYY") + "'"
    
    mSqlStr = "Update attentemp123 Set Brokrage =convert(decimal(20,4 ), Rate*0.0004) Where left(Type,1) = 'B' and scrcode not in (select scrcode from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'S' And scrcode = attentemp123.scrcode)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set Brokrage =convert(decimal(20,4 ), Rate*0.0004) Where left(Type,1) = 'S' and scrcode not in (select scrcode from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'B'  And scrcode = attentemp123.scrcode)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set Brokrage = convert(decimal(20,4 ), 0.0050) Where left(Type,1) = 'B' and scrcode  in (select scrcode from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'S'  And scrcode = attentemp123.scrcode)  And Qty in  (Select Qty from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'S'  And scrcode = attentemp123.scrcode)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set Brokrage =convert(decimal(20,4 ), 0.0050) Where left(Type,1) = 'S' and scrcode  in (select scrcode from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'B'  And scrcode = attentemp123.scrcode) And Qty in  (Select Qty from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'B'  And scrcode = attentemp123.scrcode)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set Brokrage =convert(decimal(20,4 ), 0.0050) Where left(Type,1) = 'S' and scrcode  in (select scrcode from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'B'  And scrcode = attentemp123.scrcode) And Qty in  (Select Qty from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'B'  And scrcode = attentemp123.scrcode)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set Brokrage = convert(decimal(20,4 ), Rate*0.0004) Where left(Type,1) = 'B' and scrcode  in (select scrcode from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'S'  And scrcode = attentemp123.scrcode)  And Qty not in  (Select Qty from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'S'  And scrcode = attentemp123.scrcode)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set Brokrage = Brokrage + convert(decimal(20,4 ), 0.0050) Where left(Type,1) = 'B' and scrcode  in (select scrcode from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'S'  And scrcode = attentemp123.scrcode)  And Qty not in  (Select Qty from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'S'  And scrcode = attentemp123.scrcode)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set Brokrage =convert(decimal(20,4 ), Rate*0.0004) Where left(Type,1) = 'S' and scrcode  in (select scrcode from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'B'  And scrcode = attentemp123.scrcode) And Qty not in  (Select Qty from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'B'  And scrcode = attentemp123.scrcode)"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set Brokrage =convert(decimal(20,4 ), 0.0050) Where left(Type,1) = 'S' and scrcode  in (select scrcode from attentemp123 a where docdate = attentemp123.docdate and left(Type,1) = 'B'  And scrcode = attentemp123.scrcode) "
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Alter Table attentemp123 Add BrokrageRate Money"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set BrokrageRate =convert(decimal(20,4 ), Rate+Brokrage) Where left(Type,1) = 'B'  "
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set BrokrageRate =convert(decimal(20,4 ), Rate-Brokrage) Where left(Type,1) = 'S'"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Alter Table attentemp123 Add BrokrageAmt Money"
    Cnndatabase.Execute mSqlStr
    
    mSqlStr = "Update attentemp123 Set BrokrageAmt =convert(decimal(10,2 ), Qty*BrokrageRate)"
    Cnndatabase.Execute mSqlStr
    
    GridData.Clear
    GridData.Cols = 19
    GridSales.Clear
    GridSales.Cols = 19
    
    Dim mRs As New ADODB.Recordset
    mSqlStr = "Select * from attentemp123 Where left(Type,1) = 'B' Order By ScrCode "
    mRs.Open mSqlStr, Cnndatabase, adOpenForwardOnly, adLockBatchOptimistic
    If mRs.EOF <> True Then
    Dim i As Integer
    i = 0
        GridData.TextMatrix(i, 1) = "Scr Code"
        GridData.TextMatrix(i, 2) = "Scr Name"
        GridData.TextMatrix(i, 3) = "Trade No"
        GridData.TextMatrix(i, 4) = "Rate "
        GridData.TextMatrix(i, 5) = "Qty "
        GridData.TextMatrix(i, 6) = ""
        GridData.TextMatrix(i, 7) = ""
        GridData.TextMatrix(i, 8) = "Time"
        GridData.TextMatrix(i, 9) = "Docdate"
        GridData.TextMatrix(i, 10) = "Comp Code"
        GridData.TextMatrix(i, 11) = "Type"
        GridData.TextMatrix(i, 12) = ""
        GridData.TextMatrix(i, 13) = "Order No"
        GridData.TextMatrix(i, 14) = "Value (without Brokrage)"
        GridData.TextMatrix(i, 15) = "Brokrage"
        GridData.TextMatrix(i, 16) = "Net Rate"
        GridData.TextMatrix(i, 17) = "Value (with Brokrage)"
        GridData.TextMatrix(i, 18) = ""
        
        i = 1
        Dim mIName As String, mTotalrate As Double, mtotqty As Double, mTotalval As Double, mNetrate As Double, mValueBR As Double
        Do While mRs.EOF <> True
            If mIName <> "" And mIName <> mRs!Scrcode Then
                
                GridData.TextMatrix(i, 4) = FormatNumber(mTotalrate, 4)
                GridData.TextMatrix(i, 5) = FormatNumber(mtotqty, 4)
                GridData.TextMatrix(i, 14) = FormatNumber(mTotalval, 4)
                GridData.TextMatrix(i, 16) = FormatNumber(mNetrate, 4)
                GridData.TextMatrix(i, 17) = FormatNumber(mValueBR, 2)
                GridData.TextMatrix(i, 1) = mIName
                GridData.TextMatrix(i, 9) = Format(GridData.TextMatrix(i - 1, 9), "DD-MMM-YYYY")
                GridData.Col = 1
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 9
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 4
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 5
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 14
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 16
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 17
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                
                mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0
                
                i = i + 1
                GridData.Rows = GridData.Rows + 1
                GridData.TextMatrix(i, 1) = mRs!Scrcode
                GridData.TextMatrix(i, 2) = mRs!Scrcode
                GridData.TextMatrix(i, 3) = ""
                GridData.TextMatrix(i, 4) = FormatNumber(mRs!Rate, 4)
                GridData.TextMatrix(i, 5) = mRs!Qty
                GridData.TextMatrix(i, 6) = mRs!c
                GridData.TextMatrix(i, 7) = mRs!d
                GridData.TextMatrix(i, 8) = ""
                GridData.TextMatrix(i, 9) = Format(mRs!DocDate, "DD-MMM-YYYY")
                GridData.TextMatrix(i, 10) = mRs!Compcode
                GridData.TextMatrix(i, 11) = Left(mRs!Type, 1)
                GridData.TextMatrix(i, 12) = ""
                GridData.TextMatrix(i, 13) = mRs!e
                GridData.TextMatrix(i, 14) = FormatNumber(mRs!Amt, 4)
                GridData.TextMatrix(i, 15) = FormatNumber(mRs!brokrage, 4)
                GridData.TextMatrix(i, 16) = FormatNumber(mRs!Brokragerate, 4)
                GridData.TextMatrix(i, 17) = FormatNumber(mRs!brokrageamt, 2)
                mTotalrate = FormatNumber(mRs!Rate, 4): mtotqty = FormatNumber(mRs!Qty, 4): mTotalval = FormatNumber(mRs!Amt, 4): mNetrate = FormatNumber(mRs!Brokragerate, 4): mValueBR = FormatNumber(mRs!brokrageamt, 2)
                mIName = mRs!Scrcode
            Else
                GridData.TextMatrix(i, 1) = mRs!Scrcode
                GridData.TextMatrix(i, 2) = mRs!Scrcode
                GridData.TextMatrix(i, 3) = ""
                GridData.TextMatrix(i, 4) = FormatNumber(mRs!Rate, 4)
                GridData.TextMatrix(i, 5) = mRs!Qty
                GridData.TextMatrix(i, 6) = mRs!c
                GridData.TextMatrix(i, 7) = ""
                GridData.TextMatrix(i, 8) = ""
                GridData.TextMatrix(i, 9) = Format(mRs!DocDate, "DD-MMM-YYYY")
                GridData.TextMatrix(i, 10) = mRs!Compcode
                GridData.TextMatrix(i, 11) = Left(mRs!Type, 1)
                GridData.TextMatrix(i, 12) = ""
                GridData.TextMatrix(i, 13) = ""
                GridData.TextMatrix(i, 14) = FormatNumber(mRs!Amt, 4)
                GridData.TextMatrix(i, 15) = FormatNumber(mRs!brokrage, 4)
                GridData.TextMatrix(i, 16) = FormatNumber(mRs!Brokragerate, 4)
                GridData.TextMatrix(i, 17) = FormatNumber(mRs!brokrageamt, 2)
                mIName = mRs!Scrcode
                mTotalrate = mTotalrate + FormatNumber(mRs!Rate, 4)
                mtotqty = mtotqty + FormatNumber(mRs!Qty, 4)
                mTotalval = mTotalval + FormatNumber(mRs!Amt, 4)
                mNetrate = mNetrate + FormatNumber(mRs!Brokragerate, 4)
                mValueBR = mValueBR + FormatNumber(mRs!brokrageamt, 2)
            End If
            i = i + 1
            GridData.Rows = GridData.Rows + 1
            mRs.MoveNext
        Loop
    End If
    mRs.Close
    
    GridData.ColWidth(0) = 0
    Dim n As Integer
    mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0: mIName = ""
   
    For n = 1 To GridData.Rows - 1
        GridData.Col = 4
        GridData.Row = n
        If GridData.CellBackColor = &HC0C0C0 Then
                mTotalrate = mTotalrate + FormatNumber(GridData.TextMatrix(n, 4), 4)
                mtotqty = mtotqty + FormatNumber(GridData.TextMatrix(n, 5), 4)
                mTotalval = mTotalval + FormatNumber(GridData.TextMatrix(n, 14), 4)
                mNetrate = mNetrate + FormatNumber(GridData.TextMatrix(n, 16), 4)
                mValueBR = mValueBR + FormatNumber(GridData.TextMatrix(n, 17), 2)
        End If
    Next
                GridData.TextMatrix(i, 1) = "TOTAL"
                GridData.TextMatrix(i, 4) = FormatNumber(mTotalrate, 4)
                GridData.TextMatrix(i, 5) = FormatNumber(mtotqty, 4)
                GridData.TextMatrix(i, 14) = FormatNumber(mTotalval, 4)
                GridData.TextMatrix(i, 16) = FormatNumber(mNetrate, 4)
                GridData.TextMatrix(i, 17) = FormatNumber(mValueBR, 2)
                GridData.Col = 1
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 9
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 4
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 5
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 14
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 16
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
                GridData.Col = 17
                GridData.Row = i
                GridData.CellBackColor = &HC0C0C0
                GridData.CellFontBold = True
    
    
    n = 0
    mSqlStr = "Select * from attentemp123 Where Left(type,1) = 'S' Order By scrcode "
    mRs.Open mSqlStr, Cnndatabase, adOpenDynamic, adLockBatchOptimistic
    
    GridSales.ColWidth(0) = 0
    
   ' mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0: mIName = ""
    GridSales.Cols = 19
    'If GridSales.Rows >= 2 And GridSales.TextMatrix(1, 1) <> "" Then
     If mRs.EOF <> True Then
         i = 0
         GridSales.Cols = 19
         
         GridSales.TextMatrix(i, 1) = "Scr Code"
         GridSales.TextMatrix(i, 2) = "Scr Name"
         GridSales.TextMatrix(i, 3) = "Trade No"
         GridSales.TextMatrix(i, 4) = "Rate "
         GridSales.TextMatrix(i, 5) = "Qty "
         GridSales.TextMatrix(i, 6) = ""
         GridSales.TextMatrix(i, 7) = ""
         GridSales.TextMatrix(i, 8) = "Time"
         GridSales.TextMatrix(i, 9) = "Docdate"
         GridSales.TextMatrix(i, 10) = "Comp Code"
         GridSales.TextMatrix(i, 11) = "Type"
         GridSales.TextMatrix(i, 12) = ""
         GridSales.TextMatrix(i, 13) = "Order No"
         GridSales.TextMatrix(i, 14) = "Value (without Brokrage)"
         GridSales.TextMatrix(i, 15) = "Brokrage"
         GridSales.TextMatrix(i, 16) = "Net Rate"
         GridSales.TextMatrix(i, 17) = "Value (with Brokrage)"
         GridSales.TextMatrix(i, 18) = ""
     i = 1
     mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0: mIName = ""
    Do While mRs.EOF <> True
             If mIName <> "" And mIName <> mRs!Scrcode Then
                 
                 GridSales.TextMatrix(i, 4) = FormatNumber(mTotalrate, 4)
                 GridSales.TextMatrix(i, 5) = FormatNumber(mtotqty, 4)
                 GridSales.TextMatrix(i, 14) = FormatNumber(mTotalval, 4)
                 GridSales.TextMatrix(i, 16) = FormatNumber(mNetrate, 4)
                 GridSales.TextMatrix(i, 17) = FormatNumber(mValueBR, 2)
                 GridSales.TextMatrix(i, 1) = mIName
                 GridSales.TextMatrix(i, 9) = Format(GridSales.TextMatrix(i - 1, 9), "DD-MMM-YYYY")
                 GridSales.Col = 1
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 9
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 4
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 5
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 14
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 16
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 GridSales.Col = 17
                 GridSales.Row = i
                 GridSales.CellBackColor = &HC0C0C0
                 GridSales.CellFontBold = True
                 
                 mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0
                 
                 i = i + 1
                 GridSales.Rows = GridSales.Rows + 1
                 GridSales.TextMatrix(i, 1) = mRs!Scrcode
                 GridSales.TextMatrix(i, 2) = mRs!Scrcode
                 GridSales.TextMatrix(i, 3) = ""
                 GridSales.TextMatrix(i, 4) = FormatNumber(mRs!Rate, 4)
                 GridSales.TextMatrix(i, 5) = mRs!Qty
                 GridSales.TextMatrix(i, 6) = mRs!c
                 GridSales.TextMatrix(i, 7) = mRs!d
                 GridSales.TextMatrix(i, 8) = ""
                 GridSales.TextMatrix(i, 9) = Format(mRs!DocDate, "DD-MMM-YYYY")
                 GridSales.TextMatrix(i, 10) = mRs!Compcode
                 GridSales.TextMatrix(i, 11) = Left(mRs!Type, 1)
                 GridSales.TextMatrix(i, 12) = ""
                 GridSales.TextMatrix(i, 13) = ""
                 GridSales.TextMatrix(i, 14) = FormatNumber(mRs!Amt, 4)
                 GridSales.TextMatrix(i, 15) = FormatNumber(mRs!brokrage, 4)
                 GridSales.TextMatrix(i, 16) = FormatNumber(mRs!Brokragerate, 4)
                 GridSales.TextMatrix(i, 17) = FormatNumber(mRs!brokrageamt, 2)
                 mTotalrate = FormatNumber(mRs!Rate, 4): mtotqty = FormatNumber(mRs!Qty, 4): mTotalval = FormatNumber(mRs!Amt, 4): mNetrate = FormatNumber(mRs!Brokragerate, 4): mValueBR = FormatNumber(mRs!brokrageamt, 2)
                 mIName = mRs!Scrcode
             Else
                 GridSales.TextMatrix(i, 1) = mRs!Scrcode
                 GridSales.TextMatrix(i, 2) = mRs!Scrcode
                 GridSales.TextMatrix(i, 3) = ""
                 GridSales.TextMatrix(i, 4) = FormatNumber(mRs!Rate, 4)
                 GridSales.TextMatrix(i, 5) = mRs!Qty
                 GridSales.TextMatrix(i, 6) = mRs!c
                 GridSales.TextMatrix(i, 7) = ""
                 GridSales.TextMatrix(i, 8) = ""
                 GridSales.TextMatrix(i, 9) = Format(mRs!DocDate, "DD-MMM-YYYY")
                 GridSales.TextMatrix(i, 10) = mRs!Compcode
                 GridSales.TextMatrix(i, 11) = Left(mRs!Type, 1)
                 GridSales.TextMatrix(i, 12) = ""
                 GridSales.TextMatrix(i, 13) = ""
                 GridSales.TextMatrix(i, 14) = FormatNumber(mRs!Amt, 4)
                 GridSales.TextMatrix(i, 15) = FormatNumber(mRs!brokrage, 4)
                 GridSales.TextMatrix(i, 16) = FormatNumber(mRs!Brokragerate, 4)
                 GridSales.TextMatrix(i, 17) = FormatNumber(mRs!brokrageamt, 2)
                 mIName = mRs!Scrcode
                 mTotalrate = mTotalrate + FormatNumber(mRs!Rate, 4)
                 mtotqty = mtotqty + FormatNumber(mRs!Qty, 4)
                 mTotalval = mTotalval + FormatNumber(mRs!Amt, 4)
                 mNetrate = mNetrate + FormatNumber(mRs!Brokragerate, 4)
                 mValueBR = mValueBR + FormatNumber(mRs!brokrageamt, 2)
             End If
             i = i + 1
             GridSales.Rows = GridSales.Rows + 1
             mRs.MoveNext
         Loop
     End If
     mRs.Close
    'End If
    
    GridSales.ColWidth(0) = 0
    
    mTotalrate = 0: mtotqty = 0: mTotalval = 0: mNetrate = 0: mValueBR = 0: mIName = ""
    GridSales.Cols = 19
    If GridSales.Rows >= 2 And GridSales.TextMatrix(1, 1) <> "" Then
    
    For n = 1 To GridSales.Rows - 1
        GridSales.Col = 4
        GridSales.Row = n
        If GridSales.CellBackColor = &HC0C0C0 Then
                mTotalrate = mTotalrate + FormatNumber(GridSales.TextMatrix(n, 4), 4)
                mtotqty = mtotqty + FormatNumber(GridSales.TextMatrix(n, 5), 4)
                mTotalval = mTotalval + FormatNumber(GridSales.TextMatrix(n, 14), 4)
                mNetrate = mNetrate + FormatNumber(GridSales.TextMatrix(n, 16), 4)
                mValueBR = mValueBR + FormatNumber(GridSales.TextMatrix(n, 17), 2)
        End If
    Next
                GridSales.TextMatrix(i, 1) = "TOTAL"
                GridSales.TextMatrix(i, 4) = FormatNumber(mTotalrate, 4)
                GridSales.TextMatrix(i, 5) = FormatNumber(mtotqty, 4)
                GridSales.TextMatrix(i, 14) = FormatNumber(mTotalval, 4)
                GridSales.TextMatrix(i, 16) = FormatNumber(mNetrate, 4)
                GridSales.TextMatrix(i, 17) = FormatNumber(mValueBR, 2)
                GridSales.Col = 1
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 9
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 4
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 5
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 14
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 16
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                GridSales.Col = 17
                GridSales.Row = i
                GridSales.CellBackColor = &HC0C0C0
                GridSales.CellFontBold = True
                
  End If
    For i = 1 To GridData.Cols - 1
        GridData.ColWidth(i) = 1300
    Next
    For i = 1 To GridSales.Cols - 1
        GridSales.ColWidth(i) = 1300
    Next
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
    mSqlStr = mSqlStr + "     Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,  InTime ,     OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3    Into TempInOut    From INoutdetails Where ADate between   '" + Format(txtDate.Text, "dd-mmm-yyyy") + "'  and  '" + Format(txtDateto.Text, "dd-mmm-yyyy") + "'  Order by InTime"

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
    Me.Height = Screen.Height - 500
    Me.Width = Screen.Width - 500
    'EtchedLine1(0).Width = Me.Width
    GridData.Width = Screen.Width - 500
    GridData.Height = 3855
    DocDate.Value = Now
    Me.Top = 100
    Me.Left = 100
    Set Cnndatabase = Nothing
'    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
'    rsmain.CursorLocation = adUseClient
'    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
'    If rsmain.EOF = False Then
'        mserver = rsmain.Fields("servername")
'        mNature001 = rsmain.Fields("Nature001")
'        mnTfatset = rsmain.Fields("nTfatset")
'        'mTargetserver = rsmain.Fields("TargetServer")
'        'mTargetNature001 = rsmain.Fields("TargetNature001")
'        'mTargetnTfatset = rsmain.Fields("Targetntfatset")
'        'mTargetpassword = rsmain.Fields("TargetPassword")
'        'mPassword = rsmain.Fields("Password")
'        'mTargetUser = rsmain.Fields("TargetUser")
'        'gBranch = rsmain.Fields("Branch")
'    End If
'
'    Cnndatabase.Close
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + FrmPassWord.mSqlServer + ";Initial Catalog=" + FrmPassWord.mD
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
    'txtDate.Text = Now
    Dim rsFind As New ADODB.Recordset
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Name From Master Where Branch='" + FrmPassWord.gBranch + "' and Basegr in ('U') And Flag = 'L' Order By Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        Cmbparty.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                Cmbparty.AddItem .Fields(0)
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
Private Sub GridData_DblClick()
    Dim mRow As Integer, mcol As Integer
'    mRow = GridData.RowSel
'    mcol = GridData.ColSel
'    If mcol = 10 Or mcol = 9 Then
'        If GridData.CellBackColor = vbRed Then
'            With frmAttendanceERROR
'                 .mEmpidUpdate = GridData.TextMatrix(mRow, 2)
'                 .dbcID.Text = GridData.TextMatrix(mRow, 2)
'                 .dbcEmp.Text = GridData.TextMatrix(mRow, 3)
'                 .txtDate.Text = GridData.TextMatrix(mRow, 4)
'                 .lblcompid.Caption = GridData.TextMatrix(mRow, 11)
'                 .dbcEmp.Enabled = False
'                 .dbcID.Enabled = False
'                 .cmdRefresh_Click
'                 .Enabled = True
'                 .Tag = ""
'                 .Show vbModal
'                 If frmAttendanceERROR.Tag <> "" Then
'                    CmdError_Click
'                 End If
'            End With
'            Unload frmAttendanceERROR
'         End If
'    End If
End Sub

Private Sub txtExcelFile_DblClick()
    With cmdlExcel
        .InitDir = App.Path
        .ShowOpen
        txtExcelFile.Text = cmdlExcel.FileName
    End With
End Sub
Public Function GetSnoIncrease(mSno As String, mlength As Integer, Optional mTable As String = "", Optional mField As String = "", Optional mCond As String = "")
    If mTable = "" Then
        mSno = CStr(Val(mSno) + 1)
    Else
        mSno = CStr(Val(FindData(mTable, "IsNull(Max(" + mField + "),0)", mCond)) + 1)
    End If
    If Len(mSno) < mlength Then
        mSno = Replace(Space(mlength - Len(mSno)), " ", "0") + mSno
    End If
    GetSnoIncrease = mSno
End Function
Public Function FindData(mTable As String, mField As String, Optional mCond As String = "", Optional mDataType As String = "T", Optional mSqlStr As String = "", Optional mTSGeneral As Boolean = False)
    If mDataType = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mTable = "TSGeneral.Dbo." + mTable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(mSqlStr <> "", mSqlStr, "Select " + mField + " from " + mTable + IIf(mCond <> "", " Where " + mCond, "")), Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
End Function


