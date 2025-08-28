VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form FrmUpdateAtten 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9465
   ClientLeft      =   15
   ClientTop       =   30
   ClientWidth     =   14640
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9465
   ScaleWidth      =   14640
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   5775
      Left            =   240
      TabIndex        =   23
      Top             =   3120
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   10186
      _Version        =   393216
      RowHeightMin    =   350
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.TextBox TxtSearch 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1440
      TabIndex        =   19
      Top             =   2520
      Width           =   3255
   End
   Begin VB.OptionButton optInAnyWord 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Any Where"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6360
      Style           =   1  'Graphical
      TabIndex        =   18
      Tag             =   "MM"
      Top             =   2520
      Width           =   1215
   End
   Begin VB.OptionButton optInWholeWord 
      BackColor       =   &H00E0E0E0&
      Caption         =   "By First Character"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4800
      Style           =   1  'Graphical
      TabIndex        =   17
      Tag             =   "MM"
      Top             =   2520
      Value           =   -1  'True
      Width           =   1575
   End
   Begin MSComCtl2.DTPicker FromDate 
      Height          =   375
      Left            =   1440
      TabIndex        =   15
      Top             =   1920
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   142082049
      CurrentDate     =   42265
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
      ItemData        =   "FrmAttnUpdate.frx":0000
      Left            =   7320
      List            =   "FrmAttnUpdate.frx":000A
      TabIndex        =   8
      Top             =   1920
      Width           =   3015
   End
   Begin VB.CheckBox ChkLocation 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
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
      Left            =   6120
      TabIndex        =   7
      Top             =   1920
      Width           =   1095
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   6
      Top             =   9090
      Width           =   14640
      _ExtentX        =   25823
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox PicBottom 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   120
      ScaleHeight     =   615
      ScaleWidth      =   9255
      TabIndex        =   0
      Top             =   960
      Width           =   9255
      Begin VB.TextBox TxtFilePath 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1320
         TabIndex        =   1
         Top             =   240
         Width           =   4455
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   7995
         TabIndex        =   2
         Top             =   120
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmAttnUpdate.frx":0017
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   331454
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   6840
         TabIndex        =   3
         Top             =   120
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Update"
         Picture         =   "FrmAttnUpdate.frx":07D5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   331454
      End
      Begin ProjetXPButton.XPButton cmdFileSearch 
         Height          =   285
         Left            =   5760
         TabIndex        =   4
         Top             =   240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   503
         Caption         =   "Search"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblFileSelection 
         BackStyle       =   0  'Transparent
         Caption         =   "Select File"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   1215
      End
   End
   Begin MSComDlg.CommonDialog CDialog 
      Left            =   -840
      Top             =   2400
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin XButtons.XButton Command1 
      Height          =   510
      Left            =   10440
      TabIndex        =   9
      Top             =   1800
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   900
      ForeColor       =   0
      Caption         =   "&Report"
      Picture         =   "FrmAttnUpdate.frx":0D27
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   462530
   End
   Begin XButtons.XButton CmdError 
      Height          =   510
      Left            =   11760
      TabIndex        =   10
      Top             =   1800
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   900
      ForeColor       =   0
      Caption         =   "&Error Report"
      Picture         =   "FrmAttnUpdate.frx":1DD1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   462530
   End
   Begin XButtons.XButton Command2 
      Height          =   510
      Left            =   13080
      TabIndex        =   11
      Top             =   1800
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   900
      ForeColor       =   0
      Caption         =   "Transfer"
      Picture         =   "FrmAttnUpdate.frx":2AAB
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   462530
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData1 
      Height          =   1215
      Left            =   240
      TabIndex        =   14
      Top             =   9960
      Visible         =   0   'False
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   2143
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   16744576
      BackColorBkg    =   16777215
      GridColorFixed  =   16777215
      GridLinesFixed  =   1
      AllowUserResizing=   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).TextStyleBand=   0
   End
   Begin MSComCtl2.DTPicker ToDate 
      Height          =   375
      Left            =   3840
      TabIndex        =   16
      Top             =   1920
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   142082049
      CurrentDate     =   42265
   End
   Begin XButtons.XButton cmdClose 
      Height          =   525
      Left            =   14160
      TabIndex        =   22
      ToolTipText     =   "Close the Form"
      Top             =   0
      Width           =   525
      _ExtentX        =   926
      _ExtentY        =   926
      ImageLeft       =   5
      Picture         =   "FrmAttnUpdate.frx":331D
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   462530
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00404080&
      BackStyle       =   0  'Transparent
      Caption         =   "Attendance Update From Excel (Daily)"
      BeginProperty Font 
         Name            =   "Candara"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000B&
      Height          =   435
      Left            =   120
      TabIndex        =   21
      Top             =   0
      Width           =   5805
   End
   Begin VB.Image Image1 
      Height          =   855
      Left            =   0
      Picture         =   "FrmAttnUpdate.frx":3ADB
      Top             =   0
      Width           =   20400
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Search"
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
      Index           =   1
      Left            =   240
      TabIndex        =   20
      Top             =   2520
      Width           =   630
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
      Left            =   240
      TabIndex        =   13
      Top             =   1920
      Width           =   1080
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
      Left            =   3120
      TabIndex        =   12
      Top             =   1920
      Width           =   360
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   14640
      Y1              =   1680
      Y2              =   1680
   End
End
Attribute VB_Name = "FrmUpdateAtten"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub ChkLocation_Click()
    If ChkLocation.Value = 1 Then
        CmbLocation.Enabled = True
    Else
        CmbLocation.Enabled = False
    End If
End Sub

Private Sub cmdClose_Click()
    FrmMain.Toolbar1.Visible = True
    Unload Me
End Sub

Private Sub CmdError_Click()
   If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut'") <> "" Then
           Xmain.gsDbDbf.Execute "Drop Table TempInOut"
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut2'") <> "" Then
           Xmain.gsDbDbf.Execute "Drop Table TempInOut2"
    End If
    mSqlStr = " Select  Empid,8 as Thrs,(Select Name From Employee Where branch = '" + FrmPassWord.gBranch + "' And Empid = InoutDetails.Empid) as Name,Adate,  "
    mSqlStr = mSqlStr + " Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' "
    mSqlStr = mSqlStr + " then  Cast(Case When Abs(DATEDIFF(hh,Intime,Outtime))>= 24 Then Abs(DATEDIFF(hh,Intime,Outtime))-1 Else "
    mSqlStr = mSqlStr + " Abs(DATEDIFF(hh,Intime,Outtime)) End as Float) Else '' end) as HH, Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000'"
    mSqlStr = mSqlStr + "   then  Cast(Abs(DATEDIFF(SECOND,INTime,OutTime)/60%60) as Float) Else '' end) as MM,  "
    mSqlStr = mSqlStr + "   Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
    mSqlStr = mSqlStr + "     Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,  InTime ,     OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3,(Select GradeNO From Employee Where Branch ='" + FrmPassWord.gBranch + "' And EMpid = Inoutdetails.Empid) as Grade,remarks   Into TempInOut    From INoutdetails Where Branch = '" + FrmPassWord.gBranch + "' And ADate between   '" + Format(FromDate.Value, "dd-mmm-yyyy") + "'  and  '" + Format(ToDate.Value, "dd-mmm-yyyy") + "'  Order by InTime"

    Xmain.gsDbDbf.Execute mSqlStr
    
    mSqlStr = " Select Empid,Name as Ename,Convert(varchar(10),ADate,103) as AttendanceDate, Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
    mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)>11.50 Then 12 Else "
    mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
    mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money) End as Worked,  Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
    mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)<=14 Then 0 Else "
    mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
    mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money)-12 End as OTHours,   0 as Day,InTime,OutTime, Thrs,Grade,remarks into Tempinout2 from TempInOut"
    
     Xmain.gsDbDbf.Execute mSqlStr
    
    If ChkLocation.Value = 1 Then
        mSqlStr = "Select ROW_NUMBER ( ) OVER (Order By Empid,InTime) as SrNo,Empid,EName,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours,DAY,InTime,OutTime,TempInout2.EMpid as CompId,(Select Top 1 EmpCompid From Employee Where Empid = TempInOut2.empid And Branch = '" + FrmPassWord.gBranch + "') as SmartCardId,Grade.Name as Location,Remarks from Tempinout2 Inner Join Grade on Tempinout2.Grade = Grade.Code And Grade.Branch ='" + FrmPassWord.gBranch + "' Where Grade.Name  = '" + CmbLocation.Text + "' And InTime ='1900-01-01 00:00:00.000' Or OutTime = '1900-01-01 00:00:00.000' order by Empid,intime"
    Else
        mSqlStr = "Select ROW_NUMBER ( ) OVER (Order By Empid,InTime) as SrNo,Empid,EName,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours,DAY,InTime,OutTime,TempInout2.EMpid as CompId,(Select Top 1 EmpCompid From Employee Where Empid = TempInOut2.empid And Branch = '" + FrmPassWord.gBranch + "') as SmartCardId,Grade.Name as Location,Remarks from Tempinout2 Inner Join Grade on Tempinout2.Grade = Grade.Code And Grade.Branch ='" + FrmPassWord.gBranch + "' Where InTime ='1900-01-01 00:00:00.000' Or OutTime = '1900-01-01 00:00:00.000' order by Empid,intime"
    End If
   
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
        GridData.ColWidth(11) = 2200
   Else
        GridData.Clear
        MsgBox "No data found", vbOKOnly + vbInformation
   End If
   
   Dim i As Integer, mRow As Integer, mCol As Integer
   If rsstk.EOF <> True Then
   For i = 1 To GridData.Rows - 1
        If GridData.TextMatrix(i, 10) = "1900-01-01 00:00:00" Then
            mRow = i
            mCol = 10
            GridData.Row = mRow
            GridData.Col = mCol
            GridData.CellBackColor = vbRed
        End If
        If GridData.TextMatrix(i, 9) = "1900-01-01 00:00:00" Then
            mRow = i
            mCol = 9
            GridData.Row = mRow
            GridData.Col = mCol
            GridData.CellBackColor = vbRed
        End If
   Next
   End If
   rsstk.Close

End Sub

Private Sub cmdFileSearch_Click()
    CDialog.DialogTitle = "Select Excel File For Price Update"
    CDialog.Filter = ".xls"
    CDialog.DefaultExt = "Microsoft Excel Files(*.xls)"
    CDialog.ShowOpen
    A = Right(CDialog.FileName, 3)
    If A <> "xls" Then
        MsgBox " Not An Excel File", vbOKOnly
        Exit Sub
    Else
        TxtFilePath.Text = CDialog.FileName
    End If
End Sub

Private Sub cmdSave_Click()
        Dim rsLedger As New ADODB.Recordset
        
        If TxtFilePath.Text = "" Then
            MsgBox "Please select xls file", vbOKOnly + vbInformation
            Exit Sub
        End If
        Dim WorkBook As Object
        Dim wSheet As Object
        Dim oExcel As Object
        Set oExcel = CreateObject("Excel.Application")
        Set WorkBook = oExcel.Workbooks.Open(TxtFilePath.Text)
        Set wSheet = WorkBook.Sheets(1)
        
        With wSheet
            TxtFilePath.Enabled = False
        For i = 3 To 2000
            If .Cells(i, 3).MergeCells = True Then
                    Dim mstr As String, mEmpid As String
                    Dim mstring As String
                    mstring = .Cells(i, 3).Value
                    If mstring = "" Then
                    Else
                    mstr = " Select Replace(ltrim(rtrim((substring(Left('" + mstring + "',charindex('EmpName:-', '" + mstring + "', CHARINDEX('EmpID:-', '" + mstring + "'))-1),CHARINDEX('EmpID:-','" + mstring + "') + len('EmpID:-'),LEN('" + mstring + "'))))),' ','')"
                    rsLedger.Open mstr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                    If rsLedger.EOF <> True Then
                        mEmpid = rsLedger.Fields(0)
                    End If
                    rsLedger.Close
                    End If
            Else
                If FindValue("Select Empid from Employee Where Branch = '" + FrmPassWord.gBranch + "' And EmpCompid = '" + mEmpid + "'") <> "" Then
                    Dim mEmp As String, mAdate As String
                    Dim mINtime As String, mOuttime As String, mTime As String
                    Dim mMOndate As String
                    
                    mAdate = .Cells(i, 3)
                    mMOndate = FindValue("SELECT DATEADD(s,-1,DATEADD(mm, DATEDIFF(m,0,'" & mAdate & "')+1,0))")
                    mMOndate = Format(mMOndate, "DD-MMM-YYYY")
                   
                    mINtime = .Cells(i, 6)
                    mOuttime = .Cells(i, 7)
                    mTime = .Cells(i, 8)
                   
                    StatusBar1.Panels(1).Text = "Updating row number " + CStr(i)
                    Dim mShift As String
                    mEmp = FindValue("Select Empid from Employee Where Branch = '" + FrmPassWord.gBranch + "' And EmpCompid = '" + mEmpid + "'")
                    mShift = FindValue("Select Shift from Employee Where Branch = '" + FrmPassWord.gBranch + "' And EmpCompid = '" + mEmp + "'")
                    
                                    
                    Dim mSttime As String, mEndtime As String
                    Dim mRIn As String, mROut As String
                    If mShift <> "" Then
                        mSttime = FindValue("Select convert(varchar(5),ShiftStart,108) From Shift Where Branch = '" + FrmPassWord.gBranch + "' And Code = '" + mShift + "'")
                        mEndtime = FindValue("Select convert(varchar(5),Shiftend,108) From Shift Where Branch = '" + FrmPassWord.gBranch + "' And Code = '" + mShift + "'")
                        mSttime = Replace(mSttime, ".", ":")
                        mEndtime = Replace(mEndtime, ".", ":")
                        mINtime = TxtInTime.Text
                        mOuttime = TxtOutTime.Text
                        If mINtime <> "" Then
                            If FindValue("Select DateDiff(Minute,' " + Format(mSttime, "HH:MM") + "','" + Format(mINtime, "HH:MM") + "')") > 15 Then
                                mRIn = "Late Coming"
                            Else
                                mRIn = ""
                            End If
                        End If
                        If mOuttime <> "" Then
                            If FindValue("Select DateDiff(Minute,' " + Format(mEndtime, "HH:MM") + "','" + Format(mOuttime, "HH:MM") + "')") < -15 Then
                                mROut = "Early Going"
                            Else
                                mROut = ""
                            End If
                        End If
                    End If
    
                    If FindValue("Select Empid From InoutDetails Where Branch = '" + FrmPassWord.gBranch + "' And Empid = '" + mEmp + "'   And ADate = '" + Format(mAdate, "DD-MMM-YYYY") + "'") = "" Then
                        
                        If mINtime <> "" And mOuttime <> "" Then
                        OpenRsAdd rsLedger, "InoutDetails"
                        With rsLedger
                            .AddNew
                            NullValueCheck rsLedger
                            !Empid = mEmp
                            !ADate = Format(mAdate, "DD-MMM-YYYY")
                            Dim mT As String
                            If mINtime <> "" Then
                                mT = Format(Format(mAdate, "DD-MM-YYYY") + " " + mINtime, "DD-MM-YYYY HH:MM:SS")
                                !InTime = mT
                            End If
                            If mOuttime <> "" Then
                                mT = Format(Format(mAdate, "DD-MM-YYYY") + " " + mOuttime, "DD-MM-YYYY HH:MM:SS")
                                !Outtime = mT
                            End If
                            !Branch = FrmPassWord.gBranch
                            !Remarks = mRIn + "~" + mROut
                            .Update
                            .Close
                        End With
                        End If
                    Else
                        If FindValue("Select Outtime from InOutDetails Where Branch = '" + FrmPassWord.gBranch + "' And  EmpId = '" + mEmp + "' And Adate = '" + Format(mAdate, "dd-mmm-yyyy HH:mm:ss") + "' And InTime <>'01-Jan-1900'") = "01-Jan-1900" Then
                                mT = Format(Format(mAdate, "DD-MM-YYYY") + " " + mOuttime, "DD-MM-YYYY HH:MM:SS")
                                Cnndatabase.Execute "Update Inoutdetails Set  Remarks = '" + mRIn + "~" + mROut + "',Outtime = '" + Format(mOuttime, "dd-mmm-yyyy HH:mm:ss") + "' Where Branch = '" + FrmPassWord.gBranch + "' And  Empid = '" + mEmp + "' And Adate = '" + Format(mAdate, "DD-MMM-YYYY") + "'"
                        ElseIf FindValue("Select Intime from InOutDetails Where Branch = '" + FrmPassWord.gBranch + "' And  EmpId = '" + mEmp + "' And Adate = '" + Format(mAdate, "dd-mmm-yyyy HH:mm:ss") + "' And OutTime <>'01-Jan-1900'") = "01-Jan-1900" Then
                                mT = Format(Format(mAdate, "DD-MM-YYYY") + " " + mINtime, "DD-MM-YYYY HH:MM:SS")
                                Cnndatabase.Execute "Update Inoutdetails Set Remarks = '" + mRIn + "~" + mROut + "',Intime = '" + Format(mINtime, "dd-mmm-yyyy HH:mm:ss") + "' Where Branch = '" + FrmPassWord.gBranch + "' And  Empid = '" + mEmp + "' And Adate = '" + Format(mAdate, "DD-MMM-YYYY") + "'"
                        End If
                    End If
                    Dim mDay As Double
                    If mAdate <> "" Then mDay = Day(mAdate)
                    Dim mS As String
                    mS = .Cells(i, 10)
                End If
            End If
        Next
        End With
        MsgBox "Data Saved", vbOKOnly + vbInformation
        Unload Me
        FrmMain.Toolbar1.Visible = True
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
Public Function FindValue(ByVal mSqlStr As String)
    Dim rs As New ADODB.Recordset
    FindValue = ""
    rs.CursorLocation = adUseClient
    rs.Open mSqlStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
        FindValue = rs.Fields(0)
    End If
    If IsNull(FindValue) = True Then FindValue = ""
    
    rs.Close
End Function

 
Private Sub Command1_Click()
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut'") <> "" Then
           Xmain.gsDbDbf.Execute "Drop Table TempInOut"
    End If
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TempInOut2'") <> "" Then
           Xmain.gsDbDbf.Execute "Drop Table TempInOut2"
    End If
   
    mSqlStr = " Select  Empid,8 as Thrs,(Select Name From Employee Where branch = '" + FrmPassWord.gBranch + "' And Empid = InoutDetails.Empid) as Name,Adate,  "
    mSqlStr = mSqlStr + " Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' "
    mSqlStr = mSqlStr + " then  Cast(Case When Abs(DATEDIFF(hh,Intime,Outtime))>= 24 Then Abs(DATEDIFF(hh,Intime,Outtime))-1 Else "
    mSqlStr = mSqlStr + " Abs(DATEDIFF(hh,Intime,Outtime)) End as Float) Else '' end) as HH, Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000'"
    mSqlStr = mSqlStr + "   then  Cast(Abs(DATEDIFF(SECOND,INTime,OutTime)/60%60) as Float) Else '' end) as MM,  "
    mSqlStr = mSqlStr + "   Convert(varchar(10),Case When InTime <>'1900-01-01 00:00:00.000' And OutTime <> '1900-01-01 00:00:00.000' then"
    mSqlStr = mSqlStr + "     Cast(Abs(DATEDIFF(SECOND,InTime,OutTime)/60%60) as Float) else '' end) as SS,  InTime ,     OutTime, intime1, outtime1, InTime2, OutTime2, InTime3, OutTime3,(Select GradeNO From Employee Where Branch ='" + FrmPassWord.gBranch + "' And EMpid = Inoutdetails.Empid) as Grade,remarks   Into TempInOut    From INoutdetails Where Branch = '" + FrmPassWord.gBranch + "' And ADate between   '" + Format(FromDate.Value, "dd-mmm-yyyy") + "'  and  '" + Format(ToDate.Value, "dd-mmm-yyyy") + "'  Order by InTime"

    Xmain.gsDbDbf.Execute mSqlStr
    
    mSqlStr = " Select Empid,Name as Ename,Convert(varchar(10),ADate,103) as AttendanceDate, Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
    mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)>11.50 Then 12 Else "
    mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
    mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money) End as Worked,  Case When Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else "
    mSqlStr = mSqlStr + " HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM  else MM  End as Varchar(10)),':','.') as Money)<=14 Then 0 Else "
    mSqlStr = mSqlStr + " Cast(Replace(Cast(Case When LEN(HH)= 1 then '0'+ HH  else  HH End as varchar(10)) +':'+ Cast(Case When LEN(MM)= 1 then '0'+ MM "
    mSqlStr = mSqlStr + " else MM  End as Varchar(10)),':','.') as Money)-12 End as OTHours,   0 as Day,InTime,OutTime, Thrs,Grade,remarks into Tempinout2 from TempInOut"
    
   Xmain.gsDbDbf.Execute mSqlStr
    
   If ChkLocation.Value = 1 Then
        mSqlStr = "Select ROW_NUMBER ( ) OVER (Order By Empid,InTime) as SrNo,Empid,eName,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours,DAY,InTime,OutTime,TempInout2.EMpid as CompId,(Select Top 1 EmpCompid From Employee Where Empid = TempInOut2.empid And Branch = '" + FrmPassWord.gBranch + "') as SmartCardId,Grade.Name as Location,remarks from Tempinout2 Inner Join Grade on Tempinout2.Grade = Grade.Code And Grade.Branch ='" + FrmPassWord.gBranch + "' Where Grade.Name  = '" + CmbLocation.Text + "'  order by Empid,intime"
   Else
        mSqlStr = "Select ROW_NUMBER ( ) OVER (Order By Empid,InTime) as SrNo,Empid,eName,Attendancedate,Worked as RegHrs,OtHours,Worked+othours as TotalHours,DAY,InTime,OutTime,TempInout2.EMpid as CompId,(Select Top 1 EmpCompid From Employee Where Empid = TempInOut2.empid And Branch = '" + FrmPassWord.gBranch + "') as SmartCardId,Grade.Name as Location,Remarks from Tempinout2 Inner Join Grade on Tempinout2.Grade = Grade.Code And Grade.Branch ='" + FrmPassWord.gBranch + "' order by Empid,intime"
   End If
   
   Dim rsstk As New ADODB.Recordset
   Set rsstk = Nothing
   rsstk.CursorLocation = adUseClient
   rsstk.Open mSqlStr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
   If rsstk.EOF <> True Then
        'Set GridData.DataSource = rsstk
        Dim i As Integer
        i = 1
        GridData.Cols = 15
        GridData.Rows = 2
        GridData.TextMatrix(0, 1) = "Sr No."
        GridData.TextMatrix(0, 2) = "Empid"
        GridData.TextMatrix(0, 3) = "Employee Name"
        GridData.TextMatrix(0, 4) = "Attn Date"
        GridData.TextMatrix(0, 5) = "Reg. Hrs"
        GridData.TextMatrix(0, 6) = "Ot Hrs"
        GridData.TextMatrix(0, 7) = "Total Hrs"
        GridData.TextMatrix(0, 8) = "Day"
        GridData.TextMatrix(0, 9) = "In Time"
        GridData.TextMatrix(0, 10) = "Out Time"
        GridData.TextMatrix(0, 11) = "Machine Id"
        GridData.TextMatrix(0, 12) = ""
        GridData.TextMatrix(0, 13) = "Location"
        GridData.TextMatrix(0, 14) = "Remarks"
        
        Do While rsstk.EOF <> True
            GridData.TextMatrix(i, 1) = rsstk.Fields(0)
            GridData.TextMatrix(i, 2) = rsstk.Fields(1)
            GridData.TextMatrix(i, 3) = rsstk.Fields(2)
            GridData.TextMatrix(i, 4) = rsstk.Fields(3)
            GridData.TextMatrix(i, 5) = rsstk.Fields(4)
            GridData.TextMatrix(i, 6) = rsstk.Fields(5)
            GridData.TextMatrix(i, 7) = rsstk.Fields(6)
            GridData.TextMatrix(i, 8) = rsstk.Fields(7)
            GridData.TextMatrix(i, 9) = rsstk.Fields(8)
            GridData.TextMatrix(i, 10) = rsstk.Fields(9)
            GridData.TextMatrix(i, 11) = rsstk.Fields(10)
            GridData.TextMatrix(i, 12) = rsstk.Fields(11)
             GridData.TextMatrix(i, 13) = rsstk.Fields(12)
             GridData.TextMatrix(i, 14) = rsstk.Fields(13)
            i = i + 1
            GridData.Rows = GridData.Rows + 1
            rsstk.MoveNext
        Loop
'
   ' Set List1.DataSource = rsstk
   ' DataList1.ListField = "Name"
        GridData.ColWidth(0) = 0
        GridData.ColWidth(11) = 800
        GridData.ColWidth(12) = 0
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
        GridData.Clear
        MsgBox "No data found", vbOKOnly + vbInformation
   End If
    Dim mRow As Integer, mCol As Integer
   If rsstk.EOF <> True Then
   For i = 1 To GridData.Rows - 1
        If GridData.TextMatrix(i, 10) = "1900-01-01 00:00:00" Then
            mRow = i
            mCol = 10
            GridData.Row = mRow
            GridData.Col = mCol
            GridData.CellBackColor = vbRed
        End If
        If GridData.TextMatrix(i, 9) = "1900-01-01 00:00:00" Then
            mRow = i
            mCol = 9
            GridData.Row = mRow
            GridData.Col = mCol
            GridData.CellBackColor = vbRed
        End If
   Next
   End If
   rsstk.Close
    
End Sub

Private Sub Command2_Click()
    Dim Excel As Object, WorkBook As Object, wSheet As Object, mFactor As Currency, mRow As Integer, mCol As Integer
'On Error Resume Next
    Set Excel = CreateObject("Excel.application")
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
            mCol = 0
            For n = GridData.FixedCols To GridData.Cols - 1
                If n = 4 And i <> 0 Then
                    .Cells(mRow, n) = Format(GridData.TextMatrix(i, n), "DD-MMM-YYYY")
                Else
                    .Cells(mRow, n) = GridData.TextMatrix(i, n)
                End If
            Next
            mRow = mRow + 1
        Next
        wSheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True

End Sub

Private Sub Form_Load()
    Me.Top = 100
    Me.Width = 14670
    Me.Height = 9495
    FrmMain.Toolbar1.Visible = False
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'InoutDetails' And Column_Name='Remarks'") = "" Then
        Xmain.gsDbDbf.Execute "Alter Table InoutDetails Add Remarks Text"
        Xmain.gsDbDbf.Execute "Update InoutDetails Set Remarks =''"
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'InoutDetails' And Column_Name='Branch'") = "" Then
        Xmain.gsDbDbf.Execute "Alter Table InoutDetails Add Branch varchar(6)"
        Xmain.gsDbDbf.Execute "Update InoutDetails Set Branch =''"
    End If
    Dim rsFind As New ADODB.Recordset
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Name From Grade Where Branch ='" + FrmPassWord.gBranch + "' Order By Name", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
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
    
End Sub

Private Sub GridData_dblClick()
    Dim mRow As Integer, mCol As Integer
    mRow = GridData.RowSel
    mCol = GridData.ColSel
    If mCol = 10 Or mCol = 9 Then
        'If GridData.CellBackColor = vbRed Then
            With frmAttendanceERROR
                 .mEmpidUpdate = GridData.TextMatrix(mRow, 2)
                 .dbcID.Text = GridData.TextMatrix(mRow, 2)
                 .dbcEmp.Text = GridData.TextMatrix(mRow, 3)
                 .txtDate.Text = GridData.TextMatrix(mRow, 4)
                 .lblcompid.Caption = GridData.TextMatrix(mRow, 11)
                 .dbcEmp.Enabled = False
                 .dbcID.Enabled = False
                 .cmdRefresh_Click
                 .Enabled = True
                 .Tag = ""
                 .Show vbModal
                 If frmAttendanceERROR.Tag <> "" Then
                    Command1_Click
                 End If
            End With
            Unload frmAttendanceERROR
         'End If
    End If
End Sub

Private Sub TxtSearch_KeyPress(KeyAscii As Integer)
  Dim mCol As Integer, mRow As Integer, i As Integer
    mCol = GridData.ColSel
    mRow = GridData.Row
    For i = GridData.FixedRows To GridData.Rows - 1
        If optInWholeWord.Value = True Then
            If Mid(UCase(GridData.TextMatrix(i, mCol)), 1, Len(TxtSearch.Text)) = UCase(TxtSearch.Text) Then
                GridData.Row = i
                GridData.Col = mCol
                GridData.TopRow = i
                GridData.SetFocus
                Exit For
            End If
        Else
            If InStr(UCase(GridData.TextMatrix(i, mCol)), UCase(TxtSearch.Text)) <> 0 Then
                GridData.Row = i
                GridData.Col = mCol
                GridData.TopRow = i
                GridData.SetFocus
                Exit For
            End If
        End If
    Next
    TxtSearch.SetFocus

End Sub
