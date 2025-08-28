VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{4FA875B7-EC86-11D4-91BA-000021F158E4}#1.0#0"; "NumberC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmSalaryUpdate 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9375
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13260
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   DrawMode        =   14  'Copy Pen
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
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9375
   ScaleWidth      =   13260
   Begin VB.CommandButton CmdPF 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "List of Error PFNo!!!"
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
      Left            =   4440
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   2400
      Width           =   2055
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   -120
      ScaleHeight     =   585
      ScaleWidth      =   14265
      TabIndex        =   25
      Top             =   8760
      Width           =   14295
      Begin VB.TextBox TxtSearch 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1680
         TabIndex        =   26
         Top             =   120
         Width           =   3255
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Search Text"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   27
         Top             =   165
         Width           =   1095
      End
   End
   Begin VB.CommandButton CmdRefresh 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Refresh"
      Height          =   495
      Left            =   1920
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   2400
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      ForeColor       =   &H80000008&
      Height          =   1575
      Left            =   120
      ScaleHeight     =   1545
      ScaleWidth      =   12945
      TabIndex        =   4
      Top             =   720
      Width           =   12975
      Begin VB.TextBox txtpresentDays 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   1695
         TabIndex        =   20
         Top             =   1080
         Width           =   735
      End
      Begin VB.ComboBox dbcMonth 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         ItemData        =   "FrmSalaryUpdateNew.frx":0000
         Left            =   1695
         List            =   "FrmSalaryUpdateNew.frx":0028
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   120
         Width           =   795
      End
      Begin VB.ComboBox dbcYr 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         ItemData        =   "FrmSalaryUpdateNew.frx":0068
         Left            =   1665
         List            =   "FrmSalaryUpdateNew.frx":00D8
         TabIndex        =   18
         Text            =   "Combo1"
         Top             =   600
         Width           =   1095
      End
      Begin VB.CheckBox chkShift 
         Appearance      =   0  'Flat
         BackColor       =   &H0085FAF1&
         Caption         =   "&Shift"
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
         Height          =   270
         Left            =   3240
         TabIndex        =   14
         Top             =   1080
         Width           =   855
      End
      Begin VB.ComboBox CmbShift 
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
         ItemData        =   "FrmSalaryUpdateNew.frx":01B4
         Left            =   4680
         List            =   "FrmSalaryUpdateNew.frx":01BE
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1080
         Width           =   1695
      End
      Begin VB.ComboBox CmbContractor 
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
         ItemData        =   "FrmSalaryUpdateNew.frx":01CB
         Left            =   9720
         List            =   "FrmSalaryUpdateNew.frx":01D5
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   600
         Width           =   3015
      End
      Begin VB.CheckBox ChkContractor 
         Appearance      =   0  'Flat
         BackColor       =   &H0085FAF1&
         Caption         =   "&Contractor"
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
         Height          =   270
         Left            =   8160
         TabIndex        =   11
         Top             =   600
         Width           =   1335
      End
      Begin VB.ComboBox CmbDivision 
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
         ItemData        =   "FrmSalaryUpdateNew.frx":01E2
         Left            =   4680
         List            =   "FrmSalaryUpdateNew.frx":01EC
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   600
         Width           =   3255
      End
      Begin VB.CheckBox ChkDivision 
         Appearance      =   0  'Flat
         BackColor       =   &H0085FAF1&
         Caption         =   "&Division"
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
         Height          =   270
         Left            =   3240
         TabIndex        =   9
         Top             =   600
         Width           =   1095
      End
      Begin VB.ComboBox CmbDepartment 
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
         ItemData        =   "FrmSalaryUpdateNew.frx":01F9
         Left            =   9720
         List            =   "FrmSalaryUpdateNew.frx":0203
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   120
         Width           =   3015
      End
      Begin VB.CheckBox ChkDept 
         Appearance      =   0  'Flat
         BackColor       =   &H0085FAF1&
         Caption         =   "&Department"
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
         Height          =   270
         Left            =   8160
         TabIndex        =   7
         Top             =   120
         Width           =   1455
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
         ItemData        =   "FrmSalaryUpdateNew.frx":0210
         Left            =   4680
         List            =   "FrmSalaryUpdateNew.frx":021A
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   120
         Width           =   3255
      End
      Begin VB.CheckBox ChkLocation 
         Appearance      =   0  'Flat
         BackColor       =   &H0085FAF1&
         Caption         =   "&Location"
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
         Height          =   270
         Left            =   3240
         TabIndex        =   5
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Holidays"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   1
         Left            =   135
         TabIndex        =   23
         Top             =   1080
         Width           =   810
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Month"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   0
         Left            =   135
         TabIndex        =   22
         Top             =   120
         Width           =   585
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Year"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   31
         Left            =   120
         TabIndex        =   21
         Top             =   600
         Width           =   435
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   -120
      ScaleHeight     =   525
      ScaleWidth      =   14985
      TabIndex        =   1
      Top             =   0
      Width           =   15015
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   12840
         TabIndex        =   2
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmSalaryUpdateNew.frx":0227
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   200224
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Salary Update"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   120
         Width           =   4215
      End
   End
   Begin VB.CommandButton CmdGenerate 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Generate Salary"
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
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2400
      Width           =   1695
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   12000
      TabIndex        =   15
      Top             =   2400
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmSalaryUpdateNew.frx":09E5
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   393872
   End
   Begin Numbers.NumberC TxtValue 
      Height          =   345
      Left            =   1425
      TabIndex        =   16
      Top             =   4080
      Visible         =   0   'False
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   609
      Decimals        =   1
      CheckRange      =   -1  'True
      HighValue       =   "999999"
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
      Appearance      =   0
      BackColor       =   16772846
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   5655
      Left            =   120
      TabIndex        =   17
      Top             =   3000
      Width           =   12975
      _ExtentX        =   22886
      _ExtentY        =   9975
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   350
      BackColorFixed  =   15919837
      BackColorBkg    =   15919837
      GridColorFixed  =   0
      GridLinesFixed  =   1
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
End
Attribute VB_Name = "FrmSalaryUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public mDate As String, mEmpId As String
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub CmdGenerate_Click()
    Dim mrs As New ADODB.Recordset, msql As String
    mDate = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text) & "/" & dbcMonth.ListIndex + 1 & "/" & dbcYr.Text
    mFilterSql = " Mondate='" & MMddYY(CDate(mDate)) & "' And SalType = 'S'"
    Dim mFromDate As String
    mFromDate = "01-" + dbcMonth.Text + "-" + dbcYr.Text
    
    msql = "Select name from Sysobjects where name ='TempSal1'"
    mrs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mrs.EOF <> True Then
    If mrs.Fields(0) <> "" Then
        Xmain.gsDbDbf.Execute "Drop table TempSal1"
    End If
    End If
    mrs.Close
    
    
    If CheckPfNo = True Then
        MsgBox "PF blank found!!!!", vbOKOnly + vbCritical
        GridData.Clear
        GridData.Rows = 2
        Exit Sub
    End If
    
    If CheckAtten = True Then
        MsgBox "Attendance not updated properly!!!!", vbOKOnly + vbCritical
        GridData.Clear
        GridData.Rows = 2
        Exit Sub
    End If
    
    
    
    
    msql = "Select name from Sysobjects where name ='TempSal'"
    mrs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mrs.EOF <> True Then
    If mrs.Fields(0) <> "" Then
        Xmain.gsDbDbf.Execute "Drop table TempSal"
    End If
    End If
    mrs.Close
    msql = "Select name from Sysobjects where name ='TmpMonthly'"
    mrs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mrs.EOF <> True Then
        If mrs.Fields(0) <> "" Then
            Xmain.gsDbDbf.Execute "Delete From TmpMonthly"
        End If
    Else
        Xmain.gsDbDbf.Execute "Select * into TmpMonthly From Monthly Where 1 =2 "
    End If
    mrs.Close
    msql = "Select name from Sysobjects where name ='TmpHourly'"
    mrs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mrs.EOF <> True Then
        If mrs.Fields(0) <> "" Then
            Xmain.gsDbDbf.Execute "Delete From TmpHourly"
        End If
    Else
        Xmain.gsDbDbf.Execute "Select * into TmpHourly From Monthly_Hourly Where 1 =2 "
    End If
    mrs.Close
    Dim mDays As String
    mDays = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text)
    msql = "Select Employee.PfAppl,Employee.Profappl," _
            & " isnull((Select Sum(Days) From HourlyAtten Where aDate between '" & Format(mFromDate, "DD-MMM-YYYY") & "' and '" & Format(mDate, "DD-MMM-YYYY") & "' and  Mondate = H.Mondate And Empid = H.EMpid And empin<21),0) as P, " _
            & " Abs(Case When Sum(H.Days)> 26 then Sum(H.Days)  -  " & Val(txtpresentDays.Text) & "  Else Sum(H.Days) End) as Pdays," _
            & " (Select Top 1 F008 From Addon@E Where Code = Employee.EmpId)  as Compid," _
            & " Employee.Deptno as Dept,Employee.Postno,Employee.CateNo,Employee.EMpType, " _
            & " Employee.GradeNo,H.EmpID as Empid,Employee.Shift as Shift," _
            & " Round(Round(Employee.RateHour,3),2) as Rate,employee.Basic,Employee.HrsPerDay," _
            & " Sum(H.Regular+H.OT1) as TotHours," _
            & " Sum(H.Days*Cast(Rate as Money))  as GSal, " _
            & " Sum(H.Regular) as Worked, Sum(H.OT1) as Ot1  into tempSal" _
            & " From Hourlyatten H Inner Join Employee on H.EmpID = Employee.EmpID" _
            & " Where Mondate='" & MMddYY(CDate(mDate)) & "' " _
            & " Group By H.EmpID,Employee.Shift,Employee.Empid," _
            & " Employee.Deptno,Employee.Postno,Employee.CateNo,Employee.EmpType,Employee.GradeNo," _
            & " Employee.RateHour , Employee.Basic, Employee.HrsPerDay, Employee.PfAppl, Employee.ProfAppl,H.Mondate "
     
    Xmain.gsDbDbf.Execute msql
    Dim mPfPer As Double
    If FindValuenTfatSet("Select isnull(Pfcomp,0) From PFESIC") <> "" Then
        mPfPer = FindValuenTfatSet("Select isnull(Pfcomp,0) From PFESIC")
    Else
        mPfPer = 12
    End If
    ''+(3*pdays) remove as per requirement
    'Changes made as per mail if present days > 15 then 15 else present days
    msql = "Select TempSal.P,TempSal.Worked,Tempsal.Ot1,Tempsal.EmpId,Compid,Dept,TempSal.Postno,TempSal.Cateno,TempSal.Emptype,TempSal.Gradeno," _
           & " TempSal.Shift,TempSal.Basic as BasicRate,Rate,Employee.Hrsperday,Pdays, " _
           & " Tothours,Employee.Basic*Pdays as Basic,Case When TempSal.Pfappl = 0 then 0 else " _
           & " (TempSal.Basic*pdays)*" & Val(mPfPer) & "/100 end as PF,0 as Ptax " _
           & " ,Isnull(P,0)*15 as Food,((Employee.Ratehour)*pDays) as GrossSal,isnull(GSal,0) as GSal, " _
           & " 0 as OtherAmt into tempSal1 from TempSal " _
           & " Left outer join Employee on Tempsal.Empid = Employee.EmpID" _
           & " Left outer join EmpAllowDeduct on Tempsal.Empid = EmpAllowDeduct.EmpID" _
           & " And Fld='V002'"
    
'    msql = "Select TempSal.P,TempSal.Worked,Tempsal.Ot1,Tempsal.EmpId,Compid,Dept,TempSal.Postno,TempSal.Cateno,TempSal.Emptype,TempSal.Gradeno," _
'           & " TempSal.Shift,TempSal.Basic as BasicRate,Rate,Employee.Hrsperday,Pdays, " _
'           & " Tothours,Employee.Basic*Pdays as Basic,Case When TempSal.Pfappl = 0 then 0 else " _
'           & " (TempSal.Basic*pdays)*" & Val(mPfPer) & "/100 end as PF,0 as Ptax " _
'           & " ,P*15 as Food,((Employee.Ratehour)*pDays) as GrossSal, " _
'           & " 0 as OtherAmt into tempSal1 from TempSal " _
'           & " Left outer join Employee on Tempsal.Empid = Employee.EmpID" _
'           & " Left outer join EmpAllowDeduct on Tempsal.Empid = EmpAllowDeduct.EmpID" _
'           & " And Fld='V002'"
  
    Xmain.gsDbDbf.Execute msql
    msql = "Select P,Basic as Basic1,Worked,Ot1,Tempsal1.EmpId,Dept,Postno,Cateno,Emptype,gradeno,Shift,BasicRate,Rate,Pdays," _
        & " Tothours,0 as Bonus, " _
        & " PTax,PF,Food,GrossSal,basic as basic,basic as basic1," _
        & " GrossSal-Basic as OtherAmt,GSal From tempSal1 " _
        & " Left outer join Addon@E on tempsal1.Empid = Addon@E.Code" _
        & " Left Outer Join Dept On Dept.Code = TempSal1.Dept " _
        & " Left Outer Join Shift On Shift.Code = TempSal1.Shift Where TempSal1.Empid <>'' and PDays>3 " _
   
   If ChkLocation.Enabled = True And CmbLocation.Text <> "" Then
        msql = msql + " And F007 = '" + CmbLocation.Text + "'"
   End If
   If ChkDivision.Enabled = True And CmbDivision.Text <> "" Then
        msql = msql + " And F002 = '" + CmbDivision.Text + "'"
   End If
   If ChkContractor.Enabled = True And CmbContractor.Text <> "" Then
        msql = msql + " And F005 = '" + CmbContractor.Text + "'"
   End If
   If ChkDept.Enabled = True And CmbDepartment.Text <> "" Then
        msql = msql + " And Dept.Name = '" + CmbDepartment.Text + "'"
   End If
   If chkShift.Enabled = True And CmbShift.Text <> "" Then
        msql = msql + " And Shift.Name = '" + CmbShift.Text + "'"
   End If
   
   mrs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
   
   If mrs.EOF <> True Then
        Do While mrs.EOF <> True
            Dim mAddnew As New ADODB.Recordset, mAddnew1 As New ADODB.Recordset
            mEmpId = mrs.Fields("Empid")
            If CheckNextMonth <> True Then
                 Xmain.gsDbDbf.Execute "Delete From TmpMonthly Where Mondate='" & MMddYY(CDate(FrmSalaryUpdate.mDate)) & "' And EmpID='" & mrs!Empid & "' And Branch = '" + Xmain.gsCurBranch + "'"
                 Xmain.gsDbDbf.Execute "Delete From TMpHourly Where Mondate='" & MMddYY(CDate(FrmSalaryUpdate.mDate)) & "' And EmpID='" & mrs!Empid & "' And Branch = '" + Xmain.gsCurBranch + "'"
                 If Val(mrs!Tothours) <> 0 Then
                    OpenRsAdd mAddnew, "TMpMonthly"
                    With mAddnew
                         .AddNew
                         NullValueCheck mAddnew
                            !Branch = Xmain.gsCurBranch
                            !Empid = mrs!Empid
                            !All1 = mrs!Basic1
                            !AllAmt1 = mrs!Basic1
                            !AssYear = dbcYr.Text
                            !mondate = MMddYY(CDate(mDate))
                            !Basic = mrs!Basic1
                            !Dept = mrs!Dept
                            !Post = mrs!Postno
                            !Emptype = mrs!Emptype
                            !Grade = mrs!Gradeno
                            !All2 = Round(mrs!OtherAmt, 2)
                            !AllAmt2 = Round(mrs!OtherAmt, 2)
                            !All3 = mrs!Bonus
                            !AllAmt3 = mrs!Bonus
                            !OT1 = mrs!OT1
                            !RegHr = mrs!Worked
                            
                            If FindValue("Select Isnull(PfAppl,0) From Employee Where Empid = " & mrs!Empid & " And Branch = 'HO0000'") = "1" Then
                                !PFAmtEmp = IIf(Val(mrs!pf) > 1800, 1800, Val(mrs!pf))
                                !PFamtcomp = IIf(Val(mrs!pf) > 1800, 1800, Val(mrs!pf))
                            End If
                            Dim saldate As String
                            saldate = DateAdd("d", 1, mDate)
                            !saldate = saldate
                            !Presentday = mrs!Pdays
                            
                            If Val(mrs!GSal) = 0 Then
                                !TotalAllow = Val(mrs!GrossSal) + Val(mrs!Bonus)
                            Else
                                !TotalAllow = Val(mrs!GSal) + Val(mrs!Bonus)
                            End If
                            
                            
                            
                            Dim mRecordSet As New ADODB.Recordset, mPTax As Double
                            mRecordSet.Open "Select * from PfMaster Where BRanch = '" + Xmain.gsCurBranch + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If !TotalAllow <= mRecordSet.Fields("HighPf") And !TotalAllow >= mRecordSet.Fields("LowPf") Then
                                        mPTax = mRecordSet.Fields("ProfAmt")
                                    End If
                                    mRecordSet.MoveNext
                                Loop
                            End If
                            mRecordSet.Close
                            
                            If FindValue("Select Isnull(ProfAppl,0) From Employee Where Empid = " & mrs!Empid & " And Branch = '" + Xmain.gsCurBranch + "'") = "1" Then
                                !Proftax = Val(mPTax)
                            End If
                            !SalType = "S"
                            
                            mRecordSet.Open "Select * from EmpAllowDeduct where Branch ='" & Xmain.gsCurBranch & "' and Type=0 And Empid ='" + !Empid + "' And Fld = 'V2' order by Code", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
                            If mRecordSet.EOF <> True Then
                                Dim mEq As String
                                    mEq = mRecordSet!Equation
                                    If Dir(App.Path + "\Food.inf") = "" Then
                                        If InStr(1, UCase(mEq), "PRESENTDAY") <> 0 Then
                                            mEq = Replace(UCase(mEq), "PRESENTDAY", Val(mrs!P))
                                            'mEq = Replace(UCase(mEq), "PRESENTDAY", IIf(Val(mRs!p) > 15, 15, Val(mRs!p)))
                                            'mEq = Replace(UCase(mEq), "PRESENTDAY", IIf(Val(mRs!p) > 6, 6, Val(mRs!p)))
                                        End If
                                        Dim mAmt As Double
                                        'If InStr(1, mEq, "V") = 0 Then mAmt = FindValue("Select " + mEq + "")
                                        mAmt = Val(FindValue("Select isnull(Food,0) From FoodDed Where Empid='" + mrs!Empid + "' and Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "'"))
                                    Else
                                        mAmt = 0
                                    End If
                                    !Ded2 = mAmt
                                    !DedAmt2 = mAmt
                            Else
                                !Ded2 = 0
                                !DedAmt2 = 0
                            End If
                            
                            
                            mRecordSet.Close
                            !DedAmt3 = Val(FindValue("Select isnull(Food,0) From OtherDed Where Empid='" + mrs!Empid + "' and Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "'"))
                            !TotalDed = !PFAmtEmp + !Proftax + !Ded2 + !DedAmt3
                            !Category = mrs!cateno
                            !NetSalary = !TotalAllow - !TotalDed
                            !LastUpdateDate = Format(Now, "DD-MM-YYYY HH:MM")
                         .Update
                         .Close
                    End With
                    
                    OpenRsAdd mAddnew, "TMpHourly"
                    With mAddnew
                         .AddNew
                         NullValueCheck mAddnew
                            !Branch = Xmain.gsCurBranch
                            !Empid = mrs!Empid
                            !mondate = MMddYY(CDate(mDate))
                            '!Regular = mRs!Worked
                            !RegularRt = mrs!BasicRate
                            '!OT1 = mRs!OT1
                            If InStr(1, mrs!OT1, ".") <> 0 Then
                                !OT1 = IIf(Left(Right(mrs!OT1, 2), 1) >= 5, Round(mrs!OT1, 0), Round(mrs!OT1, 2))
                            Else
                                !OT1 = mrs!OT1
                            End If
                            If InStr(1, mrs!Worked, ".") <> 0 Then
                                !Regular = IIf(Left(Right(mrs!Worked, 2), 1) >= 5, Round(mrs!Worked, 0), Round(mrs!Worked, 2))
                            Else
                                !Regular = mrs!Worked
                            End If
                            !Ot1rt = mrs!BasicRate
                            !SalType = "S"
                            !LastUpdateDate = Format(Now, "dd-mmm-yyyy")
                         .Update
                         .Close
                    End With
                 End If
             End If
             mrs.MoveNext
        Loop
   End If
   mrs.Close
    
   Xmain.gsDbDbf.Execute "Update TmpMonthly Set DedAmt3 = Case When isnull(DedAmt3,0) = 0 Then Isnull((Select Top 1 DedAmt3 From Monthly Where Empid = TmpMonthly.EmpId And MonDate = TmpMonthly.Mondate),0) Else DedAmt3 End "
   Xmain.gsDbDbf.Execute "Update TmpMonthly Set TotalDed = Case When isnull( PfAmtEmp + ProfTax + TdsAmt + DedAmt2+DedAmt3 ,0) = 0 Then Isnull((Select Top 1  PfAmtEmp + ProfTax + TdsAmt + DedAmt2+DedAmt3  From Monthly Where Empid = TmpMonthly.EmpId And MonDate = TmpMonthly.Mondate),0) Else  PfAmtEmp + ProfTax + TdsAmt + DedAmt2+DedAmt3  End "
   Xmain.gsDbDbf.Execute "Update TmpMonthly Set NetSalary =Case When isnull(TotalAllow-TotalDed ,0) = 0 Then Isnull((Select Top 1  TotalAllow-TotalDed From Monthly Where Empid = TmpMonthly.EmpId And MonDate = TmpMonthly.Mondate),0) Else  TotalAllow-TotalDed End "
    
    
   mrs.Open "Select T.Empid,E.Name as EmpName,Dept.Name as Dept,Post.Name as Post,T.PresentDay,T.Basic,T.ALLAMT2 as Other," _
               & " T.AllAmt3 as Bonus,'-'," _
               & " T.DEDAmt2 as Food,DedAmt3 as OtherDed,T.TdsAmt as TDSDed,Cast(T.PfAmtEmp as Varchar) as PfAmt,T.ProfTax,TotalAllow,TotalDed,NetSalary from TMpMonthly T" _
               & " Inner Join Employee E On T.Empid = E.Empid" _
               & " Inner Join Dept on T.Dept = Dept.Code" _
               & " Inner Join Post on T.Post = Post.Code  ", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
               
               
        i = 1
        GridData.Cols = 18
        GridData.TextMatrix(0, 1) = "Empid"
        GridData.TextMatrix(0, 2) = "Emp Name"
        GridData.TextMatrix(0, 3) = "Dept"
        GridData.TextMatrix(0, 4) = "Post"
        
        GridData.TextMatrix(0, 5) = "PresentDays"
        GridData.TextMatrix(0, 6) = "Basic"
        GridData.TextMatrix(0, 7) = "Other"
        GridData.TextMatrix(0, 8) = "Bonus"
        GridData.TextMatrix(0, 9) = "-"
        GridData.TextMatrix(0, 10) = "Food"
        GridData.TextMatrix(0, 11) = "OtherDed"
        GridData.TextMatrix(0, 12) = "TDSAmt"
        GridData.TextMatrix(0, 13) = "PFAmt"
        GridData.TextMatrix(0, 14) = "ProfTax"
        GridData.TextMatrix(0, 15) = "TotalAllow"
        GridData.TextMatrix(0, 16) = "TotalDed"
        GridData.TextMatrix(0, 17) = "Net Salary"
        
        If mrs.EOF <> True Then
            Do While mrs.EOF <> True
                GridData.TextMatrix(i, 0) = mrs.Fields(1)
                GridData.TextMatrix(i, 1) = mrs.Fields(0)
                GridData.TextMatrix(i, 2) = mrs.Fields(1)
                GridData.TextMatrix(i, 3) = mrs.Fields(2)
                GridData.TextMatrix(i, 4) = mrs.Fields(3)
                GridData.TextMatrix(i, 5) = mrs.Fields(4)
                GridData.TextMatrix(i, 6) = mrs.Fields(5)
                GridData.TextMatrix(i, 7) = mrs.Fields(6)
                GridData.TextMatrix(i, 8) = mrs.Fields(7)
                GridData.TextMatrix(i, 9) = mrs.Fields(8)
                GridData.TextMatrix(i, 10) = mrs.Fields(9)
                GridData.TextMatrix(i, 11) = mrs.Fields(10)
                GridData.TextMatrix(i, 12) = mrs.Fields(11)
                GridData.TextMatrix(i, 13) = mrs.Fields(12)
                GridData.TextMatrix(i, 14) = mrs.Fields(13)
                GridData.TextMatrix(i, 15) = mrs.Fields(14)
                GridData.TextMatrix(i, 16) = mrs.Fields(15)
                GridData.TextMatrix(i, 17) = mrs.Fields(16)
                i = i + 1
                GridData.Rows = GridData.Rows + 1
                mrs.MoveNext
            Loop
            GridData.Rows = GridData.Rows - 1
        Else
            GridData.Clear
            GridData.Rows = 1
        End If
        mrs.Close
        
        GridData.ColWidth(0) = 3000
        GridData.ColWidth(1) = 1000
        GridData.ColWidth(2) = 0
End Sub

Private Sub CmdPF_Click()
    Dim rstmp As New ADODB.Recordset
    rstmp.CursorLocation = adUseClient
    GridData.Rows = 2
    GridData.Cols = 3
    GridData.TextMatrix(0, 1) = "Empid"
    GridData.TextMatrix(0, 2) = "Name"
    GridData.ColWidth(0) = 0
    GridData.ColWidth(1) = 1000
    GridData.ColWidth(2) = 5000
    Dim i As Integer
    i = 1
    With rstmp
        .Open "Select Empid,Employee.Name,Pfno From Employee Inner Join Dept on Employee.DeptNO = Dept.Code Where  DOJ <='" + Format(mDate, "DD-MMM-YYYY") + "' And Status ='W' And PfAppl = 1  and RateHour  <> 0 Order by Employee.Name", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        If .EOF <> True Then
            Do While .EOF <> True
                If !PFNO = "" Then
                    GridData.TextMatrix(i, 1) = !Empid
                    GridData.TextMatrix(i, 2) = !Name
                    GridData.Rows = GridData.Rows + 1
                    i = i + 1
                End If
            .MoveNext
            Loop
        End If
        .Close
        Set rstmp = Nothing
    End With
End Sub

Private Sub cmdRefresh_Click()
    Dim mrs As New ADODB.Recordset
           mrs.Open "Select T.Empid,E.Name as EmpName,Dept.Name as Dept,Post.Name as Post,T.PresentDay,T.Basic,T.ALLAMT2 as Other," _
               & " T.AllAmt3 as Bonus,'-'," _
               & " T.DEDAmt2 as Food,DedAmt3 as OtherDed,T.TdsAmt as TDSDed,Cast(T.PfAmtEmp as Varchar) as PfAmt,T.ProfTax,TotalAllow,TotalDed,NetSalary from TMpMonthly T" _
               & " Inner Join Employee E On T.Empid = E.Empid" _
               & " Inner Join Dept on T.Dept = Dept.Code" _
               & " Inner Join Post on T.Post = Post.Code  ", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        
        
        i = 1
        
        GridData.Cols = 18
        GridData.Rows = 2
        
        GridData.TextMatrix(0, 1) = "Empid"
        GridData.TextMatrix(0, 2) = "Emp Name"
        GridData.TextMatrix(0, 3) = "Dept"
        GridData.TextMatrix(0, 4) = "Post"
        GridData.TextMatrix(0, 5) = "PresentDays"
        GridData.TextMatrix(0, 6) = "Basic"
        GridData.TextMatrix(0, 7) = "Other"
        GridData.TextMatrix(0, 8) = "Bonus"
        GridData.TextMatrix(0, 9) = "-"
        GridData.TextMatrix(0, 10) = "Food"
        GridData.TextMatrix(0, 11) = "OtherDed"
        GridData.TextMatrix(0, 12) = "TDSAmt"
        GridData.TextMatrix(0, 13) = "PFAmt"
        GridData.TextMatrix(0, 14) = "ProfTax"
        GridData.TextMatrix(0, 15) = "TotalAllow"
        GridData.TextMatrix(0, 16) = "TotalDed"
        GridData.TextMatrix(0, 17) = "Net Salary"
        
        
    
        If mrs.EOF <> True Then
            Do While mrs.EOF <> True
                GridData.TextMatrix(i, 0) = mrs.Fields(1)
                GridData.TextMatrix(i, 1) = mrs.Fields(0)
                GridData.TextMatrix(i, 2) = mrs.Fields(1)
                GridData.TextMatrix(i, 3) = mrs.Fields(2)
                GridData.TextMatrix(i, 4) = mrs.Fields(3)
                GridData.TextMatrix(i, 5) = mrs.Fields(4)
                GridData.TextMatrix(i, 6) = mrs.Fields(5)
                GridData.TextMatrix(i, 7) = mrs.Fields(6)
                GridData.TextMatrix(i, 8) = mrs.Fields(7)
                GridData.TextMatrix(i, 9) = mrs.Fields(8)
                GridData.TextMatrix(i, 10) = mrs.Fields(9)
                GridData.TextMatrix(i, 11) = mrs.Fields(10)
                GridData.TextMatrix(i, 12) = mrs.Fields(11)
                GridData.TextMatrix(i, 13) = mrs.Fields(12)
                GridData.TextMatrix(i, 14) = mrs.Fields(13)
                GridData.TextMatrix(i, 15) = mrs.Fields(14)
                GridData.TextMatrix(i, 16) = mrs.Fields(15)
                GridData.TextMatrix(i, 17) = mrs.Fields(16)
               
                i = i + 1
                GridData.Rows = GridData.Rows + 1
                mrs.MoveNext
            Loop
            GridData.Rows = GridData.Rows - 1
        Else
            GridData.Clear
            GridData.Rows = 1
        End If
        mrs.Close
        
        GridData.ColWidth(0) = 3000
        GridData.ColWidth(1) = 1000
        GridData.ColWidth(2) = 0
End Sub

Private Sub cmdSave_Click()
    If GridData.Cols = 3 Then Exit Sub
    Xmain.gsDbDbf.BeginTrans
    If FindValue("Select Mondate From Monthly Where Mondate in (Select mondate From TmpMonthly) And Empid In (Select Distinct Empid From TmpMonthly) ") = "" Then
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Monthly' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Monthly DROP COLUMN RecordKey"
        End If
        
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TmpMonthly' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE TmpMonthly DROP COLUMN RecordKey"
        End If
        
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Monthly_Hourly' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Monthly_Hourly DROP COLUMN RecordKey"
        End If
        
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TmpHourly' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE TmpHourly DROP COLUMN RecordKey"
        End If
        
        Xmain.gsDbDbf.Execute "Insert into Monthly Select * From TmpMonthly"
        Xmain.gsDbDbf.Execute "Insert into Monthly_Hourly Select * From TmpHourly"
    Else
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Monthly' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Monthly DROP COLUMN RecordKey"
        End If
        
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TmpMonthly' And Column_Name='RecordKey'") <> "" Then
                Xmain.gsDbDbf.Execute "ALTER TABLE TmpMonthly DROP COLUMN RecordKey"
        End If
         If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Monthly_Hourly' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Monthly_Hourly DROP COLUMN RecordKey"
        End If
        
        If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'TmpHourly' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE TmpHourly DROP COLUMN RecordKey"
        End If
        
        Xmain.gsDbDbf.Execute "Delete from Monthly Where MOndate In (select Mondate From Tmpmonthly)  And Empid In (Select Distinct Empid From TmpMonthly) "
        Xmain.gsDbDbf.Execute "Delete from Monthly_Hourly Where Mondate In (select Mondate From Tmpmonthly)  And Empid In (Select Distinct Empid From TmpMonthly) "
        Xmain.gsDbDbf.Execute "Insert into Monthly select * From TmpMonthly"
        Xmain.gsDbDbf.Execute "Insert into MOnthly_Hourly Select * From TmpHourly"
    End If
    Xmain.gsDbDbf.CommitTrans
    GridData.Clear
End Sub

Private Sub Form_Load()
    Set Cnndatabase = Nothing
    Me.Left = 3500
    Me.Top = 500
    
    Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    Dim rsFind As New ADODB.Recordset
    'F007 Location
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F007' order by DFT", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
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
    
    'F002 Division
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F002' order by DFT", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        CmbDivision.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbDivision.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With

    'F005 Contractor
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F005' order by DFT", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        CmbContractor.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbContractor.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With

    'Department
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Name From Dept Order By Name", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        CmbDepartment.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbDepartment.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    'Shift
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Name From Shift  Order By Name", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        TxtValue.Text = ""
        CmbShift.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                'cmbItemName.AddItem .Fields(0)
                CmbShift.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    dbcMonth.ListIndex = Month(Date) - 1
    dbcYr.Text = Year(Date)
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'HourlyAtten' And Column_Name='Rate'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE HourlyAtten Add Rate varchar(10)"
            Xmain.gsDbDbf.Execute "Update HourlyAtten set Rate =''"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'InOutDetails' And Column_Name='Rate'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE inoutdetails Add Rate varchar(10)"
            Xmain.gsDbDbf.Execute "Update inoutdetails set Rate =''"
    End If
    
End Sub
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
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function
Private Function CheckNextMonth() As Boolean
    Dim rstmp As New ADODB.Recordset
    rstmp.CursorLocation = adUseClient
    CheckNextMonth = False
    With rstmp
        .Open "Select Mondate From Monthly where Mondate>'" & MMddYY(CDate(FrmSalaryUpdate.mDate)) & "' And EmpID='" & mEmpId & "' And SalType = 'S' And Branch='" & Xmain.gsCurBranch & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        If .RecordCount <> 0 Then
         MsgBox "Next Month's Slip Is Already Prepared, So You Can't Delete It", vbCritical + vbOKOnly
            CheckNextMonth = True
            .Close
            Set rstmp = Nothing
            Exit Function
        End If
        .Close
        Set rstmp = Nothing
    End With
End Function
Public Function MMddYY(mDate As String) As String
    MMddYY = Format(mDate, "dd-mmm-yyyy")
End Function
Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function
Private Sub GridData_DblClick()
    Dim mRow As Integer, mcol As Integer
    mRow = GridData.RowSel
    mcol = GridData.ColSel
    GridData.Col = mcol
    GridData.Row = mRow
    If mcol = 11 Then
        TxtValue.Text = ""
        GridData.TextMatrix(mRow, 11) = ""
        If GridData.TextMatrix(mRow, mcol) <> "" Then TxtValue.Text = GridData.TextMatrix(mRow, mcol)
        TxtValue.Move GridData.Left + GridData.CellLeft, GridData.Top + GridData.CellTop, GridData.CellWidth
        TxtValue.Visible = True
        TxtValue.SetFocus
    End If
End Sub
Private Sub txtpresentDays_LostFocus()
    If Val(txtpresentDays.Text) > 31 Then
        MsgBox "Days not allowed Grater than 31"
        CmdGenerate.Enabled = False
        Exit Sub
    Else
        CmdGenerate.Enabled = True
    End If
End Sub
Public Function FindValuenTfatSet(ByVal xSqlstr As String)
    FindValuenTfatSet = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValuenTfatSet = Rs.Fields(0)
    Rs.Close
End Function
Private Sub ChkContractor_Click()
    If ChkContractor.Value = 1 Then
        CmbContractor.Enabled = True
    Else
        CmbContractor.Enabled = False
    End If
End Sub
Private Sub ChkDept_Click()
    If ChkDept.Value = 1 Then
        CmbDepartment.Enabled = True
    Else
        CmbDepartment.Enabled = False
    End If
End Sub
Private Sub ChkDivision_Click()
   If ChkDivision.Value = 1 Then
        CmbDivision.Enabled = True
    Else
        CmbDivision.Enabled = False
    End If
End Sub
Private Sub ChkLocation_Click()
    If ChkLocation.Value = 1 Then
        CmbLocation.Enabled = True
    Else
        CmbLocation.Enabled = False
    End If
End Sub
Private Sub chkShift_Click()
    If chkShift.Value = 1 Then
        CmbShift.Enabled = True
    Else
        CmbShift.Enabled = False
    End If
End Sub

Private Sub txtSearch_Change()
    mColSel = GridData.ColSel
    mRowSel = GridData.RowSel
    For i = GridData.FixedRows To GridData.Rows - 1
        If InStr(UCase(GridData.TextMatrix(i, mColSel)), UCase(TxtSearch.Text)) <> 0 Then
            GridData.Row = i
            GridData.Col = mColSel
            GridData.TopRow = i
            GridData.SetFocus
            Exit For
        End If
    Next
    TxtSearch.SetFocus
End Sub

Private Sub TxtValue_Click()
       GridData.TextMatrix(mRow, mcol) = TxtValue.Text
End Sub
Private Sub TxtValue_KeyDown(KeyCode As Integer, Shft As Integer)
       If KeyCode = 13 Then
             If TxtValue.Text <> "" Then
                    TxtValue.Visible = False
                    GridData.TextMatrix(GridData.Row, GridData.Col) = Val(TxtValue.Text)
                    If Val(TxtValue.Text) > Val(GridData.TextMatrix(GridData.Row, 15)) Then
                        MsgBox "Deduction not accept more than Totalallowance", vbOKOnly + vbInformation
                        GridData.TextMatrix(GridData.Row, GridData.Col) = 0
                        Exit Sub
                    ElseIf Val(TxtValue.Text) <> 0 Then
                        Xmain.gsDbDbf.Execute "Update TmpMonthly Set DedAmt3 = " & Val(GridData.TextMatrix(GridData.Row, GridData.Col)) & " Where Empid = '" + GridData.TextMatrix(GridData.Row, 1) + "'"
                        Xmain.gsDbDbf.Execute "Update TmpMonthly Set TotalDed = PfAmtEmp + ProfTax + TdsAmt + DedAmt2 +" & Val(GridData.TextMatrix(GridData.Row, GridData.Col)) & "  Where Empid = '" + GridData.TextMatrix(GridData.Row, 1) + "'"
                        Xmain.gsDbDbf.Execute "Update TmpMonthly Set NetSalary = TotalAllow-TotalDed  Where Empid = '" + GridData.TextMatrix(GridData.Row, 1) + "'"
                    End If
                    GridData.Row = mRow
                    mcol = 1
                    GridData.ColSel = 1
                    cmdRefresh_Click
                    GridData.SetFocus
             Else
                    TxtValue.Visible = False
                    mcol = 1
                    GridData.RowSel = mRow
                    GridData.ColSel = 1
                    GridData.Col = 1
                    GridData.Row = mRow
            End If
       End If
End Sub
Private Function CheckPfNo() As Boolean
    Dim rstmp As New ADODB.Recordset
    rstmp.CursorLocation = adUseClient
    CheckPfNo = False
    With rstmp
        .Open " Select Empid,Employee.Name,Pfno From Employee Inner Join Dept on Employee.DeptNO = Dept.Code Where DOJ <='" + Format(mDate, "DD-MMM-YYYY") + "' And Status ='W' And PfAppl = 1  and RateHour  <> 0 ", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        If .EOF <> True Then
            Do While .EOF <> True
                If !PFNO = "" Then
                    CheckPfNo = True
                    .Close
                    Set rstmp = Nothing
                    Exit Function
                End If
            .MoveNext
            Loop
        End If
        .Close
        Set rstmp = Nothing
    End With
End Function

Private Function CheckAtten() As Boolean
    Dim rstmp As New ADODB.Recordset
    rstmp.CursorLocation = adUseClient
    CheckAtten = False
    With rstmp
        .Open " Select Empid,Sum(1) as P From Inoutdetails Where month(Adate) =month('" + Format(mDate, "DD-MMM-YYYY") + "') and Year(Adate) =Year('" + Format(mDate, "DD-MMM-YYYY") + "') and abs(datediff(HH,INtime,Outtime))>=6  Group By Empid ", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        If .EOF <> True Then
            Do While .EOF <> True
                If Val(!P) <> 0 Then
'                    If !Empid = "110577" Then
'                        MsgBox "Ok"
'                    End If
                    If FindValue("Select isnull(sum(Days),0) From HourlyAtten Where Empid = '" + !Empid + "' and month(Adate) =month('" + Format(mDate, "DD-MMM-YYYY") + "') and Year(Adate) =Year('" + Format(mDate, "DD-MMM-YYYY") + "')") <> Val(!P) Then
                        CheckAtten = True
                        MsgBox "Attendance not updated properly Empid " + !Empid + " !!!!", vbOKOnly + vbCritical
                        .Close
                        Set rstmp = Nothing
                        Exit Function
                    End If
                End If
            .MoveNext
            Loop
        End If
        .Close
        Set rstmp = Nothing
    End With
End Function

