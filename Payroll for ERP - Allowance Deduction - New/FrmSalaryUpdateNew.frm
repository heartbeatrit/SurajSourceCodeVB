VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{4FA875B7-EC86-11D4-91BA-000021F158E4}#1.0#0"; "NumberC.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmSalaryUpdate 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9360
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   14505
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
   ScaleHeight     =   9360
   ScaleWidth      =   14505
   Begin Numbers.NumberC TxtValue 
      Height          =   345
      Left            =   1440
      TabIndex        =   20
      Top             =   3480
      Visible         =   0   'False
      Width           =   1380
      _ExtentX        =   2434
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
   Begin VB.PictureBox Picture4 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      ForeColor       =   &H80000008&
      Height          =   1335
      Left            =   120
      ScaleHeight     =   1305
      ScaleWidth      =   14145
      TabIndex        =   7
      Top             =   840
      Width           =   14175
      Begin VB.ComboBox dbcYr 
         Appearance      =   0  'Flat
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
         ItemData        =   "FrmSalaryUpdateNew.frx":0000
         Left            =   1170
         List            =   "FrmSalaryUpdateNew.frx":0070
         TabIndex        =   17
         Text            =   "Combo1"
         Top             =   720
         Width           =   1095
      End
      Begin VB.ComboBox dbcMonth 
         Appearance      =   0  'Flat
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
         ItemData        =   "FrmSalaryUpdateNew.frx":014C
         Left            =   1200
         List            =   "FrmSalaryUpdateNew.frx":0174
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   240
         Width           =   1035
      End
      Begin VB.TextBox txtpresentDays 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   10680
         TabIndex        =   14
         Top             =   1800
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.ComboBox CmbDivision 
         BackColor       =   &H00FFFFFF&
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
         Left            =   4080
         List            =   "FrmSalaryUpdateNew.frx":01BE
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   720
         Width           =   3015
      End
      Begin VB.CheckBox ChkDivision 
         Appearance      =   0  'Flat
         BackColor       =   &H0085FAF1&
         Caption         =   "&Division"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   270
         Left            =   2760
         TabIndex        =   12
         Top             =   720
         Width           =   1095
      End
      Begin VB.ComboBox CmbDepartment 
         BackColor       =   &H00FFFFFF&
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
         Left            =   9240
         List            =   "FrmSalaryUpdateNew.frx":01D5
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   240
         Width           =   3015
      End
      Begin VB.CheckBox ChkDept 
         Appearance      =   0  'Flat
         BackColor       =   &H0085FAF1&
         Caption         =   "&Department"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   270
         Left            =   7680
         TabIndex        =   10
         Top             =   240
         Width           =   1455
      End
      Begin VB.ComboBox CmbLocation 
         BackColor       =   &H00FFFFFF&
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
         Left            =   4080
         List            =   "FrmSalaryUpdateNew.frx":01EC
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   240
         Width           =   3015
      End
      Begin VB.CheckBox ChkLocation 
         Appearance      =   0  'Flat
         BackColor       =   &H0085FAF1&
         Caption         =   "&Location"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   270
         Left            =   2760
         TabIndex        =   8
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Year"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Index           =   31
         Left            =   225
         TabIndex        =   19
         Top             =   720
         Width           =   375
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Month"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Index           =   0
         Left            =   240
         TabIndex        =   18
         Top             =   240
         Width           =   540
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Holidays"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Index           =   1
         Left            =   9480
         TabIndex        =   15
         Top             =   1800
         Visible         =   0   'False
         Width           =   735
      End
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   0
      ScaleHeight     =   585
      ScaleWidth      =   14865
      TabIndex        =   4
      Top             =   8880
      Width           =   14895
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   13395
         TabIndex        =   5
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmSalaryUpdateNew.frx":01F9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   5441174
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   12360
         TabIndex        =   6
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmSalaryUpdateNew.frx":09B7
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   5441174
      End
      Begin XButtons.XButton CmdGenerate 
         Height          =   465
         Left            =   0
         TabIndex        =   21
         Top             =   0
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Generate"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   5441174
      End
      Begin XButtons.XButton CmdRefresh 
         Height          =   465
         Left            =   1680
         TabIndex        =   22
         Top             =   0
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Refresh"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Segoe UI"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   5441174
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   -120
      ScaleHeight     =   525
      ScaleWidth      =   14745
      TabIndex        =   0
      Top             =   0
      Width           =   14775
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   14100
         TabIndex        =   1
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmSalaryUpdateNew.frx":0F09
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1052066
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Salary Update"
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
         TabIndex        =   2
         Top             =   105
         Width           =   4215
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   6255
      Left            =   135
      TabIndex        =   3
      Top             =   2400
      Width           =   14175
      _ExtentX        =   25003
      _ExtentY        =   11033
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   350
      BackColorFixed  =   8780529
      BackColorBkg    =   16777215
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

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub CmdGenerate_Click()
    Dim mRs As New ADODB.Recordset, msql As String
    mDate = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text) & "/" & dbcMonth.ListIndex + 1 & "/" & dbcYr.Text
    mFilterSql = " Mondate='" & MMddYY(CDate(mDate)) & "' And SalType = 'S'"
    
    msql = "Select name from Sysobjects where name ='TempSal1'"
    
    mRs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mRs.EOF <> True Then
        If mRs.Fields(0) <> "" Then
            Xmain.gsDbDbf.Execute "Drop table TempSal1"
        End If
    End If
    mRs.Close
    
    msql = "Select name from Sysobjects where name ='TempSal'"
    mRs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mRs.EOF <> True Then
        If mRs.Fields(0) <> "" Then
            Xmain.gsDbDbf.Execute "Drop table TempSal"
        End If
    End If
    mRs.Close
    
    msql = "Select name from Sysobjects where name ='TmpMonthly'"
    mRs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mRs.EOF <> True Then
        If mRs.Fields(0) <> "" Then
            Xmain.gsDbDbf.Execute "Delete From TmpMonthly"
        End If
    Else
        Xmain.gsDbDbf.Execute "Select * into TmpMonthly From MOnthly Where 1 =2 "
    End If
    mRs.Close
    
    msql = "Select name from Sysobjects where name ='TmpHourly'"
    mRs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mRs.EOF <> True Then
        If mRs.Fields(0) <> "" Then
            Xmain.gsDbDbf.Execute "Delete From TmpHourly"
        End If
    Else
        Xmain.gsDbDbf.Execute "Select * into TmpHourly From Monthly_Hourly Where 1 =2 "
    End If
    mRs.Close
    
    Dim mDays As String
    mDays = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text)
    
    msql = "Select Employee.PfAppl,Employee.Profappl," _
            & " Abs(Case When Sum(H.Days)> 26 then 26 Else Sum(H.Days) End) as Pdays,Employee.EmpCompid  as Compid," _
            & " Employee.Deptno as Dept,Employee.Postno,Employee.CateNo,Employee.EMpType, " _
            & " Employee.GradeNo,H.EmpID as Empid,H.Shift as Shift," _
            & " Employee.Basic as Rate,employee.Basic as Basic,Sum(days) as Days," _
            & " Sum(Case When Left(Right(H.Regular, 2), 1) >= 5 then Round(H.Regular, 0) else Round(H.Regular, 2) end) +Sum(Case When Left(Right(H.OT1, 2), 1) >= 5 then Round(H.Ot1, 0) else Round(H.OT1, 2) end) as TotHours," _
            & " Sum(Case When Left(Right(H.Regular, 2), 1) >= 5 then Round(H.Regular, 0) else Round(H.Regular, 2) end) as Worked, Sum(Case When Left(Right(H.OT1, 2), 1) >= 5 then Round(H.Ot1, 0) else Round(H.OT1, 2) end) as Ot1  into tempSal" _
            & " From Hourlyatten H Inner Join Employee on H.EmpID = Employee.EmpID " _
            & " Where Mondate='" & MMddYY(CDate(mDate)) & "'" _
            & " Group By H.EmpID,H.Shift,Employee.Empid," _
            & " Employee.Deptno,Employee.Postno,Employee.CateNo,Employee.EMpType,Employee.GradeNo," _
            & " Employee.Basic, Employee.PfAppl, Employee.ProfAppl,Employee.EmpCompid"
    
    
    Xmain.gsDbDbf.Execute msql
    
    msql = "Select TempSal.Worked,Tempsal.Ot1,Tempsal.EmpId,Compid,Dept,Postno,Cateno,Emptype,Gradeno," _
           & " Shift,Basic as Basicrate,Rate,days as Pdays, " _
           & " Tothours,Basic*days as Basic,Case When Pfappl = 0 then 0 else " _
           & " (Basic*pdays)*12/100 end as PF,0 as Ptax " _
           & " ,days*3 as Food,0 as GrossSal, " _
           & " 0 as OtherAmt into tempSal1 from TempSal " _
           
  
    Xmain.gsDbDbf.Execute msql
    'Modify as per new suraj's new changes in salary calculation on date 21-01-2014
    ' msql = "Select Worked,Ot1,EmpId,Dept,Postno,Cateno,Emptype,gradeno,Shift,BasicRate,Rate,Pdays," _
    '        & "Tothours,Basic,PTax,PF,Food,GrossSal,Case When GrossSal-Basic<0 then 0 else " _
    '        & "GrossSal-Basic End as OtherAmt From tempSal1 "
    
            msql = " Select Worked,Ot1,Tempsal1.EmpId,tempsal1.Dept,Postno,Cateno,Emptype,gradeno,Shift,BasicRate,Rate,Pdays," _
                & " Tothours,0 as Bonus, " _
                & " PTax,PF,0 as Food,GrossSal,basicrate as Basic1,Basic,Case When GrossSal-Basic<0 then 0 else " _
                & " GrossSal-Basic End as OtherAmt From tempSal1 " _
                & " Left outer join AddOnMas on tempsal1.empid = addonmas.empid" _
                & " Left outer join Dept on tempsal1.Dept = Dept.DeptNo" _
                & " Where TempSal1.Empid <>'' " _

            If ChkLocation.Enabled = True And CmbLocation.Text <> "" Then
                msql = msql + " And F003 = '" + CmbLocation.Text + "'"
            End If
            If ChkDivision.Enabled = True And CmbDivision.Text <> "" Then
                msql = msql + " And F007 = '" + CmbDivision.Text + "'"
            End If
            If ChkDept.Enabled = True And CmbDepartment.Text <> "" Then
                msql = msql + " And Dept.Dept = '" + CmbDepartment.Text + "'"
            End If
            If chkShift.Enabled = True And CmbShift.Text <> "" Then
                msql = msql + " And F013 = '" + CmbShift.Text + "'"
            End If

    
    mRs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mRs.EOF <> True Then
        Do While mRs.EOF <> True
            Dim mAddnew As New ADODB.Recordset, mAddnew1 As New ADODB.Recordset
            mEmpId = mRs.Fields("Empid")
            If CheckNextMonth <> True Then
                'mAddnew1.Open "Select Mondate From Monthly where Mondate='" & MMddYY(CDate(FrmSalaryUpdate.mDate)) & "' And EmpID='" & mRs!Empid & "' And Branch = '" + Xmain.gsCurBranch + "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                'If mAddnew1.EOF = False Then
                
                
                    Xmain.gsDbDbf.Execute "Delete From TmpMonthly Where Mondate='" & MMddYY(CDate(FrmSalaryUpdate.mDate)) & "' And EmpID='" & mRs!Empid & "' And Branch = 'HO'"
                    Xmain.gsDbDbf.Execute "Delete From TmpHourly Where Mondate='" & MMddYY(CDate(FrmSalaryUpdate.mDate)) & "' And EmpID='" & mRs!Empid & "' And Branch = 'HO'"
                'End If
                'If mAddnew1.EOF = True Then
                 If Val(mRs!Tothours) <> 0 Then
                    OpenRsAdd mAddnew, "TmpMonthly"
                    With mAddnew
                         .AddNew
                         NullValueCheck mAddnew
                            !Branch = "HO"
                            !Empid = mRs!Empid
                            !AssYear = dbcYr.Text
                            !mondate = MMddYY(CDate(mDate))
                            !Dept = mRs!Dept
                            !Post = mRs!Postno
                            !Emptype = mRs!Emptype
                            !Grade = mRs!Gradeno
                            
                            Dim mRecordSet As New ADODB.Recordset, mPfAmtEmp As Double, mPfAmtComp As Double
                            Dim X As Integer
                            X = 1
                            
                            Dim LeaveDays As Double, Presentday As Double, PublicHoliday As Double
                            Dim WeekHoliday As Double, MonthDays As Double, absent As Double
                            
                            LeaveDays = 0
                            Presentday = mRs!Pdays
                            PublicHoliday = 0
                            WeekHoliday = 0
                            MonthDays = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text)
                            absent = Val(MonthDays) - Val(Presentday)
                            
                            mRecordSet.Open "Select * from EmpAllowDeduct where Branch ='" & Xmain.gsCurBranch & "' and Type=1 And Empid ='" + !Empid + "' order by Code", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
                            
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    Dim mEq As String
                                    mEq = mRecordSet!Equation
                                    If InStr(1, UCase(mEq), "LEAVEDAYS") <> 0 Then
                                        mEq = Replace(UCase(mEq), "LEAVEDAYS", LeaveDays)
                                    End If
                                    If InStr(1, UCase(mEq), "PRESENTDAY") <> 0 Then
                                        mEq = Replace(UCase(mEq), "PRESENTDAY", Presentday)
                                    End If
                                    If InStr(1, UCase(mEq), "PUBLICHOLIDAY") <> 0 Then
                                        mEq = Replace(UCase(mEq), "PUBLICHOLIDAY", PublicHoliday)
                                    End If
                                    If InStr(1, UCase(mEq), "WEEKHOLIDAY") <> 0 Then
                                        mEq = Replace(UCase(mEq), "WEEKHOLIDAY", WeekHoliday)
                                    End If
                                    If InStr(1, UCase(mEq), "HOLIDAYS") <> 0 Then
                                        mEq = Replace(UCase(mEq), "HOLIDAYS", 0)
                                    End If
                                    If InStr(1, UCase(mEq), "MONTHDAYS") <> 0 Then
                                        mEq = Replace(UCase(mEq), "MONTHDAYS", MonthDays)
                                    End If
                                    If InStr(1, UCase(mEq), "BASIC") <> 0 Then
                                        mEq = Replace(UCase(mEq), "BASIC", mRs!Basic1)
                                    End If
                                    
                                    If InStr(1, UCase(mEq), "V1") <> 0 Then
                                        mEq = Replace(UCase(mEq), "V1", 0)
                                    End If
                                    
                                    If InStr(1, UCase(mEq), "-V4") <> 0 Then
                                        mEq = Replace(UCase(mEq), "-V4", 0)
                                    End If
                                    
                                    Dim mAmt As Double
                                    mAmt = FindValue("Select " + mEq + "")
                                    !Basic = mRs!Basicrate
                                    If X = 1 Then
                                        !All1 = Round(mAmt, 2)
                                        !AllAmt1 = Round(mAmt, 2)
                                        '!Basic = mRs!Basic1 * 40 / 100
                                        '!Basic = Round(mAmt, 2)
                                    ElseIf X = 2 Then
                                        !All2 = Round(mAmt, 2)
                                        !AllAmt2 = Round(mAmt, 2)
                                    ElseIf X = 3 Then
                                        !All3 = Round(mAmt, 2)
                                        !AllAmt3 = Round(mAmt, 2)
                                    ElseIf X = 4 Then
                                        !All4 = Round(mAmt, 2)
                                        !AllAmt4 = Round(mAmt, 2)
                                    ElseIf X = 5 Then
                                        !All5 = Round(mAmt, 2)
                                        !AllAmt5 = Round(mAmt, 2)
                                    ElseIf X = 6 Then
                                        !All6 = Round(mAmt, 2)
                                        !AllAmt6 = Round(mAmt, 2)
                                    ElseIf X = 7 Then
                                        !All7 = Round(mAmt, 2)
                                        !AllAmt7 = Round(mAmt, 2)
                                    ElseIf X = 8 Then
                                        !All8 = Round(mAmt, 2)
                                        !AllAmt8 = Round(mAmt, 2)
                                    ElseIf X = 9 Then
                                        !All9 = Round(mAmt, 2)
                                        !AllAmt9 = Round(mAmt, 2)
                                    ElseIf X = 10 Then
                                        !All10 = Round(mAmt, 2)
                                        !AllAmt10 = Round(mAmt, 2)
                                    ElseIf X = 11 Then
                                        !All11 = Round(mAmt, 2)
                                        !AllAmt11 = Round(mAmt, 2)
                                    ElseIf X = 12 Then
                                        !All12 = Round(mAmt, 2)
                                        !AllAmt12 = Round(mAmt, 2)
                                    ElseIf X = 13 Then
                                        !All13 = Round(mAmt, 2)
                                        !AllAmt13 = Round(mAmt, 2)
                                    ElseIf X = 14 Then
                                        !All14 = Round(mAmt, 2)
                                        !AllAmt14 = Round(mAmt, 2)
                                    ElseIf X = 15 Then
                                        !All15 = Round(mAmt, 2)
                                        !AllAmt15 = Round(mAmt, 2)
                                    ElseIf X = 16 Then
                                        !All16 = Round(mAmt, 2)
                                        !AllAmt16 = Round(mAmt, 2)
                                    ElseIf X = 17 Then
                                        !All17 = Round(mAmt, 2)
                                        !AllAmt17 = Round(mAmt, 2)
                                    ElseIf X = 18 Then
                                        !All18 = Round(mAmt, 2)
                                        !AllAmt18 = Round(mAmt, 2)
                                    ElseIf X = 19 Then
                                        !All19 = Round(mAmt, 2)
                                        !AllAmt19 = Round(mAmt, 2)
                                    ElseIf X = 20 Then
                                        !All20 = Round(mAmt, 2)
                                        !AllAmt20 = Round(mAmt, 2)
                                    End If
                                    
                                    Dim mSaldate As String, mMonth As String
                                    mMonth = Month(!mondate) + 1
                                    mSaldate = "07" + "/"
                                    mSaldate = mSaldate + CStr(mMonth) + "/"
                                    mSaldate = mSaldate + CStr(Year(!mondate))
                                    !saldate = Format(mSaldate, "DD-MMM-YYYY")
                                    X = X + 1
                                    mRecordSet.MoveNext
                                Loop
                            End If
                            mRecordSet.Close
                            
                            '!AllAmt1 = mRs!Basic1 * 40 / 100
                            '!AllAmt2 = mRs!Basic1 * 20 / 100
                            '!AllAmt3 = mRs!Basic1 * 15 / 100
                            '!Allamt4 = mRs!Basic1 * 10 / 100
                            '!Allamt5 = mRs!Basic1 * 5 / 100
                            '!Allamt6 = mRs!Basic1 * 10 / 100
                            '!AllAmt7 = mRs!Bonus
                            
                            'PF Amount
                            mRecordSet.Open "Select * from TfatCompInfo", Xmain.gsDbSet, adOpenDynamic, adLockReadOnly
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If !Basic > mRecordSet.Fields("PfUpLimit") Then
                                        mPfAmtEmp = 1800
                                        mPfAmtComp = 1800
                                    Else
                                        mPfAmtEmp = Round(!AllAmt1 * Val(mRecordSet.Fields("PfEmp")) / 100, 2)
                                        mPfAmtComp = Round(!AllAmt1 * Val(mRecordSet.Fields("PfComp")) / 100, 2)
                                    End If
                                    mRecordSet.MoveNext
                                Loop
                            End If
                            mRecordSet.Close
                            If FindValue("Select Isnull(PfAppl,0) From Employee Where Empid = " & mRs!Empid & " And Branch = 'HO'") = "1" Then
                                !PFAmtEmp = Val(mPfAmtEmp)
                                !PfAmtComp = Val(mPfAmtComp)
                            End If
                          
                          'ESIC
                            Dim mESICEmp As Double, mESICComp As Double
                            mRecordSet.Open "Select * from TfatCompInfo", Xmain.gsDbSet, adOpenDynamic, adLockReadOnly
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If !Basic >= mRecordSet.Fields("ESICLow") Then
                                        mESICEmp = !Basic * Val(mRecordSet.Fields("ESICEmp")) / 100
                                        mESICComp = !Basic * Val(mRecordSet.Fields("ESICComp")) / 100
                                    End If
                                    mRecordSet.MoveNext
                                Loop
                            End If
                            mRecordSet.Close
                            
                            If FindValue("Select Isnull(ESICAppl,0) From Employee Where Empid = " & mRs!Empid & " And Branch = 'HO'") = "1" Then
                                !EsicEmp = mESICEmp
                                !ESICComp = mESICComp
                            End If
                            Dim saldate As String
                            saldate = DateAdd("d", 1, mDate)
                            
                            !saldate = saldate
                            !Presentday = mRs!Pdays
                            
                            !TotalAllow = !AllAmt1 + !AllAmt2 + !AllAmt3 + !AllAmt4 + !AllAmt5 + !AllAmt6
                            
                            If InStr(1, mRs!OT1, ".") <> 0 Then
                                !OT1 = IIf(Left(Right(mRs!OT1, 2), 1) >= 5, Round(mRs!OT1, 0), Round(mRs!OT1, 2))
                            Else
                                !OT1 = mRs!OT1
                            End If
                            If InStr(1, mRs!Worked, ".") <> 0 Then
                                !RegHr = IIf(Left(Right(mRs!Worked, 2), 1) >= 5, Round(mRs!Worked, 0), Round(mRs!Worked, 2))
                            Else
                                !RegHr = mRs!Worked
                            End If
                            'Prof Tax
                            Dim mPTax As Double
                            mRecordSet.Open "Select * from PfMaster Where BRanch = 'HO'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                            If mRecordSet.EOF <> True Then
                                Do While mRecordSet.EOF <> True
                                    If !TotalAllow <= mRecordSet.Fields("HighPf") And !TotalAllow >= mRecordSet.Fields("LowPf") Then
                                        mPTax = mRecordSet.Fields("ProfAmt")
                                    End If
                                    mRecordSet.MoveNext
                                Loop
                            End If
                            mRecordSet.Close
                            If FindValue("Select Isnull(ProfAppl,0) From Employee Where Empid = " & mRs!Empid & " And Branch = 'HO'") = "1" Then
                                !Proftax = Val(mPTax)
                            End If
                            !SalType = "S"
                            
                            !DedAmt2 = mRs!Food
                            !Totalded = !PFAmtEmp + !Proftax + mRs!Food + !EsicEmp
                            !NetSalary = !TotalAllow - !Totalded
                            !Category = mRs!cateno
                            .Update
                            .Close
                    End With
                    
                    OpenRsAdd mAddnew, "TmpHourly"
                    With mAddnew
                         .AddNew
                         NullValueCheck mAddnew
                            !Branch = "HO"
                            !Empid = mRs!Empid
                            !mondate = MMddYY(CDate(mDate))
                            '!Regular = mRs!Worked
                            !RegularRt = mRs!Basicrate
                            '!OT1 = mRs!OT1
                            If InStr(1, mRs!OT1, ".") <> 0 Then
                                !OT1 = IIf(Left(Right(mRs!OT1, 2), 1) >= 5, Round(mRs!OT1, 0), Round(mRs!OT1, 2))
                            Else
                                !OT1 = mRs!OT1
                            End If
                            If InStr(1, mRs!Worked, ".") <> 0 Then
                                !Regular = IIf(Left(Right(mRs!Worked, 2), 1) >= 5, Round(mRs!Worked, 0), Round(mRs!Worked, 2))
                            Else
                                !Regular = mRs!Worked
                            End If
                            !Ot1rt = mRs!Basicrate
                            !SalType = "S"
                           '!Lastupdatedate = Format(Now, "dd-mmm-yyyy")
                         .Update
                         .Close
                    End With
                    
                    Xmain.gsDbDbf.Execute "Delete From MonthlyLeave Where Mondate='" & MMddYY(CDate(FrmSalaryUpdate.mDate)) & "' And EmpID='" & mRs!Empid & "' And Branch = 'HO'"
                    Dim mWH As String, mWholiday As String
                    
                    Dim mStartdate As String, mEndDate As String
                    mStartdate = Year(FrmSalaryUpdate.mDate)
                    mStartdate = mStartdate + "-" + CStr(Month(FrmSalaryUpdate.mDate))
                    mStartdate = mStartdate + "-" + "01"
                    
                    mEndDate = Format(FrmSalaryUpdate.mDate, "YYYY-MM-DD")
                    
                    mWholiday = FindValue("Select WKHoli1 From Employee Where Empid = '" + mRs!Empid + "' And Branch ='HO'")
                    If mWholiday <> "(none)" Then
                        msql = " Declare @startdate datetime " _
                        & " Declare @enddate datetime" _
                        & " Declare @count int" _
                        & " set @count=0" _
                        & " set @startdate='" + mStartdate + "'" _
                        & " set @enddate='" + mEndDate + "'" _
                        & "     while @startdate<=@enddate" _
                        & "     Begin" _
                        & "         IF DatePart(WEEKDAY,@startdate) = 1" _
                        & "            SET @count=@count+1" _
                        & "         SET @startdate=DateAdd(d,1,@startdate)" _
                        & "     End" _
                        & " select @count"
                        
                        mRecordSet.Open msql, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                        If mRecordSet.EOF <> True Then
                            mWH = mRecordSet.Fields(0)
                        End If
                        mRecordSet.Close
                        If Val(mWH) <> 0 Then
                        OpenRsAdd mAddnew, "MonthlyLeave"
                        With mAddnew
                             .AddNew
                             NullValueCheck mAddnew
                                !Branch = "HO"
                                !Empid = mRs!Empid
                                !mondate = MMddYY(CDate(mDate))
                                !Type = "WH"
                                !Days = mWH
                                !SalType = "S"
                                !EnteredBy = FrmPassWord.gUser
                                !AuthIds = !EnteredBy
                                !Authorise = "A00"
                             .Update
                             .Close
                        End With
                        Else
                            mWH = 0
                        End If
                    End If
                    OpenRsAdd mAddnew, "MonthlyLeave"
                    With mAddnew
                         .AddNew
                         NullValueCheck mAddnew
                            !Branch = "HO"
                            !Empid = mRs!Empid
                            !mondate = MMddYY(CDate(mDate))
                            !Type = "P"
                            !Days = Presentday
                            !SalType = "S"
                            !EnteredBy = FrmPassWord.gUser
                            !AuthIds = !EnteredBy
                            !Authorise = "A00"
                         .Update
                         .Close
                    End With
                    
                    OpenRsAdd mAddnew, "MonthlyLeave"
                    With mAddnew
                         .AddNew
                         NullValueCheck mAddnew
                            !Branch = "HO"
                            !Empid = mRs!Empid
                            !mondate = MMddYY(CDate(mDate))
                            !Type = "A"
                            !Days = Val(MonthDays) - Val(Presentday)
                            !SalType = "S"
                            !EnteredBy = FrmPassWord.gUser
                            !AuthIds = !EnteredBy
                            !Authorise = "A00"
                         .Update
                         .Close
                    End With
                    OpenRsAdd mAddnew, "MonthlyLeave"
                    With mAddnew
                         .AddNew
                         NullValueCheck mAddnew
                            !Branch = "HO"
                            !Empid = mRs!Empid
                            !mondate = MMddYY(CDate(mDate))
                            !Type = "AP"
                            !Days = Val(Presentday) + Val(mWH)
                            !SalType = "S"
                            !EnteredBy = FrmPassWord.gUser
                            !AuthIds = !EnteredBy
                            !Authorise = "A00"
                         .Update
                         .Close
                    End With
                 End If
                 'mAddnew1.Close
                 'End If
             End If
                mRs.MoveNext
        Loop
        'MsgBox "Successfully Updated", vbOKOnly + vbInformation
        mRs.Close
        
        mRs.Open "Select T.Empid,E.Ename+' '+E.Efname +' '+Esname as EmpName,Dept.Dept,Post.Post,T.AllAmt1 as Basic,T.ALLAMT2 as HRA," _
               & " T.AllAmt3 as Conv,T.ALLAMT4 as Charges,T.ALLAMT5 as Medical,T.ALLAMT6 as Other,'-'," _
               & " T.DEDAmt2 as Food,0 as OtherDed,0 as TDSDed,Round(cast(T.PfAmtEmp as Float),2) as PfAmt,T.ProfTax,TotalAllow,TotalDed,NetSalary from TMpMonthly T" _
               & " Inner Join EMployee E On T.Empid = E.Empid" _
               & " Inner Join Dept on T.Dept = Dept.DeptNo" _
               & " Inner Join Post on T.Post = Post.PostNo  ", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        i = 1
        GridData.Cols = 20
        GridData.TextMatrix(0, 1) = "Empid"
        GridData.TextMatrix(0, 2) = "Emp Name"
        GridData.TextMatrix(0, 3) = "Dept"
        GridData.TextMatrix(0, 4) = "Post"
        GridData.TextMatrix(0, 5) = "Basic"
        GridData.TextMatrix(0, 6) = "HRA "
        GridData.TextMatrix(0, 7) = "Conv"
        GridData.TextMatrix(0, 8) = "Charges"
        GridData.TextMatrix(0, 9) = "Medical"
        GridData.TextMatrix(0, 10) = "Other"
        GridData.TextMatrix(0, 11) = "-"
        GridData.TextMatrix(0, 12) = "Food"
        GridData.TextMatrix(0, 13) = "OtherDed"
        GridData.TextMatrix(0, 14) = "TDSAmt"
        GridData.TextMatrix(0, 15) = "PFAmt"
        GridData.TextMatrix(0, 16) = "ProfTax"
        GridData.TextMatrix(0, 17) = "TotalAllow"
        GridData.TextMatrix(0, 18) = "TotalDed"
        GridData.TextMatrix(0, 19) = "Net Salary"
        
    
        If mRs.EOF <> True Then
            Do While mRs.EOF <> True
                GridData.TextMatrix(i, 1) = mRs.Fields(0)
                GridData.TextMatrix(i, 2) = mRs.Fields(1)
                GridData.TextMatrix(i, 3) = mRs.Fields(2)
                GridData.TextMatrix(i, 4) = mRs.Fields(3)
                GridData.TextMatrix(i, 5) = mRs.Fields(4)
                GridData.TextMatrix(i, 6) = mRs.Fields(5)
                GridData.TextMatrix(i, 7) = mRs.Fields(6)
                GridData.TextMatrix(i, 8) = mRs.Fields(7)
                GridData.TextMatrix(i, 9) = mRs.Fields(8)
                GridData.TextMatrix(i, 10) = mRs.Fields(9)
                GridData.TextMatrix(i, 11) = mRs.Fields(10)
                GridData.TextMatrix(i, 12) = mRs.Fields(11)
                GridData.TextMatrix(i, 13) = mRs.Fields(12)
                GridData.TextMatrix(i, 14) = mRs.Fields(13)
                GridData.TextMatrix(i, 15) = mRs.Fields(14)
                GridData.TextMatrix(i, 16) = mRs.Fields(15)
                GridData.TextMatrix(i, 17) = mRs.Fields(16)
                GridData.TextMatrix(i, 18) = mRs.Fields(17)
                GridData.TextMatrix(i, 19) = mRs.Fields(18)
                i = i + 1
                GridData.Rows = GridData.Rows + 1
                mRs.MoveNext
            Loop
            GridData.Rows = GridData.Rows - 1
        Else
            GridData.Clear
        End If
        mRs.Close
        GridData.ColWidth(0) = 0
        GridData.ColWidth(1) = 700
        GridData.ColWidth(2) = 3000
        GridData.ColWidth(3) = 1300
        GridData.ColWidth(4) = 1300
        GridData.ColWidth(5) = 1000
        GridData.ColWidth(6) = 1000
        GridData.ColWidth(15) = 1000
        GridData.ColWidth(16) = 1000
    Else
        MsgBox "No Data Found", vbOKOnly + vbInformation
    End If
    
    'Unload Me
End Sub

Private Sub cmdRefresh_Click()
        Dim mRs As New ADODB.Recordset
       mRs.Open "Select T.Empid,E.Ename+' '+E.Efname +' '+Esname as EmpName,Dept.Dept,Post.Post,T.AllAmt1 as Basic,T.ALLAMT2 as HRA," _
               & " T.AllAmt3 as Conv,T.ALLAMT4 as Charges,T.ALLAMT5 as Medical,T.ALLAMT6 as Other,'-'," _
               & " T.DEDAmt2 as Food,0 as OtherDed,T.TdsAmt as TDSDed,Cast(T.PfAmtEmp as Varchar) as PfAmt,T.ProfTax,TotalAllow,TotalDed,NetSalary from TMpMonthly T" _
               & " Inner Join EMployee E On T.Empid = E.Empid" _
               & " Inner Join Dept on T.Dept = Dept.DeptNo" _
               & " Inner Join Post on T.Post = Post.PostNo  ", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        
        
                i = 1
        GridData.Cols = 20
        GridData.TextMatrix(0, 1) = "Empid"
        GridData.TextMatrix(0, 2) = "Emp Name"
        GridData.TextMatrix(0, 3) = "Dept"
        GridData.TextMatrix(0, 4) = "Post"
        GridData.TextMatrix(0, 5) = "Basic"
        GridData.TextMatrix(0, 6) = "HRA "
        GridData.TextMatrix(0, 7) = "Conv"
        GridData.TextMatrix(0, 8) = "Charges"
        GridData.TextMatrix(0, 9) = "Medical"
        GridData.TextMatrix(0, 10) = "Other"
        GridData.TextMatrix(0, 11) = "-"
        GridData.TextMatrix(0, 12) = "Food"
        GridData.TextMatrix(0, 13) = "OtherDed"
        GridData.TextMatrix(0, 14) = "TDSAmt"
        GridData.TextMatrix(0, 15) = "PFAmt"
        GridData.TextMatrix(0, 16) = "ProfTax"
        GridData.TextMatrix(0, 17) = "TotalAllow"
        GridData.TextMatrix(0, 18) = "TotalDed"
        GridData.TextMatrix(0, 19) = "Net Salary"
        
    
        If mRs.EOF <> True Then
            Do While mRs.EOF <> True
                GridData.TextMatrix(i, 1) = mRs.Fields(0)
                GridData.TextMatrix(i, 2) = mRs.Fields(1)
                GridData.TextMatrix(i, 3) = mRs.Fields(2)
                GridData.TextMatrix(i, 4) = mRs.Fields(3)
                GridData.TextMatrix(i, 5) = mRs.Fields(4)
                GridData.TextMatrix(i, 6) = mRs.Fields(5)
                GridData.TextMatrix(i, 7) = mRs.Fields(6)
                GridData.TextMatrix(i, 8) = mRs.Fields(7)
                GridData.TextMatrix(i, 9) = mRs.Fields(8)
                GridData.TextMatrix(i, 10) = mRs.Fields(9)
                GridData.TextMatrix(i, 11) = mRs.Fields(10)
                GridData.TextMatrix(i, 12) = mRs.Fields(11)
                GridData.TextMatrix(i, 13) = mRs.Fields(12)
                GridData.TextMatrix(i, 14) = mRs.Fields(13)
                GridData.TextMatrix(i, 15) = mRs.Fields(14)
                GridData.TextMatrix(i, 16) = mRs.Fields(15)
                GridData.TextMatrix(i, 17) = mRs.Fields(16)
                GridData.TextMatrix(i, 18) = mRs.Fields(17)
                GridData.TextMatrix(i, 19) = mRs.Fields(18)
                i = i + 1
                GridData.Rows = GridData.Rows + 1
                mRs.MoveNext
            Loop
            GridData.Rows = GridData.Rows - 1
        Else
            GridData.Clear
            GridData.Rows = 1
        End If
        mRs.Close
        
End Sub

Private Sub cmdSave_Click()
    Xmain.gsDbDbf.BeginTrans
    If FindValue("Select Mondate From Monthly Where Mondate in (Select mondate From TmpMonthly) And Empid In (Select Distinct Empid From TmpMonthly) ") = "" Then
        Xmain.gsDbDbf.Execute "Insert into Monthly Select * From TmpMonthly"
        Xmain.gsDbDbf.Execute "Insert into Monthly_Hourly Select * From TmpHourly"
    Else
        Xmain.gsDbDbf.Execute "Delete from Monthly Where MOndate In (select Mondate From Tmpmonthly)  And Empid In (Select Distinct Empid From TmpMonthly) "
        Xmain.gsDbDbf.Execute "Delete from Monthly_Hourly Where MOndate In (select Mondate From Tmpmonthly)  And Empid In (Select Distinct Empid From TmpMonthly) "
        
        Xmain.gsDbDbf.Execute "Insert into Monthly select * From TmpMonthly"
        Xmain.gsDbDbf.Execute "Insert into MOnthly_Hourly Select * From TmpHourly"
    End If
    Xmain.gsDbDbf.CommitTrans
    GridData.Clear
End Sub

Private Sub Form_Load()
    Me.Left = 500
    Me.Top = 500
    
    dbcMonth.ListIndex = Month(Date) - 1
    dbcYr.Text = Year(Date)
    
    
     Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    Dim rsFind As New ADODB.Recordset
    'F007 Location
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F003' order by DFT", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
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
        .Open "Select Distinct F007 From Addonmas Where ISNULL(F007,'')<>'' order by F007", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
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

    'Department
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dept From Dept Order By Dept", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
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
    
    'shift
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct f013 From Addonmas  order by f013", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        'cmbItemName.Clear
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
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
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
            XStd.nMsgBox "Next Month's Slip Is Already Prepared, So You Can't Delete It", vbCritical + vbOKOnly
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
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open xSqlstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If rs.RecordCount > 0 Then FindValue = rs.Fields(0)
    rs.Close
End Function


Private Sub GridData_DblClick()
    Dim mRow As Integer, mCol As Integer
    mRow = GridData.RowSel
    mCol = GridData.ColSel
    GridData.Col = mCol
    GridData.Row = mRow
    If mCol = 14 And FindValue("Select TdsAppl From Employee Where Empid = '" + GridData.TextMatrix(mRow, 1) + "' And Branch ='HO'") = 1 Then
        TxtValue.Text = ""
        GridData.TextMatrix(mRow, 14) = ""
        If GridData.TextMatrix(mRow, mCol) <> "" Then TxtValue.Text = GridData.TextMatrix(mRow, mCol)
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

Private Sub TxtValue_Click()
       GridData.TextMatrix(mRow, mCol) = TxtValue.Text
End Sub

Private Sub TxtValue_KeyDown(KeyCode As Integer, Shft As Integer)
          If KeyCode = 13 Then
             If TxtValue.Text <> "" Then
                    TxtValue.Visible = False
                    GridData.TextMatrix(GridData.Row, GridData.Col) = Val(TxtValue.Text)
                    If Val(TxtValue.Text) <> 0 Then
                        Xmain.gsDbDbf.Execute "Update TmpMonthly Set TDSAmt = " & Val(GridData.TextMatrix(GridData.Row, GridData.Col)) & " Where Empid = '" + GridData.TextMatrix(GridData.Row, 1) + "'"
                        Xmain.gsDbDbf.Execute "Update TmpMonthly Set TotalDed = TotalDed+" & Val(GridData.TextMatrix(GridData.Row, GridData.Col)) & "  Where Empid = '" + GridData.TextMatrix(GridData.Row, 1) + "'"
                        Xmain.gsDbDbf.Execute "Update TmpMonthly Set NetSalary = TotalAllow-TotalDed  Where Empid = '" + GridData.TextMatrix(GridData.Row, 1) + "'"
                    End If
                    
                    GridData.Row = mRow
                    mCol = 1
                    GridData.ColSel = 1
                    cmdRefresh_Click
             Else
                    TxtValue.Visible = False
                    mCol = 1
                    GridData.RowSel = mRow
                    GridData.ColSel = 1
                    GridData.Col = 1
                    GridData.Row = mRow
            End If
       End If
End Sub
