VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{4FA875B7-EC86-11D4-91BA-000021F158E4}#1.0#0"; "NumberC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmSalaryPost 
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
   Begin VB.CommandButton CmdPending 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Pending for Bill"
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
      Left            =   4920
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   1920
      Width           =   1695
   End
   Begin VB.Frame FrameProcess 
      BackColor       =   &H80000018&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Segoe UI Semibold"
         Size            =   9.75
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   825
      Left            =   4800
      TabIndex        =   20
      Top             =   3120
      Visible         =   0   'False
      Width           =   2775
      Begin VB.Image Img4 
         Height          =   585
         Left            =   240
         Picture         =   "FrmSalaryPost.frx":0000
         Top             =   120
         Width           =   585
      End
      Begin VB.Image Img3 
         Height          =   585
         Left            =   240
         Picture         =   "FrmSalaryPost.frx":0730
         Top             =   135
         Width           =   585
      End
      Begin VB.Image Img1 
         Height          =   585
         Left            =   240
         Picture         =   "FrmSalaryPost.frx":0E6E
         Top             =   135
         Width           =   585
      End
      Begin VB.Shape Shape4 
         BorderColor     =   &H000080FF&
         BorderWidth     =   3
         Height          =   825
         Left            =   0
         Top             =   0
         Width           =   2775
      End
      Begin VB.Label LblWait 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Please Wait..."
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   240
         Left            =   1080
         TabIndex        =   21
         Top             =   285
         Width           =   1350
      End
      Begin VB.Image Img2 
         Height          =   585
         Left            =   240
         Picture         =   "FrmSalaryPost.frx":15AD
         Top             =   135
         Width           =   585
      End
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   -120
      ScaleHeight     =   585
      ScaleWidth      =   14265
      TabIndex        =   16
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
         TabIndex        =   17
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
         TabIndex        =   18
         Top             =   165
         Width           =   1095
      End
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      ForeColor       =   &H80000008&
      Height          =   1095
      Left            =   120
      ScaleHeight     =   1065
      ScaleWidth      =   12945
      TabIndex        =   4
      Top             =   720
      Width           =   12975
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
         ItemData        =   "FrmSalaryPost.frx":1CE6
         Left            =   1695
         List            =   "FrmSalaryPost.frx":1D0E
         Style           =   2  'Dropdown List
         TabIndex        =   13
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
         ItemData        =   "FrmSalaryPost.frx":1D4E
         Left            =   1665
         List            =   "FrmSalaryPost.frx":1DBE
         TabIndex        =   12
         Text            =   "Combo1"
         Top             =   600
         Width           =   1095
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
         ItemData        =   "FrmSalaryPost.frx":1E9A
         Left            =   4800
         List            =   "FrmSalaryPost.frx":1EA4
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   8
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
         Left            =   3240
         TabIndex        =   7
         Top             =   600
         Width           =   1335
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
         ItemData        =   "FrmSalaryPost.frx":1EB1
         Left            =   4800
         List            =   "FrmSalaryPost.frx":1EBB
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
         TabIndex        =   15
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
         TabIndex        =   14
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
         Picture         =   "FrmSalaryPost.frx":1EC8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1247764
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Salary Paid/Unpaid"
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
      Caption         =   "&Generate"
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
      Top             =   1920
      Width           =   1695
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   12000
      TabIndex        =   9
      Top             =   1920
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmSalaryPost.frx":2686
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1443422
   End
   Begin Numbers.NumberC TxtValue 
      Height          =   345
      Left            =   1425
      TabIndex        =   10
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
      Height          =   6015
      Left            =   120
      TabIndex        =   11
      Top             =   2520
      Width           =   12975
      _ExtentX        =   22886
      _ExtentY        =   10610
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
   Begin XButtons.XButton Command2 
      Height          =   465
      Left            =   10680
      TabIndex        =   19
      Top             =   1920
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "Transfer"
      Picture         =   "FrmSalaryPost.frx":2BD8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1443422
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   9360
      TabIndex        =   23
      Top             =   1920
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmSalaryPost.frx":344A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1443422
   End
End
Attribute VB_Name = "FrmSalaryPost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public mDate As String, mEmpId As String

Private Sub cmdCancel_Click()
    GridData.Clear
    GridData.Rows = 2
    dbcMonth.Enabled = True
    dbcYr.Enabled = True
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub CmdGenerate_Click()
    dbcMonth.Enabled = False
    dbcYr.Enabled = False
    FrameProcess.Visible = True
    Dim mrs As New ADODB.Recordset, msql As String
    mDate = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text) & "/" & CStr(dbcMonth.ListIndex) + 1 & "/" & dbcYr.Text
    mFilterSql = " Mondate='" & MMddYY(CDate(mDate)) & "' And SalType = 'S'"
    
    msql = "Select name from Sysobjects where name ='TempSal1'"
    mrs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mrs.EOF <> True Then
    If mrs.Fields(0) <> "" Then
        Xmain.gsDbDbf.Execute "Drop table TempSal1"
    End If
    End If
    mrs.Close
'    If CheckPfNo = True Then
'        MsgBox "PF blank found!!!!", vbOKOnly + vbCritical
'        Exit Sub
'    End If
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
    msql = "Select Employee.Empid,Employee.Name,Post.Name as Post,Dept.Name as   Dept,Addon@E.F007 as Location,(Select Paid From SalaryPaidStatus Where Empid =monthly.empid and mon ='" + dbcMonth.Text + "' and yr='" + dbcYr.Text + "') as Status," _
        & " Monthly.basic,Monthly.Allamt2 as OtherAmt,Monthly.allamt3 as Bonus1,(Monthly.TotalAllow) as GrossSal," _
        & " Monthly.PfAmtEMP as PF,Monthly.Proftax as Ptax,Monthly.Ded2 as Food,DedAmt3 as Adv,Monthly.TotalAllow," _
        & " Isnull(Monthly.PfAmtEMP,0)+Isnull(Monthly.Proftax,0)+Isnull(Monthly.Ded2,0)+DedAmt3 as  totDed," _
        & " Cast(Monthly.NetSalary as Decimal(14,2)) as NetSalary,F005 as Contractor,Monthly.PresentDay,F019 " _
        & " From  Monthly   Inner JOIN Employee  on Employee.EmpID  = Monthly.EmpID  Inner JOIN EmpCategory  on EmpCategory.CateNo = Employee.Cateno " _
        & " Inner JOIN Post on Post.Code = Monthly.Post  Inner JOIN Dept on Dept.Code = Monthly.Dept " _
        & "  Inner JOIN Grade on Grade.GradeNo = Monthly.Grade  inner join Addon@E on Addon@E.Code = Employee.Empid" _
        & " Where Monthly.Empid<>'' and monthly.mondate= '" + Format(mDate, "DD-MMM-YYYY") + "' "
    
    If ChkLocation.Enabled = True And CmbLocation.Text <> "" Then
        msql = msql + " And F007 = '" + CmbLocation.Text + "'"
   End If
   If ChkContractor.Enabled = True And CmbContractor.Text <> "" Then
        msql = msql + " And F005 = '" + CmbContractor.Text + "'"
   End If
   msql = msql + " order by monthly.Empid"
   mrs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        i = 1
        GridData.Cols = 21
        GridData.TextMatrix(0, 1) = "Empid"
        GridData.TextMatrix(0, 0) = "Name"
        GridData.TextMatrix(0, 2) = "Emp Name"
        GridData.TextMatrix(0, 4) = "Dept"
        GridData.TextMatrix(0, 3) = "Post"
        GridData.TextMatrix(0, 5) = "Location"
        'GridData.TextMatrix(0, 19) = ""
        GridData.TextMatrix(0, 6) = "Status"
        GridData.TextMatrix(0, 7) = "Basic"
        GridData.TextMatrix(0, 8) = "Other Amt"
        GridData.TextMatrix(0, 9) = "Bonus"
        GridData.TextMatrix(0, 10) = "Gross Sal"
        
        GridData.TextMatrix(0, 11) = "PFAmt"
        GridData.TextMatrix(0, 12) = "ProfTax"
        GridData.TextMatrix(0, 13) = "Food"
        GridData.TextMatrix(0, 14) = "OtherDed"
        
        GridData.TextMatrix(0, 15) = "TotalAllow"
        GridData.TextMatrix(0, 16) = "TotalDed"
        GridData.TextMatrix(0, 17) = "Net Salary"
        GridData.TextMatrix(0, 18) = "Contractor"
        GridData.TextMatrix(0, 19) = "PresentDays"
        GridData.TextMatrix(0, 20) = "Acc No"
        GridData.FixedCols = 2
        If mrs.EOF <> True Then
            Do While mrs.EOF <> True
                GridData.TextMatrix(i, 0) = mrs.Fields(1)
                GridData.TextMatrix(i, 1) = mrs.Fields(0)
                GridData.TextMatrix(i, 2) = mrs.Fields(1)
                GridData.TextMatrix(i, 3) = mrs.Fields(2)
                GridData.TextMatrix(i, 4) = mrs.Fields(3)
                GridData.TextMatrix(i, 5) = mrs.Fields(4)
                GridData.TextMatrix(i, 6) = IIf(IsNull(mrs.Fields(5)) = True, "", mrs.Fields(5))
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
                GridData.TextMatrix(i, 18) = IIf(IsNull(mrs.Fields(17)) = True, "", mrs.Fields(17))
                
                If IsNull(mrs.Fields(5)) = True Then
                    GridData.TextMatrix(i, 6) = "Yes"
                Else
                    GridData.TextMatrix(i, 6) = mrs.Fields(5)
                End If
                GridData.TextMatrix(i, 19) = mrs.Fields(18)
                GridData.TextMatrix(i, 20) = mrs.Fields(19)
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
        FrameProcess.Visible = False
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

Private Sub CmdPending_Click()
                dbcMonth.Enabled = False
                dbcYr.Enabled = False
                Dim mRec As New ADODB.Recordset
                
                Dim mEmpidsnew As String
                mEmpidsnew = ""
                Dim mR As New ADODB.Recordset
                mR.Open "Select empids From CVoucher  Where Mon = '" + dbcMonth.Text + "' And Yr = '" + dbcYr.Text + "' And Contractor = '" + CmbContractor.Text + "'  ", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
                
                Do While mR.EOF <> True
                     If mR!Empids <> "" Then
                        If mEmpidsnew = "" Then
                            mEmpidsnew = mR!Empids
                        Else
                            mEmpidsnew = mEmpidsnew + "," + mR!Empids
                        End If
                    End If
                    mR.MoveNext
                Loop
                mR.Close
                
                
                
                mstr = "Select Empid,Name,GrossSal" _
                    & "   from SalaryPaidStatus" _
                    & " Where Mon = '" + dbcMonth.Text + "' And Yr = '" + dbcYr.Text + "' And Contractor = '" + CmbContractor.Text + "' and Paid='Yes'"
                    
                    If CmbLocation.Text <> "" Then
                        mstr = mstr + " And Location = '" + CmbLocation.Text + "'"
                    End If
                    If mEmpidsnew <> "" Then
                        mstr = mstr + " and Empid not in (" + mEmpidsnew + ") "
                    End If
                mRec.Open mstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
                If mRec.EOF <> True Then
                    Set GridData.DataSource = mRec
                End If
                mRec.Close
                
End Sub

Private Sub cmdSave_Click()
    If GridData.Cols = 4 Or GridData.Cols = 3 Then Exit Sub
   Xmain.gsDbDbf.BeginTrans
    'Dim i As Integer
        Dim i As Integer, mrs As New ADODB.Recordset
        For i = 1 To GridData.Rows - 1
             
            mstr = "Delete From SalaryPaidStatus Where Empid ='" + GridData.TextMatrix(i, 1) + "' and mon ='" + dbcMonth.Text + "' and yr='" + dbcYr.Text + "'"
            Xmain.gsDbDbf.Execute mstr
            OpenRsAdd mrs, "SalaryPaidStatus"
            mrs.AddNew
            NullValueCheck mrs
            mrs!Empid = GridData.TextMatrix(i, 1)
            mrs!Name = GridData.TextMatrix(i, 2)
            mrs!Dept = GridData.TextMatrix(i, 4)
            mrs!Post = GridData.TextMatrix(i, 3)
            mrs!Location = GridData.TextMatrix(i, 5)
            mrs!PresentDays = Val(GridData.TextMatrix(i, 19))
            mrs!Basic = Val(GridData.TextMatrix(i, 7))
            mrs!OtherAmt = Val(GridData.TextMatrix(i, 8))
            mrs!Bonus = Val(GridData.TextMatrix(i, 9))
            mrs!GrossSal = Val(GridData.TextMatrix(i, 10))
            
            mrs!PFAMt = Val(GridData.TextMatrix(i, 11))
            mrs!Proftax = Val(GridData.TextMatrix(i, 12))
            mrs!Food = Val(GridData.TextMatrix(i, 13))
            mrs!OtherDed = Val(GridData.TextMatrix(i, 14))
            
            mrs!TotalAllow = Val(GridData.TextMatrix(i, 15))
            mrs!TotalDed = Val(GridData.TextMatrix(i, 16))
            mrs!NetSalary = Val(GridData.TextMatrix(i, 17))
            mrs!Contractor = CStr(GridData.TextMatrix(i, 18))
            mrs!Paid = GridData.TextMatrix(i, 6)
            mrs!Accno = GridData.TextMatrix(i, 20)
            mrs!Mon = dbcMonth.Text
            mrs!Yr = dbcYr.Text
            mrs.Update
            mrs.Close
            
        Next
    Xmain.gsDbDbf.CommitTrans
    MsgBox "Records saved"
    GridData.Clear
    GridData.Rows = 2
End Sub

Private Sub Command2_Click()
  Dim Excel As Excel.Application, WorkBook As WorkBook, wSheet As Worksheet, mFactor As Currency, mRow As Integer, mcol As Integer
    FrameProcess.Visible = True
    Set Excel = New Excel.Application
    Set WorkBook = Excel.Workbooks.Add
    Set wSheet = WorkBook.ActiveSheet
    With wSheet.Rows
        'Report Heading
        mRow = 1
        .Font.Name = GridData.Font.Name
        .Font.Size = GridData.Font.Size
        Dim n As Integer, i As Integer
        For i = 0 To GridData.Rows - 1
            mcol = 0
            For n = 1 To GridData.Cols - 1
                .Cells(mRow, n) = GridData.TextMatrix(i, n)
            Next
            mRow = mRow + 1
        Next
        wSheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True
    FrameProcess.Visible = False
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
    dbcMonth.ListIndex = Month(Date) - 1
    dbcYr.Text = Year(Date)
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'SalaryPaidStatus'") = "" Then
            Xmain.gsDbDbf.Execute "Create Table SalaryPaidStatus (Empid varchar(10),Name nVarchar(254),Dept nvarchar(100),Post nVarchar(100),Location nVarchar(100),PresentDays MOney,Basic MOney,OtherAmt Money,Bonus MOney,GrossSal Money,PFAmt Money,ProfTax Money,Food Money,OtherDed Money,TotalAllow Money,TotalDed Money,NetSalary Money,Contractor nVarchar(100),Paid nVarchar(3),Mon nVarchar(3),Yr nVarchar(4))"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'SalaryPaidStatus' and Column_Name='Accno'") = "" Then
            Xmain.gsDbDbf.Execute "Alter Table SalaryPaidStatus Add Accno varchar(100)"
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
    If mcol = 6 Then
       ' TxtValue.Text = ""
        If GridData.TextMatrix(mRow, 6) = "Yes" Then
            GridData.TextMatrix(mRow, 6) = "No"
        Else
            GridData.TextMatrix(mRow, 6) = "Yes"
        End If
        'If GridData.TextMatrix(mRow, mCol) <> "" Then TxtValue.Text = GridData.TextMatrix(mRow, mCol)
        'TxtValue.Move GridData.Left + GridData.CellLeft, GridData.Top + GridData.CellTop, GridData.CellWidth
        'TxtValue.Visible = True
        'TxtValue.SetFocus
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
'Private Sub TxtValue_Click()
'       GridData.TextMatrix(mRow, mCol) = TxtValue.Text
'End Sub
'Private Sub TxtValue_KeyDown(KeyCode As Integer, Shft As Integer)
'       If KeyCode = 13 Then
'             If TxtValue.Text <> "" Then
'                    TxtValue.Visible = False
'                    GridData.TextMatrix(GridData.Row, GridData.Col) = Val(TxtValue.Text)
'                    If Val(TxtValue.Text) > Val(GridData.TextMatrix(GridData.Row, 15)) Then
'                        MsgBox "Deduction not accept more than Totalallowance", vbOKOnly + vbInformation
'                        GridData.TextMatrix(GridData.Row, GridData.Col) = 0
'                        Exit Sub
'                    ElseIf Val(TxtValue.Text) <> 0 Then
'                        Xmain.gsDbDbf.Execute "Update TmpMonthly Set DedAmt3 = " & Val(GridData.TextMatrix(GridData.Row, GridData.Col)) & " Where Empid = '" + GridData.TextMatrix(GridData.Row, 1) + "'"
'                        Xmain.gsDbDbf.Execute "Update TmpMonthly Set TotalDed = PfAmtEmp + ProfTax + TdsAmt + DedAmt2 +" & Val(GridData.TextMatrix(GridData.Row, GridData.Col)) & "  Where Empid = '" + GridData.TextMatrix(GridData.Row, 1) + "'"
'                        Xmain.gsDbDbf.Execute "Update TmpMonthly Set NetSalary = TotalAllow-TotalDed  Where Empid = '" + GridData.TextMatrix(GridData.Row, 1) + "'"
'                    End If
'                    GridData.Row = mRow
'                    mCol = 1
'                    GridData.ColSel = 1
'                    cmdRefresh_Click
'                    GridData.SetFocus
'             Else
'                    TxtValue.Visible = False
'                    mCol = 1
'                    GridData.RowSel = mRow
'                    GridData.ColSel = 1
'                    GridData.Col = 1
'                    GridData.Row = mRow
'            End If
'       End If
'End Sub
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

