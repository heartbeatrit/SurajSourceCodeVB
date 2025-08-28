VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmPickTime 
   Appearance      =   0  'Flat
   BackColor       =   &H0080FFFF&
   Caption         =   "Pick time from biomatrix machine"
   ClientHeight    =   6810
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10965
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6810
   ScaleWidth      =   10965
   WindowState     =   2  'Maximized
   Begin VB.CheckBox ChkStatus 
      BackColor       =   &H0080FFFF&
      Height          =   240
      Left            =   6240
      TabIndex        =   16
      Top             =   720
      Width           =   255
   End
   Begin VB.CheckBox Chkfilter 
      BackColor       =   &H0080FFFF&
      Height          =   240
      Left            =   6240
      TabIndex        =   15
      Top             =   240
      Width           =   255
   End
   Begin VB.ComboBox CmbStatus 
      Height          =   360
      Left            =   6600
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   720
      Width           =   2415
   End
   Begin VB.ComboBox CmbFilter 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   6600
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   240
      Width           =   4935
   End
   Begin VB.ComboBox CmbLeave 
      Height          =   360
      IntegralHeight  =   0   'False
      Left            =   2880
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   1680
      Visible         =   0   'False
      Width           =   735
   End
   Begin MSComCtl2.DTPicker dtpto 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "MM/dd/yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   3
      EndProperty
      Height          =   375
      Left            =   1080
      TabIndex        =   4
      Top             =   720
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   112852993
      CurrentDate     =   41086
   End
   Begin MSComCtl2.DTPicker dtpfrom 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "MM/dd/yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   3
      EndProperty
      Height          =   375
      Left            =   1080
      TabIndex        =   3
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   112852993
      CurrentDate     =   41086
   End
   Begin VB.TextBox txtYear 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   3600
      TabIndex        =   2
      Text            =   "2011"
      Top             =   -1200
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtMonth 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2760
      TabIndex        =   1
      Text            =   "11"
      Top             =   -1200
      Visible         =   0   'False
      Width           =   615
   End
   Begin XButtons.XButton cmdPick 
      Height          =   750
      Left            =   2760
      TabIndex        =   7
      Top             =   240
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1323
      ForeColor       =   0
      Caption         =   "  Fetch Data"
      Picture         =   "FrmPickTime.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   721728
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Griddata 
      Height          =   8295
      Left            =   240
      TabIndex        =   9
      Top             =   1320
      Width           =   13935
      _ExtentX        =   24580
      _ExtentY        =   14631
      _Version        =   393216
      RowHeightMin    =   400
      BackColorFixed  =   12648447
      BackColorBkg    =   12632256
      GridColorUnpopulated=   14737632
      AllowUserResizing=   3
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton CmdUpdate 
      Height          =   870
      Left            =   12360
      TabIndex        =   10
      Top             =   240
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   1535
      ForeColor       =   0
      Caption         =   "&Update in Tfat"
      Picture         =   "FrmPickTime.frx":03D2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   721728
   End
   Begin XButtons.XButton CmdRefresh 
      Height          =   390
      Left            =   9360
      TabIndex        =   17
      Top             =   720
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   688
      ForeColor       =   0
      Caption         =   "&Refresh"
      Picture         =   "FrmPickTime.frx":0924
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   721728
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Status"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4320
      TabIndex        =   13
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Employee Selection "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4320
      TabIndex        =   12
      Top             =   240
      Width           =   1935
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "To"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   720
      Width           =   375
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "From"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Pick Data of the Month"
      Height          =   495
      Left            =   600
      TabIndex        =   0
      Top             =   -1200
      Visible         =   0   'False
      Width           =   2175
   End
End
Attribute VB_Name = "FrmPickTime"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
   Dim mMondate As String, i As Integer, mMonthDay As Integer
   Public mDate As String
   Public mRow As Integer, mCol As Integer
Private Sub CmdError_Click()
    Dim mStr As String
    Dim mFrmdate As String, mTodate As String

    mFrmdate = Format(dtpfrom.value, "yyyy/mm/dd")
    mTodate = Format(dtpto.value, "yyyy/mm/dd")

    mStr = " Select Empid,(select name From Employee where Empid = HoursDetails.EmpID) as Name,Convert(varchar(10),aDate,103) as AttnDate,EmpIn,EmpOut,Case When Empout = 0 then 0 else abs(Cast(Cast(DateDiff(HH,Replace(EmpIn,'.',':'),replace(EmpOut,'.',':')) as Varchar)+'.'+  " _
        & " Cast(right(DateDiff(MINUTE,Replace(EmpIn,'.',':'),replace(EmpOut,'.',':')),2)as Varchar) as Money)) End as Dif1," _
        & " EmpIn1,EmpOut1," _
        & " Case When Empout1<>0.00 then Abs(Cast(Cast(DateDiff(HH,Replace(EmpIn1,'.',':'),replace(EmpOut1,'.',':')) as Varchar)+'.'+ " _
        & " Cast(right(DateDiff(MINUTE,Replace(EmpIn1,'.',':'),replace(EmpOut1,'.',':')),2)as Varchar) as Money)) else 0 end as Dif2, " _
        & " EmpIn2,EmpOut2," _
        & " Case When Empout2<>0.00 then abs(Cast(Cast(DateDiff(HH,Replace(EmpIn2,'.',':'),replace(EmpOut2,'.',':')) as Varchar)+'.'+" _
        & " Cast(right(DateDiff(MINUTE,Replace(EmpIn2,'.',':'),replace(EmpOut2,'.',':')),2)as Varchar) as Money)) else 0 end as Dif3," _
        & " EmpIn3,EmpOut3," _
        & " Case When Empout3<>0.00 then abs(Cast(Cast(DateDiff(HH,Replace(EmpIn3,'.',':'),replace(EmpOut3,'.',':')) as Varchar)+'.'+" _
        & " Cast(right(DateDiff(MINUTE,Replace(EmpIn3,'.',':'),replace(EmpOut3,'.',':')),2)as Varchar) as Money)) else 0 end as Dif4," _
        & " EmpIn4,EmpOut4," _
        & " Case When Empout4<>0.00 then abs(Cast(Cast(DateDiff(HH,Replace(EmpIn4,'.',':'),replace(EmpOut4,'.',':')) as Varchar)+'.'+" _
        & " Cast(right(DateDiff(MINUTE,Replace(EmpIn4,'.',':'),replace(EmpOut4,'.',':')),2)as Varchar) as Money)) else 0 end as Dif5" _
        & " from HoursDetails Where Adate between '" + Format(mFrmdate, "dd-mmm-yyyy") + "' And '" + Format(mTodate, "dd-mmm-yyyy") + "' Order By EmpID,aDate"
    
    Dim rsEmp As New ADODB.Recordset
    rsEmp.Open mStr, Cnndatabase, adOpenDynamic, adLockReadOnly
    If rsEmp.EOF <> True Then
        Set Griddata.DataSource = rsEmp
        Griddata.ColWidth(0) = 0
        Griddata.ColWidth(1) = 1000
        Griddata.ColWidth(2) = 2500
        Griddata.ColWidth(3) = 1200
        Griddata.ColWidth(4) = 900
        Griddata.ColWidth(5) = 900
        Griddata.ColWidth(6) = 900
        Griddata.ColWidth(7) = 900
        Griddata.ColWidth(8) = 900
        Griddata.ColWidth(9) = 900
        Griddata.ColWidth(10) = 900
    End If
    rsEmp.Close
    
End Sub

Private Sub Chkfilter_Click()
    If Chkfilter.value = 1 Then
        CmbFilter.Enabled = True
    Else
        CmbFilter.Enabled = False
    End If
End Sub

Private Sub ChkStatus_Click()
    If ChkStatus.value = 1 Then
        CmbStatus.Enabled = True
    Else
        CmbStatus.Enabled = False
    End If
End Sub

Private Sub CmbLeave_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        mRow = Griddata.RowSel
        mCol = Griddata.ColSel
        
        
        If CmbLeave.Text = "CL" Or CmbLeave.Text = "PL" Or CmbLeave.Text = "SL" Then
            If FindValue("Select Sum(days) From DailyLeave Where Type ='CL' And Empid ='" + Griddata.TextMatrix(mRow, 0) + "'") <> 0 And CmbLeave.Text = "CL" Then
                MsgBox "Only One CL allow for this month", vbOKOnly + vbInformation
                CmbLeave.Text = "A"
                CmbLeave.SetFocus
            ElseIf FindValue("Select Sum(days) From DailyLeave Where Type ='SL' And Empid ='" + Griddata.TextMatrix(mRow, 0) + "'") <> 0 And CmbLeave.Text = "SL" Then
                MsgBox "Only One SL allow for this month", vbOKOnly + vbInformation
                CmbLeave.Text = "A"
                CmbLeave.SetFocus
            ElseIf FindValue("Select Sum(days) From DailyLeave Where Type ='PL' And Empid ='" + Griddata.TextMatrix(mRow, 0) + "'") <> 0 And CmbLeave.Text = "PL" Then
                MsgBox "Only One PL allow for this month", vbOKOnly + vbInformation
                CmbLeave.Text = "A"
                CmbLeave.SetFocus
            Else
                If FindValue("Select Count(*) From HoursDetailsNew Where HWserial ='CL' And Empid ='" + Griddata.TextMatrix(mRow, 0) + "'") <> 0 And CmbLeave.Text = "CL" Then
                    MsgBox "Only One CL allow for this month", vbOKOnly + vbInformation
                    CmbLeave.Text = "A"
                    CmbLeave.SetFocus
                    Exit Sub
                ElseIf FindValue("Select Count(*) From HoursDetailsNew Where hwserial ='SL' And Empid ='" + Griddata.TextMatrix(mRow, 0) + "'") <> 0 And CmbLeave.Text = "SL" Then
                    MsgBox "Only One SL allow for this month", vbOKOnly + vbInformation
                    CmbLeave.Text = "A"
                    CmbLeave.SetFocus
                    Exit Sub
                ElseIf FindValue("Select Count(*) From HoursDetailsNew Where hwserial ='PL' And Empid ='" + Griddata.TextMatrix(mRow, 0) + "'") <> 0 And CmbLeave.Text = "PL" Then
                    MsgBox "Only One PL allow for this month", vbOKOnly + vbInformation
                    CmbLeave.Text = "A"
                    CmbLeave.SetFocus
                    Exit Sub
                End If
                If Griddata.TextMatrix(mRow, 0) <> "" Then
                    Griddata.TextMatrix(mRow, 4) = CmbLeave.Text
                    If CmbLeave.Text = "CL" Then
                        Cnndatabase.Execute "Update HoursDetailsNew Set Hwserial ='" + CmbLeave.Text + "',Days=0.50 Where Empid = '" + Griddata.TextMatrix(mRow, 0) + "' And Adate= '" + Format(Griddata.TextMatrix(mRow, 2), "dd-mmm-yyyy") + "'"
                    Else
                        Cnndatabase.Execute "Update HoursDetailsNew Set Hwserial ='" + CmbLeave.Text + "',Days=0.75 Where Empid = '" + Griddata.TextMatrix(mRow, 0) + "' And Adate= '" + Format(Griddata.TextMatrix(mRow, 2), "dd-mmm-yyyy") + "'"
                    End If
                End If
                CmbLeave.Visible = False
            End If
        Else
            If Griddata.TextMatrix(mRow, 0) <> "" Then Griddata.TextMatrix(mRow, 4) = CmbLeave.Text
            CmbLeave.Visible = False
        End If
    End If
End Sub

Private Sub CmbLeave_LostFocus()
        mRow = Griddata.RowSel
        mCol = Griddata.ColSel
        If CmbLeave.Text = "CL" Or CmbLeave.Text = "PL" Or CmbLeave.Text = "SL" Then
            If FindValue("Select Sum(days) From DailyLeave Where Type ='CL' And Empid ='" + Griddata.TextMatrix(mRow, 0) + "'") <> 0 Then
                MsgBox "Only One CL allow for this month", vbOKOnly + vbInformation
                CmbLeave.Text = "A"
                'CmbLeave.SetFocus
            ElseIf FindValue("Select Sum(days) From DailyLeave Where Type ='SL' And Empid ='" + Griddata.TextMatrix(mRow, 0) + "'") <> 0 Then
                MsgBox "Only One SL allow for this month", vbOKOnly + vbInformation
                CmbLeave.Text = "A"
                'CmbLeave.SetFocus
            ElseIf FindValue("Select Sum(days) From DailyLeave Where Type ='PL' And Empid ='" + Griddata.TextMatrix(mRow, 0) + "'") <> 0 Then
                MsgBox "Only One PL allow for this month", vbOKOnly + vbInformation
                CmbLeave.Text = "A"
                'CmbLeave.SetFocus
            Else
                Griddata.TextMatrix(mRow, 4) = CmbLeave.Text
                CmbLeave.Visible = False
            End If
            
        Else
            Griddata.TextMatrix(mRow, 4) = CmbLeave.Text
            CmbLeave.Visible = False
        End If
End Sub
Private Sub cmdPick_Click()
    Dim mFrmdate As String, mTodate As String
   ' If IsDate(MMddYY("01-" + txtMonth.Text + "-" + txtYear.Text)) = False Then
   '     MsgBox "Entered month and year is not valid", vbOKOnly + vbInformation
   '     Exit Sub
   ' End If
    i = DateDiff("d", MMddYY(dtpfrom.value), MMddYY(dtpto.value))
    'mMonDate = MMddYY(DateAdd("d", i - 1, MMddYY("01-" + txtMonth.Text + "-" + txtYear.Text)))
    mMondate = FindValue("Select Convert(Varchar(10),Cast(DATEADD(s,-1,DATEADD(mm, DATEDIFF(m,0,'" & Format(dtpfrom.value, "dd-mmm-yyyy") & "')+1,0)) as DateTime),103) as MonDate")
    'mMonDate = DateAdd("mm", 30, dtpfrom.value)

    mMonthDay = i
    mMondate = Format(mMondate, "DD-MMM-YYYY")
    'mFrmDate = MMddYY(dtpfrom.value)
    'mTodate = MMddYY(dtpto.value)
'        Dim mFrmdate As String, mTodate As String

    mFrmdate = Format(dtpfrom.value, "yyyy/mm/dd")
    mTodate = Format(dtpto.value, "yyyy/mm/dd")
    
    If FindData("Monthly", "EMPID", "MonDate= '" + Format(mMondate, "dd-mmm-yyyy") + "'") <> "" Then
        MsgBox "Salary already entered of this month. You can't update it now.", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim rsData As New ADODB.Recordset, mSTime As String, mETime As String, merror As Boolean, rsEmp As New ADODB.Recordset, mTouchValue As String
    cnnAccess.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\Config.mdb;ms access;Pwd=arms2721954"
    
    mTouchValue = "0010104" + Format(FindValue("Select getdate()"), "yyyyhhmm")
    
    rsData.CursorLocation = adUseClient
    Dim mStrQuery As String
    'mStrQuery = "Select Distinct ECode,EDate from EmpAttendance where Month(EDate)='" + CStr(Val(txtMonth.Text)) + "' And Year(EDate)='" + CStr(Val(txtYear.Text)) + "' Order by ECode,EDate"
    mStrQuery = "Select * From EmpAttendance where Format(EDate,'yyyy/mm/dd') Between '" + mFrmdate + "' And '" + mTodate + "' Order by ECode,EDate,ETime"
    'mStrQuery = "Select Ecode,Edate From Empattendance where Edate Between '" + mFrmDate + "' And '" + mTodate + "' "
    ''Old Query ''
    rsData.Open mStrQuery, cnnAccess, adOpenStatic, adLockReadOnly, adCmdText
    ''New Change By Ramesh 26-06-2012''
    'rsData.Open mStrQuery, cnnAccess, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.RecordCount = 0 Then
        MsgBox "No Data found", vbOKOnly + vbInformation
        rsData.Close
        cnnAccess.Close
        Exit Sub
    End If
    
    Cnndatabase.Execute "If (Select count(*) From SysObjects where Name='TmpEmpAtted')>0 Begin Drop Table TmpEmpAtted End"
    Cnndatabase.Execute "Create Table TmpEmpAtted (EmpID Varchar(6),DocDate DateTime,WorkingDay Money) "
    'Dim rsEmp As New ADODB.Recordset
    If rsData.EOF <> True Then
    rsData.MoveFirst
    Do While rsData.EOF <> True
        rsEmp.CursorLocation = adUseClient
        rsEmp.Open "Select * from TmpEmpAtted where 1=2", Cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
        rsEmp.AddNew
        NullValueCheck rsEmp
        rsEmp!EmpId = rsData!ECode
        rsEmp!Docdate = rsData!EDate
        rsEmp!WorkingDay = Replace(rsData!etime, ":", ".")
        rsEmp.Update
        rsEmp.Close
        rsData.MoveNext
    Loop
    End If
    rsData.Close
    cnnAccess.Close
    Cnndatabase.Execute "If (Select count(*) From SysObjects where Name='HoursDetailsNew')>0 Begin Drop Table HoursDetailsNew End"
    Cnndatabase.Execute "Select * into HoursDetailsNew From HoursDetails Where 1 = 2 "
    
    If FindValue("Select count(*) From SysObjects where Name='HoursDetails1'") = "0" Then
        Cnndatabase.Execute "Select * into HoursDetails1 From HoursDetails Where 1 = 2 "
    End If
    mStrQuery = "Select Distinct Empid,Docdate From TmpEmpAtted Where Docdate Between '" + Format(mFrmdate, "dd-mmm-yyyy") + "' And '" + Format(mTodate, "dd-mmm-yyyy") + "' "
    rsData.Open mStrQuery, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF <> True Then
        Do While rsData.EOF <> True
            rsEmp.CursorLocation = adUseClient
            Dim b As Integer, a As Integer
            rsEmp.Open "Select * from TmpEmpAtted where Empid = '" + rsData!EmpId + "' And Docdate = '" + Format(rsData!Docdate, "dd-mmm-yyyy") + "' Order By WorkingDay", Cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
            If rsEmp.EOF <> True Then
                Do While rsEmp.EOF <> True
                    Dim rsEmp1 As New ADODB.Recordset
                    'If FindValue("Select Isnull(Empid,'') from HoursDetailsNew Where Empid = '" + "1" + rsemp!Empid + "' And Adate = '" + Format(rsData!Docdate, "dd-mmm-yyyy") + "'") = "" Then
                        rsEmp1.CursorLocation = adUseClient
                        rsEmp1.Open "Select * from HoursDetailsNew where 1=2", Cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
                        b = FindValue("Select Count(*) From TmpEmpAtted Where EMpid = '" + rsData!EmpId + "' And Docdate = '" + Format(rsData!Docdate, "dd-mmm-yyyy") + "'")
                        rsEmp1.AddNew
                        NullValueCheck rsEmp1
                        rsEmp1!EmpId = "1" + rsEmp!EmpId
                        rsEmp1!Adate = rsEmp!Docdate
                        rsEmp1!mondate = FindValue("Select DATEADD(d, -1, DATEADD(m, DATEDIFF(m, 0, '" & Format(rsEmp!Docdate, "dd-mmm-yyyy") & "') + 1, 0))")
                        rsEmp1!Authorise = "A00"
                        If b > 1 Then
                            For a = 1 To b
                                If a = 1 Then
                                    rsEmp1!EmpIn = rsEmp!WorkingDay
                                ElseIf a = 2 Then
                                    rsEmp.MoveNext
                                    rsEmp1!EmpOut = rsEmp!WorkingDay
                                ElseIf a = 3 Then
                                    rsEmp.MoveNext
                                    rsEmp1!Empin1 = rsEmp!WorkingDay
                                ElseIf a = 4 Then
                                    rsEmp.MoveNext
                                    rsEmp1!EmpOut1 = rsEmp!WorkingDay
                                ElseIf a = 5 Then
                                    rsEmp.MoveNext
                                    rsEmp1!Empin2 = rsEmp!WorkingDay
                                ElseIf a = 6 Then
                                    rsEmp.MoveNext
                                    rsEmp1!EmpOut2 = rsEmp!WorkingDay
                                ElseIf a = 7 Then
                                    rsEmp.MoveNext
                                    rsEmp1!Empin3 = rsEmp!WorkingDay
                                ElseIf a = 8 Then
                                    rsEmp.MoveNext
                                    rsEmp1!EmpOut3 = rsEmp!WorkingDay
                                ElseIf a = 9 Then
                                    rsEmp.MoveNext
                                    rsEmp1!Empin4 = rsEmp!WorkingDay
                                ElseIf a = 10 Then
                                    rsEmp1!EmpOut4 = rsEmp!WorkingDay
                                End If
                                
                            Next
                        Else
                            rsEmp1!EmpIn = rsEmp!WorkingDay
                        End If
                        rsEmp1!Shift = FindValue("Select Shift from employee where Branch = '" + gBranch + "' And Empid ='" + rsEmp1!EmpId + "'")
                        rsEmp1!Authids = gUser
                        rsEmp1!HWserial = gHWSerial
                        rsEmp1!HwSerial2 = gHWSerial
                        rsEmp1!Authorise = "A00"
                        rsEmp1.Update
                        rsEmp1.Close
                    'End If
                    rsEmp.MoveNext
                    Loop
            End If
            rsEmp.Close
            rsData.MoveNext
        Loop
    End If
    rsData.Close
    
    Dim mGatepassleave As String, mDiff As Integer, mWKday As String, mMinute As String
    Dim mWorkingMinute As String
    Dim mStr As String, mWSTime As String, mWETime As String
    
    mStr = "Select Distinct Empid,Adate From HoursDetailsNew Where  Adate between  '" + Format(mFrmdate, "dd-mmm-yyyy") + "' and '" + Format(mTodate, "dd-mmm-yyyy") + "'"
    rsData.Open mStr, Cnndatabase, adOpenDynamic, adLockReadOnly
    If rsData.EOF <> True Then
        Do While rsData.EOF <> True
                 mWKday = CStr(Val(DatePart("w", rsData!Adate)))
                 If mWKday = "2" Then
                     mWKday = "Mon"
                 ElseIf mWKday = "3" Then
                     mWKday = "Tue"
                 ElseIf mWKday = "4" Then
                     mWKday = "Wed"
                 ElseIf mWKday = "5" Then
                     mWKday = "Thu"
                 ElseIf mWKday = "6" Then
                     mWKday = "Fri"
                 ElseIf mWKday = "7" Then
                     mWKday = "Sat"
                 ElseIf mWKday = "1" Then
                     mWKday = "Sun"
                 End If
             
             mWSTime = FindValue("Select Top 1 " + mWKday + "From From EmpHoursSetup where EmpID='" + rsData!EmpId + "' And Branch='" + gBranch + "'")
             mWETime = FindValue("Select Top 1 " + mWKday + "To   From EmpHoursSetup where EmpID='" + rsData!EmpId + "' And Branch='" + gBranch + "'")
                 
'             If Val(mWSTime) = 0 Or Val(mWETime) = 0 Then GoTo mNext
                 
             mWSTime = Replace(mWSTime, ".", ":")
             mWETime = Replace(mWETime, ".", ":")
                 
            If Len(mWSTime) < 3 Then mWSTime = PAD(mWSTime, 2, "0") + ":00"
                 
            If Len(mWETime) < 3 Then mWETime = PAD(mWETime, 2, "0") + ":00"
                 
            mWSTime = PAD(mWSTime, 5, "0", False)
            mWETime = PAD(mWETime, 5, "0", False)
            
            
            If FindValue("Select Count(Empid) From EmpGatepass Where Empid = '" & rsData!EmpId & "' And Month(leavedate) = '" & Month(rsData!Adate) & "' And Year(leavedate) = ' " & Year(rsData!Adate) & "'") <= 2 Then
                mGatepassleave = Val(FindValue("Select IsNull(Sum(Cast(LeavePending as Int)),0) as mVal From EmpGatePass where EmpID='" + rsData!EmpId + "' and LeaveDate='" + MMddYY(rsData!Adate) + "' And Flag ='P'"))
            Else
                mGatepassleave = 0
            End If
                
            If Val(mGatepassleave) = 0 Then mGatepassleave = Val(FindValue("Select IsNull(Sum(Cast(LeavePending as Int)),0) as mVal From EmpGatePass where EmpID='" + rsData!EmpId + "' and LeaveDate='" + MMddYY(rsData!Adate) + "' and Flag ='O'"))
            
            If Val(FindValue("Select IsNull(Sum(Cast(LeavePending as Int)),0) as mVal From EmpGatePass where EmpID='" + rsData!EmpId + "' and LeaveDate='" + MMddYY(rsData!Adate) + "' and  Flag ='O'")) = 0 And Val(FindValue("Select IsNull(Sum(Cast(LeavePending as Int)),0) as mVal From EmpGatePass where EmpID='" + rsData!EmpId + "' and LeaveDate='" + MMddYY(rsData!Adate) + "' and  Flag ='OD'")) = 0 Then
                mWorkingMinute = DateDiff("n", "01-Apr-2011 " + mWSTime + ":00", "01-Apr-2011 " + mWETime + ":00")
                mWorkingMinute = mWorkingMinute
                mWorkingMinute = mWorkingMinute / 60
                
                mStr = "SELECT Empin,Empout,Empin1,Empout1,Empin2,Empout2,EmpIn3,Empout3,Empin4,Empout4," _
                      & " case when Empin<>0 and Empout<>0 then  Convert(VARCHAR,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(cast(Empout as Varchar),'.',':'), Replace(cast(Empin as varchar),'.',':')),'00:00:00'),108) else '0.00' end  as TDiff1," _
                      & "  Case when Empin1<>0 and Empout1<>0 then  Convert(VARCHAR,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(cast(Empout1 as Varchar),'.',':'), Replace(cast(Empin1 as varchar),'.',':')),'00:00:00'),108) else '0.00' end  as TDiff2, " _
                      & "  Case when Empin2<>0 and Empout2<>0 then  Convert(VARCHAR,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(cast(Empout2 as Varchar),'.',':'), Replace(cast(Empin2 as varchar),'.',':')),'00:00:00'),108) else '0.00' end  as TDiff3, " _
                      & "  Case when Empin3<>0 and Empout3<>0 then  Convert(VARCHAR,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(cast(Empout3 as Varchar),'.',':'), Replace(cast(Empin3 as varchar),'.',':')),'00:00:00'),108) else '0.00' end  as TDiff4, " _
                      & "  Case when Empin4<>0 and Empout4<>0 then  Convert(VARCHAR,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(cast(Empout4 as Varchar),'.',':'), Replace(cast(Empin4 as varchar),'.',':')),'00:00:00'),108) else '0.00' end  as TDiff5 " _
                      & "  From HoursdetailsNew Where Branch ='" + gBranch + "' And  Empid = '" + rsData!EmpId + "' And adate = '" + Format(rsData!Adate, "DD-mmm-YYYY") + "'"
                
                Dim rsdata1 As New ADODB.Recordset
                Dim mWorkhour As Double, mInTime As Double, mouttime As Double
                
                mWorkhour = 0
                mInTime = 0
                mouttime = 0
                rsdata1.Open mStr, Cnndatabase, adOpenStatic, adLockReadOnly
                
                If rsdata1.EOF <> True Then
                    Do While rsdata1.EOF <> True
                        mWorkhour = mWorkhour + Replace(Left(rsdata1!TDiff1, 5), ":", ".") + Replace(Left(rsdata1!TDiff2, 5), ":", ".") + Replace(Left(rsdata1!TDiff3, 5), ":", ".") + Replace(Left(rsdata1!TDiff4, 5), ":", ".") + Replace(Left(rsdata1!TDiff5, 5), ":", ".")
                        mInTime = rsdata1!EmpIn
                        mouttime = rsdata1!EmpOut
                        rsdata1.MoveNext
                    Loop
                End If
                rsdata1.Close
                
                If Val(mGatepassleave) <> 0 Then mGatepassleave = mGatepassleave / 60
                If Val(mGatepassleave) > 4 Then mGatepassleave = mGatepassleave - 4
                
                'mMinute = mMinute / 60
                'mMinute = mWorkhour * 60
                
                mWKday = "0"
                If Val(mGatepassleave) <> 0 Then
                    mGatepassleave = Round(mGatepassleave - FindValue("Select IsNull(Sum(Cast(EnteredBY as Int)),0)/60 as mVal From HoursDetailsNew where EmpID='" + rsData!EmpId + "' and Month(ADate) =Month('" + MMddYY(rsData!Adate) + "') "), 2)
                    If Val(mGatepassleave) > 4 Then
                        mWorkhour = mWorkhour - mGatepassleave
                    Else
                        mWorkhour = mWorkhour + mGatepassleave
                    End If
                    Dim mMin As String, MOut As String
                    mMin = FindValue("Select IsNull(LeaveFrom,0) as mVal From EmpGatePass where EmpID='" + rsData!EmpId + "' and LeaveDate='" + MMddYY(rsData!Adate) + "' and Flag ='P'")
                    MOut = FindValue("Select IsNull(LeaveTo,0) as mVal From EmpGatePass where EmpID='" + rsData!EmpId + "' and LeaveDate='" + MMddYY(rsData!Adate) + "' and Flag ='P'")
                    mMin = Replace(Left(mMin, 5), ":", ".")
                    MOut = Replace(Left(MOut, 5), ":", ".")
                    Cnndatabase.Execute "Update HoursDetailsNew Set Empin4 =" & mMin & ",EmpOut4 = " & MOut & " , Regular = " & mWorkhour & ",Worked = " & mWorkhour & ",EnteredBy = '" & mGatepassleave & "'  Where Adate = '" + Format(rsData!Adate, "dd-mmm-yyyy") + "' And Empid = '" & rsData!EmpId & "' "
                    
                Else
                ' addd new validation
                Dim mGatepassleavenew   As String
                    mGatepassleavenew = 0
                    mGatepassleave = Val(FindValue("Select IsNull(Sum(Cast(LeavePending as Int)),0)/60 as mVal From EmpGatePass where EmpID='" + rsData!EmpId + "' and LeaveDate='" + MMddYY(rsData!Adate) + "' And Flag ='P'"))
                    If mGatepassleave <> 0 Then
                        mGatepassleavenew = mGatepassleave + Val(FindValue("Select IsNull(Sum(Cast(EnteredBY as Int)),0)  as mVal From HoursDetailsNew where EmpID='" + rsData!EmpId + "'"))
                    End If
                    If Val(mGatepassleavenew) > 4 Then
                        mWorkhour = mWorkhour - mGatepassleave
                        mGatepassleave = 0
                    Else
                        mWorkhour = mWorkhour + mGatepassleave
                    End If
                    
                    mMin = FindValue("Select IsNull(LeaveFrom,0) as mVal From EmpGatePass where EmpID='" + rsData!EmpId + "' and LeaveDate='" + MMddYY(rsData!Adate) + "' and Flag ='P'")
                    MOut = FindValue("Select IsNull(LeaveTo,0) as mVal From EmpGatePass where EmpID='" + rsData!EmpId + "' and LeaveDate='" + MMddYY(rsData!Adate) + "' and Flag ='P'")
                    mMin = Replace(Left(mMin, 5), ":", ".")
                    MOut = Replace(Left(MOut, 5), ":", ".")
                    If Val(mGatepassleave) <> 0 Then Cnndatabase.Execute "Update HoursDetailsNew Set EnteredBy = '" & mGatepassleave & "', Empin4 =" & mMin & ",EmpOut4 = " & MOut & " , Regular = " & mWorkhour & ",Worked = " & mWorkhour & "  Where Adate = '" + Format(rsData!Adate, "dd-mmm-yyyy") + "' And Empid = '" & rsData!EmpId & "' "
                    mWorkhour = mWorkhour
                End If
                'mMinute = 9
                mMinute = mWorkhour
                If Val(mWorkingMinute) <> 0 Then
                     mDiff = (mMinute * 100 / mWorkingMinute)
                End If
                'mInTime = 12
                If mMinute > mWorkingMinute Then
                    If mInTime - Replace(mWSTime, ":", ".") < 1 Then
                        If Val(mMinute) < 4 Then
                            mWKday = "0"
                        ElseIf Val(mMinute) = 4 Then
                            mWKday = "0.50"
                        ElseIf Val(mMinute) > 5 Then
                            mWKday = "1"
                        End If
                    Else
                        mWKday = "0"
                    End If
               Else
                    If mInTime - Replace(mWSTime, ":", ".") < 1 Then
                        mWKday = "0"
                    Else
                        mWKday = "1"
                    End If
               End If
            If Dir(App.Path + "\TfatShiftUpdate.Inf") <> "" Then
               If mInTime < Replace(mWSTime, ":", ".") Then
                    mWKday = 0
               ElseIf mouttime < Replace(mWETime, ":", ".") Then
                    mWKday = 0
               End If
            End If
            
            Else
                If Val(mGatepassleave) <> 0 Then
                       mWorkhour = mWorkhour + mGatepassleave
                End If
                mWKday = "1"
            End If
            If Val(mWorkhour) = 0 Then mWKday = 0
                
            Cnndatabase.Execute "Update HoursDetailsNew Set Days =" & mWKday & ",Regular = " & mWorkhour & ",Worked = " & mWorkhour & "  Where Adate = '" + Format(rsData!Adate, "dd-mmm-yyyy") + "' And Empid = '" & rsData!EmpId & "' "
            
            rsData.MoveNext
        Loop
    End If
    rsData.Close
    
    
'
'    mStr = " Select Empid,(select name From Employee where Empid = HoursDetails.EmpID) as Name,Convert(varchar(10),aDate,103) as AttnDate,EmpIn,EmpOut,Case When Empout = 0 then 0 else abs(Cast(Cast(DateDiff(HH,Replace(EmpIn,'.',':'),replace(EmpOut,'.',':')) as Varchar)+'.'+  " _
'        & " Cast(right(DateDiff(MINUTE,Replace(EmpIn,'.',':'),replace(EmpOut,'.',':')),2)as Varchar) as Money)) End as Dif1," _
'        & " EmpIn1,EmpOut1," _
'        & " Case When Empout1<>0.00 then Abs(Cast(Cast(DateDiff(HH,Replace(EmpIn1,'.',':'),replace(EmpOut1,'.',':')) as Varchar)+'.'+ " _
'        & " Cast(right(DateDiff(MINUTE,Replace(EmpIn1,'.',':'),replace(EmpOut1,'.',':')),2)as Varchar) as Money)) else 0 end as Dif2, " _
'        & " EmpIn2,EmpOut2," _
'        & " Case When Empout2<>0.00 then abs(Cast(Cast(DateDiff(HH,Replace(EmpIn2,'.',':'),replace(EmpOut2,'.',':')) as Varchar)+'.'+" _
'        & " Cast(right(DateDiff(MINUTE,Replace(EmpIn2,'.',':'),replace(EmpOut2,'.',':')),2)as Varchar) as Money)) else 0 end as Dif3," _
'        & " EmpIn3,EmpOut3," _
'        & " Case When Empout3<>0.00 then abs(Cast(Cast(DateDiff(HH,Replace(EmpIn3,'.',':'),replace(EmpOut3,'.',':')) as Varchar)+'.'+" _
'        & " Cast(right(DateDiff(MINUTE,Replace(EmpIn3,'.',':'),replace(EmpOut3,'.',':')),2)as Varchar) as Money)) else 0 end as Dif4," _
'        & " EmpIn4,EmpOut4," _
'        & " Case When Empout4<>0.00 then abs(Cast(Cast(DateDiff(HH,Replace(EmpIn4,'.',':'),replace(EmpOut4,'.',':')) as Varchar)+'.'+" _
'        & " Cast(right(DateDiff(MINUTE,Replace(EmpIn4,'.',':'),replace(EmpOut4,'.',':')),2)as Varchar) as Money)) else 0 end as Dif5" _
'        & " from HoursDetails Where Adate between '" + Format(mFrmdate, "dd-mmm-yyyy") + "' And '" + Format(mTodate, "dd-mmm-yyyy") + "' Order By EmpID,aDate"
'
'           mStr = " SELECT Empid,(Select Name from Employee where branch = Hoursdetails.BRanch And Empid = Hoursdetails.Empid) as Name,Empin as Empin1,EmpOut as Empout1,Case when Empin<>0 and Empout<>0 then  Convert(VARCHAR,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(Empout,'.',':'), Replace(Empin,'.',':')),'00:00:00'),108) else '0.00' end  as TDiff1," _
'                       & "  Empin1 as Empin2,EmpOut1 as Empout2,Case when Empin1<>0 and Empout1<>0 then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(Empout1,'.',':'), Replace(Empin1,'.',':')),'00:00:00'),108) else '0.00' end as Tdiff2, " _
'                       & "  Empin2 as Empin3,EmpOut2 as Empout3,Case when Empin2<>0 and Empout2<>0 then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(Empout2,'.',':'), Replace(Empin2,'.',':')),'00:00:00'),108) else '0.00' end as Tdiff3," _
'                       & "  Empin3 as Empin4,EmpOut3 as Empout4,Case when Empin3<>0 and Empout4<>0 then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(Empout3,'.',':'), Replace(Empin3,'.',':')),'00:00:00'),108) else '0.00' end as Tdiff4," _
'                       & "  Empin4 as Empin5,EmpOut4 as Empout5,Case when Empin4<>0 and Empout4<>0 then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(Empout4,'.',':'), Replace(Empin4,'.',':')),'00:00:00'),108) else '0.00' end as Tdiff5" _
'                       & "  From Hoursdetails Where Branch = '" + gBranch + "' And Adate between '" + Format(mFrmdate, "dd-mmm-yyyy") + "' And '" + Format(mTodate, "dd-mmm-yyyy") + "' Order By EmpID,aDate"
         

        If FindValue("Select Name From Sysobjects Where Name = 'TmpAttendance' ") <> "" Then
            Cnndatabase.Execute "Drop Table TmpAttendance"
        End If

        mStr = "SELECT DATENAME(DW,aDate) as WName,Employee.WKHoli1,Employee.WKholi2,Adate,Employee.Empid,Employee.Name as Name, " _
             & " Isnull(Cast(Empin as Varchar),'') as Empin1,Isnull(Cast(EmpOut as Varchar),'') as Empout1,Case when Empin<>0 and Empout<>0 then Convert(VARCHAR,DATEADD(SECOND, " _
             & " - DATEDIFF(SECOND, Replace(cast(Empout as Varchar),'.',':'), Replace(cast(Empin as Varchar),'.',':')),'00:00:00'),108) else '0.00' end   as TDiff1, " _
             & "  Isnull(cast(Empin1 as Varchar),'') as Empin2,Isnull(Cast(EmpOut1 as Varchar),'') as Empout2,Case when Empin1<>0 and Empout1<>0 then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(cast(Empout1 as Varchar),'.',':'), " _
             & "  Replace(cast(Empin1 as Varchar),'.',':')),'00:00:00'),108) else '0.00' end as Tdiff2," _
             & "  Isnull(Cast(Empin2 as Varchar),'') as Empin3,Isnull(Cast(EmpOut2 as Varchar),'') as Empout3,Case when Empin2<>0 and Empout2<>0 " _
             & "  then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(cast(Empout2 as Varchar),'.',':'), Replace(cast(Empin2 as Varchar),'.',':')),'00:00:00'),108) else '0.00' end as Tdiff3, " _
             & "  Isnull(Cast(Empin3 as Varchar),'') as Empin4,Isnull(Cast(EmpOut3 as Varchar),'') as Empout4,Case when Empin3<>0 and Empout4<>0 then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(Cast(Empout3 as Varchar),'.',':')," _
             & "  Replace(cast(Empin3 as Varchar),'.',':')),'00:00:00'),108) else '0.00' end as Tdiff4," _
             & "   Isnull(cast(Empin4 as Varchar),'') as Empin5,Isnull(Cast(EmpOut4 as Varchar),'') as Empout5, Case when Empin4<>0 and Empout4<>0 then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(Cast(Empout4 as Varchar),'.',':'), " _
             & "  Replace(cast(Empin4 as Varchar),'.',':')),'00:00:00'),108) else '0.00' end as Tdiff5,Case When days = 0 then 'A' Else (Case When Regular = 4 and days<>0  then 'H' Else (case When days<>0 And Regular>4 Then 'P' Else ' ' End)  End)End as Stat Into TmpAttendance  From Employee Left outer join HoursDetailsNew on " _
             & "  Employee.Empid = HoursDetailsNew.EmpID And Adate between '" + Format(mFrmdate, "dd-mmm-yyyy") + "' And '" + Format(mTodate, "dd-mmm-yyyy") + "'  Where Employee.Branch = '" + gBranch + "' Order By Employee.EmpID "
         
         Cnndatabase.Execute mStr
            mStr = " Select Empid,Name,Convert(Varchar(10),Isnull(Adate,''),103) as ADate,Case When Cast(Right(Round(Cast(Replace(Left(TDiff1,5),':','.') as Float)+Cast(Replace(Left(TDiff2,5),':','.') as Float)+ " _
                & " Cast(Replace(Left(TDiff3,5),':','.') as Float)+Cast(Replace(Left(TDiff4,5),':','.') as Float)+Cast(Replace(Left(TDiff5,5),':','.') as Float),2),2) as Float) >59 Then Round(Cast(Replace(Left(TDiff1,5),':','.') as Float)+Cast(Replace(Left(TDiff2,5),':','.') as Float)+ " _
                & " Cast(Replace(Left(TDiff3,5),':','.') as Float)+Cast(Replace(Left(TDiff4,5),':','.') as Float)+Cast(Replace(Left(TDiff5,5),':','.') as Float),0) Else Round(Cast(Replace(Left(TDiff1,5),':','.') as Float)+Cast(Replace(Left(TDiff2,5),':','.') as Float)+ " _
                & " Cast(Replace(Left(TDiff3,5),':','.') as Float)+Cast(Replace(Left(TDiff4,5),':','.') as Float)+Cast(Replace(Left(TDiff5,5),':','.') as Float),2) End as TotHrs," _
                & " Case When Wname = WkHoli1 Then 'WH' Else (Case When Wname = WkHoli2 then 'WH' Else Stat End) End as Status,0 as LeaveBalance, " _
                & " Empin1,Empout1,TDiff1,Empin2,Empout2,TDiff2,Empin3,Empout3,TDiff3,Empin4,Empout4,TDiff4,Empin5,Empout5,TDiff5,Isnull((Select Top 1 Case When Flag='OD' Then 'Outdoor Duty Gatepass' Else Case when Flag ='P' Then 'Personal Gatepass' Else Case When Flag ='O' Then 'Official Gatepass' else ' ' End END End as Gatepass From Empgatepass Where Empid = TmpAttendance.Empid And leaveDate=TmpAttendance.Adate),'') as Gatepass From TmpAttendance"
         '& " Case When Cast(Replace(Left(TDiff1,5),':','.') as Float)+Cast(Replace(Left(TDiff2,5),':','.') as Float)+ " _
                & " Cast(Replace(Left(TDiff3,5),':','.') as Float)+Cast(Replace(Left(TDiff4,5),':','.') as Float)+Cast(Replace(Left(TDiff5,5),':','.') as Float)=0 Then 'A' Else 'P' end
    rsEmp.Open mStr, Cnndatabase, adOpenDynamic, adLockReadOnly
    Griddata.Cols = 22
    If rsEmp.EOF <> True Then
        i = Griddata.Rows - 1
        
        Griddata.TextMatrix(0, 0) = "Empid"
        Griddata.TextMatrix(0, 1) = "Name"
        Griddata.TextMatrix(0, 2) = "AttenDate"
        Griddata.TextMatrix(0, 3) = "TotHrs"
        Griddata.TextMatrix(0, 4) = "Status"
        Griddata.TextMatrix(0, 5) = "Leave Bal"
        Griddata.TextMatrix(0, 6) = "In 1"
        Griddata.TextMatrix(0, 7) = "Out 1"
        Griddata.TextMatrix(0, 8) = "Diff 1"
        Griddata.TextMatrix(0, 9) = "In 2"
        Griddata.TextMatrix(0, 10) = "Out 2"
        Griddata.TextMatrix(0, 11) = "Diff 2"
        Griddata.TextMatrix(0, 12) = "In 3"
        Griddata.TextMatrix(0, 13) = "Out 3"
        Griddata.TextMatrix(0, 14) = "Diff 3"
        Griddata.TextMatrix(0, 15) = "In 4"
        Griddata.TextMatrix(0, 16) = "Out 4"
        Griddata.TextMatrix(0, 17) = "Diff 4"
        Griddata.TextMatrix(0, 18) = "In 5"
        Griddata.TextMatrix(0, 19) = "Out 5"
        Griddata.TextMatrix(0, 20) = "Diff 5"
        Griddata.TextMatrix(0, 21) = "Gatepass"
        
        Do While rsEmp.EOF <> True
            Griddata.TextMatrix(i, 0) = rsEmp.Fields(0)
            Griddata.TextMatrix(i, 1) = rsEmp.Fields(1)
            Griddata.TextMatrix(i, 2) = IIf(rsEmp.Fields(2) = "01/01/1900", "", rsEmp.Fields(2))
            Griddata.TextMatrix(i, 3) = Val(rsEmp.Fields(3))
            Griddata.TextMatrix(i, 4) = rsEmp.Fields(4)
            Griddata.TextMatrix(i, 5) = rsEmp.Fields(5)
            Griddata.TextMatrix(i, 6) = rsEmp.Fields(6)
            Griddata.TextMatrix(i, 7) = rsEmp.Fields(7)
            Griddata.TextMatrix(i, 8) = rsEmp.Fields(8)
            Griddata.TextMatrix(i, 9) = rsEmp.Fields(9)
            Griddata.TextMatrix(i, 10) = rsEmp.Fields(10)
            Griddata.TextMatrix(i, 11) = rsEmp.Fields(11)
            Griddata.TextMatrix(i, 12) = rsEmp.Fields(12)
            Griddata.TextMatrix(i, 13) = rsEmp.Fields(13)
            Griddata.TextMatrix(i, 14) = rsEmp.Fields(14)
            Griddata.TextMatrix(i, 15) = rsEmp.Fields(15)
            Griddata.TextMatrix(i, 16) = rsEmp.Fields(16)
            Griddata.TextMatrix(i, 17) = rsEmp.Fields(17)
            Griddata.TextMatrix(i, 18) = rsEmp.Fields(18)
            Griddata.TextMatrix(i, 19) = rsEmp.Fields(19)
            Griddata.TextMatrix(i, 20) = rsEmp.Fields(20)
            Griddata.TextMatrix(i, 21) = rsEmp.Fields(21)
            Griddata.Rows = Griddata.Rows + 1
            i = i + 1
            rsEmp.MoveNext
        Loop
        Griddata.ColWidth(0) = 1000
        Griddata.ColWidth(1) = 2500
        Griddata.ColWidth(2) = 1200
        Griddata.ColWidth(3) = 1200
        Griddata.ColWidth(4) = 900
        Griddata.ColWidth(5) = 0
        Griddata.ColWidth(6) = 900
        Griddata.ColWidth(7) = 900
        Griddata.ColWidth(8) = 900
        Griddata.ColWidth(9) = 900
        Griddata.ColWidth(10) = 900
    End If
    rsEmp.Close
    
    
    For i = 1 To Griddata.Rows - 1
        If Griddata.TextMatrix(i, 7) <> "0.00" And Griddata.TextMatrix(i, 6) = "0.00" Then
            mRow = i
            mCol = 6
            Griddata.Row = mRow
            Griddata.Col = mCol
            Griddata.CellBackColor = vbRed
        ElseIf Griddata.TextMatrix(i, 7) = "0.00" And Griddata.TextMatrix(i, 6) <> "0.00" Then
            mRow = i
            mCol = 7
            Griddata.Row = mRow
            Griddata.Col = mCol
            Griddata.CellBackColor = vbRed
       
        ElseIf Griddata.TextMatrix(i, 9) = "0.00" And Griddata.TextMatrix(i, 10) <> "0.00" Then
            mRow = i
            mCol = 9
            Griddata.Row = mRow
            Griddata.Col = mCol
            Griddata.CellBackColor = vbRed
        ElseIf Griddata.TextMatrix(i, 10) = "0.00" And Griddata.TextMatrix(i, 9) <> "0.00" Then
            mRow = i
            mCol = 10
            Griddata.Row = mRow
            Griddata.Col = mCol
            Griddata.CellBackColor = vbRed
        ElseIf Griddata.TextMatrix(i, 12) = "0.00" And Griddata.TextMatrix(i, 13) <> "0.00" Then
            mRow = i
            mCol = 12
            Griddata.Row = mRow
            Griddata.Col = mCol
            Griddata.CellBackColor = vbRed
        ElseIf Griddata.TextMatrix(i, 13) = "0.00" And Griddata.TextMatrix(i, 12) <> "0.00" Then
            mRow = i
            mCol = 13
            Griddata.Row = mRow
            Griddata.Col = mCol
            Griddata.CellBackColor = vbRed
        ElseIf Griddata.TextMatrix(i, 15) = "0.00" And Griddata.TextMatrix(i, 16) <> "0.00" Then
            mRow = i
            mCol = 15
            Griddata.Row = mRow
            Griddata.Col = mCol
            Griddata.CellBackColor = vbRed
        ElseIf Griddata.TextMatrix(i, 16) = "0.00" And Griddata.TextMatrix(i, 15) <> "0.00" Then
            mRow = i
            mCol = 16
            Griddata.Row = mRow
            Griddata.Col = mCol
            Griddata.CellBackColor = vbRed
        ElseIf Griddata.TextMatrix(i, 18) = "0.00" And Griddata.TextMatrix(i, 19) <> "0.00" Then
            mRow = i
            mCol = 18
            Griddata.Row = mRow
            Griddata.Col = mCol
            Griddata.CellBackColor = vbRed
        ElseIf Griddata.TextMatrix(i, 19) = "0.00" And Griddata.TextMatrix(i, 18) <> "0.00" Then
            mRow = i
            mCol = 19
            Griddata.Row = mRow
            Griddata.Col = mCol
            Griddata.CellBackColor = vbRed
       
       End If
    Next
   'cnnAccess.Close
   'MsgBox "Please check " + App.Path + "\AttendanceError.txt for if any query found when attendance genration"
End Sub

Private Sub cmdRefresh_Click()
    Dim mLeave As String
'    If ChkStatus.value = "1" And Chkfilter.value = "0" Then
'        For i = Griddata.Rows - 1 To 1 Step -1
'            mLeave = UCase(Left(CmbStatus.Text, InStr(1, CmbStatus.Text, "-") - 1))
'            If UCase(Griddata.TextMatrix(i, 4)) = mLeave Then
'
'            Else
'               If i = 1 And Griddata.Rows = 2 Then
'                    Griddata.TextMatrix(i, 0) = ""
'                    Griddata.TextMatrix(i, 1) = ""
'                    Griddata.TextMatrix(i, 2) = ""
'                    Griddata.TextMatrix(i, 3) = ""
'                    Griddata.TextMatrix(i, 4) = ""
'                    Griddata.TextMatrix(i, 5) = ""
'                    Griddata.TextMatrix(i, 6) = ""
'                    Griddata.TextMatrix(i, 7) = ""
'                    Griddata.TextMatrix(i, 8) = ""
'                    Griddata.TextMatrix(i, 9) = ""
'                    Griddata.TextMatrix(i, 10) = ""
'                    Griddata.TextMatrix(i, 11) = ""
'                    Griddata.TextMatrix(i, 12) = ""
'                    Griddata.TextMatrix(i, 13) = ""
'                    Griddata.TextMatrix(i, 14) = ""
'                    Griddata.TextMatrix(i, 15) = ""
'                    Griddata.TextMatrix(i, 16) = ""
'                    Griddata.TextMatrix(i, 17) = ""
'                    Griddata.TextMatrix(i, 18) = ""
'                    Griddata.TextMatrix(i, 19) = ""
'               Else
'                    Griddata.RemoveItem (i)
'               End If
'            End If
'        Next
'    ElseIf ChkStatus.value = "0" And Chkfilter.value = "1" Then
'        For i = Griddata.Rows - 1 To 1 Step -1
'            mLeave = UCase(CmbFilter.Text)
'            If UCase(Griddata.TextMatrix(i, 1)) + " - " + UCase(Griddata.TextMatrix(i, 0)) = mLeave Then
'
'            Else
'               If i = 1 And Griddata.Rows = 2 Then
'                    Griddata.TextMatrix(i, 0) = ""
'                    Griddata.TextMatrix(i, 1) = ""
'                    Griddata.TextMatrix(i, 2) = ""
'                    Griddata.TextMatrix(i, 3) = ""
'                    Griddata.TextMatrix(i, 4) = ""
'                    Griddata.TextMatrix(i, 5) = ""
'                    Griddata.TextMatrix(i, 6) = ""
'                    Griddata.TextMatrix(i, 7) = ""
'                    Griddata.TextMatrix(i, 8) = ""
'                    Griddata.TextMatrix(i, 9) = ""
'                    Griddata.TextMatrix(i, 10) = ""
'                    Griddata.TextMatrix(i, 11) = ""
'                    Griddata.TextMatrix(i, 12) = ""
'                    Griddata.TextMatrix(i, 13) = ""
'                    Griddata.TextMatrix(i, 14) = ""
'                    Griddata.TextMatrix(i, 15) = ""
'                    Griddata.TextMatrix(i, 16) = ""
'                    Griddata.TextMatrix(i, 17) = ""
'                    Griddata.TextMatrix(i, 18) = ""
'                    Griddata.TextMatrix(i, 19) = ""
'               Else
'                    Griddata.RemoveItem (i)
'               End If
'            End If
'        Next
'    Else
        If FindValue("Select Name From Sysobjects Where Name = 'TmpAttendance' ") <> "" Then
            Cnndatabase.Execute "Drop Table TmpAttendance"
        End If
          Dim mFrmdate As String, mTodate As String
            mFrmdate = Format(dtpfrom.value, "yyyy/mm/dd")
            mTodate = Format(dtpto.value, "yyyy/mm/dd")
        Dim mStr As String
        mStr = "SELECT DATENAME(DW,aDate) as WName,Employee.WKHoli1,Employee.WKholi2,Adate,Employee.Empid,Employee.Name as Name, " _
             & " Isnull(Cast(Empin as Varchar),'') as Empin1,Isnull(Cast(EmpOut as Varchar),'') as Empout1,Case when Empin<>0 and Empout<>0 then Convert(VARCHAR,DATEADD(SECOND, " _
             & " - DATEDIFF(SECOND, Replace(Cast(Empout as Varchar),'.',':'), Replace(Cast(Empin as varchar),'.',':')),'00:00:00'),108) else '0.00' end   as TDiff1, " _
             & "  Isnull(Cast(Empin1 as Varchar),'') as Empin2,Isnull(Cast(EmpOut1 as Varchar),'') as Empout2,Case when Empin1<>0 and Empout1<>0 then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(Cast(Empout1  as Varchar),'.',':'), " _
             & "  Replace(Cast(Empin1  as Varchar),'.',':')),'00:00:00'),108) else '0.00' end as Tdiff2," _
             & "  Isnull(Cast(Empin2  as Varchar),'') as Empin3,Isnull(Cast(EmpOut2 as Varchar),'') as Empout3,Case when Empin2<>0 and Empout2<>0 " _
             & "  then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(Cast(Empout2  as Varchar),'.',':'), Replace(Cast(Empin2 as Varchar),'.',':')),'00:00:00'),108) else '0.00' end as Tdiff3, " _
             & "  Isnull(Cast(Empin3 as Varchar),'') as Empin4,Isnull(Cast(EmpOut3 as Varchar),'') as Empout4,Case when Empin3<>0 and Empout4<>0 then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(Cast(Empout3 as Varchar),'.',':')," _
             & "  Replace(Cast(Empin3 as Varchar),'.',':')),'00:00:00'),108) else '0.00' end as Tdiff4," _
             & "   Isnull(Cast(Empin4 as Varchar),'') as Empin5,Isnull(Cast(EmpOut4 as Varchar),'') as Empout5, Case when Empin4<>0 and Empout4<>0 then Convert(varchar,DATEADD(SECOND, - DATEDIFF(SECOND, Replace(cast(Empout4 as Varchar),'.',':'), " _
             & "  Replace(Cast(Empin4 as Varchar),'.',':')),'00:00:00'),108) else '0.00' end as Tdiff5,Case When Days = 0 then 'A' Else (Case When Regular = 4  then 'H' Else (case When days<>0 And Regular>4 Then 'P' Else ' ' End)  End)End as Stat Into TmpAttendance  From Employee Left outer join HoursDetailsNew on " _
             & "  Employee.Empid = HoursDetailsNew.EmpID And Adate between '" + Format(mFrmdate, "dd-mmm-yyyy") + "' And '" + Format(mTodate, "dd-mmm-yyyy") + "'  Where Employee.Branch = '" + gBranch + "' Order By Employee.EmpID "
         
         Cnndatabase.Execute mStr
         
         mStr = " Select Empid,Name,Convert(Varchar(10),Isnull(Adate,''),103) as ADate,Case When Cast(Right(Round(Cast(Replace(Left(TDiff1,5),':','.') as Float)+Cast(Replace(Left(TDiff2,5),':','.') as Float)+ " _
                & " Cast(Replace(Left(TDiff3,5),':','.') as Float)+Cast(Replace(Left(TDiff4,5),':','.') as Float)+Cast(Replace(Left(TDiff5,5),':','.') as Float),2),2) as Float) >59 Then Round(Cast(Replace(Left(TDiff1,5),':','.') as Float)+Cast(Replace(Left(TDiff2,5),':','.') as Float)+ " _
                & " Cast(Replace(Left(TDiff3,5),':','.') as Float)+Cast(Replace(Left(TDiff4,5),':','.') as Float)+Cast(Replace(Left(TDiff5,5),':','.') as Float),0) Else Round(Cast(Replace(Left(TDiff1,5),':','.') as Float)+Cast(Replace(Left(TDiff2,5),':','.') as Float)+ " _
                & " Cast(Replace(Left(TDiff3,5),':','.') as Float)+Cast(Replace(Left(TDiff4,5),':','.') as Float)+Cast(Replace(Left(TDiff5,5),':','.') as Float),2) End as TotHrs," _
                & " Case When Wname = WkHoli1 Then 'WH' Else (Case When Wname = WkHoli2 then 'WH' Else Stat End) End as Status,0 as LeaveBalance, " _
                & " Empin1,Empout1,TDiff1,Empin2,Empout2,TDiff2,Empin3,Empout3,TDiff3,Empin4,Empout4,TDiff4,Empin5,Empout5,TDiff5,Isnull((Select Top 1 Case When Flag='OD' Then 'Outdoor Duty Gatepass' Else Case when Flag ='P' Then 'Personal Gatepass' " _
                & " Else Case When Flag ='O' Then 'Official Gatepass' else ' ' End END End as Gatepass From EmpGatePass where empid = Tmpattendance.empid and LeaveDate = TmpAttendance.Adate),0) as gatepass   From TmpAttendance"
                
         If ChkStatus.value = 1 And Chkfilter.value = 0 Then
                mLeave = UCase(Left(CmbStatus.Text, InStr(1, CmbStatus.Text, "-") - 1))
                If mLeave <> "" Then mStr = mStr + " Where   Case When Wname = WkHoli1 Then 'WH' Else (Case When Wname = WkHoli2 then 'WH' Else Stat End) End  ='" + mLeave + "'"
         ElseIf ChkStatus.value = 0 And Chkfilter.value = 1 Then
                mStr = mStr + " Where Name+' - '+Empid ='" + CmbFilter.Text + "'"
         ElseIf ChkStatus.value = 1 And Chkfilter.value = 1 Then
                mLeave = UCase(Left(CmbStatus.Text, Val(InStr(1, CmbStatus.Text, "-")) - 1))
                mStr = mStr + " Where Case When Wname = WkHoli1 Then 'WH' Else (Case When Wname = WkHoli2 then 'WH' Else Stat End) End  ='" + mLeave + "' And Name+' - '+empid ='" + CmbFilter.Text + "' "
         End If
           Dim rsEmp As New ADODB.Recordset
            Griddata.Clear
            Griddata.Rows = 2
            rsEmp.Open mStr, Cnndatabase, adOpenDynamic, adLockReadOnly
            If rsEmp.EOF <> True Then
                i = Griddata.Rows - 1
                Griddata.Cols = 22
                Griddata.TextMatrix(0, 0) = "Empid"
                Griddata.TextMatrix(0, 1) = "Name"
                Griddata.TextMatrix(0, 2) = "AttenDate"
                Griddata.TextMatrix(0, 3) = "TotHrs"
                Griddata.TextMatrix(0, 4) = "Status"
                Griddata.TextMatrix(0, 5) = "Leave Bal"
                Griddata.TextMatrix(0, 6) = "In 1"
                Griddata.TextMatrix(0, 7) = "Out 1"
                Griddata.TextMatrix(0, 8) = "Diff 1"
                Griddata.TextMatrix(0, 9) = "In 2"
                Griddata.TextMatrix(0, 10) = "Out 2"
                Griddata.TextMatrix(0, 11) = "Diff 2"
                Griddata.TextMatrix(0, 12) = "In 3"
                Griddata.TextMatrix(0, 13) = "Out 3"
                Griddata.TextMatrix(0, 14) = "Diff 3"
                Griddata.TextMatrix(0, 15) = "In 4"
                Griddata.TextMatrix(0, 16) = "Out 4"
                Griddata.TextMatrix(0, 17) = "Diff 4"
                Griddata.TextMatrix(0, 18) = "In 5"
                Griddata.TextMatrix(0, 19) = "Out 5"
                Griddata.TextMatrix(0, 20) = "Diff 5"
                Griddata.TextMatrix(0, 21) = "Gatepass"
              
                i = 1
                Do While rsEmp.EOF <> True
                    Griddata.TextMatrix(i, 0) = rsEmp.Fields(0)
                    Griddata.TextMatrix(i, 1) = rsEmp.Fields(1)
                    Griddata.TextMatrix(i, 2) = IIf(rsEmp.Fields(2) = "01/01/1900", "", rsEmp.Fields(2))
                    Griddata.TextMatrix(i, 3) = Val(rsEmp.Fields(3))
                    Griddata.TextMatrix(i, 4) = rsEmp.Fields(4)
                    Griddata.TextMatrix(i, 5) = rsEmp.Fields(5)
                    Griddata.TextMatrix(i, 6) = rsEmp.Fields(6)
                    Griddata.TextMatrix(i, 7) = rsEmp.Fields(7)
                    Griddata.TextMatrix(i, 8) = rsEmp.Fields(8)
                    Griddata.TextMatrix(i, 9) = rsEmp.Fields(9)
                    Griddata.TextMatrix(i, 10) = rsEmp.Fields(10)
                    Griddata.TextMatrix(i, 11) = rsEmp.Fields(11)
                    Griddata.TextMatrix(i, 12) = rsEmp.Fields(12)
                    Griddata.TextMatrix(i, 13) = rsEmp.Fields(13)
                    Griddata.TextMatrix(i, 14) = rsEmp.Fields(14)
                    Griddata.TextMatrix(i, 15) = rsEmp.Fields(15)
                    Griddata.TextMatrix(i, 16) = rsEmp.Fields(16)
                    Griddata.TextMatrix(i, 17) = rsEmp.Fields(17)
                    Griddata.TextMatrix(i, 18) = rsEmp.Fields(18)
                    Griddata.TextMatrix(i, 19) = rsEmp.Fields(19)
                    Griddata.TextMatrix(i, 20) = rsEmp.Fields(20)
                    Griddata.TextMatrix(i, 21) = rsEmp.Fields(21)
                    Griddata.Rows = Griddata.Rows + 1
                    i = i + 1
                    rsEmp.MoveNext
                Loop
                Griddata.ColWidth(0) = 1000
                Griddata.ColWidth(1) = 2500
                Griddata.ColWidth(2) = 1200
                Griddata.ColWidth(3) = 1200
                Griddata.ColWidth(4) = 900
                Griddata.ColWidth(5) = 900
                Griddata.ColWidth(6) = 900
                Griddata.ColWidth(7) = 900
                Griddata.ColWidth(8) = 900
                Griddata.ColWidth(9) = 900
                Griddata.ColWidth(10) = 900
            End If
            rsEmp.Close
            
            For i = 1 To Griddata.Rows - 1
                 Griddata.CellBackColor = vbWhite
            Next
            
'            For i = 1 To Griddata.Rows - 1
'                If Griddata.TextMatrix(i, 7) <> "0" And Griddata.TextMatrix(i, 6) = "0" Then
'                    mRow = i
'                    mCol = 6
'                    Griddata.Row = mRow
'                    Griddata.Col = mCol
'                    Griddata.CellBackColor = vbRed
'                ElseIf Griddata.TextMatrix(i, 7) = "0" And Griddata.TextMatrix(i, 6) <> "0" Then
'                    mRow = i
'                    mCol = 7
'                    Griddata.Row = mRow
'                    Griddata.Col = mCol
'                    Griddata.CellBackColor = vbRed
'               End If
'            Next
            For i = 1 To Griddata.Rows - 1
                If Griddata.TextMatrix(i, 7) <> "0.00" And Griddata.TextMatrix(i, 6) = "0.00" Then
                    mRow = i
                    mCol = 6
                    Griddata.Row = mRow
                    Griddata.Col = mCol
                    Griddata.CellBackColor = vbRed
                ElseIf Griddata.TextMatrix(i, 7) = "0.00" And Griddata.TextMatrix(i, 6) <> "0.00" Then
                    mRow = i
                    mCol = 7
                    Griddata.Row = mRow
                    Griddata.Col = mCol
                    Griddata.CellBackColor = vbRed
               
                ElseIf Griddata.TextMatrix(i, 9) = "0.00" And Griddata.TextMatrix(i, 10#) <> "0.00" Then
                    mRow = i
                    mCol = 9
                    Griddata.Row = mRow
                    Griddata.Col = mCol
                    Griddata.CellBackColor = vbRed
                ElseIf Griddata.TextMatrix(i, 10#) = "0.00" And Griddata.TextMatrix(i, 9) <> "0.00" Then
                    mRow = i
                    mCol = 10#
                    Griddata.Row = mRow
                    Griddata.Col = mCol
                    Griddata.CellBackColor = vbRed
                ElseIf Griddata.TextMatrix(i, 12) = "0.00" And Griddata.TextMatrix(i, 13) <> "0.00" Then
                    mRow = i
                    mCol = 12
                    Griddata.Row = mRow
                    Griddata.Col = mCol
                    Griddata.CellBackColor = vbRed
                ElseIf Griddata.TextMatrix(i, 13) = "0.00" And Griddata.TextMatrix(i, 12) <> "0.00" Then
                    mRow = i
                    mCol = 13
                    Griddata.Row = mRow
                    Griddata.Col = mCol
                    Griddata.CellBackColor = vbRed
                ElseIf Griddata.TextMatrix(i, 15) = "0.00" And Griddata.TextMatrix(i, 16) <> "0.00" Then
                    mRow = i
                    mCol = 15
                    Griddata.Row = mRow
                    Griddata.Col = mCol
                    Griddata.CellBackColor = vbRed
                ElseIf Griddata.TextMatrix(i, 16) = "0.00" And Griddata.TextMatrix(i, 15) <> "0.00" Then
                    mRow = i
                    mCol = 16
                    Griddata.Row = mRow
                    Griddata.Col = mCol
                    Griddata.CellBackColor = vbRed
                ElseIf Griddata.TextMatrix(i, 18) = "0.00" And Griddata.TextMatrix(i, 19) <> "0.00" Then
                    mRow = i
                    mCol = 18
                    Griddata.Row = mRow
                    Griddata.Col = mCol
                    Griddata.CellBackColor = vbRed
                ElseIf Griddata.TextMatrix(i, 19) = "0.00" And Griddata.TextMatrix(i, 18) <> "0.00" Then
                    mRow = i
                    mCol = 19
                    Griddata.Row = mRow
                    Griddata.Col = mCol
                    Griddata.CellBackColor = vbRed
               
               End If
            Next
'   End If
End Sub

Private Sub CmdUpdate_Click()
    For i = 1 To Griddata.Rows - 1
        Dim rsData As New ADODB.Recordset
         If Griddata.TextMatrix(i, 2) <> "" Then
            'If FindValue("Select Empid From HoursDetails Where aDate = '" + Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY") + "' And Empid ='" + Griddata.TextMatrix(i, 0) + "'") = "" Then
            
            
            Cnndatabase.Execute "Delete From HoursDetails1 Where aDate = '" + Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY") + "' And Empid ='" + Griddata.TextMatrix(i, 0) + "'"
                    OpenRsAdd rsData, "HoursDetails1", ""
                    With rsData
                       .AddNew
                       NullValueCheck rsData
                       !Adate = Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")
                       !mondate = mMondate
                       !EmpId = Griddata.TextMatrix(i, 0)
                       !Authids = gUser
                       !HWserial = gHWSerial
                       !HwSerial2 = gHWSerial
                       !Authorise = "A00"
                       !EmpIn = Griddata.TextMatrix(i, 6)
                       !EmpOut = Griddata.TextMatrix(i, 7)
                       !Empin1 = Griddata.TextMatrix(i, 9)
                       !EmpOut1 = Griddata.TextMatrix(i, 10)
                       !Empin2 = Griddata.TextMatrix(i, 12)
                       !EmpOut2 = Griddata.TextMatrix(i, 13)
                       !Empin3 = Griddata.TextMatrix(i, 15)
                       !EmpOut3 = Griddata.TextMatrix(i, 16)
                       !Empin4 = Griddata.TextMatrix(i, 18)
                       !EmpOut4 = Griddata.TextMatrix(i, 19)
                       !Worked = Val(Griddata.TextMatrix(i, 3))
                       If !Worked >= 8 Then
                            !Days = 1
                       ElseIf Griddata.TextMatrix(i, 4) = "PL" Then
                            !Days = 0.75
                       ElseIf Griddata.TextMatrix(i, 4) = "SL" Then
                            !Days = 0.75
                       ElseIf Griddata.TextMatrix(i, 4) = "CL" Then
                            !Days = 0.5
                       Else
                            !Days = 0
                       End If
                            .Update
                    End With
                    rsData.Close
                
                Cnndatabase.Execute "Delete From HoursDetails Where aDate = '" + Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY") + "' And Empid ='" + Griddata.TextMatrix(i, 0) + "'"
                    OpenRsAdd rsData, "HoursDetails", ""
                    With rsData
                       .AddNew
                       NullValueCheck rsData
                       !Adate = Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")
                       !mondate = mMondate
                       !EmpId = Griddata.TextMatrix(i, 0)
                       !Authids = gUser
                       !HWserial = gHWSerial
                       !HwSerial2 = gHWSerial
                       !Authorise = "A00"
                    Dim mWSTime As String, mWETime As String, mWKday As String
                               
                      'TfatShiftUpdate.inf
                    If Dir(App.Path + "\TfatShiftUpdate.Inf") <> "" Then
                       mWKday = CStr(Val(DatePart("w", Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY"))))
                        If mWKday = "2" Then
                            mWKday = "Mon"
                        ElseIf mWKday = "3" Then
                            mWKday = "Tue"
                        ElseIf mWKday = "4" Then
                            mWKday = "Wed"
                        ElseIf mWKday = "5" Then
                            mWKday = "Thu"
                        ElseIf mWKday = "6" Then
                            mWKday = "Fri"
                        ElseIf mWKday = "7" Then
                            mWKday = "Sat"
                        ElseIf mWKday = "1" Then
                            mWKday = "Sun"
                        End If

                       mWSTime = FindValue("Select Top 1 " + mWKday + "From From EmpHoursSetup where EmpID='" + rsData!EmpId + "' And Branch='" + gBranch + "'")
                       mWETime = FindValue("Select Top 1 " + mWKday + "To   From EmpHoursSetup where EmpID='" + rsData!EmpId + "' And Branch='" + gBranch + "'")
                       If Len(Trim(mWSTime)) < 3 Then mWSTime = PAD(mWSTime, 2, "0") + ":00"
                             
                       If Len(Trim(mWETime)) < 3 Then mWETime = PAD(CStr(mWETime), 2, "0") + ":00"
                             
                        mWSTime = PAD(CStr(mWSTime), 5, "0", False)
                        mWETime = PAD(CStr(mWETime), 5, "0", False)
                        mWSTime = Replace(mWSTime, ":", ".")
                        mWETime = Replace(mWETime, ":", ".")
                        
                        If Val(Griddata.TextMatrix(i, 6)) < Val(mWSTime) Then
                            !EmpIn = mWSTime
                        Else
                            !EmpIn = Griddata.TextMatrix(i, 6)
                        End If
                    End If
                       !EmpOut = Griddata.TextMatrix(i, 7)
                       !Empin1 = Griddata.TextMatrix(i, 9)
                       !EmpOut1 = Griddata.TextMatrix(i, 10)
                       !Empin2 = Griddata.TextMatrix(i, 12)
                       !EmpOut2 = Griddata.TextMatrix(i, 13)
                       !Empin3 = Griddata.TextMatrix(i, 15)
                       !EmpOut3 = Griddata.TextMatrix(i, 16)
                       !Empin4 = Griddata.TextMatrix(i, 18)
                       !EmpOut4 = Griddata.TextMatrix(i, 19)
                       Dim mWorked As Double
                    If Dir(App.Path + "\TfatShiftUpdate.Inf") <> "" Then
                       mWorked = Abs(Val(!EmpIn - !EmpOut)) + Abs(Val(!Empin1 - !EmpOut1)) + Abs(Val(!Empin2 - !EmpOut2)) + Abs(Val(!Empin3 - !EmpOut3)) + Abs(Val(!Empin4 - !EmpOut4))
                       !Worked = Val(mWorked)
                    Else
                        !Worked = Val(Griddata.TextMatrix(i, 19))
                    End If
                       If !Worked >= 8 Then
                            !Days = 1
                       ElseIf Griddata.TextMatrix(i, 4) = "PL" Then
                            !Days = 0.75
                       ElseIf Griddata.TextMatrix(i, 4) = "SL" Then
                            !Days = 0.75
                       ElseIf Griddata.TextMatrix(i, 4) = "CL" Then
                            !Days = 0.5
                       Else
                            !Days = 0
                       End If
                       .Update
                    End With
                    rsData.Close
            'End If
            Dim mGp As String
            mGp = FindValue("Select Isnull(Sum(Cast(EnteredBy as Money)),0)  From Hourlyatten Where aDate = '" + Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY") + "' And Empid ='" + Griddata.TextMatrix(i, 0) + "'")
            mGp = mGp * 60
            If Griddata.TextMatrix(i, 21) <> "" Then Cnndatabase.Execute "Update Empgatepass Set LeavePending = LeavePending -" & mGp & " Where LeaveDate = '" + Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY") + "' And Empid ='" + Griddata.TextMatrix(i, 0) + "'"
            
            'If FindValue("Select Empid  From Hourlyatten Where aDate = '" + Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY") + "' And Empid ='" + Griddata.TextMatrix(i, 0) + "'") = "" Then
                Cnndatabase.Execute "Delete From Hourlyatten Where aDate = '" + Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY") + "' And Empid ='" + Griddata.TextMatrix(i, 0) + "'"
               OpenRsAdd rsData, "Hourlyatten", ""
                With rsData
                   .AddNew
                   NullValueCheck rsData
                   !Adate = Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")
                   !mondate = mMondate
                   !EmpId = Griddata.TextMatrix(i, 0)
                   !Authids = gUser
                   !HWserial = gHWSerial
                   !HwSerial2 = gHWSerial
                   !Authorise = "A00"
                   !EmpIn = Griddata.TextMatrix(i, 6)
                   !EmpOut = Griddata.TextMatrix(i, 7)
                   !Empin1 = Griddata.TextMatrix(i, 9)
                   !EmpOut1 = Griddata.TextMatrix(i, 10)
                   !Empin2 = Griddata.TextMatrix(i, 12)
                   !EmpOut2 = Griddata.TextMatrix(i, 13)
                   !Empin3 = Griddata.TextMatrix(i, 15)
                   !EmpOut3 = Griddata.TextMatrix(i, 16)
                   !Empin4 = Griddata.TextMatrix(i, 18)
                   !EmpOut4 = Griddata.TextMatrix(i, 19)
                   If Griddata.TextMatrix(i, 4) = "P" Then
                        !Days = 1
                   ElseIf Griddata.TextMatrix(i, 4) = "CL" Then
                        !Days = 0.75
                   ElseIf Griddata.TextMatrix(i, 4) = "PL" Then
                        !Days = 0.5
                   End If
                   .Update
                End With
                rsData.Close
            'End If
            
            If FindValue("Select Empid From DailyAtten Where Mondate = '" + mMondate + "' And Empid ='" + Griddata.TextMatrix(i, 0) + "'") <> "" Then
                Cnndatabase.Execute "Update DailyAtten Set Day" & Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) & " = '" + Griddata.TextMatrix(i, 4) + "'   Where Mondate  = '" + mMondate + "' And Empid ='" + Griddata.TextMatrix(i, 0) + "'    "
            Else
                OpenRsAdd rsData, "DailyAtten", ""
                With rsData
                   .AddNew
                   NullValueCheck rsData
                   !mondate = mMondate
                   !EmpId = Griddata.TextMatrix(i, 0)
                   !Authids = gUser
                   !HWserial = gHWSerial
                   !HwSerial2 = gHWSerial
                   !Authorise = "A00"
                   If Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "1" Then
                       !Day1 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "2" Then
                       !Day2 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "3" Then
                       !Day3 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "4" Then
                       !Day4 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "5" Then
                       !Day5 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "6" Then
                       !Day6 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "7" Then
                       !Day7 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "8" Then
                       !Day8 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "9" Then
                       !Day9 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "10" Then
                       !Day10 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "11" Then
                       !Day11 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "12" Then
                       !Day12 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "13" Then
                       !Day13 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "14" Then
                       !Day14 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "15" Then
                       !Day15 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "16" Then
                       !Day16 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "17" Then
                       !Day17 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "18" Then
                       !Day18 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "19" Then
                       !Day19 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "20" Then
                       !Day20 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "21" Then
                       !Day21 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "22" Then
                       !Day22 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "23" Then
                       !Day23 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "24" Then
                       !Day24 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "25" Then
                       !Day25 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "26" Then
                       !Day26 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "27" Then
                       !Day27 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "28" Then
                       !Day28 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "29" Then
                       !Day29 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "30" Then
                       !Day30 = Griddata.TextMatrix(i, 4)
                   ElseIf Day(Format(Griddata.TextMatrix(i, 2), "DD-MMM-YYYY")) = "31" Then
                       !Day31 = Griddata.TextMatrix(i, 4)
                   End If
                   .Update
                End With
                rsData.Close
            End If
        End If
    Next
    
    OpenRsView rsData, "DailyAtten", "Mondate ='" + mMondate + "'", "Empid,Mondate"
    Dim mStr As String
    If rsData.EOF <> True Then
          Do While rsData.EOF <> True
            If FindValue("Select Empid From DailyLeave Where Mondate = '" + Format(rsData!mondate, "dd-mmm-yyyy") + "' And Empid ='" + rsData!EmpId + "'  ") <> "" Then
                Cnndatabase.Execute "Delete From DailyLeave  Where Mondate  = '" + Format(rsData!mondate, "dd-mmm-yyyy") + "' And Empid ='" + rsData!EmpId + "'"
            Else
                mStr = "Select Empid,Present,WH,Cl,PL,SL,HD,H,Present+WH+Cl+PL+SL+HD+H as Pdays,Absent,TotalDays From (Select Empid,Mondate,(Case when Day1 ='P' Then 1 Else 0 End)+(Case when Day2 ='P' Then 1 Else 0 End)+(Case when Day3 ='P' Then 1 Else 0 End)+   (Case when Day4 ='P' Then 1 Else 0 End)+(Case when Day5 ='P' Then 1 Else 0 End)+(Case when Day6 ='P' Then 1 Else 0 End)+(Case when Day7 ='P' Then 1 Else 0 End)+(Case when Day8 ='P' Then 1 Else 0 End)+(Case when Day9 ='P' Then 1 Else 0 End)+(Case when Day10 ='P' Then 1 Else 0 End)+(Case when Day11 ='P' Then 1 Else 0 End)+ " _
                    & " (Case when Day12 ='P' Then 1 Else 0 End)+(Case when Day13 ='P' Then 1 Else 0 End)+(Case when Day14 ='P' Then 1 Else 0 End)+(Case when Day15 ='P' Then 1 Else 0 End)+(Case when Day16 ='P' Then 1 Else 0 End)+(Case when Day17 ='P' Then 1 Else 0 End)+(Case when Day18 ='P' Then 1 Else 0 End)+(Case when Day19 ='P' Then 1 Else 0 End)+(Case when Day20 ='P' Then 1 Else 0 End)+(Case when Day21 ='P' Then 1 Else 0 End)+(Case when Day22 ='P' Then 1 Else 0 End)+  (Case when Day23 ='P' Then 1 Else 0 End)+(Case when Day24 ='P' Then 1 Else 0 End)+(Case when Day25 ='P' Then 1 Else 0 End)+(Case when Day26 ='P' Then 1 Else 0 End)+(Case when Day27 ='P' Then 1 Else 0 End)+(Case when Day28 ='P' Then 1 Else 0 End)+  (Case when Day29 ='P' Then 1 Else 0 End)+(Case when Day30 ='P' Then 1 Else 0 End)+(Case when Day31 ='P' Then 1 Else 0 End) as Present," _
                    & " (Case when Day1 ='A' Then 1 Else 0 End)+(Case when Day2 ='A' Then 1 Else 0 End)+(Case when Day3 ='A' Then 1 Else 0 End)+ (Case when Day4 ='A' Then 1 Else 0 End)+(Case when Day5 ='A' Then 1 Else 0 End)+(Case when Day6 ='A' Then 1 Else 0 End)+ (Case when Day7 ='A' Then 1 Else 0 End)+(Case when Day8 ='A' Then 1 Else 0 End)+(Case when Day9 ='A' Then 1 Else 0 End)+(Case when Day10 ='A' Then 1 Else 0 End)+(Case when Day11 ='A' Then 1 Else 0 End)+  (Case when Day12 ='A' Then 1 Else 0 End)+(Case when Day13 ='A' Then 1 Else 0 End)+(Case when Day14 ='A' Then 1 Else 0 End)+(Case when Day15 ='A' Then 1 Else 0 End)+(Case when Day16 ='A' Then 1 Else 0 End)+  (Case when Day17 ='A' Then 1 Else 0 End)+(Case when Day18 ='A' Then 1 Else 0 End)+(Case when Day19 ='A' Then 1 Else 0 End)+        (Case when Day20 ='A' Then 1 Else 0 End)+(Case when Day21 ='A' Then 1 Else 0 End)+(Case when Day22 ='A' Then 1 Else 0 End)+ " _
                    & " (Case when Day23 ='A' Then 1 Else 0 End)+(Case when Day24 ='A' Then 1 Else 0 End)+(Case when Day25 ='A' Then 1 Else 0 End)+        (Case when Day26 ='A' Then 1 Else 0 End)+(Case when Day27 ='A' Then 1 Else 0 End)+(Case when Day28 ='A' Then 1 Else 0 End)+ (Case when Day29 ='A' Then 1 Else 0 End)+(Case when Day30 ='A' Then 1 Else 0 End)+(Case when Day31 ='A' Then 1 Else 0 End) as Absent,        (Case when Day1 ='SL' Then 1 Else 0 End)+(Case when Day2 ='SL' Then 1 Else 0 End)+(Case when Day3 ='SL' Then 1 Else 0 End)+  (Case when Day4 ='SL' Then 1 Else 0 End)+(Case when Day5 ='SL' Then 1 Else 0 End)+(Case when Day6 ='SL' Then 1 Else 0 End)+        (Case when Day7 ='SL' Then 1 Else 0 End)+(Case when Day8 ='SL' Then 1 Else 0 End)+(Case when Day9 ='SL' Then 1 Else 0 End)+(Case when Day10 ='SL' Then 1 Else 0 End)+(Case when Day11 ='SL' Then 1 Else 0 End)+  " _
                    & " (Case when Day12 ='SL' Then 1 Else 0 End)+(Case when Day13 ='SL' Then 1 Else 0 End)+(Case when Day14 ='SL' Then 1 Else 0 End)+(Case when Day15 ='SL' Then 1 Else 0 End)+(Case when Day16 ='SL' Then 1 Else 0 End)+        (Case when Day17 ='SL' Then 1 Else 0 End)+(Case when Day18 ='SL' Then 1 Else 0 End)+(Case when Day19 ='SL' Then 1 Else 0 End)+  (Case when Day20 ='SL' Then 1 Else 0 End)+(Case when Day21 ='SL' Then 1 Else 0 End)+(Case when Day22 ='SL' Then 1 Else 0 End)+        (Case when Day23 ='SL' Then 1 Else 0 End)+(Case when Day24 ='SL' Then 1 Else 0 End)+(Case when Day25 ='SL' Then 1 Else 0 End)+  (Case when Day26 ='SL' Then 1 Else 0 End)+(Case when Day27 ='SL' Then 1 Else 0 End)+(Case when Day28 ='SL' Then 1 Else 0 End)+        (Case when Day29 ='SL' Then 1 Else 0 End)+(Case when Day30 ='SL' Then 1 Else 0 End)+(Case when Day31 ='SL' Then 1 Else 0 End) as SL, " _
                    & " (Case when Day1 ='CL' Then 1 Else 0 End)+(Case when Day2 ='CL' Then 1 Else 0 End)+(Case when Day3 ='CL' Then 1 Else 0 End)+        (Case when Day4 ='CL' Then 1 Else 0 End)+(Case when Day5 ='CL' Then 1 Else 0 End)+(Case when Day6 ='CL' Then 1 Else 0 End)+  (Case when Day7 ='CL' Then 1 Else 0 End)+(Case when Day8 ='CL' Then 1 Else 0 End)+(Case when Day9 ='CL' Then 1 Else 0 End)+(Case when Day10 ='CL' Then 1 Else 0 End)+(Case when Day11 ='CL' Then 1 Else 0 End)+  (Case when Day12 ='CL' Then 1 Else 0 End)+(Case when Day13 ='CL' Then 1 Else 0 End)+(Case when Day14 ='CL' Then 1 Else 0 End)+(Case when Day15 ='CL' Then 1 Else 0 End)+(Case when Day16 ='CL' Then 1 Else 0 End) + (Case when Day17 ='CL' Then 1 Else 0 End)+(Case when Day18 ='CL' Then 1 Else 0 End)+(Case when Day19 ='CL' Then 1 Else 0 End)+        (Case when Day20 ='CL' Then 1 Else 0 End)+(Case when Day21 ='CL' Then 1 Else 0 End)+(Case when Day22 ='CL' Then 1 Else 0 End)+ " _
                    & " (Case when Day23 ='CL' Then 1 Else 0 End)+(Case when Day24 ='CL' Then 1 Else 0 End)+(Case when Day25 ='CL' Then 1 Else 0 End)+        (Case when Day26 ='CL' Then 1 Else 0 End)+(Case when Day27 ='CL' Then 1 Else 0 End)+(Case when Day28 ='CL' Then 1 Else 0 End)+         (Case when Day29 ='CL' Then 1 Else 0 End)+(Case when Day30 ='CL' Then 1 Else 0 End)+(Case when Day31 ='CL' Then 1 Else 0 End) as CL,        (Case when Day1 ='PL' Then 1 Else 0 End)+(Case when Day2 ='PL' Then 1 Else 0 End)+(Case when Day3 ='PL' Then 1 Else 0 End)+         (Case when Day4 ='PL' Then 1 Else 0 End)+(Case when Day5 ='PL' Then 1 Else 0 End)+(Case when Day6 ='PL' Then 1 Else 0 End)+        (Case when Day7 ='PL' Then 1 Else 0 End)+(Case when Day8 ='PL' Then 1 Else 0 End)+(Case when Day9 ='PL' Then 1 Else 0 End)+(Case when Day10 ='PL' Then 1 Else 0 End)+(Case when Day11 ='PL' Then 1 Else 0 End)+ " _
                    & " (Case when Day12 ='PL' Then 1 Else 0 End)+(Case when Day13 ='PL' Then 1 Else 0 End)+(Case when Day14 ='PL' Then 1 Else 0 End)+(Case when Day15 ='PL' Then 1 Else 0 End)+(Case when Day16 ='PL' Then 1 Else 0 End)+          (Case when Day17 ='PL' Then 1 Else 0 End)+(Case when Day18 ='PL' Then 1 Else 0 End)+(Case when Day19 ='PL' Then 1 Else 0 End)+        (Case when Day20 ='PL' Then 1 Else 0 End)+(Case when Day21 ='PL' Then 1 Else 0 End)+(Case when Day22 ='PL' Then 1 Else 0 End)+        (Case when Day23 ='PL' Then 1 Else 0 End)+(Case when Day24 ='PL' Then 1 Else 0 End)+(Case when Day25 ='PL' Then 1 Else 0 End)+        (Case when Day26 ='PL' Then 1 Else 0 End)+(Case when Day27 ='PL' Then 1 Else 0 End)+(Case when Day28 ='PL' Then 1 Else 0 End)+ " _
                    & " (Case when Day29 ='PL' Then 1 Else 0 End)+(Case when Day30 ='PL' Then 1 Else 0 End)+(Case when Day31 ='PL' Then 1 Else 0 End) as PL,        (Case when Day1 ='WH' Then 1 Else 0 End)+(Case when Day2 ='WH' Then 1 Else 0 End)+(Case when Day3 ='WH' Then 1 Else 0 End)+         (Case when Day4 ='WH' Then 1 Else 0 End)+(Case when Day5 ='WH' Then 1 Else 0 End)+(Case when Day6 ='WH' Then 1 Else 0 End)+        (Case when Day7 ='WH' Then 1 Else 0 End)+(Case when Day8 ='WH' Then 1 Else 0 End)+(Case when Day9 ='WH' Then 1 Else 0 End)+(Case when Day10 ='WH' Then 1 Else 0 End)+(Case when Day11 ='WH' Then 1 Else 0 End)+ " _
                    & " (Case when Day12 ='WH' Then 1 Else 0 End)+(Case when Day13 ='WH' Then 1 Else 0 End)+(Case when Day14 ='WH' Then 1 Else 0 End)+(Case when Day15 ='WH' Then 1 Else 0 End)+(Case when Day16 ='WH' Then 1 Else 0 End)+        (Case when Day17 ='WH' Then 1 Else 0 End)+(Case when Day18 ='WH' Then 1 Else 0 End)+(Case when Day19 ='WH' Then 1 Else 0 End)+        (Case when Day20 ='WH' Then 1 Else 0 End)+(Case when Day21 ='WH' Then 1 Else 0 End)+(Case when Day22 ='WH' Then 1 Else 0 End)+ (Case when Day23 ='WH' Then 1 Else 0 End)+(Case when Day24 ='WH' Then 1 Else 0 End)+(Case when Day25 ='WH' Then 1 Else 0 End)+    (Case when Day26 ='WH' Then 1 Else 0 End)+(Case when Day27 ='WH' Then 1 Else 0 End)+(Case when Day28 ='WH' Then 1 Else 0 End)+ " _
                    & " (Case when Day29 ='WH' Then 1 Else 0 End)+(Case when Day30 ='WH' Then 1 Else 0 End)+(Case when Day31 ='WH' Then 1 Else 0 End) as WH, (Case when Day1 ='HD' Then 1 Else 0 End)+(Case when Day2 ='HD' Then 1 Else 0 End)+(Case when Day3 ='HD' Then 1 Else 0 End)+        (Case when Day4 ='HD' Then 1 Else 0 End)+(Case when Day5 ='HD' Then 1 Else 0 End)+(Case when Day6 ='HD' Then 1 Else 0 End)+" _
                    & " (Case when Day7 ='HD' Then 1 Else 0 End)+(Case when Day8 ='HD' Then 1 Else 0 End)+(Case when Day9 ='HD' Then 1 Else 0 End)+(Case when Day10 ='HD' Then 1 Else 0 End)+(Case when Day11 ='HD' Then 1 Else 0 End)+        (Case when Day12 ='HD' Then 1 Else 0 End)+(Case when Day13 ='HD' Then 1 Else 0 End)+(Case when Day14 ='HD' Then 1 Else 0 End)+(Case when Day15 ='HD' Then 1 Else 0 End)+(Case when Day16 ='HD' Then 1 Else 0 End)+  " _
                    & " (Case when Day17 ='HD' Then 1 Else 0 End)+(Case when Day18 ='HD' Then 1 Else 0 End)+(Case when Day19 ='HD' Then 1 Else 0 End)+        (Case when Day20 ='HD' Then 1 Else 0 End)+(Case when Day21 ='HD' Then 1 Else 0 End)+(Case when Day22 ='HD' Then 1 Else 0 End)+(Case when Day23 ='HD' Then 1 Else 0 End)+(Case when Day24 ='HD' Then 1 Else 0 End)+(Case when Day25 ='HD' Then 1 Else 0 End)+        (Case when Day26 ='HD' Then 1 Else 0 End)+(Case when Day27 ='HD' Then 1 Else 0 End)+(Case when Day28 ='HD' Then 1 Else 0 End)+  " _
                    & " (Case when Day29 ='HD' Then 1 Else 0 End)+(Case when Day30 ='HD' Then 1 Else 0 End)+(Case when Day31 ='HD' Then 1 Else 0 End) as HD, " _
                    & " (Case when Day1 ='H' Then 1 Else 0 End)+(Case when Day2 ='H' Then 1 Else 0 End)+(Case when Day3 ='H' Then 1 Else 0 End)+        (Case when Day4 ='H' Then 1 Else 0 End)+(Case when Day5 ='H' Then 1 Else 0 End)+(Case when Day6 ='H' Then 1 Else 0 End)+        (Case when Day7 ='H' Then 1 Else 0 End)+(Case when Day8 ='H' Then 1 Else 0 End)+(Case when Day9 ='H' Then 1 Else 0 End)+(Case when Day10 ='H' Then 1 Else 0 End)+(Case when Day11 ='H' Then 1 Else 0 End)+ " _
                    & " (Case when Day12 ='H' Then 1 Else 0 End)+(Case when Day13 ='H' Then 1 Else 0 End)+(Case when Day14 ='H' Then 1 Else 0 End)+(Case when Day15 ='H' Then 1 Else 0 End)+(Case when Day16 ='H' Then 1 Else 0 End)+ " _
                    & " (Case when Day17 ='H' Then 1 Else 0 End)+(Case when Day18 ='H' Then 1 Else 0 End)+(Case when Day19 ='H' Then 1 Else 0 End)+        (Case when Day20 ='H' Then 1 Else 0 End)+(Case when Day21 ='H' Then 1 Else 0 End)+(Case when Day22 ='H' Then 1 Else 0 End)+ " _
                    & " (Case when Day23 ='H' Then 1 Else 0 End)+(Case when Day24 ='H' Then 1 Else 0 End)+(Case when Day25 ='H' Then 1 Else 0 End)+ " _
                    & " (Case when Day26 ='H' Then 1 Else 0 End)+(Case when Day27 ='H' Then 1 Else 0 End)+(Case when Day28 ='H' Then 1 Else 0 End)+ " _
                    & " (Case when Day29 ='H' Then 1 Else 0 End)+(Case when Day30 ='H' Then 1 Else 0 End)+(Case when Day31 ='H' Then 1 Else 0 End) as H, " _
                    & " Left(Convert(varchar(10),mondate ,103),2) as TotalDays  From DailyAtten Where Empid ='" + rsData!EmpId + " ' And MonDate = ' " + Format(rsData!mondate, "dd-mmm-yyyy") + "') as P"
                
                Dim Data1 As New ADODB.Recordset
                
                Data1.Open mStr, Cnndatabase, adOpenStatic, adLockReadOnly
                If Data1.EOF <> True Then
                        Do While Data1.EOF <> True
                            Dim rsDatanew As New ADODB.Recordset
                            For i = 1 To 8
                                OpenRsAdd rsDatanew, "DailyLeave", ""
                                    With rsDatanew
                                        .AddNew
                                        NullValueCheck rsDatanew
                                        !EmpId = Data1!EmpId
                                        !mondate = rsData!mondate
                                        !Authids = gUser
                                        !HWserial = gHWSerial
                                        !HwSerial2 = gHWSerial
                                        !Authorise = "A00"
                                        !branch = gBranch
                                        !Saltype = "S"
                                        If i = 1 Then
                                            !Days = Data1!Present
                                            !Type = "P"
                                        ElseIf i = 2 Then
                                            !Days = Data1!Absent
                                            !Type = "A"
                                        ElseIf i = 3 Then
                                            !Days = Data1!CL
                                            !Type = "CL"
                                        ElseIf i = 4 Then
                                            !Days = Data1!PL
                                            !Type = "PL"
                                        ElseIf i = 5 Then
                                            !Days = Data1!SL
                                            !Type = "SL"
                                        ElseIf i = 6 Then
                                            !Days = Data1!WH
                                            !Type = "WH"
                                        ElseIf i = 7 Then
                                            !Days = Data1!H
                                            !Type = "H"
                                        ElseIf i = 8 Then
                                            !Days = Data1!HD
                                            !Type = "HD"
                                        End If
                                        .Update
                                    End With
                                rsDatanew.Close
                            Next
                            Data1.MoveNext
                        Loop
                End If
                Data1.Close
            End If
          rsData.MoveNext
          Loop
    End If
    rsData.Close
    Griddata.Clear
    Griddata.Rows = 2
    MsgBox "Successfully Updated"
    Cnndatabase.Execute "If (Select count(*) From SysObjects where Name='TmpEmpAtted')>0 Begin Drop Table TmpEmpAtted End"
    Cnndatabase.Execute "If (Select count(*) From SysObjects where Name='HoursDetailsNew')>0 Begin Drop Table HoursDetailsNew End"
End Sub

Private Sub Form_Load()
    'Config.mdb -->   arms2721954
    dtpfrom.value = Format(Now, "dd-mmm-yyyy")
    dtpto.value = Format(Now, "dd-mmm-yyyy")
    txtMonth.Text = PAD(CStr(Month(Date) + 1), 2, "0")
    txtYear.Text = Year(Date)
    CmbLeave.Clear
    Dim Rs As New ADODB.Recordset
    Rs.Open "Select 'P' as Name Union All Select 'A' as Name Union All Select 'WH' as Name Union All Select 'HD' as Name Union All Select 'H' as Name Union All Select Leave from Leave", Cnndatabase, adOpenStatic
    If Rs.EOF <> True Then
        Do While Rs.EOF <> True
            CmbLeave.AddItem Rs.Fields(0)
            Rs.MoveNext
        Loop
    End If
    Rs.Close
    CmbStatus.Clear
    Rs.Open "Select 'P-Present' as Name Union All Select 'A-Abesnt' as Name Union All Select 'WH-Working Holiday' as Name Union All Select 'HD-Holiday' as Name Union All Select 'H-Halfday' as Name Union All Select Leave from Leave", Cnndatabase, adOpenStatic
    If Rs.EOF <> True Then
        Do While Rs.EOF <> True
            CmbStatus.AddItem Rs.Fields(0)
            Rs.MoveNext
        Loop
    End If
    Rs.Close
    ComboAdd CmbFilter, "Select Name+' - '+EmpID as Name from Employee Where Status = 'W' Order By 1 "
    ChkStatus_Click
    Chkfilter_Click
End Sub
Private Sub GridData_Click()
   mRow = Griddata.RowSel
   mCol = Griddata.ColSel
    If mCol = 4 Then
        If Griddata.TextMatrix(mRow, mCol) <> "P" And Griddata.TextMatrix(mRow, 5) <> "" Then
            Griddata.Col = mCol
            Griddata.Row = mRow
            CmbLeave.Move Griddata.Left + Griddata.CellLeft, Griddata.Top + Griddata.CellTop, Griddata.CellWidth
            CmbLeave.Visible = True
        Else
            CmbLeave.Visible = False
        End If
    ElseIf mCol = 6 Or mCol = 7 Or mCol = 9 Or mCol = 10 Or mCol = 12 Or mCol = 13 Or mCol = 15 Or mCol = 16 Or mCol = 18 Or mCol = 19 Then
        If Griddata.CellBackColor = vbRed Then
            With frmAttendanceERROR
                 .mEmpidUpdate = Griddata.TextMatrix(mRow, 0)
                 .dbcID.Text = Griddata.TextMatrix(mRow, 0)
                 .dbcEmp.Text = Griddata.TextMatrix(mRow, 1)
                 .txtDate.Text = Griddata.TextMatrix(mRow, 2)
                 .mColumn = mCol
                 .dbcEmp.Enabled = False
                 .dbcID.Enabled = False
                 .cmdRefresh_Click
                 .Enabled = True
                 .Tag = ""
                 .Show vbModal
                 If frmAttendanceERROR.Tag <> "" Then
                    cmdRefresh_Click
                 End If
            End With
            Unload frmAttendanceERROR
        End If
    End If
    'CmbLeave.Visible = False
End Sub


Private Sub txtMonth_Validate(Cancel As Boolean)
    txtMonth.Text = PAD(CStr(Val(txtMonth.Text)), 2, "0")
End Sub
Private Function FindValueAccess(mStr As String) As String
    FindValueAccess = ""
    Dim rsfind As New ADODB.Recordset
    rsfind.CursorLocation = adUseClient
    rsfind.Open mStr, cnnAccess, adOpenStatic, adLockReadOnly, adCmdText
    If rsfind.EOF = False Then
        FindValueAccess = rsfind.Fields(0).value
    End If
End Function

Private Sub XButton1_Click()

End Sub
