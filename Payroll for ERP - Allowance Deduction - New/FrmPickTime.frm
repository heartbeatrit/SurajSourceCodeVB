VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmPickTime 
   BackColor       =   &H0085FAF1&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Pick time from biomatrix machine"
   ClientHeight    =   2970
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6225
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
   MaxButton       =   0   'False
   ScaleHeight     =   2970
   ScaleWidth      =   6225
   StartUpPosition =   2  'CenterScreen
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
      Left            =   3720
      TabIndex        =   5
      Top             =   1080
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
      _Version        =   393216
      Format          =   158466049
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
      Left            =   1440
      TabIndex        =   4
      Top             =   1080
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   158466049
      CurrentDate     =   41086
   End
   Begin VB.CommandButton cmdPick 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Pick Data"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1920
      Width           =   1455
   End
   Begin VB.TextBox txtYear 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   3600
      TabIndex        =   2
      Text            =   "2011"
      Top             =   360
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtMonth 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2760
      TabIndex        =   1
      Text            =   "11"
      Top             =   360
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "From"
      Height          =   255
      Left            =   600
      TabIndex        =   6
      Top             =   1200
      Width           =   615
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Pick Data of the Month"
      Height          =   495
      Left            =   720
      TabIndex        =   0
      Top             =   360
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
    Dim mMonDate As String, i As Integer, mMonthDay As Integer
    
Private Sub cmdPick_Click()
    Dim mFrmdate As String, mToDate As String
   ' If IsDate(MMddYY("01-" + txtMonth.Text + "-" + txtYear.Text)) = False Then
   '     MsgBox "Entered month and year is not valid", vbOKOnly + vbInformation
   '     Exit Sub
   ' End If
    
    i = DateDiff("d", MMddYY(dtpfrom.Value), MMddYY(dtpto.Value))
    'mMonDate = MMddYY(DateAdd("d", i - 1, MMddYY("01-" + txtMonth.Text + "-" + txtYear.Text)))
    mMonDate = FindValue("Select Convert(Varchar(10),Cast(DATEADD(s,-1,DATEADD(mm, DATEDIFF(m,0,'" & Format(dtpfrom.Value, "dd-mmm-yyyy") & "')+1,0)) as DateTime),103) as MonDate")
    'mMonDate = DateAdd("mm", 30, dtpfrom.value)

    mMonthDay = i
    mMonDate = Format(mMonDate, "DD-MMM-YYYY")
    'mFrmDate = MMddYY(dtpfrom.value)
    'mTodate = MMddYY(dtpto.value)
    mFrmdate = Format(dtpfrom.Value, "yyyy/mm/dd")
    mToDate = Format(dtpto.Value, "yyyy/mm/dd")
    
    If FindData("Monthly", "EMPID", "MonDate= '" + Format(mMonDate, "dd-mmm-yyyy") + "'") <> "" Then
        MsgBox "Salary already entered of this month. You can't update it now.", vbOKOnly + vbInformation
        Exit Sub
    End If
     Dim cnnAccess As New ADODB.Connection
    Dim rsData As New ADODB.Recordset, mSTime As String, mETime As String, mError As Boolean, rsEmp As New ADODB.Recordset, mTouchValue As String
    cnnAccess.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\Config.mdb;ms access;Pwd=arms2721954"
    
    mTouchValue = "0010104" + Format(FindValue("Select getdate()"), "yyyyhhmm")
    
    rsData.CursorLocation = adUseClient
    Dim mStrQuery As String
    'mStrQuery = "Select Distinct ECode,EDate from EmpAttendance where Month(EDate)='" + CStr(Val(txtMonth.Text)) + "' And Year(EDate)='" + CStr(Val(txtYear.Text)) + "' Order by ECode,EDate"
    mStrQuery = "Select * From EmpAttendance where Format(EDate,'yyyy/mm/dd') Between '" + mFrmdate + "' And '" + mToDate + "' Order by ECode,EDate,ETime"
    'mStrQuery = "Select Ecode,Edate From Empattendance where Edate Between '" + mFrmDate + "' And '" + mTodate + "' "
    ''Old Query ''
    rsData.Open mStrQuery, cnnAccess, adOpenStatic, adLockReadOnly, adCmdText
    ''New Change By Ramesh 26-06-2012''
    'rsData.Open mStrQuery, cnnAccess, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.RecordCount = 0 Then
        MsgBox "No Data found", vbOKOnly + vbInformation
        rsData.Close
        Exit Sub
    End If
    
    If Dir(App.Path + "\AttendanceError.txt") <> "" Then Kill App.Path + "\AttendanceError.txt"
    
    Open App.Path + "\AttendanceError.txt" For Output As #1  'open file for input'
    
    Xmain.gsDbDbf.Execute "If (Select count(*) From SysObjects where Name='TmpEmpAtted')>0 Begin Drop Table TmpEmpAtted End"
    Xmain.gsDbDbf.Execute "Create Table TmpEmpAtted (EmpID Varchar(6),DocDate DateTime,WorkingDay MOney) "
    
    mError = False
    Dim mMinute As Currency, mWorkingMinute As Currency, mWETime As String, mWSTime As String, mDayName As String
    Dim mWKDay As String, mEmpId As String, mDay As Currency, mDiff As Currency, mHalfDay As Integer, mGatePassLeave As Integer
    Dim mOldEmpId As String
    rsData.MoveFirst
    Do While rsData.EOF = False
        If rsData!ECode = "00014" Then
            mGatePassLeave = 0
        End If
        mEmpId = "1" + rsData!ECode
        If mEmpId = mOldEmpId And mOldEmpId <> "" Then
            i = i + 1
        Else
            i = i + 1
        End If
       'mMinute = DateDiff("n", "01-Apr-2011 " + mSTime + ":00", "01-Apr-2011 " + mETime + ":00")
       If i > 2 Then
                 mFrmdate = Format(dtpfrom.Value, "dd-MMM-yyyy") + " " + mSTime + ":00"
                 mToDate = Format(dtpto.Value, "dd-MMM-yyyy") + " " + mETime + ":00"
                
                 mMinute = DateDiff("n", mFrmdate, mToDate)
                 
                 
                 mWKDay = CStr(Val(DatePart("w", rsData!EDate)))
                 
                 If mWKDay = "2" Then
                     mWKDay = "Mon"
                 ElseIf mWKDay = "3" Then
                     mWKDay = "Tue"
                 ElseIf mWKDay = "4" Then
                     mWKDay = "Wed"
                 ElseIf mWKDay = "5" Then
                     mWKDay = "Thu"
                 ElseIf mWKDay = "6" Then
                     mWKDay = "Fri"
                 ElseIf mWKDay = "7" Then
                     mWKDay = "Sat"
                 ElseIf mWKDay = "1" Then
                     mWKDay = "Sun"
                 End If
                 
                 mWSTime = FindValue("Select Top 1 " + mWKDay + "From From EmpHoursSetup where EmpID='" + mEmpId + "' And Branch='" + gBranch + "'")
                 mWETime = FindValue("Select Top 1 " + mWKDay + "To   From EmpHoursSetup where EmpID='" + mEmpId + "' And Branch='" + gBranch + "'")
                 
                 If Val(mWSTime) = 0 Or Val(mWETime) = 0 Then GoTo mNext
                 
                 mWSTime = Replace(mWSTime, ".", ":")
                 mWETime = Replace(mWETime, ".", ":")
                 
                 If Len(mWSTime) < 3 Then mWSTime = PAD(mWSTime, 2, "0") + ":00"
                 If Len(mWETime) < 3 Then mWETime = PAD(mWETime, 2, "0") + ":00"
                 
                 mWSTime = PAD(mWSTime, 5, "0", False)
                 mWETime = PAD(mWETime, 5, "0", False)
                 Debug.Print rsData!EDate
                 On Error Resume Next
                 mGatePassLeave = Val(FindValue("Select IsNull(Sum(Cast(LeaveMinute as Int)),0) as mVal From EmpGatePass where EmpID='" + mEmpId + "' and LeaveDate='" + MMddYY(rsData!EDate) + "' and LeaveDeduct=1"))
                 
                 mWorkingMinute = DateDiff("n", "01-Apr-2011 " + mWSTime + ":00", "01-Apr-2011 " + mWETime + ":00")
                 mWorkingMinute = mWorkingMinute - mGatePassLeave
                 mWorkingMinute = mWorkingMinute / 60
                 mMinute = mMinute / 60
                 mWKDay = "0"
                 
                 mDiff = (mMinute * 100 / mWorkingMinute)
                 
                 If mMinute < mWorkingMinute Then
                     If mDiff > 5 And mDiff <= 25 Then
                         mWKDay = "0.25"
                     ElseIf mDiff > 25 And mDiff <= 50 Then
                         mWKDay = "0.50"
                     ElseIf mDiff > 50 And mDiff <= 75 Then
                         mWKDay = "0.75"
                     ElseIf mDiff > 75 Then
                         mWKDay = "1"
                     End If
                 Else
                     mWKDay = "1"
                 End If
                 
                 If Val(mWKDay) <> 0 Then
                     'Xmain.gsDbDbf.Execute "Delete fROM HoursDetails Where EmpId = '" + mEmpID + "' And ADate = '" + MMddYY(rsData!EDate) + "'"
                     If FindData("HoursDetails", "EMPID", "EmpId = '" + mEmpId + "' And ADate = '" + MMddYY(rsData!EDate) + "'") = "" Then
                          Xmain.gsDbDbf.Execute "Insert into TmpEmpAtted (EmpID,DocDate,WorkingDay) Values ('" + mEmpId + "','" + MMddYY(rsData!EDate) + "'," + CStr(Val(mWKDay)) + ")"
                         Xmain.gsDbDbf.Execute "Insert into HoursDetails (EmpID, MonDate,aDate,EmpIN,EmpOut,Days,Worked) " _
                             & "Select '" + mEmpId + "' as EmpID, '" + Format(mMonDate, "dd-mmm-yyyy") + "' as MonDate," _
                             & "'" + MMddYY(rsData!EDate) + "' as aDate," _
                             & CStr(Val(Replace(mSTime, ":", "."))) + " as EmpIN," _
                             & CStr(Val(Replace(mETime, ":", "."))) + " as EmpOUT," + CStr(Val(mWKDay)) + " as Days,1 as Worked"
                     End If
                 End If
                Else
            mSTime = FindValueAccess("Select Top 1 ETime From EmpAttendance where EDate=#" + MMddYY(rsData!EDate) + "# And ECode='" + rsData!ECode + "' Order by ETime")
            mETime = FindValueAccess("Select Top 1 ETime From EmpAttendance where EDate=#" + MMddYY(rsData!EDate) + "# And ECode='" + rsData!ECode + "' Order by ETime Desc")
            If mSTime = "" Or mETime = "" Then
                Print #1, "EmpID : " + rsData!ECode
                If mError = False Then mError = True
                GoTo mNext
            End If
             mFrmdate = Format(dtpfrom.Value, "dd-MMM-yyyy") + " " + mSTime + ":00"
        mToDate = Format(dtpto.Value, "dd-MMM-yyyy") + " " + mETime + ":00"
       
        mMinute = DateDiff("n", mFrmdate, mToDate)
        
        
        mWKDay = CStr(Val(DatePart("w", rsData!EDate)))
        
        If mWKDay = "2" Then
            mWKDay = "Mon"
        ElseIf mWKDay = "3" Then
            mWKDay = "Tue"
        ElseIf mWKDay = "4" Then
            mWKDay = "Wed"
        ElseIf mWKDay = "5" Then
            mWKDay = "Thu"
        ElseIf mWKDay = "6" Then
            mWKDay = "Fri"
        ElseIf mWKDay = "7" Then
            mWKDay = "Sat"
        ElseIf mWKDay = "1" Then
            mWKDay = "Sun"
        End If
        
        mWSTime = FindValue("Select Top 1 " + mWKDay + "From From EmpHoursSetup where EmpID='" + mEmpId + "' And Branch='" + gBranch + "'")
        mWETime = FindValue("Select Top 1 " + mWKDay + "To   From EmpHoursSetup where EmpID='" + mEmpId + "' And Branch='" + gBranch + "'")
        
        If Val(mWSTime) = 0 Or Val(mWETime) = 0 Then GoTo mNext
        
        mWSTime = Replace(mWSTime, ".", ":")
        mWETime = Replace(mWETime, ".", ":")
        
        If Len(mWSTime) < 3 Then mWSTime = PAD(mWSTime, 2, "0") + ":00"
        If Len(mWETime) < 3 Then mWETime = PAD(mWETime, 2, "0") + ":00"
        
        mWSTime = PAD(mWSTime, 5, "0", False)
        mWETime = PAD(mWETime, 5, "0", False)
        Debug.Print rsData!EDate
        On Error Resume Next
        mGatePassLeave = Val(FindValue("Select IsNull(Sum(Cast(LeaveMinute as Int)),0) as mVal From EmpGatePass where EmpID='" + mEmpId + "' and LeaveDate='" + MMddYY(rsData!EDate) + "' and LeaveDeduct=1"))
        
        mWorkingMinute = DateDiff("n", "01-Apr-2011 " + mWSTime + ":00", "01-Apr-2011 " + mWETime + ":00")
        mWorkingMinute = mWorkingMinute - mGatePassLeave
        mWorkingMinute = mWorkingMinute / 60
        mMinute = mMinute / 60
        mWKDay = "0"
        
        mDiff = (mMinute * 100 / mWorkingMinute)
        
        If mMinute < mWorkingMinute Then
            If mDiff > 5 And mDiff <= 25 Then
                mWKDay = "0.25"
            ElseIf mDiff > 25 And mDiff <= 50 Then
                mWKDay = "0.50"
            ElseIf mDiff > 50 And mDiff <= 75 Then
                mWKDay = "0.75"
            ElseIf mDiff > 75 Then
                mWKDay = "1"
            End If
        Else
            mWKDay = "1"
        End If
        
        If Val(mWKDay) <> 0 Then
            'Xmain.gsDbDbf.Execute "Delete fROM HoursDetails Where EmpId = '" + mEmpID + "' And ADate = '" + MMddYY(rsData!EDate) + "'"
            If FindData("HoursDetails", "EMPID", "EmpId = '" + mEmpId + "' And ADate = '" + MMddYY(rsData!EDate) + "'") = "" Then
                 Xmain.gsDbDbf.Execute "Insert into TmpEmpAtted (EmpID,DocDate,WorkingDay) Values ('" + mEmpId + "','" + MMddYY(rsData!EDate) + "'," + CStr(Val(mWKDay)) + ")"
                Xmain.gsDbDbf.Execute "Insert into HoursDetails (EmpID, MonDate,aDate,EmpIN,EmpOut,Days,Worked) " _
                    & "Select '" + mEmpId + "' as EmpID, '" + Format(mMonDate, "dd-mmm-yyyy") + "' as MonDate," _
                    & "'" + MMddYY(rsData!EDate) + "' as aDate," _
                    & CStr(Val(Replace(mSTime, ":", "."))) + " as EmpIN," _
                    & CStr(Val(Replace(mETime, ":", "."))) + " as EmpOUT," + CStr(Val(mWKDay)) + " as Days,1 as Worked"
            End If
        End If
    End If
mNext:
    mOldEmpId = mEmpId
        rsData.MoveNext
    Loop
    rsData.Close
    Close #1
    'Xmain.gsDbDbf.Execute "Delete From DailyAtten where MonDate='" + mMonDate + "'"
    If FindData("DailyAtten", "EMPID", " EmpID='" + mEmpId + "' And MonDate='" + mMonDate + "' And Branch='" + gBranch + "'") = "" Then
    rsData.CursorLocation = adUseClient
    rsData.Open "Select * from TmpEmpAtted Order by EmpID,DocDate", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        rsData.MoveFirst
        Do While rsData.EOF = False
            If FindValue("Select IsNull(EmpID,'') From DailyAtten where EmpID='" + rsData!Empid + "' And MonDate='" + mMonDate + "' And Branch='" + gBranch + "'") = "" Then
                rsEmp.CursorLocation = adUseClient
                rsEmp.Open "Select * from DailyAtten where 1=2", Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
                rsEmp.AddNew
                NullValueCheck rsEmp
                rsEmp!Branch = gBranch
                rsEmp!Empid = rsData!Empid
                rsEmp!mondate = mMonDate
                rsEmp.Update
                rsEmp.Close
            End If
            
            mWKDay = ""
            If rsData!WorkingDay = 1 Then
                mWKDay = "P"
            ElseIf rsData!WorkingDay = 0.25 Then
                mWKDay = "1/4"
            ElseIf rsData!WorkingDay = 0.5 Then
                mWKDay = "H"
            ElseIf rsData!WorkingDay = 0.75 Then
                mWKDay = "3/4"
            End If
            
            Xmain.gsDbDbf.Execute "Update DailyAtten Set Day" + CStr(Day(rsData!Docdate)) + "='" + mWKDay + "' where EmpID='" + rsData!Empid + "' And MonDate='" + mMonDate + "' and Branch='" + gBranch + "'"
            rsData.MoveNext
        Loop
    End If
    rsData.Close
    End If
    
    With rsData
        
        Xmain.gsDbDbf.Execute "Delete From DailyLeave where MonDate='" + mMonDate + "'"
        
        .CursorLocation = adUseClient
        .Open "Select * From DailyAtten where MonDate='" + mMonDate + "' and Branch='" + gBranch + "'", Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                
                mDay = 0: mHalfDay = 0
                For i = 1 To mMonthDay
                    If Trim(.Fields("Day" + CStr(i)).Value) = "" Then .Fields("Day" + CStr(i)).Value = "A"
                    
                    If .Fields("Day" + CStr(i)).Value = "P" Then
                        mDay = mDay + 1
                    ElseIf .Fields("Day" + CStr(i)).Value = "1/2" Then
                        mDay = mDay + 0.25
                    ElseIf .Fields("Day" + CStr(i)).Value = "H" Then
                        mHalfDay = mHalfDay + 0.5
                    ElseIf .Fields("Day" + CStr(i)).Value = "3/4" Then
                        mDay = mDay + 0.75
                    End If
                Next
                .Update
                
                Xmain.gsDbDbf.Execute "Insert into DailyLeave (Branch,Days,EmpID,MonDate,SalType,Type,TouchValue,EnteredBy,Authorise,AuthIDS,HWSerial,HWSerial2) " _
                    & " Select Branch='" + gBranch + "',Days=" + CStr(mDay) + ",EmpID='" + rsData!Empid + "',MonDate='" + MMddYY(mMonDate) + "'," _
                    & "SalType='S',Type='P',TouchValue=" + CStr(Val(mTouchValue)) + ",EnteredBy='Super',Authorise='',AuthIDS='',HWSerial='',HWSerial2=''"
                
                Xmain.gsDbDbf.Execute "Insert into DailyLeave (Branch,Days,EmpID,MonDate,SalType,Type,TouchValue,EnteredBy,Authorise,AuthIDS,HWSerial,HWSerial2) " _
                    & " Select Branch='" + gBranch + "',Days=" + CStr(mMonthDay - mDay) + ",EmpID='" + rsData!Empid + "',MonDate='" + MMddYY(mMonDate) + "'," _
                    & "SalType='S',Type='A',TouchValue=" + CStr(Val(mTouchValue)) + ",EnteredBy='Super',Authorise='',AuthIDS='',HWSerial='',HWSerial2=''"
                
                Xmain.gsDbDbf.Execute "Insert into DailyLeave (Branch,Days,EmpID,MonDate,SalType,Type,TouchValue,EnteredBy,Authorise,AuthIDS,HWSerial,HWSerial2) " _
                    & " Select Branch='" + gBranch + "',Days=" + CStr(mHalfDay) + ",EmpID='" + rsData!Empid + "',MonDate='" + MMddYY(mMonDate) + "'," _
                    & "SalType='S',Type='H',TouchValue=" + CStr(Val(mTouchValue)) + ",EnteredBy='Super',Authorise='',AuthIDS='',HWSerial='',HWSerial2=''"
                
                Xmain.gsDbDbf.Execute "Insert into DailyLeave (Branch,Days,EmpID,MonDate,SalType,Type,TouchValue,EnteredBy,Authorise,AuthIDS,HWSerial,HWSerial2) " _
                    & " Select Branch='" + gBranch + "',Days=0,EmpID='" + rsData!Empid + "',MonDate='" + MMddYY(mMonDate) + "'," _
                    & "SalType='S',Type='WH',TouchValue=" + CStr(Val(mTouchValue)) + ",EnteredBy='Super',Authorise='',AuthIDS='',HWSerial='',HWSerial2=''"
                
                Xmain.gsDbDbf.Execute "Insert into DailyLeave (Branch,Days,EmpID,MonDate,SalType,Type,TouchValue,EnteredBy,Authorise,AuthIDS,HWSerial,HWSerial2) " _
                    & " Select Branch='" + gBranch + "',Days=0,EmpID='" + rsData!Empid + "',MonDate='" + MMddYY(mMonDate) + "'," _
                    & "SalType='S',Type='T',TouchValue=" + CStr(Val(mTouchValue)) + ",EnteredBy='Super',Authorise='',AuthIDS='',HWSerial='',HWSerial2=''"
                
                Xmain.gsDbDbf.Execute "Insert into DailyLeave (Branch,Days,EmpID,MonDate,SalType,Type,TouchValue,EnteredBy,Authorise,AuthIDS,HWSerial,HWSerial2) " _
                    & " Select Branch='" + gBranch + "',Days=0,EmpID='" + rsData!Empid + "',MonDate='" + MMddYY(mMonDate) + "'," _
                    & "SalType='S',Type='HD',TouchValue=" + CStr(Val(mTouchValue)) + ",EnteredBy='Super',Authorise='',AuthIDS='',HWSerial='',HWSerial2=''"
                .MoveNext
            Loop
        End If
        .Close
    End With
    cnnAccess.Close
    MsgBox "Please check " + App.Path + "\AttendanceError.txt for if any query found when attendance genration"
End Sub

Private Sub Form_Load()
    'Config.mdb -->   arms2721954
    dtpfrom.Value = Format(Now, "dd-mmm-yyyy")
    dtpto.Value = Format(Now, "dd-mmm-yyyy")
    txtMonth.Text = PAD(CStr(Month(Date) + 1), 2, "0")
    txtYear.Text = Year(Date)
End Sub

Private Sub txtMonth_Validate(Cancel As Boolean)
    txtMonth.Text = PAD(CStr(Val(txtMonth.Text)), 2, "0")

End Sub

Private Function FindValueAccess(mstr As String) As String
    FindValueAccess = ""
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open mstr, cnnAccess, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.EOF = False Then
        FindValueAccess = rsFind.Fields(0).Value
    End If
End Function
