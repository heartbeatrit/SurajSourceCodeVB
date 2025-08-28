VERSION 5.00
Object = "{143BC727-C2E3-11D3-8405-008048CACFAA}#1.1#0"; "Etched.ocx"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmShiftRotation 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   ClientHeight    =   2745
   ClientLeft      =   120
   ClientTop       =   120
   ClientWidth     =   4500
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   2745
   ScaleWidth      =   4500
   StartUpPosition =   3  'Windows Default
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
      Left            =   2760
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   2160
      Width           =   1575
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
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   1320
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
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   840
      Width           =   1815
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   8985
      TabIndex        =   0
      Top             =   0
      Width           =   9015
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   3960
         TabIndex        =   1
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmShiftRotation.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   68076
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Shift Rotation"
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
         Left            =   120
         TabIndex        =   2
         Top             =   105
         Width           =   4215
      End
   End
   Begin Etched.EtchedLine EtchedLine1 
      Height          =   30
      Index           =   0
      Left            =   0
      TabIndex        =   7
      Top             =   2040
      Width           =   7785
      _ExtentX        =   13732
      _ExtentY        =   53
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
      Left            =   240
      TabIndex        =   6
      Top             =   1320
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
      Left            =   240
      TabIndex        =   5
      Top             =   840
      Width           =   1215
   End
End
Attribute VB_Name = "FrmShiftRotation"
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
  Dim mRs As New ADODB.Recordset
  Dim mStr As String
  If FindValue("Select Name From sysobjects Where Name ='Wname'") = "" Then
        Cnndatabase.Execute "Create table WName (Dt Datetime,WName Varchar(50))"
  Else
        Cnndatabase.Execute "Delete From WName"
  End If
  If FindValue("Select Name From sysobjects Where Name ='ShiftUpdate'") = "" Then
        Cnndatabase.Execute "Create table ShiftUpdate (Dt Datetime)"
  End If
  
  mStr = " DECLARE @i int = 0 " _
        & " DECLARE @adate Datetime = str(Month(getdate()))+'/01/'+Str(Year(getdate())) " _
        & " WHILE @i <= DAY(@adate) BEGIN" _
    & " SET @i = @i + 1 " _
    & " Insert into Wname" _
    & " SELECT @adate,Case When DATEPART(Weekday,@adate) = 1 then 'Sunday' Else" _
    & " (Case When DATEPART(Weekday,@adate) = 2 then 'Monday' Else " _
    & " (Case When DATEPART(Weekday,@adate) = 3 then 'Tuesday' Else " _
    & " (Case When DATEPART(Weekday,@adate) = 4 then 'Wednesday' Else" _
    & " (Case When DATEPART(Weekday,@adate) = 5 then 'Thursday' Else" _
    & " (Case When DATEPART(Weekday,@adate) = 6 then 'Friday' Else" _
    & " (Case When DATEPART(Weekday,@adate) = 7 then 'Sunday' Else '' End) END) End)END)END)END)End as Dayname" _
    & " Set @adate = DATEADD(D,1,@adate) End"

        
    Cnndatabase.Execute mStr
    
    
    Dim mRecordSet As New ADODB.Recordset, A As Integer
    Dim mDt As String
    mDt = Format(Now, "DD-mmm-yyyy")
    mRecordSet.Open "Select * from WName Where Dt <= '" & mDt & "' Order By Dt", Cnndatabase, adOpenDynamic, adLockReadOnly
    A = 0
    If mRecordSet.EOF <> True Then
        Do While mRecordSet.EOF <> True
            If UCase(mRecordSet.Fields("wname")) = "FRIDAY" Then
                   If DatePart("W", Format(mDt, "dd/mm/yyyy")) = 6 Then
                        A = A + 1
                   End If
            End If
            mRecordSet.MoveNext
        Loop
    End If
    mRecordSet.Close
    Dim i As Integer
    If A = 1 Or A = 3 Then
        Dim mDate As String, mShift As String
        If FindValue("Select Dt From ShiftUpdate Where Dt = '" + mDt + "'") = "" Then
            'mDate = DateAdd("d", -15, Format(Now, "dd-mmm-yyyy"))
            OpenRsView mRs, "Employee", "Branch = 'HO0000'", "EmpId,(Select Name From Shift Where Code= Employee.Shift) as Shift"
            i = 1
            If mRs.EOF <> True Then
                Do While mRs.EOF <> True
                    mShift = ""
                    If UCase(mRs.Fields("Shift")) = "1ST" Then
                        mShift = FindValue("Select Isnull(Code,'') from Shift Where Name= '2nd'")
                        Cnndatabase.Execute "Update Employee Set Shift = '" + mShift + "',UptoDate ='" + Format(Now, "dd-mmm-yyyy") + "'  Where Empid = '" + mRs!Empid + "'"
                    ElseIf UCase(mRs.Fields("Shift")) = "2ND" Then
                        mShift = FindValue("Select Isnull(Code,'') from Shift Where Name= '1ST'")
                        Cnndatabase.Execute "Update Employee Set Shift = '" + mShift + "',UptoDate ='" + Format(Now, "dd-mmm-yyyy") + "'  Where Empid = '" + mRs!Empid + "'"
                    'ElseIf UCase(mRs.Fields("Shift")) = "3RD" Then
                    '    mShift = FindValue("Select Isnull(Code,'') from Shift Where Name= '1ST'")
                    '    Cnndatabase.Execute "Update Employee Set Shift = '" + mShift + "',UptoDate ='" + Format(Now, "dd-mmm-yyyy") + "'  Where Empid = '" + mRs!Empid + "'"
                    End If
                    If i = 1 Then Cnndatabase.Execute "Insert into ShiftUpdate (Dt) Values ('" + mDt + "')"
                    i = i + 1
                    mRs.MoveNext
                Loop
            End If
        mRs.Close
        Else
            MsgBox "Shift already Updated", vbCritical + vbInformation, "Tfat Payroll"
        End If
   End If
   Unload Me
   Cnndatabase.Close
End Sub

Private Sub Form_Load()
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mserver = rsmain.Fields("servername")
        mNature001 = rsmain.Fields("nature001")
        mnTfatset = rsmain.Fields("nTfatset")
        'mTargetserver = rsmain.Fields("TargetServer")
        'mTargetNature001 = rsmain.Fields("TargetNature001")
        'mTargetnTfatset = rsmain.Fields("Targetntfatset")
        'mTargetpassword = rsmain.Fields("TargetPassword")
        'mPassword = rsmain.Fields("Password")
        'mTargetUser = rsmain.Fields("TargetUser")
        gBranch = rsmain.Fields("Branch")
    End If
    
    Cnndatabase.Close
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + mserver + ";Initial Catalog=" + mNature001
    Cnndatabase.CommandTimeout = 0
    Cnndatabase.ConnectionString = mconnstr
    Cnndatabase.Open
    'DtpDate.Value = Now
    'DtpDateto.Value = Now
    Txtserver.Text = mserver
    TxtDatabase.Text = mNature001
End Sub
Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function

