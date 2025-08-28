VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmTimer 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFF80&
   Caption         =   "Auto Attendance"
   ClientHeight    =   990
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2895
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00C0FFFF&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   990
   ScaleWidth      =   2895
   Begin VB.CommandButton CmdUpdate 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Update in Tfat"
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
      Left            =   9000
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1320
      Width           =   1695
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   3000
      Top             =   1320
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   6855
      Left            =   120
      TabIndex        =   2
      Top             =   1320
      Width           =   8775
      _ExtentX        =   15478
      _ExtentY        =   12091
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   200
      BackColorFixed  =   12648447
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Time :"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   360
      Width           =   735
   End
   Begin VB.Label lbltime 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   1080
      TabIndex        =   0
      Top             =   360
      Width           =   1575
   End
End
Attribute VB_Name = "FrmTimer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Public rs1 As New zkemkeeper.CZKEM
'Public iMachine As Integer
'Public mConnect As String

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

Private Sub Form_Load()
    Set Cnndatabase = Nothing
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mserver = rsmain.Fields("servername")
        mNature001 = rsmain.Fields("Nature001")
        mnTfatset = rsmain.Fields("nTfatset")
        'mTargetserver = rsmain.Fields("TargetServer")
        'mTargetNature001 = rsmain.Fields("TargetNature001")
        ''mTargetnTfatset = rsmain.Fields("Targetntfatset")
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
    
    lbltime.Caption = Format(Now, "HH:MM:SS")
End Sub

Private Function TimeUpdate()
    Dim i As Integer
    i = 0
    Dim am As String
    Grid.Cols = 7
    Grid.TextMatrix(0, 1) = "EmpId"
    Grid.TextMatrix(0, 2) = "Attn Date"
    Grid.TextMatrix(0, 3) = "Time"
    Grid.TextMatrix(0, 4) = "Time"
    Grid.TextMatrix(0, 5) = "Intime"
    Grid.TextMatrix(0, 6) = "Outtime"
    
    Dim mRecordSet As New ADODB.Recordset
    Dim mstr As String
    
    'mStr = "Select Empid,Date as Adate,Itime as ITime1,timezone,IpAddress as MachineIp FROM [AttenData] Where date ='" + Format(Now, "DD-MMM-YYYY") + "' Order By 1,2,3"
    
    mstr = "Select Empid,Date as ADate,itime as Itime1,Case When CONVERT(varchar(5),Itime,108) between In_TimeZone_From And IN_TimeZone_To Then ITime Else '' End as InTIme," _
            & " Case When CONVERT(varchar(5),Itime,108) between Out_TimeZone_From And Out_TimeZone_To Then ITime Else '' End as OutTime from attendata where Date = '" + Format(Now, "DD-MMM-YYYY") + "'"
 
    
    
    mRecordSet.Open mstr, Cnndatabase, adOpenDynamic, adLockReadOnly
    
    
    i = 1
    If mRecordSet.EOF <> True Then
            Do While mRecordSet.EOF <> True
                Grid.TextMatrix(i, 1) = mRecordSet!Empid
                Grid.TextMatrix(i, 2) = Format(mRecordSet!ADate, "DD-MMM-YYYY")
                Grid.TextMatrix(i, 3) = Format(mRecordSet!Itime1, "HH:MM:SS")
                Grid.TextMatrix(i, 4) = mRecordSet!Itime1
                Grid.TextMatrix(i, 5) = mRecordSet!InTime
                Grid.TextMatrix(i, 6) = mRecordSet!OutTime
                Grid.ColWidth(0) = 0
                Grid.ColWidth(3) = 0
                Grid.ColWidth(4) = 2500
                Grid.ColWidth(5) = 100
                Grid.Rows = Grid.Rows + 1
                
                i = i + 1
                
                mRecordSet.MoveNext
            Loop
    End If
    Grid.Row = Grid.Rows - 1
    mRecordSet.Close
    
    Dim A As Integer, mEmpId As String, TZ As Long
    Dim mTime As String, mAdate As String, mDatetime As String
    Dim mTZInfo As String, mUserTime As String
    Dim mDay1 As String, mDay2 As String, mDay3 As String, mDay4 As String, mDay5 As String, mDay6 As String, mDay7 As String
    Dim mCurrDay  As String
    
    For A = 1 To Grid.Rows - 1
        mEmpId = FindValue("Select EmpiD From Employee Where Branch ='HO' And EmpCompid = '" + Grid.TextMatrix(A, 1) + "'")
            'If Grid.TextMatrix(A, 5) <> "" Then TZ = Left(Grid.TextMatrix(A, 5), 1)
        If mEmpId <> "" Then
            mTime = Grid.TextMatrix(A, 3)
            mAdate = Grid.TextMatrix(A, 2)
            mDatetime = Grid.TextMatrix(A, 4)
            Dim mIntime As Integer, mOuttime As Integer, mCurrTime As Integer, mFlag As String
            
                InTime = Format(Grid.TextMatrix(A, 5), "HH:MM:SS")
                OutTime = Format(Grid.TextMatrix(A, 6), "HH:MM:SS")
                If InTime <> "00:00:00" Then
                    mFlag = "IN"
                ElseIf OutTime <> "00:00:00" Then
                    mFlag = "Out"
                Else
                    mFlag = ""
                End If
            Dim m As String
            
            m = mFlag
            If mFlag = "Out" Then
                Dim mTime1 As String, mTime2 As String
                mTime1 = Format(mDatetime, "yyyy-mm-dd HH:MM")
                mTime2 = Format(Format(mDatetime, "dd-mmm-yyyy") + " 09.30", "YYYY-mm-dd HH:MM")
                    
                
                If mTime1 <= mTime2 Then
                    mAdate = DateAdd("D", -1, Format(mAdate, "dd-mmm-yyyy"))
                Else
                    mAdate = Format(mAdate, "dd-mmm-yyyy")
                End If
                
                Dim mTimeCheck As String
                    mTimeCheck = FindValue("Select INTime From InOutdetails Where  EmpId = '" + mEmpId + "' And ADate = '" & Format(mAdate, "dd-mmm-yyyy") & "'")
                    If Format(mTimeCheck, "yyyy-mm-dd HH:MM") > Format(mDatetime, "yyyy-mm-dd hh:mm") Then
                        mAdate = DateAdd("d", -1, mAdate)
                    End If
                
            Else
                mAdate = Format(mAdate, "dd-mmm-yyyy")
            End If
            
            If FindValue("Select UpdateIn from InOutDetails Where EmpId = '" + mEmpId + "' And ADate = '" & Format(mAdate, "dd-mmm-yyyy") & "'") = False Or FindValue("Select UpdateOut from InOutDetails Where EmpId = '" + mEmpId + "' And ADate = '" & Format(mAdate, "dd-mmm-yyyy") & "'") = "" Then
                If FindValue("Select Empid from InOutDetails Where EmpId = '" + mEmpId + "' And ADate = '" & Format(mAdate, "dd-mmm-yyyy") & "'") = "" Then
                    Dim rsAtten As New ADODB.Recordset
                    OpenRsAdd rsAtten, "InOutDetails"
                        With rsAtten
                            .AddNew
                            NullValueCheck rsAtten
                            !TouchValue = Format(Now, "YYYYMMDDHHMM")
                            !Empid = mEmpId
                            !ADate = Format(mAdate, "dd-mmm-yyyy")
                            If UCase(mFlag) = "IN" Then
                                  'InTime = Format(Grid.TextMatrix(A, 5), "HH:MM:SS")
                                  'Outtime = Format(Grid.TextMatrix(A, 6), "HH:MM:SS")
                                !InTime = Format(Grid.TextMatrix(A, 5), "dd-mmm-yyyy HH:mm:ss")
                                !UpdateIn = 1
                                !UpdateOut = 0
                            Else
                                !OutTime = Format(Grid.TextMatrix(A, 6), "dd-mmm-yyyy HH:mm:ss")
                                !UpdateIn = 0
                                !UpdateOut = 1
                            End If
                            !Authids = "Super"
                            .Update
                        End With
                    rsAtten.Close
                End If
            Else
                If mFlag = "Out" Then
                    Xmain.gsDbDbf.Execute "Update INoutdetails Set Outtime = '" + Format(Grid.TextMatrix(A, 6), "dd-mmm-yyyy HH:mm:ss") + "',UpdateOut = 1  Where EmpId = '" + mEmpId + "' And ADate = '" & Format(mAdate, "dd-mmm-yyyy") & "'"
                Else
                    Xmain.gsDbDbf.Execute "Update INoutdetails Set Intime = '" + Format(Grid.TextMatrix(A, 5), "dd-mmm-yyyy HH:mm:ss") + "',UpdateIn = 1  Where EmpId = '" + mEmpId + "' And ADate = '" & Format(mAdate, "dd-mmm-yyyy") & "'"
                End If
            End If
            'rs1.RefreshData (iMachine)
            'rs1.Disconnect
            
        End If
    Next
    Grid.Clear
End Function
Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function

Private Sub Timer1_Timer()
    lbltime.Caption = Format(Now, "HH:MM:SS")
    If lbltime.Caption = "10:00:00" Or lbltime.Caption = "19:30:00" Or lbltime.Caption = "04:00:00" Then
        TimeUpdate
    End If
'    If Format(Now, "HH:MM:SS") = "07:15:00" Or Format(Now, "HH:MM:SS") = "16:00:00" Or Format(Now, "HH:MM:SS") = "01:50:00" Then
'        Getdata
'    End If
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

Private Function Getdata()
         Shell App.Path + "\Live Data Update.exe", vbMinimizedFocus
         Shell App.Path + "\Live Data Update1.exe", vbMinimizedFocus
End Function
