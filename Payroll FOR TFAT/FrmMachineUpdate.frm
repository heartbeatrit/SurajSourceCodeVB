VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMachineUpdate 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   Caption         =   "Shift Rotation"
   ClientHeight    =   7590
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8985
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
   ScaleHeight     =   7590
   ScaleWidth      =   8985
   Begin VB.PictureBox Picture1 
      BackColor       =   &H0085FAF1&
      ClipControls    =   0   'False
      Height          =   1935
      Left            =   0
      ScaleHeight     =   1875
      ScaleWidth      =   9915
      TabIndex        =   1
      Top             =   0
      Width           =   9975
      Begin VB.TextBox txtIp1 
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   3240
         TabIndex        =   16
         Text            =   "192.168.1.201"
         Top             =   120
         Width           =   1455
      End
      Begin VB.CommandButton Command3 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Transfer In Excel"
         Height          =   495
         Left            =   7080
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   600
         Visible         =   0   'False
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker mToDate 
         Height          =   375
         Left            =   5160
         TabIndex        =   11
         Top             =   1320
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   39976961
         CurrentDate     =   41888
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Get Attn Log From Machine "
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   4080
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   120
         Visible         =   0   'False
         Width           =   2535
      End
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
         Left            =   7080
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1200
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.TextBox txtIp 
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   960
         TabIndex        =   5
         Text            =   "192.168.1.201"
         Top             =   120
         Width           =   1455
      End
      Begin VB.TextBox TxtPort 
         Appearance      =   0  'Flat
         Height          =   390
         Left            =   960
         TabIndex        =   4
         Text            =   "4370"
         Top             =   600
         Width           =   1095
      End
      Begin VB.CommandButton CmdConnect 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Shift Rotation"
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
         Left            =   2040
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   1200
         Width           =   1695
      End
      Begin VB.CommandButton Command2 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Emp. Update"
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
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1200
         Width           =   1695
      End
      Begin MSComCtl2.DTPicker mFromDate 
         Height          =   375
         Left            =   5160
         TabIndex        =   12
         Top             =   840
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Format          =   39976961
         CurrentDate     =   41888
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "IP 2"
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
         Left            =   2640
         TabIndex        =   17
         Top             =   120
         Width           =   375
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "To Date"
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
         Left            =   4080
         TabIndex        =   14
         Top             =   1320
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "From Date"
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
         Left            =   4080
         TabIndex        =   13
         Top             =   840
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "IP"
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
         TabIndex        =   7
         Top             =   120
         Width           =   375
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Port"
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
         Top             =   600
         Width           =   375
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   10200
      Top             =   -240
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   5415
      Left            =   120
      TabIndex        =   10
      Top             =   2040
      Width           =   8775
      _ExtentX        =   15478
      _ExtentY        =   9551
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
   Begin VB.Label lblTZ 
      Caption         =   "Label3"
      Height          =   615
      Left            =   1440
      TabIndex        =   0
      Top             =   -1200
      Visible         =   0   'False
      Width           =   1695
   End
End
Attribute VB_Name = "FrmMachineUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Rs As New zkemkeeper.CZKEM
Public rs1 As New zkemkeeper.CZKEM
Public iMachine As Integer
Public mConnect As String, mConnect2 As String
Public Cnndatabase As New ADODB.Connection
'Dim rs_OnAttTransactionEx1 As New zkemkeeper_IZKEMEvents_OnAttTransactionExEventHandler
Private FText As String
Public Event OnChange(ByVal rs_OnHIDNum As Integer)
Dim A As Integer, sPassword As String, sName As String, sEnrollNumber As String, bEnabled As Boolean
    Dim iPrivilege As Integer

Private Sub CmdConnect_Click()
    Dim am As String
    A = TxtPort.Text
    If CmdConnect.Caption = "Disconnect" Then
        Unload FrmShiftUpdate
        Exit Sub
    End If
    iMachine = 1
    'iPrivilege = 0
    'sPassword = ""
    'sName = ""
    sEnrollNumber = ""
    'bEnabled = False
    
    mConnect = "False"
    mConnect = Rs.Connect_Net(txtIp.Text, A)
    If mConnect = "True" Then
        CmdConnect.Caption = "Disconnect"
    Else
        CmdConnect.Caption = "Connect"
    End If
    mConnect2 = "False"
    mConnect2 = rs1.Connect_Net(Txtip1.Text, A)
    If mConnect2 = "True" Then
        CmdConnect.Caption = "Disconnect"
    Else
        CmdConnect.Caption = "Connect"
    End If
     
    If CmdConnect.Caption = "Connect" Then Exit Sub
    
    Rs.ReadAllUserID (iMachine)
    While Rs.SSR_GetAllUserInfo(iMachine, sEnrollNumber, sName, sPassword, 0, bEnabled)
        'Combo1.AddItem (sEnrollNumber)
        Dim mRs As New ADODB.Recordset
        mRs.Open "Select * From Employee Where EmpCompid = '" + sEnrollNumber + "'", Cnndatabase, adOpenDynamic, adLockReadOnly
        If mRs.EOF <> True Then
            Dim TZ As String, OLDTZ As String, mShift As String
            mShift = mRs.Fields("Shift")
            OLDTZ = ""
            
            If UCase(FindValue("Select Name from Shift where CODE = '" + mShift + "'")) = "1ST" Then
                If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
                    lblTZ.Caption = OLDTZ
                End If
                
                If mRs!HrsPerDay = 8 Then
                    If lblTZ.Caption = "0:0:0:0" Then
                        TZ = "0:0:0:0"
                    ElseIf lblTZ.Caption = "1:2:0:1" Then
                        TZ = "3:4:0:0"
                    ElseIf lblTZ.Caption = "3:4:0:1" Then
                        TZ = "1:2:0:1"
                    Else
                        TZ = ""
                    End If
                Else
                    If lblTZ.Caption = "0:0:0:0" Then
                        TZ = "0:0:0:0"
                    ElseIf lblTZ.Caption = "5:6:0:1" Then
                        TZ = "7:8:0:1"
                    ElseIf lblTZ.Caption = "7:8:0:1" Then
                        TZ = "5:6:0:1"
                    Else
                        TZ = ""
                    End If
                End If
                If TZ <> "" Then
                    If Rs.SetUserTZStr(iMachine, sEnrollNumber, TZ) Then
                    End If
                    If rs1.SetUserTZStr(iMachine, sEnrollNumber, TZ) Then
                    End If
                    Dim Shift As String
                    Shift = FindValue("Select Code From Shift where Name = '2nd'")
                    Cnndatabase.Execute "Update Employee Set Shift = '" + Shift + "' Where EMpid = '" + mRs!Empid + "'"
                End If
            ElseIf UCase(FindValue("Select Name from Shift where Code = '" + mRs!Shift + "'")) = "2ND" Then
                If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
                    lblTZ.Caption = OLDTZ
                End If
                
                If mRs!HrsPerDay = 8 Then
                    If lblTZ.Caption = "0:0:0:0" Then
                        TZ = "0:0:0:0"
                    ElseIf lblTZ.Caption = "1:2:0:1" Then
                        TZ = "3:4:0:1"
                    ElseIf lblTZ.Caption = "3:4:0:1" Then
                        TZ = "1:2:0:1"
                    Else
                        TZ = ""
                    End If
                Else
                    If lblTZ.Caption = "0:0:0:0" Then
                        TZ = "0:0:0:0"
                    ElseIf lblTZ.Caption = "5:6:0:1" Then
                        TZ = "7:8:0:1"
                    ElseIf lblTZ.Caption = "7:8:0:1" Then
                        TZ = "5:6:0:1"
                    Else
                        TZ = ""
                    End If
                End If
                If TZ <> "" Then
                    If Rs.SetUserTZStr(iMachine, sEnrollNumber, TZ) Then
                    End If
                    If rs1.SetUserTZStr(iMachine, sEnrollNumber, TZ) Then
                    End If
                
                    Shift = FindValue("Select Code From Shift where Name = '1st'")
                    Cnndatabase.Execute "Update Employee Set Shift = '" + Shift + "' Where EMpid = '" + mRs!Empid + "'"
                End If
            End If
        End If
        mRs.Close
    Wend
    Rs.Disconnect
    rs1.Disconnect
End Sub
Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function

Private Sub CmdUpdate_Click()
    Dim A As Integer, mEmpId As String, TZ As Long
    Dim mTime As String, mAdate As String, mDatetime As String
    Dim mTZInfo As String, mUserTime As String
    Dim mDay1 As String, mDay2 As String, mDay3 As String, mDay4 As String, mDay5 As String, mDay6 As String, mDay7 As String
    Dim mCurrDay  As String
    For A = 1 To Grid.Rows - 1
        mEmpId = FindValue("Select EmpiD From Employee Where Branch ='HO0000' And EmpCompid = '" + Grid.TextMatrix(A, 1) + "'")
        If Grid.TextMatrix(A, 5) <> "" Then TZ = Left(Grid.TextMatrix(A, 5), 1)
        If mEmpId <> "" Then
            mTime = Grid.TextMatrix(A, 3)
            mAdate = Grid.TextMatrix(A, 2)
            mDatetime = Grid.TextMatrix(A, 4)
            If Rs.GetTZInfo(1, TZ, mTZInfo) Then
                mUserTime = mTZInfo
            End If
            Dim InTime As String, Outtime As String
            If mUserTime <> "" Then
                mDay1 = Mid(mUserTime, 1, 8)
                mDay2 = Mid(mUserTime, 9, 8)
                mDay3 = Mid(mUserTime, 17, 8)
                mDay4 = Mid(mUserTime, 25, 8)
                mDay5 = Mid(mUserTime, 33, 8)
                mDay6 = Mid(mUserTime, 41, 8)
                mDay7 = Mid(mUserTime, 49, 8)
            End If
            Dim mIntime As Integer, mOuttime As Integer, mCurrTime As Integer, mFlag As String
            If mAdate <> "" Then mCurrDay = WeekdayName(Weekday(mAdate), False, 2)
            If mCurrDay = "Sunday" Then
                InTime = Left(mDay1, 4)
                Outtime = Mid(mDay1, 5, 4)
                
                mIntime = InTime
                mOuttime = Outtime
                mCurrTime = Format(mTime, "HHMM")
                
                
            ElseIf mCurrDay = "Monday" Then
                InTime = Left(mDay2, 4)
                Outtime = Mid(mDay2, 5, 4)
                mIntime = InTime
                mOuttime = Outtime
                mCurrTime = Format(mTime, "HHMM")
                If mCurrTime >= mIntime And mCurrTime <= mOuttime Then
                    mFlag = "IN"
                Else
                    mFlag = "Out"
                End If
            ElseIf mCurrDay = "Tuesday" Then
                InTime = Left(mDay3, 4)
                Outtime = Mid(mDay3, 5, 4)
                mIntime = InTime
                mOuttime = Outtime
                mCurrTime = Format(mTime, "HHMM")
                If mCurrTime >= mIntime And mCurrTime <= mOuttime Then
                    mFlag = "IN"
                Else
                    mFlag = "Out"
                End If
            ElseIf mCurrDay = "Wednesday" Then
                InTime = Left(mDay4, 4)
                Outtime = Mid(mDay4, 5, 4)
                mIntime = InTime
                mOuttime = Outtime
                mCurrTime = Format(mTime, "HHMM")
                If mCurrTime >= mIntime And mCurrTime <= mOuttime Then
                    mFlag = "IN"
                Else
                    mFlag = "Out"
                End If
            ElseIf mCurrDay = "Thursday" Then
                InTime = Left(mDay5, 4)
                Outtime = Mid(mDay5, 5, 4)
                mIntime = InTime
                mOuttime = Outtime
                mCurrTime = Format(mTime, "HHMM")
                If mCurrTime >= mIntime And mCurrTime <= mOuttime Then
                    mFlag = "IN"
                Else
                    mFlag = "Out"
                End If
            ElseIf mCurrDay = "Friday" Then
                InTime = Left(mDay6, 4)
                Outtime = Mid(mDay6, 5, 4)
                mIntime = InTime
                mOuttime = Outtime
                mCurrTime = Format(mTime, "HHMM")
                If mCurrTime >= mIntime And mCurrTime <= mOuttime Then
                    mFlag = "IN"
                Else
                    mFlag = "Out"
                End If
            ElseIf mCurrDay = "Saturday" Then
                InTime = Left(mDay7, 4)
                Outtime = Mid(mDay7, 5, 4)
                mIntime = InTime
                mOuttime = Outtime
                mCurrTime = Format(mTime, "HHMM")
                If mCurrTime >= mIntime And mCurrTime <= mOuttime Then
                    mFlag = "IN"
                Else
                    mFlag = "Out"
                End If
            End If
            Dim m As String
            m = mFlag
            If mFlag = "Out" Then
                If Val(Replace(Left(mTime, 4), ":", "")) <= Val(1000) Then
                    mAdate = DateAdd("D", -1, Format(mAdate, "dd-mmm-yyyy"))
                Else
                    mAdate = Format(mAdate, "dd-mmm-yyyy")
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
                            !Empid = Grid.TextMatrix(A, 1)
                            !ADate = Format(mAdate, "dd-mmm-yyyy")
                            If UCase(mFlag) = "IN" Then
                                !InTime = Format(mDatetime, "dd-mmm-yyyy HH:mm:ss")
                                !UpdateIn = 1
                                !UpdateOut = 0
                            Else
                                !Outtime = Format(mDatetime, "dd-mmm-yyyy HH:mm:ss")
                                !UpdateIn = 0
                                !UpdateOut = 1
                            End If
                            !AuthIds = "Super"
                            .Update
                        End With
                    rsAtten.Close
                End If
            Else
                If mFlag = "Out" Then
                    Cnndatabase.Execute "Update INoutdetails Set Outtime = '" + Format(mDatetime, "dd-mmm-yyyy HH:mm:ss") + "',UpdateOut = 1  Where EmpId = '" + mEmpId + "' And ADate = '" & Format(mAdate, "dd-mmm-yyyy") & "'"
                Else
                    Cnndatabase.Execute "Update INoutdetails Set Intime = '" + Format(mDatetime, "dd-mmm-yyyy HH:mm:ss") + "',UpdateIn = 1  Where EmpId = '" + mEmpId + "' And ADate = '" & Format(mAdate, "dd-mmm-yyyy") & "'"
                End If
            End If
        End If
    Next
    Unload Me
End Sub

Private Sub Command1_Click()
    Dim am As String
    A = TxtPort.Text
    If Command1.Caption = "Disconnect" Then
        Unload FrmMachineUpdate
        Exit Sub
    End If
    iMachine = 1
    'iPrivilege = 0
    'sPassword = ""
    'sName = ""
    sEnrollNumber = ""
    'bEnabled = False
    
    mConnect = "False"
    mConnect = Rs.Connect_Net(txtIp.Text, A)
    If mConnect = "True" Then
        Command1.Caption = "Disconnect"
    Else
        Command1.Caption = "Connect"
    End If
    
    Dim i As Integer
    i = 0
    
    Grid.Cols = 6
    Grid.TextMatrix(0, 1) = "EmpId"
    Grid.TextMatrix(0, 2) = "Attn Date"
    Grid.TextMatrix(0, 3) = "Time"
    Grid.TextMatrix(0, 4) = "Time"
    
    Dim idwVerifyMode As Long, idwInOutMode As Long, idwYear As Long, idwMonth As Long, idwDay As Long, idwHour As Long, idwMinute As Long, idwSecond  As Long, idwWorkcode As Long
    If Rs.ReadAllUserID(iMachine) Then
        If Rs.ReadGeneralLogData(iMachine) Then
            While Rs.SSR_GetGeneralLogData(iMachine, sEnrollNumber, idwVerifyMode, idwInOutMode, idwYear, idwMonth, idwDay, idwHour, idwMinute, idwSecond, idwWorkcode)
                Dim mDatetime As Date, mTime As String
                If idwDay <> 0 Then mDatetime = Format(CStr(idwYear) + "-" + CStr(idwMonth) + "-" + CStr(idwDay), "DD/MM/YYYY")
                If idwHour <> 0 Then mTime = CStr(idwHour) + ":" + CStr(idwMinute) + ":" + CStr(idwSecond)
                If mDatetime >= Format(mFromDate, "DD/MM/YYYY") And mDatetime <= Format(mToDate, "DD/MM/YYYY") Then
                    Grid.Rows = Grid.Rows + 1
                    i = i + 1
                    Grid.TextMatrix(i, 1) = sEnrollNumber
                    Grid.TextMatrix(i, 2) = mDatetime
                    Grid.TextMatrix(i, 3) = mTime
                    Grid.TextMatrix(i, 4) = CStr(mDatetime) + " " + CStr(mTime)
                    Dim mTimeZone As Boolean, OLDTZ As String
                    OLDTZ = ""
                    mTimeZone = Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ)
                    
                    Grid.ColWidth(0) = 0
                    Grid.ColWidth(3) = 0
                    Grid.ColWidth(4) = 2500
                    Grid.ColWidth(5) = 100
                    
                    Grid.TextMatrix(i, 5) = OLDTZ
                End If
            Wend
            Grid.Row = Grid.Rows - 1
        End If
    End If
    Rs.Disconnect
End Sub

Public Function FindValue1(ByVal xSqlstr As String)
    FindValue1 = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue1 = Rs.Fields(0)
    Rs.Close
End Function

Private Sub Command2_Click()
    Dim am As String
    A = TxtPort.Text
    If Command2.Caption = "Disconnect" Then
        Unload FrmShiftUpdate
        Exit Sub
    End If
    iMachine = 1
    'iPrivilege = 0
    'sPassword = ""
    'sName = ""
    sEnrollNumber = ""
    'bEnabled = False
    mConnect = "False"
    mConnect = Rs.Connect_Net(txtIp.Text, A)
    If mConnect = "True" Then
        Command2.Caption = "Disconnect"
    Else
        Command2.Caption = "Connect"
    End If
    
    mConnect2 = "False"
    mConnect2 = rs1.Connect_Net(Txtip1.Text, A)
    If mConnect2 = "True" Then
        Command2.Caption = "Disconnect"
    Else
        Command2.Caption = "Connect"
    End If
    
    Rs.ReadAllUserID (iMachine)
    While Rs.SSR_GetAllUserInfo(iMachine, sEnrollNumber, sName, sPassword, 0, bEnabled)
        Dim mRs As New ADODB.Recordset
        Set mRs = Nothing
        mRs.Open "Select * From Employee Where EmpCompid = '" + sEnrollNumber + "' And Status = 'L'", Cnndatabase, adOpenDynamic, adLockReadOnly
        If mRs.EOF <> True Then
            Dim mStatus As String
            mStatus = mRs.Fields("Status")
            If mStatus = "L" Then
                If Rs.SSR_DeleteEnrollData(iMachine, sEnrollNumber, 12) Then
                End If
                If rs1.SSR_DeleteEnrollData(iMachine, sEnrollNumber, 12) Then
                End If
            End If
        End If
        mRs.Close
    Wend
    Rs.RefreshData (iMachine)
    rs1.RefreshData (iMachine)
    Rs.Disconnect
    rs1.Disconnect
    Unload Me
End Sub

Private Sub Command3_Click()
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
    Dim mDataBase As String
    Dim msqlserver As String, mPwd As String
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    
    If rsmain.EOF = False Then
        mDataBase = rsmain.Fields("databasename")
        msqlserver = rsmain.Fields("servername")
        gsHwSerial = rsmain.Fields("hwserial")
        gNature001 = rsmain.Fields("nature001")
        gnTfatSet = rsmain.Fields("ntfatset")
        gDataBaseGen = gnTfatSet
        gDataBaseGenStr = gnTfatSet + ".Dbo."
    End If
    rsmain.Close
    Cnndatabase.Close
    
    
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + msqlserver + ";Initial Catalog=" + mDataBase + ";Password = " + IIf(Trim(mPwd) <> "", " '" + mPwd + "'", "") + ";"
    Cnndatabase.Open mconnstr
    mFromDate = Format(Now, "DD-mmm-yyyy")
    mToDate = Format(Now, "DD-mmm-yyyy")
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

