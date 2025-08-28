VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.0#0"; "NewDateC.ocx"
Begin VB.Form frmAttendanceEntry 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   ClientHeight    =   4500
   ClientLeft      =   120
   ClientTop       =   120
   ClientWidth     =   8295
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4500
   ScaleWidth      =   8295
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H0080FFFF&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   8265
      TabIndex        =   19
      Top             =   0
      Width           =   8295
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   7800
         TabIndex        =   20
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmAttendanceEntry.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   852736
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Manual Attendance Entry"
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
         Left            =   240
         TabIndex        =   21
         Top             =   105
         Width           =   4215
      End
   End
   Begin VB.ComboBox LblMode 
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
      ItemData        =   "FrmAttendanceEntry.frx":07BE
      Left            =   2040
      List            =   "FrmAttendanceEntry.frx":07C5
      TabIndex        =   16
      Top             =   2400
      Width           =   1215
   End
   Begin VB.TextBox TxtOutTime 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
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
      Left            =   2040
      TabIndex        =   13
      Top             =   3360
      Width           =   1215
   End
   Begin VB.TextBox TxtInTime 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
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
      Left            =   2040
      TabIndex        =   12
      Top             =   2880
      Width           =   1215
   End
   Begin VB.ComboBox cmbmode 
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
      ItemData        =   "FrmAttendanceEntry.frx":07CD
      Left            =   2040
      List            =   "FrmAttendanceEntry.frx":07D4
      TabIndex        =   11
      Top             =   3840
      Width           =   1215
   End
   Begin XButtons.XButton cmdRefresh 
      Height          =   390
      Left            =   6900
      TabIndex        =   0
      ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
      Top             =   1800
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   688
      Caption         =   "&Refresh"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1180660
   End
   Begin MSDataListLib.DataCombo dbcID 
      Bindings        =   "FrmAttendanceEntry.frx":07DD
      Height          =   345
      Left            =   2055
      TabIndex        =   1
      Top             =   1335
      Width           =   1680
      _ExtentX        =   2963
      _ExtentY        =   609
      _Version        =   393216
      MatchEntry      =   -1  'True
      Appearance      =   0
      Style           =   2
      ListField       =   "EmpCompID"
      BoundColumn     =   "EmpID"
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
   End
   Begin MSDataListLib.DataCombo dbcEmp 
      Bindings        =   "FrmAttendanceEntry.frx":07F2
      Height          =   345
      Left            =   2055
      TabIndex        =   2
      Top             =   1830
      Width           =   4680
      _ExtentX        =   8255
      _ExtentY        =   609
      _Version        =   393216
      MatchEntry      =   -1  'True
      Appearance      =   0
      Style           =   2
      ListField       =   "Name"
      BoundColumn     =   "EmpID"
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
   End
   Begin NewDateC.NewDate txtDate 
      Height          =   330
      Left            =   2055
      TabIndex        =   5
      Top             =   840
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartDate       =   41498
      LastDate        =   41498
      Text            =   "29/03/03"
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   6975
      TabIndex        =   9
      Top             =   3960
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmAttendanceEntry.frx":0807
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1180660
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   5880
      TabIndex        =   10
      Top             =   3960
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      Caption         =   "&Save"
      Picture         =   "FrmAttendanceEntry.frx":0FC5
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1180660
   End
   Begin MSAdodcLib.Adodc datEmp 
      Height          =   315
      Left            =   4680
      Top             =   360
      Visible         =   0   'False
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   4
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Emp"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin NewDateC.NewDate InDate 
      Height          =   330
      Left            =   2040
      TabIndex        =   17
      Top             =   2640
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartDate       =   41498
      LastDate        =   41498
      Text            =   "29/03/03"
   End
   Begin NewDateC.NewDate OutDate 
      Height          =   330
      Left            =   2040
      TabIndex        =   18
      Top             =   3120
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   582
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartDate       =   41498
      LastDate        =   41498
      Text            =   "29/03/03"
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "In Mode                   :  "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   4
      Left            =   240
      TabIndex        =   15
      Top             =   2400
      Width           =   1650
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Out Mode  "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   3
      Left            =   240
      TabIndex        =   14
      Top             =   3840
      Width           =   900
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Out Time            :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   2
      Left            =   240
      TabIndex        =   8
      Top             =   3360
      Width           =   1350
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "In Time               :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   0
      Left            =   240
      TabIndex        =   7
      Top             =   2880
      Width           =   1335
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Attendance Date :"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   17
      Left            =   240
      TabIndex        =   6
      Top             =   840
      Width           =   1500
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Employee ID"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   1
      Left            =   240
      TabIndex        =   4
      Top             =   1335
      Width           =   1035
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Name"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Index           =   41
      Left            =   255
      TabIndex        =   3
      Top             =   1830
      Width           =   495
   End
End
Attribute VB_Name = "frmAttendanceEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdcancel_Click()
    Unload Me
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdRefresh_Click()
    Dim rsAtten As New ADODB.Recordset, MCompid As String
    cmdSave.Enabled = True
    cmbmode.Text = ""
    TxtInTime.Text = ""
    TxtOutTime.Text = ""
    InDate.Text = ""
    OutDate.Text = ""
    'LblMode = "."
    'CmbModeOut.Text = ""
    'cmbmodeIn.Visible = True
    'CmbModeOut.Visible = True
    Dim mEmpcompid As String
    MCompid = FindValue("Select Isnull(EMPID,'') from EMPLOYEE Where EMPID = '" + dbcID.Text + "'")
    'mCompid = FindValue("Select Isnull(empid,'') from Employee Where EmpCompId = '" + dbcID.Text + "'")
    If FindValue("Select Empid from HoursDetails Where EmpId = '" & MCompid & "' And ADate = '" & Format(txtDate.Text, "dd-mmm-yyyy") & "' ") <> "" Then
         rsAtten.Open "Select Left(Convert(varchar(10),EMPIN,114),5) as InTime,Left(Convert(varchar(10),EmpOut,114),5) as OutTime,Convert(varchar(10),Adate,103) as InDate,Convert(varchar(10),adate,103) as OutDate from HoursDetails Where EmpId = '" & MCompid & "' And ADate =  '" & Format(txtDate.Text, "dd-mmm-yyyy") & "'", Cnndatabase, adOpenDynamic, adLockReadOnly
         If rsAtten.EOF <> True Then
            Do While rsAtten.EOF <> True
                If rsAtten.Fields("InTime") = "0" Then
                    TxtInTime.Text = ""
                    InDate.Text = ""
                Else
                    TxtInTime.Text = rsAtten.Fields("InTime")
                    InDate.Text = rsAtten.Fields("INDate")
                    LblMode.Text = "IN"
                End If
                If rsAtten.Fields("OutTime") = "0" Then
                    TxtOutTime.Text = ""
                    OutDate.Text = ""
                Else
                    TxtOutTime.Text = rsAtten.Fields("OutTime")
                    OutDate.Text = rsAtten.Fields("OutDate")
                    cmbmode.Text = "OUT"
                End If
                
                'LblMode.Caption = IIf(rsAtten!InTime <> "", "IN", "OUT")
                
                If TxtInTime.Text <> "" Then
                    TxtInTime.Enabled = False
                    InDate.Enabled = False
                Else
                    TxtInTime.Enabled = True
                    InDate.Enabled = True
                End If
                If TxtOutTime.Text <> "" Then
                    TxtOutTime.Enabled = False
                    OutDate.Enabled = False
                Else
                    TxtOutTime.Enabled = True
                    OutDate.Enabled = True
                End If
                
                rsAtten.MoveNext
            Loop
         End If
         rsAtten.Close
    End If
    If TxtInTime.Text <> "" And TxtOutTime.Text <> "" And Val(TxtInTime.Text) <> 0 And Val(TxtOutTime.Text) <> 0 Then
        MsgBox "In and Out time is there", vbOKOnly + vbInformation
        cmdSave.Enabled = False
    End If
End Sub

Private Sub cmdSave_Click()
    Dim mEmp As String
    mEmp = FindValue("Select Isnull(empid,'') from employee Where empid = '" + dbcID.Text + "'")
    Dim mTime2 As String, mTime1 As String
    mTime2 = Format(InDate.Text + " " + TxtInTime.Text, "yyyy-mm-dd HH:MM")
    mTime1 = Format(OutDate.Text + " " + TxtOutTime.Text, "yyyy-mm-dd HH:MM")
    If mTime2 > mTime1 Then
        MsgBox "In Date not allowed grater than out time", vbOKOnly + vbInformation
        Exit Sub
    End If
   
    If FindValue("Select Isnull(Empid,'') from HoursDetails Where Empid = '" + mEmp + "' And Month(Adate) = '" & Month(txtDate.Text) & "' And Day(Adate)='" & Day(txtDate.Text) & "' And Year(Adate) = '" & Year(txtDate.Text) & "'") <> "" Then
        MsgBox "Can't Save, Attendance found of this date", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If TxtInTime.Text = "" Then
        MsgBox "Can't Save,In time is blank", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If TxtOutTime.Text = "" Then
        MsgBox "Can't Save,Out time is blank", vbOKOnly + vbInformation
        Exit Sub
    End If
     Dim rsData As New ADODB.Recordset
        Cnndatabase.Execute "Delete From HoursDetails Where aDate = '" + Format(txtDate.Text, "DD-MMM-YYYY") + "' And Empid ='" + dbcID.Text + "'"
        OpenRsAdd rsData, "HoursDetails"
            With rsData
               .AddNew
               NullValueCheck rsData
                !EmpId = dbcID.Text
                !EmpIn = TxtInTime.Text
                !EmpOut = TxtOutTime.Text
                !Adate = txtDate.Text
                !TouchValue = Val(Format(Now, "YYYYMMDDHHMM"))
                !Authids = gUser
                !EmpId = mEmp
                !Adate = Format(txtDate.Text, "dd-mmm-yyyy")
                !HWserial = gHWSerial
                !Authorise = "A00"
                !Days = 1
                .Update
            End With
        rsData.Close
        
        Cnndatabase.Execute "Delete From HourlyAtten Where aDate = '" + Format(txtDate.Text, "DD-MMM-YYYY") + "' And Empid ='" + dbcID.Text + "'"
        OpenRsAdd rsData, "HourlyAtten"
            With rsData
                .AddNew
                NullValueCheck rsData
                !EmpId = dbcID.Text
                !EmpIn = TxtInTime.Text
                !EmpOut = TxtOutTime.Text
                !Adate = txtDate.Text
                !TouchValue = Val(Format(Now, "YYYYMMDDHHMM"))
                !Authids = gUser
                !EmpId = mEmp
                !Adate = Format(txtDate.Text, "dd-mmm-yyyy")
                !HWserial = gHWSerial
                !Authorise = "A00"
                !Days = 1
                .Update
                'Next
            End With
        rsData.Close
        
        
        Dim mMondate As String
        mMondate = FindValue("Select Convert(Varchar(10),Cast(DATEADD(s,-1,DATEADD(mm, DATEDIFF(m,0,'" & Format(txtDate.Text, "dd-mmm-yyyy") & "')+1,0)) as DateTime),103) as MonDate")
        mMondate = Format(mMondate, "dd-mmm-yyyy")
        If FindValue("Select Empid From DailyAtten   Where MonDate = '" + Format(txtDate.Text, "DD-MMM-YYYY") + "' And Empid ='" + dbcID.Text + "'") <> "" Then
            Cnndatabase.Execute "Update DailyAtten Set Day" & Day(Format(txtDate.Text, "DD-MMM-YYYY")) & " = 'P'  Where Mondate  = '" + mMondate + "' And Empid ='" + dbcID.Text + "'"
        Else
            OpenRsAdd rsData, "DailyAtten", ""
                With rsData
                   .AddNew
                   NullValueCheck rsData
                   !mondate = mMondate
                   !EmpId = dbcID.Text
                   !Authids = gUser
                   !HWserial = gHWSerial
                   !HwSerial2 = gHWSerial
                   !Authorise = "A00"
                   If Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "1" Then
                       !Day1 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "2" Then
                       !Day2 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "3" Then
                       !Day3 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "4" Then
                       !Day4 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "5" Then
                       !Day5 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "6" Then
                       !Day6 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "7" Then
                       !Day7 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "8" Then
                       !Day8 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "9" Then
                       !Day9 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "10" Then
                       !Day10 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "11" Then
                       !Day11 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "12" Then
                       !Day12 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "13" Then
                       !Day13 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "14" Then
                       !Day14 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "15" Then
                       !Day15 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "16" Then
                       !Day16 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "17" Then
                       !Day17 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "18" Then
                       !Day18 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "19" Then
                       !Day19 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "20" Then
                       !Day20 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "21" Then
                       !Day21 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "22" Then
                       !Day22 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "23" Then
                       !Day23 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "24" Then
                       !Day24 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "25" Then
                       !Day25 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "26" Then
                       !Day26 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "27" Then
                       !Day27 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "28" Then
                       !Day28 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "29" Then
                       !Day29 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "30" Then
                       !Day30 = "P"
                   ElseIf Day(Format(txtDate.Text, "DD-MMM-YYYY")) = "31" Then
                       !Day31 = "P"
                   End If
                   .Update
                End With
                rsData.Close
        End If
        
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
    MsgBox "Attendance Updated successfully", vbOKOnly, "TFat PayRoll"
    Unload Me
End Sub

Private Sub dbcEmp_Click(Area As Integer)
    dbcID.BoundText = dbcEmp.BoundText
End Sub

Private Sub dbcID_Click(Area As Integer)
    dbcEmp.BoundText = dbcID.BoundText
End Sub

Private Sub Form_Load()
    'Set Cnndatabase = Nothing
    Me.Left = 3500
    Me.Top = 2500
    Me.Width = 8535
    Me.Height = 4740
    Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    dbcEmp.Refresh
    dbcID.Refresh
    
    Dim msql As String
    txtDate.Text = ""
    txtDate.StartDate = Format(Now, "dd-mmm-yyyy")
    txtDate.Text = Format(txtDate.StartDate, "dd-mmm-yyyy")
    mDate = Format(txtDate.Text, "dd-mmm-yyyy")
    msql = "Select Empid,Name, Branch,EmpId as  EmpCompID "
    msql = msql & " from Employee Where Left(Authorise,1)='A' And DOJ <= '" + MMddYY(CDate(mDate)) + "' And Status = 'W'"
    msql = msql & " order by Name;"
 
    datEmp.ConnectionString = "Provider=SQLOLEDB.1;User Id=sa;PassWord=;server=" + mSqlServer + ";Initial Catalog=" + mDataBase
    datEmp.RecordSource = msql
    datEmp.Refresh
    Set datEmp.Recordset.ActiveConnection = Nothing
    rsEply.Open msql, Cnndatabase, adOpenKeyset, adLockReadOnly
    If datEmp.Recordset.RecordCount > 0 Then
       Do While Not datEmp.Recordset.EOF
          If datEmp.Recordset!branch <> gBranch Then
             If rsEply.RecordCount > 0 Then
                rsEply.MoveFirst
                rsEply.Find "EmpId = '" & datEmp.Recordset!EmpId & "'"
                If rsEply.EOF = False Then
                Else
                   '''jjjdatEmp.Recordset.Delete
                End If
             Else
                '''jjjdatEmp.Recordset.Delete
             End If
          End If
          If Not datEmp.Recordset.EOF Then datEmp.Recordset.MoveNext
       Loop
    End If
    '
    If rsEply.State = adStateOpen Then rsEply.Close
    LblMode.Text = "IN"
    cmbmode.Text = "OUT"
End Sub
 
Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        'Debug.Print CStr(xdatabase.Fields(i).Type) + "  " + xdatabase.Fields(i).Name
        If (xdatabase.Fields(i).value = Empty Or IsNull(xdatabase.Fields(i).value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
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
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).value = TouchValueGet
    Next
End Function

Private Sub TxtInTime_LostFocus()
    If Val(TxtInTime.Text) > 24 Then
        MsgBox "Please entered Valid Time", vbOKOnly + vbInformation
        TxtInTime.SetFocus
        Exit Sub
    End If
End Sub

Private Sub TxtOutTime_LostFocus()
    If Val(TxtOutTime.Text) > 24 Then
        MsgBox "Please entered Valid Time", vbOKOnly + vbInformation
        TxtOutTime.SetFocus
        Exit Sub
    End If
End Sub
