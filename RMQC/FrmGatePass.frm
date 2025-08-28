VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmGatePass 
   BackColor       =   &H0085FAF1&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Leave Gatepass"
   ClientHeight    =   7095
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   8385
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
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7095
   ScaleWidth      =   8385
   Begin VB.CommandButton cmdDelete 
      Caption         =   "&Delete"
      Height          =   375
      Left            =   4560
      TabIndex        =   21
      Top             =   4200
      Width           =   1215
   End
   Begin VB.TextBox txtReason 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2520
      MaxLength       =   100
      TabIndex        =   19
      Top             =   2760
      Width           =   5415
   End
   Begin VB.TextBox txtLeaveMinute 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   360
      Left            =   3480
      TabIndex        =   16
      Top             =   2160
      Width           =   1215
   End
   Begin VB.TextBox txtLeaveLimit 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   360
      Left            =   2520
      TabIndex        =   15
      Top             =   2160
      Width           =   855
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   6480
      TabIndex        =   20
      Top             =   3360
      Width           =   1455
   End
   Begin MSComCtl2.DTPicker txtTimeFrom 
      Height          =   375
      Left            =   2520
      TabIndex        =   12
      Top             =   1560
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   92209154
      CurrentDate     =   40952
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H0085FAF1&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   255
      Left            =   4560
      TabIndex        =   8
      Top             =   960
      Width           =   3375
      Begin VB.OptionButton OptOd 
         BackColor       =   &H0085FAF1&
         Caption         =   "OD"
         Height          =   255
         Left            =   2280
         TabIndex        =   23
         Top             =   0
         Width           =   1215
      End
      Begin VB.OptionButton optPersonal 
         BackColor       =   &H0085FAF1&
         Caption         =   "Personal"
         Height          =   255
         Left            =   1080
         TabIndex        =   10
         Top             =   0
         Width           =   1215
      End
      Begin VB.OptionButton optOfficial 
         BackColor       =   &H0085FAF1&
         Caption         =   "Official"
         Height          =   255
         Left            =   0
         TabIndex        =   9
         Top             =   0
         Value           =   -1  'True
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdHistory 
      Caption         =   "Check Leave History"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   6000
      TabIndex        =   22
      Top             =   4200
      Width           =   1935
   End
   Begin MSComCtl2.DTPicker txtDate 
      Height          =   375
      Left            =   2520
      TabIndex        =   4
      Top             =   960
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   92209153
      CurrentDate     =   40952
   End
   Begin VB.ComboBox cmbEmployee 
      Height          =   360
      Left            =   2520
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   360
      Width           =   4215
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   2175
      Left            =   480
      TabIndex        =   6
      Top             =   4680
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   3836
      _Version        =   393216
      Cols            =   5
      FixedCols       =   0
      BackColorFixed  =   12648447
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   "Purpose    |  Leave Date  |  Time From | Time To  | Minute       "
      _NumberOfBands  =   1
      _Band(0).Cols   =   5
   End
   Begin MSComCtl2.DTPicker txtTimeTo 
      Height          =   375
      Left            =   4680
      TabIndex        =   13
      Top             =   1560
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   92209154
      CurrentDate     =   40952
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Reason"
      Height          =   255
      Left            =   480
      TabIndex        =   18
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label lblHours 
      BackStyle       =   0  'Transparent
      Caption         =   "."
      Height          =   255
      Left            =   6240
      TabIndex        =   17
      Top             =   1560
      Width           =   1575
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   8640
      Y1              =   4080
      Y2              =   4080
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "To"
      Height          =   255
      Left            =   4080
      TabIndex        =   14
      Top             =   1560
      Width           =   615
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Time From"
      Height          =   255
      Left            =   480
      TabIndex        =   11
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Personal Leave Limit"
      Height          =   255
      Left            =   480
      TabIndex        =   7
      Top             =   2160
      Width           =   1815
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Leave History of Selected Month"
      Height          =   255
      Left            =   480
      TabIndex        =   5
      Top             =   4200
      Width           =   3135
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Leave On Date"
      Height          =   255
      Left            =   480
      TabIndex        =   3
      Top             =   960
      Width           =   2055
   End
   Begin VB.Label lblEmpID 
      BackStyle       =   0  'Transparent
      Caption         =   "."
      Height          =   255
      Left            =   6960
      TabIndex        =   1
      Top             =   360
      Width           =   975
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Employee Name"
      Height          =   255
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   1815
   End
End
Attribute VB_Name = "FrmGatePass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mRow As String
    
Private Sub cmbEmployee_Validate(Cancel As Boolean)
    If cmbEmployee.ListIndex = -1 Then Exit Sub
    lblEmpID.Caption = FindData("Employee", "EmpID", "Name='" + cmbEmployee.Text + "'")
    lblEmpID.Tag = FindData("Employee", "EmpCompID", "Name='" + cmbEmployee.Text + "'")
    txtLeaveLimit.Text = FindData("Addon@E", "F002", "Code='" + lblEmpID.Tag + "'")
    txtLeaveMinute.Text = FindData("Addon@E", "F003", "Code='" + lblEmpID.Tag + "'")
End Sub

Private Sub cmdDelete_Click()
    mRow = Grid.RowSel
    Dim mCount As String
    mCount = Grid.Rows
    If Grid.TextMatrix(mRow, 1) <> "" And Val(Grid.TextMatrix(mRow, 3)) <> 0 Then
        If Grid.Rows = 1 Then Grid.FixedRows = 0
        If mRow = 1 And mCount = 2 Then
            Cnndatabase.Execute ("delete from EmpGatePass where RecordKey='" + Grid.TextMatrix(mRow, 0) + "'")
            Grid.TextMatrix(mRow, 0) = ""
            Grid.TextMatrix(mRow, 1) = ""
            Grid.TextMatrix(mRow, 2) = ""
            Grid.TextMatrix(mRow, 3) = ""
            Grid.TextMatrix(mRow, 4) = ""
            Grid.TextMatrix(mRow, 5) = ""
            Grid.TextMatrix(mRow, 6) = ""
        Else
            Cnndatabase.Execute ("delete from EmpGatePass where RecordKey='" + Grid.TextMatrix(mRow, 0) + "'")
            Grid.RemoveItem mRow
        End If
    End If
    If Grid.Rows = 1 Then Grid.Rows = 2
    Grid.FixedRows = 1
End Sub

Private Sub cmdHistory_Click()
    Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
    
    Dim rsData As New ADODB.Recordset
    
    OpenRsView rsData, , , , "Select Code=RecordKey,Purpose=(Case when Flag='O' then 'Official' else 'Personal' End),Convert(Varchar(10),LeaveDate,103) as LeaveDate," _
        & "[Time From]=LeaveFrom,[Time To]=LeaveTo,Hours=LeaveMinute,Reason " _
        & "From EmpGatePass where EmpID='" + lblEmpID.Caption + "' and Month(LeaveDate)=" + CStr(Month(txtDate.value))
    
    If rsData.EOF = False Then
        Set Grid.DataSource = rsData
    End If
    rsData.Close
End Sub

Private Sub cmdSave_Click()
    If lblEmpID.Caption = "" Or cmbEmployee.Text = "" Then
        MsgBox "Please select employee proper", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If txtTimeFrom.value = "00:00:00" Or txtTimeTo.value = "00:00:00" Or TimeValue(txtTimeFrom.value) > TimeValue(txtTimeTo.value) Then
        MsgBox "Please select time value proper", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    lblHours.Caption = Val(DateDiff("n", MMddYY(txtDate.value) + " " + Format(txtTimeFrom.value, "hh:mm:ss"), MMddYY(txtDate.value) + " " + Format(txtTimeTo.value, "hh:mm:ss")))
    If Val(lblHours.Caption) <= 0 Then Exit Sub
        
    Dim mTouchValue As Currency, mDate As String, mLeaveDeduct As Integer
    mDate = MMddYY(FindValue("Select GetDate()"))
    mTouchValue = TouchValueGet
    
    mLeaveDeduct = 0
    
    If Val(FindValue("Select count(*) from EmpGatePass where EmpID='" + lblEmpID.Caption + "' and Month(LeaveDate)=" + CStr(Month(txtDate.value)) + " and Flag='P'")) > Val(txtLeaveLimit.Text) Then
        mLeaveDeduct = 1
    End If
    Dim mOPt As String
    If optPersonal.value = True Then
        mOPt = "P"
    ElseIf optOfficial.value = True Then
        mOPt = "O"
    ElseIf OptOd.value = True Then
        mOPt = "OD"
    End If
        
    Cnndatabase.Execute "Insert Into EmpGatePass (EmpID,DocDate,LeaveDate,LeaveFrom,LeaveTo,LeaveMinute,Flag,Reason,LeaveDeduct,LeavePending)" _
        & "Select EmpID='" + lblEmpID.Caption + "', DocDate='" + mDate + "', LeaveDate='" + MMddYY(txtDate.value) + "'," _
        & "LeaveFrom='" + Format(txtTimeFrom.value, "HH:MM:SS") + "',LeaveTo='" + Format(txtTimeTo.value, "HH:MM:SS") + "'," _
        & "LeaveMinute='" + lblHours.Caption + "',Flag='" + mOPt + "',Reason='" + txtReason.Text + "',LeaveDeduct=" + CStr(mLeaveDeduct) + ",LeaveMinute='" + lblHours.Caption + "'"
    
    txtTimeFrom.value = "00:00:00": txtTimeTo.value = "00:00:00": cmbEmployee.ListIndex = -1
    txtReason.Text = "": txtLeaveMinute.Text = "": txtLeaveLimit.Text = ""
    Form_Load
End Sub

Private Sub Form_Load()
    ComboAdd cmbEmployee, "Select Name,EmpID from Employee order by Name", "EmpID"
    lblEmpID.Caption = ""
    'cmbEmployee.Text = ""
    
    TableCreate
    
    If FindFieldInTable("LeavePending", "EmpGatePass") = False Then
        Cnndatabase.Execute "Alter table EmpGatepass add LeavePending Varchar(10)"
        Cnndatabase.Execute "Update EmpGatepass set LeavePending = '0'"
    End If
    txtDate.value = FindValue("Select getdate()")
    txtTimeFrom.value = "00:00:00"
    txtTimeTo.value = "00:00:00"
End Sub

Private Sub TableCreate()
    If Val(FindValue("Select count(*) from Sysobjects where Name='EmpGatePass'")) = 0 Then
        Cnndatabase.Execute "Create Table EmpGatePass (RecordKey Integer  IDENTITY(1,1),EmpID Varchar(20),DocDate DateTime,LeaveDate DateTime," _
            & "LeaveFrom Varchar(10),LeaveTo Varchar(10),LeaveMinute Varchar(10),Flag Varchar(1),Reason Varchar(100),LeaveDeduct Bit,LeavePending Varchar(10))"
    End If
End Sub

Private Sub txtTimeFrom_LostFocus()
    lblHours.Caption = Val(DateDiff("n", MMddYY(txtDate.value) + " " + Format(txtTimeFrom.value, "hh:mm:ss"), MMddYY(txtDate.value) + " " + Format(txtTimeTo.value, "hh:mm:ss")))
End Sub

Private Sub txtTimeTo_LostFocus()
    lblHours.Caption = Val(DateDiff("n", MMddYY(txtDate.value) + " " + Format(txtTimeFrom.value, "hh:mm:ss"), MMddYY(txtDate.value) + " " + Format(txtTimeTo.value, "hh:mm:ss")))
End Sub
