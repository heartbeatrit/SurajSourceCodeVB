VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "NewDateC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmPaidHoliday 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8430
   ClientLeft      =   75
   ClientTop       =   120
   ClientWidth     =   12795
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8430
   ScaleWidth      =   12795
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      ForeColor       =   &H80000008&
      Height          =   1575
      Left            =   120
      ScaleHeight     =   1545
      ScaleWidth      =   12465
      TabIndex        =   10
      Top             =   840
      Width           =   12495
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
         Left            =   120
         TabIndex        =   20
         Top             =   600
         Width           =   1095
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
         ItemData        =   "FrmPaidHoliday.frx":0000
         Left            =   1440
         List            =   "FrmPaidHoliday.frx":000A
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   600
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
         Left            =   4560
         TabIndex        =   18
         Top             =   600
         Width           =   1455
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
         ItemData        =   "FrmPaidHoliday.frx":0017
         Left            =   6120
         List            =   "FrmPaidHoliday.frx":0021
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   600
         Width           =   2895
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
         Left            =   120
         TabIndex        =   16
         Top             =   1080
         Width           =   1095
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
         ItemData        =   "FrmPaidHoliday.frx":002E
         Left            =   1440
         List            =   "FrmPaidHoliday.frx":0038
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   1080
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
         Left            =   4560
         TabIndex        =   14
         Top             =   1080
         Width           =   1335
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
         ItemData        =   "FrmPaidHoliday.frx":0045
         Left            =   6120
         List            =   "FrmPaidHoliday.frx":004F
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1080
         Width           =   2895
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
         ItemData        =   "FrmPaidHoliday.frx":005C
         Left            =   10680
         List            =   "FrmPaidHoliday.frx":0066
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1080
         Width           =   1455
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
         Left            =   9720
         TabIndex        =   11
         Top             =   1080
         Width           =   855
      End
      Begin NewDateC.NewDate txtDate 
         Height          =   330
         Left            =   1440
         TabIndex        =   24
         Top             =   120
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
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   " Date :-"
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
         Height          =   375
         Left            =   120
         TabIndex        =   23
         Top             =   120
         Width           =   855
      End
   End
   Begin VB.ComboBox cmbItemName 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      ItemData        =   "FrmPaidHoliday.frx":0073
      Left            =   3000
      List            =   "FrmPaidHoliday.frx":007D
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   2640
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   13665
      TabIndex        =   1
      Top             =   0
      Width           =   13695
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   12240
         TabIndex        =   2
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmPaidHoliday.frx":0087
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3081840
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Paid Holiday"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   105
         Width           =   4215
      End
   End
   Begin MSAdodcLib.Adodc datEmp 
      Height          =   315
      Left            =   6600
      Top             =   -360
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   4935
      Left            =   120
      TabIndex        =   0
      Top             =   2760
      Width           =   12495
      _ExtentX        =   22040
      _ExtentY        =   8705
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   400
      BackColorFixed  =   8780529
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
   Begin VB.PictureBox Picture2 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   13395
      TabIndex        =   4
      Top             =   7920
      Width           =   13455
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
         Left            =   6000
         TabIndex        =   7
         Top             =   75
         Width           =   3255
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   11715
         TabIndex        =   5
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmPaidHoliday.frx":0845
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1704344
      End
      Begin XButtons.XButton cmdRefresh 
         Height          =   465
         Left            =   0
         TabIndex        =   9
         ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
         Top             =   0
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Refresh"
         Picture         =   "FrmPaidHoliday.frx":1003
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1704344
      End
      Begin XButtons.XButton XButton1 
         Height          =   465
         Left            =   0
         TabIndex        =   21
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         Caption         =   "&Save"
         Picture         =   "FrmPaidHoliday.frx":137A
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1704344
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   10680
         TabIndex        =   22
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmPaidHoliday.frx":18CC
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1704344
      End
      Begin XButtons.XButton cmdAll 
         Height          =   465
         Left            =   2415
         TabIndex        =   25
         Top             =   0
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "All Absent"
         BackColor       =   8780529
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1704344
      End
      Begin XButtons.XButton cmdTDSBankDetail 
         Height          =   465
         Left            =   1320
         TabIndex        =   26
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "All Present"
         BackColor       =   8780529
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1704344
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
         Left            =   4800
         TabIndex        =   6
         Top             =   120
         Width           =   1095
      End
   End
End
Attribute VB_Name = "FrmPaidHoliday"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Rs As New zkemkeeper.CZKEM
Public rs1 As New zkemkeeper.CZKEM
Public iMachine As Integer
Public mConnect As String
Private FText As String
Public Event OnChange(ByVal rs_OnHIDNum As Integer)
Dim A As Integer, sPassword As String, sName As String, sEnrollNumber As String, bEnabled As Boolean
Dim A1 As Integer, sPassword1 As String, sName1 As String, sEnrollNumber1 As String, bEnabled1 As Boolean
    Dim iPrivilege As Integer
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

Private Sub cmbItemName_Click()
     GridData.TextMatrix(mRow, mCol) = cmbItemName.Text
End Sub

Private Sub cmbItemName_KeyDown(KeyCode As Integer, Shift As Integer)
       If KeyCode = 13 Then
             If cmbItemName.Text <> "" Then
                    cmbItemName.Visible = False
                    GridData.TextMatrix(GridData.Row, GridData.Col) = cmbItemName.Text
                    GridData.Row = mRow
                    mCol = 4
                    GridData.ColSel = 4
             Else
                    cmbItemName.Visible = False
                    mCol = 1
                    GridData.RowSel = mRow
                    GridData.ColSel = 4
                    GridData.Col = 4
                    GridData.Row = mRow
            End If
       End If
End Sub

Private Sub cmdAll_Click()
    Dim i As Integer
    On Error Resume Next
    For i = 1 To GridData.Rows - 1
        If LTrim(RTrim(GridData.TextMatrix(i, 4))) = "" Or LTrim(RTrim(GridData.TextMatrix(i, 4))) = "P" Then
            GridData.TextMatrix(i, 4) = "A"
        End If
    Next
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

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
        
End Sub

Private Sub cmdDelete_Click()
    Dim mRow As Integer, mCol As Integer
    Dim i As Integer
    For i = 1 To GriddataData.Rows - 1
         GriddataData.Col = 1
         GriddataData.Row = i
         If GriddataData.CellBackColor = vbGreen Then
             If FindValue("Select Isnull(EMPID,'') From HourlyAtten Where Empid = '" + GriddataData.TextMatrix(i, 2) + "' And ADate = '" + Format(GriddataData.TextMatrix(i, 4), "dd-mmm-yyyy") + "'") = "" Then
                Xmain.gsDbDbf.Execute "Delete From InoutDetails  Where Empid = '" + GriddataData.TextMatrix(i, 2) + "' And ADate = '" + Format(GriddataData.TextMatrix(i, 4), "dd-mmm-yyyy") + "'"
             ElseIf FindValue("Select Isnull(EMPID,'') From HourlyAtten Where Empid = '" + GriddataData.TextMatrix(i, 2) + "' And ADate = '" + Format(GriddataData.TextMatrix(i, 4), "dd-mmm-yyyy") + "'") <> "" Then
                Xmain.gsDbDbf.Execute "Delete From HourlyAtten  Where Empid = '" + GriddataData.TextMatrix(i, 2) + "' And ADate = '" + Format(GriddataData.TextMatrix(i, 4), "dd-mmm-yyyy") + "'"
                Xmain.gsDbDbf.Execute "Delete From InoutDetails  Where Empid = '" + GriddataData.TextMatrix(i, 2) + "' And ADate = '" + Format(GriddataData.TextMatrix(i, 4), "dd-mmm-yyyy") + "'"
             End If
         End If
    Next
    cmdRefresh_Click
End Sub

Private Sub CmdConnect1_Click()
    Dim am1 As String
    A1 = txtport1.Text
    If CmdConnect1.Caption = "Disconnect" Then
        Unload FrmShiftUpdate
        Exit Sub
    End If
    iMachine = 1
    'iPrivilege = 0
    'sPassword = ""
    'sName = ""
    sEnrollNumber1 = ""
    'bEnabled = False
    
    mConnect1 = "False"
    mConnect1 = rs1.Connect_Net(Txtip1.Text, A1)
    If mConnect1 = "True" Then
        CmdConnect1.Caption = "Disconnect"
    Else
        CmdConnect1.Caption = "Connect"
    End If
End Sub


Private Sub cmdRefresh_Click()
   mSqlStr = "Select Employee.Name,Empid,Shift.Name  as Shift,' ' Status From Employee Inner Join Shift on Employee.Shift = Shift.Code Inner Join Dept on Dept.Code = Employee.DeptNo Inner Join Addon@E ON EMPloyee.empid = Addon@E.Code Where DOJ < '" + Format(txtDate.Text, "DD-MMM-YYYY") + "' And Status = 'W' "
   
   If ChkLocation.Enabled = True And CmbLocation.Text <> "" Then
        mSqlStr = mSqlStr + " And F007 = '" + CmbLocation.Text + "'"
   End If
   If ChkDivision.Enabled = True And CmbDivision.Text <> "" Then
        mSqlStr = mSqlStr + " And F002 = '" + CmbDivision.Text + "'"
   End If
   If ChkContractor.Enabled = True And CmbContractor.Text <> "" Then
        mSqlStr = mSqlStr + " And F005 = '" + CmbContractor.Text + "'"
   End If
   If ChkDept.Enabled = True And CmbDepartment.Text <> "" Then
        mSqlStr = mSqlStr + " And Dept.Name = '" + CmbDepartment.Text + "'"
   End If
   If chkShift.Enabled = True And CmbShift.Text <> "" Then
        mSqlStr = mSqlStr + " And Shift.Name = '" + CmbShift.Text + "'"
   End If
   
   
   
   mSqlStr = mSqlStr + " Order By Empid"
   Dim rsstk As New ADODB.Recordset
   Set rsstk = Nothing
   rsstk.CursorLocation = adUseClient
   rsstk.Open mSqlStr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
   If rsstk.EOF <> True Then
        Set GridData.DataSource = rsstk
        GridData.ColWidth(0) = 0
        GridData.ColWidth(1) = 3000
        GridData.ColWidth(2) = 1000
        GridData.ColWidth(3) = 1000
        GridData.ColWidth(4) = 1200
   Else
        MsgBox "Data not found", vbOKOnly + vbInformation
   End If
   
   Dim i As Integer, mRow As Integer, mCol As Integer
   If rsstk.EOF <> True Then
   
   End If
   rsstk.Close
   GridData.Cols = 5
End Sub

Private Sub dbcEmp_Click(Area As Integer)
    dbcID.BoundText = dbcEmp.BoundText
End Sub

Private Sub dbcID_Click(Area As Integer)
    dbcEmp.BoundText = dbcID.BoundText
End Sub

Private Sub cmdSave_Click()
        Dim i As Integer
        For i = 1 To GridData.Rows - 1
            If GridData.TextMatrix(i, 4) <> " " And GridData.TextMatrix(i, 4) <> "A" Then
                If FindValue("Select Empid From InoutDetails Where Empid = '" + GridData.TextMatrix(i, 2) + "' And ADate = '" + Format(DateAdd("D", 1, txtDate.Text), "DD-mmm-yyyy") + "'") <> "" Or FindValue("Select Empid From InoutDetails Where Empid = '" + GridData.TextMatrix(i, 2) + "' And ADate = '" + Format(DateAdd("D", -1, txtDate.Text), "DD-mmm-yyyy") + "'") <> "" Then
                    If FindValue("Select Empid From InoutDetails Where Empid = '" + GridData.TextMatrix(i, 2) + "' And  ADate = '" + Format(txtDate.Text, "DD-mmm-yyyy") + "'") = "" Then
                            Dim rsAtten As New ADODB.Recordset, mTime As String
                            OpenRsAdd rsAtten, "Inoutdetails"
                                With rsAtten
                                    .AddNew
                                    NullValueCheck rsAtten
                                    !Empid = GridData.TextMatrix(i, 2)
                                    If FindValue("Select Shiftstart From Shift where Name = '" + GridData.TextMatrix(i, 3) + "'") <> 0 Then
                                        mTime = CStr(FindValue("Select Shiftstart From Shift where Name = '" + GridData.TextMatrix(i, 3) + "'"))
                                        mTime = Format(mTime, "00.00")
                                        mTime = Format(mTime, "HH:MM")
                                        mTime = txtDate.Text + " " + mTime
                                        mTime = Format(mTime, "YYYY-MM-DD HH:MM:SS")
                                        !InTime = mTime
                                    End If
                                    If FindValue("Select ShiftEnd From Shift where Name = '" + GridData.TextMatrix(i, 3) + "'") <> 0 Then
                                        mTime = CStr(FindValue("Select ShiftEnd From Shift where Name = '" + GridData.TextMatrix(i, 3) + "'"))
                                        mTime = Format(mTime, "00.00")
                                        mTime = Format(mTime, "HH:MM")
                                        mTime = txtDate.Text + " " + mTime
                                        mTime = Format(mTime, "YYYY-MM-DD HH:MM:SS")
                                        !Outtime = mTime
                                    End If
                                    !TouchValue = Val(Format(Now, "YYYYMMDDHHMM"))
                                    !Authids = gUser
                                    !ADate = Format(txtDate.Text, "dd-mmm-yyyy")
                                    !Rate = Val(FindValue("Select isnull(Ratehour,0) From Employee Where Empid ='" + GridData.TextMatrix(i, 2) + "'"))
                                    .Update
                                    'Next
                                End With
                            rsAtten.Close
                            
                            Dim mMondate As String
                            Dim mMonth As Integer, mYear As Integer
                            mMonth = Month(txtDate.Text)
                            mYear = Year(txtDate.Text)
                            mMondate = XStd.LastDayOfMonth(mMonth, mYear)
                            mMondate = CStr(mMondate) + "/" + CStr(mMonth) + "/" + CStr(mYear)
                                    
                                    
                            If FindValue("Select Empid From DailyAtten Where Empid = '" + GridData.TextMatrix(i, 2) + "' And Mondate ='" + Format(mMondate, "DD-MMM-YYYY") + "'") = "" Then
                                OpenRsAdd rsAtten, "DailyAtten"
                                With rsAtten
                                    .AddNew
                                    NullValueCheck rsAtten
                                    !Branch = "HO0000"
                                    !Empid = GridData.TextMatrix(i, 2)
                                    If Day(txtDate.Text) = 1 Then
                                        !Day1 = "P"
                                    ElseIf Day(txtDate.Text) = 2 Then
                                        !Day2 = "P"
                                    ElseIf Day(txtDate.Text) = 3 Then
                                        !Day3 = "P"
                                    ElseIf Day(txtDate.Text) = 4 Then
                                        !Day4 = "P"
                                    ElseIf Day(txtDate.Text) = 5 Then
                                        !Day5 = "P"
                                    ElseIf Day(txtDate.Text) = 6 Then
                                        !Day6 = "P"
                                    ElseIf Day(txtDate.Text) = 7 Then
                                        !Day7 = "P"
                                    ElseIf Day(txtDate.Text) = 8 Then
                                        !Day8 = "P"
                                    ElseIf Day(txtDate.Text) = 9 Then
                                        !Day9 = "P"
                                    ElseIf Day(txtDate.Text) = 10 Then
                                        !Day10 = "P"
                                    ElseIf Day(txtDate.Text) = 11 Then
                                        !Day11 = "P"
                                    ElseIf Day(txtDate.Text) = 12 Then
                                        !Day12 = "P"
                                    ElseIf Day(txtDate.Text) = 13 Then
                                        !Day13 = "P"
                                    ElseIf Day(txtDate.Text) = 14 Then
                                        !Day14 = "P"
                                    ElseIf Day(txtDate.Text) = 15 Then
                                        !Day15 = "P"
                                    ElseIf Day(txtDate.Text) = 16 Then
                                        !Day16 = "P"
                                    ElseIf Day(txtDate.Text) = 17 Then
                                        !Day17 = "P"
                                    ElseIf Day(txtDate.Text) = 18 Then
                                        !Day18 = "P"
                                    ElseIf Day(txtDate.Text) = 19 Then
                                        !Day19 = "P"
                                    ElseIf Day(txtDate.Text) = 20 Then
                                        !Day20 = "P"
                                    ElseIf Day(txtDate.Text) = 21 Then
                                        !Day21 = "P"
                                    ElseIf Day(txtDate.Text) = 22 Then
                                        !Day22 = "P"
                                    ElseIf Day(txtDate.Text) = 23 Then
                                        !Day23 = "P"
                                    ElseIf Day(txtDate.Text) = 24 Then
                                        !Day24 = "P"
                                    ElseIf Day(txtDate.Text) = 25 Then
                                        !Day25 = "P"
                                    ElseIf Day(txtDate.Text) = 26 Then
                                        !Day26 = "P"
                                    ElseIf Day(txtDate.Text) = 27 Then
                                        !Day27 = "P"
                                    ElseIf Day(txtDate.Text) = 28 Then
                                        !Day28 = "P"
                                    ElseIf Day(txtDate.Text) = 29 Then
                                        !Day29 = "P"
                                    ElseIf Day(txtDate.Text) = 30 Then
                                        !Day30 = "P"
                                    ElseIf Day(txtDate.Text) = 31 Then
                                        !Day31 = "P"
                                    End If
                                    !TouchValue = Val(Format(Now, "YYYYMMDDHHMM"))
                                    !Authids = gUser
                                    '!ADate = Format(txtDate.Text, "dd-mmm-yyyy")
                                    !mondate = Format(mMondate, "DD-MMM-YYYY")
                                    .Update
                                    'Next
                                End With
                                rsAtten.Close
                            Else
                                Xmain.gsDbDbf.Execute "Update DailyAtten Set Day" + CStr(Day(txtDate.Text)) + "='P' Where Empid = '" + GridData.TextMatrix(i, 2) + "' And Branch = 'HO0000'"
                            End If
                    End If
                End If
            End If
        Next
        Unload Me
End Sub

Private Sub cmdTDSBankDetail_Click()
    Dim i As Integer
    For i = 1 To GridData.Rows - 1
        If LTrim(RTrim(GridData.TextMatrix(i, 4))) = "" Or LTrim(RTrim(GridData.TextMatrix(i, 4))) = "A" Then
            GridData.TextMatrix(i, 4) = "P"
        End If
    Next
End Sub

Private Sub Form_Load()
    Set Cnndatabase = Nothing
    Me.Left = 3500
    Me.Top = 1000
    txtDate.Text = Format(Now, "DD-mmm-yyyy")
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
    
    'shift
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Name From Shift  Order By Name", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        cmbItemName.Clear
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
    
    cmbItemName.AddItem "P"
    cmbItemName.AddItem "A"
    
End Sub
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    On Error Resume Next
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function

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

Private Sub GridData_DblClick()
    Dim mRow As Integer, mCol As Integer
    mRow = GridData.RowSel
    mCol = GridData.ColSel
    GridData.Col = mCol
    GridData.Row = mRow
    If mCol = 4 Then
        ComboDataSelect cmbItemName, ""
        GridData.TextMatrix(mRow, 4) = ""
        If GridData.TextMatrix(mRow, mCol) <> "" Then cmbItemName.Text = GridData.TextMatrix(mRow, mCol)
        cmbItemName.Move GridData.Left + GridData.CellLeft, GridData.Top + GridData.CellTop, GridData.CellWidth
        cmbItemName.Visible = True
        cmbItemName.SetFocus
    End If
End Sub

Public Function ComboDataSelect(mCombo As ComboBox, mStr As String)
    Dim i As Integer, mFind  As Boolean
    mFind = False
    For i = 0 To mCombo.ListCount - 1
        mCombo.ListIndex = i
        If mCombo.Text = mStr Then
            mFind = True
            Exit For
        End If
    Next
    If mFind = False Then mCombo.ListIndex = -1
End Function

Private Sub TxtSearch_Change()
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
