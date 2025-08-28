VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmShiftUpdate 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8535
   ClientLeft      =   75
   ClientTop       =   120
   ClientWidth     =   12795
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8535
   ScaleWidth      =   12795
   Begin VB.CommandButton CmdConnect 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Connect"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4560
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   720
      Width           =   1455
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      ForeColor       =   &H80000008&
      Height          =   1695
      Left            =   240
      ScaleHeight     =   1665
      ScaleWidth      =   12225
      TabIndex        =   13
      Top             =   1200
      Width           =   12255
      Begin VB.TextBox txtReq 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1440
         TabIndex        =   26
         Top             =   1200
         Visible         =   0   'False
         Width           =   3015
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
         Left            =   120
         TabIndex        =   21
         Top             =   120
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
         ItemData        =   "FrmShiftUpdate.frx":0000
         Left            =   1440
         List            =   "FrmShiftUpdate.frx":000A
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   120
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
         Left            =   4800
         TabIndex        =   19
         Top             =   120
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
         ItemData        =   "FrmShiftUpdate.frx":0017
         Left            =   6360
         List            =   "FrmShiftUpdate.frx":0021
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   120
         Width           =   3015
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
         TabIndex        =   17
         Top             =   600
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
         ItemData        =   "FrmShiftUpdate.frx":002E
         Left            =   1440
         List            =   "FrmShiftUpdate.frx":0038
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   600
         Width           =   3015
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
         ItemData        =   "FrmShiftUpdate.frx":0045
         Left            =   6360
         List            =   "FrmShiftUpdate.frx":004F
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   600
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
         Left            =   4800
         TabIndex        =   14
         Top             =   600
         Width           =   855
      End
      Begin XButtons.XButton cmdRefresh 
         Height          =   465
         Left            =   9720
         TabIndex        =   25
         ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
         Top             =   480
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Refresh"
         Picture         =   "FrmShiftUpdate.frx":005C
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2753962
      End
      Begin XButtons.XButton XButton2 
         Height          =   345
         Left            =   4800
         TabIndex        =   27
         Top             =   1200
         Visible         =   0   'False
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   609
         ForeColor       =   0
         Caption         =   "&Pick Req."
         BackColor       =   8454016
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2753962
      End
      Begin VB.Label Label72 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Requirement"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   28
         Top             =   1200
         Visible         =   0   'False
         Width           =   1095
      End
   End
   Begin VB.TextBox TxtPort 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   3240
      TabIndex        =   10
      Text            =   "4370"
      Top             =   720
      Width           =   1095
   End
   Begin VB.TextBox txtIp 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   600
      TabIndex        =   9
      Text            =   "192.168.1.201"
      Top             =   720
      Width           =   1935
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
      Left            =   1680
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   3480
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
         Picture         =   "FrmShiftUpdate.frx":03D3
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2360136
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Shift Update Manually"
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
      Left            =   240
      TabIndex        =   0
      Top             =   3000
      Width           =   12255
      _ExtentX        =   21616
      _ExtentY        =   8705
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   450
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
      BackColor       =   &H0085FAF1&
      Height          =   615
      Left            =   0
      ScaleHeight     =   555
      ScaleWidth      =   13395
      TabIndex        =   4
      Top             =   8040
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
         Left            =   3000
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
         Picture         =   "FrmShiftUpdate.frx":0B91
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9046844
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   10680
         TabIndex        =   23
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmShiftUpdate.frx":134F
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9046844
      End
      Begin XButtons.XButton Command2 
         Height          =   465
         Left            =   6960
         TabIndex        =   24
         Top             =   0
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "Transfer"
         Picture         =   "FrmShiftUpdate.frx":18A1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9046844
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
         Left            =   1440
         TabIndex        =   6
         Top             =   120
         Width           =   1095
      End
   End
   Begin VB.Label Label3 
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
      Left            =   2640
      TabIndex        =   12
      Top             =   720
      Width           =   375
   End
   Begin VB.Label Label2 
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
      TabIndex        =   11
      Top             =   720
      Width           =   375
   End
End
Attribute VB_Name = "FrmShiftUpdate"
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
                    mCol = 1
                    GridData.ColSel = 1
             Else
                    cmbItemName.Visible = False
                    mCol = 1
                    GridData.RowSel = mRow
                    GridData.ColSel = 1
                    GridData.Col = 1
                    GridData.Row = mRow
            End If
       End If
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
   mSqlStr = "Select Employee.EName+' '+EfName+' ' +EsName as Name,employee.Empid,F013  as CurrShift,' ' NewShift,' ',' ',EmpCompid,F003 as Plant,F007 as Div,Dept.Dept,Post.Post,F004 as Section  From Employee  Inner Join Post on Post.PostNo = Employee.PostNo Inner Join Dept on Dept.DeptNo = Employee.DeptNo Inner Join Addonmas ON EMPloyee.empid = Addonmas.empid Where Status = 'W' "
   
   If ChkLocation.Enabled = True And CmbLocation.Text <> "" Then
        mSqlStr = mSqlStr + " And F003 = '" + CmbLocation.Text + "'"
   End If
   If ChkDivision.Enabled = True And CmbDivision.Text <> "" Then
        mSqlStr = mSqlStr + " And F007 = '" + CmbDivision.Text + "'"
   End If
   If ChkDept.Enabled = True And CmbDepartment.Text <> "" Then
        mSqlStr = mSqlStr + " And Dept.Dept = '" + CmbDepartment.Text + "'"
   End If
   If chkShift.Enabled = True And CmbShift.Text <> "" Then
        mSqlStr = mSqlStr + " And F013 = '" + CmbShift.Text + "'"
   End If
   
   mSqlStr = mSqlStr + " Order By EMployee.Empid"
   
   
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
        GridData.ColWidth(7) = 1000
        GridData.ColWidth(8) = 0
        GridData.ColWidth(9) = 0
        GridData.ColWidth(10) = 0
        GridData.ColWidth(11) = 0
        GridData.ColWidth(12) = 0
   Else
        MsgBox "Data not found", vbOKOnly + vbInformation
   End If
   
   Dim i As Integer, mRow As Integer, mCol As Integer
   rsstk.Close
   'GridData.Cols = 8
   Dim n As Integer
   
'   For n = 1 To GridData.Rows - 1
'         Dim TZ4 As String, OLDTZ As String, mShift As String
'         Dim mTZ4 As String
'         mTZ4 = ""
'         TZ4 = ""
'         OLDTZ = ""
'         sEnrollNumber = GridData.TextMatrix(n, 7)
'         iMachine = 1
'         On Error Resume Next
'         If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
'            mTZ4 = OLDTZ
'         End If
'         OLDTZ = ""
'         If rs1.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
'            TZ4 = OLDTZ
'         End If
'         GridData.TextMatrix(n, 5) = mTZ4
'         GridData.TextMatrix(n, 6) = TZ4
'   Next
End Sub

Private Sub dbcEmp_Click(Area As Integer)
    dbcID.BoundText = dbcEmp.BoundText
End Sub

Private Sub dbcID_Click(Area As Integer)
    dbcEmp.BoundText = dbcID.BoundText
End Sub

Private Sub cmdSave_Click()
        Dim i As Integer
'        If txtReq.Text = "" Then
'            MsgBox "Requisation not selected,Can't Continue", vbOKOnly + vbInformation
'            Exit Sub
'        End If
'        Dim abc As Integer
'          If txtReq.Text <> "" Then
'                    If Val(FindValue("Select isnull(Pending,0) From Requisation Where Replace(convert(varchar(11),docdate,106),' ','-')+Srl ='" + txtReq.Text + "' ")) <= 0 Then
'                        MsgBox "Pending requisation not found ,Can't Save ", vbOKOnly + vbInformation
'                        Exit Sub
'                    End If
'          End If
        
        
        For i = 1 To GridData.Rows - 1
            If GridData.TextMatrix(i, 4) <> " " Then
                Dim TZ As String, OLDTZ As String, mShift As String
                Dim mTZ As String
                mShift = GridData.TextMatrix(i, 3)
                OLDTZ = ""
                'sEnrollNumber = GridData.TextMatrix(i, 2)
                sEnrollNumber = FindValue("Select EmpCompid From Employee where Branch ='HO' And Empid = '" + GridData.TextMatrix(i, 2) + "'")
                Dim mTotalemp As Double, mReqEmp As Double
                'UCase(GridData.TextMatrix(i, 4))
                
                    mTotalemp = Val(FindValue("Select isnull(count(*),0) From Employee Inner Join Addonmas On Addonmas.empid=Employee.empid Inner Join Dept on Dept.Deptno = Employee.Deptno Inner Join Post on Post.Postno = Employee.PostNo Where F003 = '" + GridData.TextMatrix(i, 8) + "' And Dept.Dept ='" + GridData.TextMatrix(i, 10) + "' and F007 ='" + GridData.TextMatrix(i, 9) + "' and F004 ='" + GridData.TextMatrix(i, 12) + "'   And F013 ='" + GridData.TextMatrix(i, 4) + "' and Post.Post ='" + GridData.TextMatrix(i, 11) + "' and Employee.Status ='W'"))
                    mReqEmp = Val(FindValue("Select isnull(sum(isnull(noofworkers,0)),0) From Crewsize Where Plant = '" + GridData.TextMatrix(i, 8) + "' And Department ='" + GridData.TextMatrix(i, 10) + "' and Division ='" + GridData.TextMatrix(i, 9) + "' and Section ='" + GridData.TextMatrix(i, 12) + "' And Shift ='" + GridData.TextMatrix(i, 4) + "' And Post = '" + GridData.TextMatrix(i, 11) + "'"))
                    If (mTotalemp + 1) > Val(mReqEmp) Then
                           MsgBox "Pending requirement not found ,Can't Save ", vbOKOnly + vbInformation
                           Exit For
                    End If
                    
                If UCase(GridData.TextMatrix(i, 4)) = "1ST" Then
                    If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
                        mTZ = OLDTZ
                    Else
                        mTZ = ""
                    End If
                    If mTZ <> "" Then
                        If mTZ = "0:0:0:0" Then
                            TZ = "0:0:0:0"
                        ElseIf mTZ = "1:2:0:1" Then
                            TZ = "3:4:0:1"
                        ElseIf mTZ = "3:4:0:1" Then
                            TZ = "3:4:0:1"
                        ElseIf mTZ = "5:6:0:1" Then
                            TZ = "3:4:0:1"
                        ElseIf mTZ = "7:8:0:1" Then
                            TZ = "3:4:0:1"
                        End If
                        
                        If Rs.SetUserTZStr(iMachine, CLng(sEnrollNumber), TZ) Then
                             Rs.RefreshData (iMachine)
                        Else
                        End If
                    End If
                ElseIf UCase(GridData.TextMatrix(i, 4)) = "2ND" Then
                    If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
                        mTZ = OLDTZ
                    Else
                        mTZ = ""
                    End If
                    If mTZ <> "" Then
                        If mTZ = "0:0:0:0" Then
                            TZ = "0:0:0:0"
                        ElseIf mTZ = "1:2:0:1" Then
                            TZ = "5:6:0:1"
                        ElseIf mTZ = "3:4:0:1" Then
                            TZ = "5:6:0:1"
                        ElseIf mTZ = "5:6:0:1" Then
                            TZ = "5:6:0:1"
                        ElseIf mTZ = "7:8:0:1" Then
                            TZ = "5:6:0:1"
                        End If
                        If Rs.SetUserTZStr(iMachine, CLng(sEnrollNumber), TZ) Then
                            Rs.RefreshData (iMachine)
                        Else
                            
                        End If
                    End If
                ElseIf UCase(GridData.TextMatrix(i, 4)) = "3RD" Then
                    If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
                        mTZ = OLDTZ
                    Else
                        mTZ = ""
                    End If
                    If mTZ <> "" Then
                        If mTZ = "0:0:0:0" Then
                            TZ = "0:0:0:0"
                        ElseIf mTZ = "1:2:0:1" Then
                            TZ = "7:8:0:1"
                        ElseIf mTZ = "3:4:0:1" Then
                            TZ = "7:8:0:1"
                        ElseIf mTZ = "5:6:0:1" Then
                            TZ = "7:8:0:1"
                        ElseIf mTZ = "7:8:0:1" Then
                            TZ = "7:8:0:1"
                        End If
                        If Rs.SetUserTZStr(iMachine, CLng(sEnrollNumber), TZ) Then
                            Rs.RefreshData (iMachine)
                        Else
                            
                        End If
                    End If
                ElseIf UCase(GridData.TextMatrix(i, 4)) = "GENERAL" Then
                    If Rs.GetUserTZStr(iMachine, sEnrollNumber, OLDTZ) Then
                        mTZ = OLDTZ
                    Else
                        mTZ = ""
                    End If
                    If mTZ <> "" Then
                        If mTZ = "0:0:0:0" Then
                            TZ = "0:0:0:0"
                        ElseIf mTZ = "1:2:0:1" Then
                            TZ = "1:2:0:1"
                        ElseIf mTZ = "3:4:0:1" Then
                            TZ = "1:2:0:1"
                        ElseIf mTZ = "5:6:0:1" Then
                            TZ = "1:2:0:1"
                        ElseIf mTZ = "7:8:0:1" Then
                            TZ = "1:2:0:1"
                        End If
                        If Rs.SetUserTZStr(iMachine, CLng(sEnrollNumber), TZ) Then
                            Rs.RefreshData (iMachine)
                        Else
                        End If
                    End If
                End If
                
                'Xmain.gsDbDbf.Execute "Update Requisation Set Pending = Pending -1 Where Replace(convert(varchar(11),docdate,106),' ','-') + Srl ='" + txtReq.Text + "'"
                
                
                If UCase(GridData.TextMatrix(i, 4)) = "1ST" Then
                    Shift = UCase(GridData.TextMatrix(i, 4))
                    Xmain.gsDbDbf.Execute "Update AddonMas Set F013 = '" + Shift + "' Where Empid = '" + GridData.TextMatrix(i, 2) + "' "
                ElseIf UCase(GridData.TextMatrix(i, 4)) = "2ND" Then
                    Shift = UCase(GridData.TextMatrix(i, 4))
                    Xmain.gsDbDbf.Execute "Update AddonMas Set F013 = '" + Shift + "' Where EMpid = '" + GridData.TextMatrix(i, 2) + "'  "
                ElseIf UCase(GridData.TextMatrix(i, 4)) = "3RD" Then
                    Shift = UCase(GridData.TextMatrix(i, 4))
                    Xmain.gsDbDbf.Execute "Update AddonMas Set F013 = '" + Shift + "' Where EMpid = '" + GridData.TextMatrix(i, 2) + "'  "
                ElseIf UCase(GridData.TextMatrix(i, 4)) = "GENERAL" Then
                    Shift = UCase(GridData.TextMatrix(i, 4))
                    Xmain.gsDbDbf.Execute "Update ADDONMAS Set F013 = '" + Shift + "' Where EMpid = '" + GridData.TextMatrix(i, 2) + "' "
                End If
            End If
        Next
        Unload Me
End Sub

Private Sub Command2_Click()
    Dim Excel As Excel.Application, WorkBook As WorkBook, wSheet As Worksheet, mFactor As Currency, mRow As Integer, mCol As Integer
    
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
            mCol = 0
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
    Set Cnndatabase = Nothing
    Me.Left = 3500
    Me.Top = 1000
    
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
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F007' order by DFT", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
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
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F013' order by DFT", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
        cmbItemName.Clear
        CmbShift.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                cmbItemName.AddItem .Fields(0)
                CmbShift.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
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

Private Sub XButton1_Click()

End Sub

Private Sub XButton2_Click()
    With FrmFind
        .Tag = "RequisationShift"
        .Show vbModal
        If .Tag <> "" Then
           txtReq.Text = .Tag
           Dim mRsnew As New ADODB.Recordset
           mRsnew.Open "Select * From Requisation Where Replace(convert(varchar(11),docdate,106),' ','-')+Srl ='" + txtReq.Text + "'", Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
           If mRsnew.EOF <> True Then
                CmbShift.Clear
                CmbShift.AddItem mRsnew!Shift
           End If
           mRsnew.Close
        Else
           txtReq.Text = ""
        End If
    End With
    Unload FrmFind

End Sub
