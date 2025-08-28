VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.1#0"; "NewDateC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmLeave 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4935
   ClientLeft      =   75
   ClientTop       =   120
   ClientWidth     =   6630
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Picture         =   "FrmLeave.frx":0000
   ScaleHeight     =   4935
   ScaleWidth      =   6630
   Begin VB.ComboBox CmbLeave 
      BackColor       =   &H00FFFFFF&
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
      ItemData        =   "FrmLeave.frx":04C5
      Left            =   1560
      List            =   "FrmLeave.frx":04C7
      TabIndex        =   6
      Top             =   2640
      Width           =   3015
   End
   Begin VB.TextBox txtRemark 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   1560
      MultiLine       =   -1  'True
      TabIndex        =   7
      Top             =   3120
      Width           =   4695
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   -120
      ScaleHeight     =   525
      ScaleWidth      =   10545
      TabIndex        =   17
      Top             =   0
      Width           =   10575
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   6240
         TabIndex        =   18
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmLeave.frx":04C9
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3083364
      End
      Begin VB.Label lblMode 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "LblMode"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   255
         Left            =   5040
         TabIndex        =   24
         Top             =   105
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Leave Application"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080C0FF&
         Height          =   255
         Left            =   360
         TabIndex        =   19
         Top             =   105
         Width           =   2175
      End
   End
   Begin MSDataListLib.DataCombo dbcID 
      Bindings        =   "FrmLeave.frx":0C87
      Height          =   345
      Left            =   1575
      TabIndex        =   0
      Top             =   735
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
      Bindings        =   "FrmLeave.frx":0C9C
      Height          =   345
      Left            =   1575
      TabIndex        =   1
      Top             =   1215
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
   Begin NewDateC.NewDate txtDateFrom 
      Height          =   330
      Left            =   1575
      TabIndex        =   4
      Top             =   2160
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
   Begin NewDateC.NewDate txtDateto 
      Height          =   330
      Left            =   4560
      TabIndex        =   5
      Top             =   2160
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
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   -120
      ScaleHeight     =   465
      ScaleWidth      =   10665
      TabIndex        =   20
      Top             =   4440
      Width           =   10695
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   5595
         TabIndex        =   12
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmLeave.frx":0CB1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1115276
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   4560
         TabIndex        =   11
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmLeave.frx":146F
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1115276
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   2295
         TabIndex        =   10
         Top             =   0
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "FrmLeave.frx":19C1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1115276
      End
      Begin XButtons.XButton cmdChange 
         Height          =   465
         Left            =   1200
         TabIndex        =   9
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "C&hange"
         Picture         =   "FrmLeave.frx":1FEF
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1115276
      End
      Begin XButtons.XButton cmdAdd 
         Height          =   465
         Left            =   120
         TabIndex        =   8
         Top             =   0
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         ForeColor       =   0
         Caption         =   "&Add"
         Picture         =   "FrmLeave.frx":2431
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1115276
      End
   End
   Begin NewDateC.NewDate txtDate 
      Height          =   330
      Left            =   1560
      TabIndex        =   2
      Top             =   1680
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
   Begin XButtons.XButton cmdRefresh 
      Height          =   345
      Left            =   3600
      TabIndex        =   3
      Top             =   1680
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   609
      ForeColor       =   0
      Caption         =   "&Refresh"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2559772
   End
   Begin VB.Label Date 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Entered Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Index           =   4
      Left            =   240
      TabIndex        =   23
      Top             =   1680
      Width           =   1110
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Reason"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Index           =   3
      Left            =   240
      TabIndex        =   22
      Top             =   3120
      Width           =   585
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Type of Leave "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Index           =   2
      Left            =   240
      TabIndex        =   21
      Top             =   2640
      Width           =   1245
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Leave To "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   0
      Left            =   3600
      TabIndex        =   16
      Top             =   2160
      Width           =   825
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Leave From "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Index           =   17
      Left            =   240
      TabIndex        =   15
      Top             =   2160
      Width           =   1005
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Employee ID"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Index           =   1
      Left            =   240
      TabIndex        =   14
      Top             =   735
      Width           =   1035
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "&Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Index           =   41
      Left            =   255
      TabIndex        =   13
      Top             =   1215
      Width           =   465
   End
End
Attribute VB_Name = "FrmLeave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdAdd_Click()
        txtRemark.Enabled = True
        txtDateFrom.Enabled = True
        txtDateto.Enabled = True
        txtDate.Enabled = True
        dbcID.Enabled = True
        dbcEmp.Enabled = True
        CmbLeave.Enabled = True
        CmbLeave.Text = ""
        txtRemark.Text = ""
        dbcID.Text = ""
        dbcEmp.Text = ""
        lblMode.Caption = "Add Mode"
        lblMode.Visible = True
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdChange_Click()
        txtRemark.Enabled = True
        txtDateFrom.Enabled = True
        txtDateto.Enabled = True
        txtDate.Enabled = True
        dbcID.Enabled = True
        dbcEmp.Enabled = True
        CmbLeave.Enabled = True
        lblMode.Caption = "Edit Mode"
        lblMode.Visible = True
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdDelete_Click()
    If MsgBox("Are you sure to Delete?", vbYesNo + vbQuestion, "T-fat") = vbNo Then
        Exit Sub
    Else
        Xmain.gsDbDbf.Execute "Delete From LeaveAppl Where Empid = '" + dbcID.Text + "' And Convert(Date,LastUpdateDate,103) = '" + Format(txtDate.Text, "DD-MMM-YYYY") + "'"
    End If
End Sub

Private Sub cmdRefresh_Click()
   
   mSqlStr = "Select * From LeaveAppl Where Empid  = '" + dbcID.Text + "' And convert(Date,LastUpdatedate,103) = '" + Format(txtDate.Text, "DD-MMM-YYYY") + "'"
   Dim rsstk As New ADODB.Recordset
   Set rsstk = Nothing
   rsstk.CursorLocation = adUseClient
   rsstk.Open mSqlStr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
   If rsstk.EOF <> True Then
        txtDateFrom.Text = rsstk!Fromdt
        txtDateto.Text = rsstk!todt
        CmbLeave.Text = FindValue("Select Leave From Leave Where Shortt = '" + rsstk!Type + "'")
        txtRemark.Text = rsstk!Reason
        
        txtRemark.Enabled = False
        txtDateFrom.Enabled = False
        txtDateto.Enabled = False
        txtDate.Enabled = False
        dbcID.Enabled = False
        dbcEmp.Enabled = False
        CmbLeave.Enabled = False
        lblMode.Caption = "View Mode"
   Else
        'MsgBox "Data not found", vbOKOnly + vbInformation
        lblMode.Caption = "Add Mode"
        txtRemark.Enabled = True
        txtDateFrom.Enabled = True
        txtDateto.Enabled = True
        txtDate.Enabled = True
        dbcID.Enabled = True
        dbcEmp.Enabled = True
        CmbLeave.Enabled = True
        CmbLeave.Text = ""
        txtRemark.Text = ""
        dbcID.Text = ""
        dbcEmp.Text = ""
   End If
   
   rsstk.Close
    
End Sub

Private Sub cmdSave_Click()
    If txtDateFrom.Text > txtDateto.Text Then
        MsgBox "Fromdate not allow greater than to Date", vbOKOnly + vbInformation
        Exit Sub
    End If
    If lblMode.Caption = "Edit Mode" Then
        Xmain.gsDbDbf.Execute "Delete From LeaveAppl Where Empid = '" + dbcID.Text + "' And Convert(Date,LastUpdateDate,103) = '" + Format(txtDate.Text, "DD-MMM-YYYY") + "'"
    Else
        If FindValue("Select Empid From LeaveAppl Where '" + Format(txtDateFrom.Text, "dd-mmm-yyyy") + "' Between Fromdt and Todt And Empid = '" + dbcID.Text + "'") <> "" Then
            MsgBox "Leave Already entered", vbCritical + vbInformation
            Exit Sub
        End If
        If FindValue("Select Empid From LeaveAppl Where '" + Format(txtDateto.Text, "DD-MMM-YYYY") + "' Between Fromdt and Todt And Empid = '" + dbcID.Text + "'") <> "" Then
            MsgBox "Leave Already entered", vbCritical + vbInformation
            Exit Sub
        End If
    End If
    Dim rsAtten As New ADODB.Recordset
      OpenRsAdd rsAtten, "LeaveAppl"
            With rsAtten
                .AddNew
                NullValueCheck rsAtten
                !Empid = dbcID.Text
                !ApplNo = FindValue("Select max(ApplNo)+1 From LeaveAppl")
                !Branch = "HO0000"
                !LastUpdateDate = Format(txtDate.Text, "DD-mmm-yyyy")
                !Fromdt = Format(txtDateFrom.Text, "DD-mmm-yyyy")
                !todt = Format(txtDateto.Text, "DD-mmm-yyyy")
                !Reason = txtRemark.Text
                !Type = FindValue("Select Shortt From Leave Where Leave = '" + CmbLeave.Text + "' And Branch ='HO0000'")
                !Authids = UCase(FrmPassWord.gUser)
                !EnteredBy = UCase(FrmPassWord.gUser)
                .Update
                'Next
            End With
       rsAtten.Close
        lblMode.Caption = "View Mode"
        txtRemark.Enabled = False
        txtDateFrom.Enabled = False
        txtDateto.Enabled = False
        txtDate.Enabled = False
        dbcID.Enabled = False
        dbcEmp.Enabled = False
        CmbLeave.Enabled = False
End Sub

Private Sub dbcEmp_Click(Area As Integer)
    dbcID.BoundText = dbcEmp.BoundText
End Sub

Private Sub dbcID_Click(Area As Integer)
    dbcEmp.BoundText = dbcID.BoundText
End Sub

Private Sub Form_Load()
    Me.Left = 3500
    Me.Top = 2500
    
    Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    dbcEmp.Refresh
    dbcID.Refresh
  Dim Cnndatabase As New ADODB.Connection
    Dim rsmain As New ADODB.Recordset
    Dim mserver As String, mNature001 As String, mnTfatset As String, mPassword As String, gBranch As String
    'Dim mRecordSet As New ADODB.Recordset, rsEply As New ADODB.Recordset
    Set Cnndatabase = Nothing
    Cnndatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnndatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        mserver = rsmain.Fields("servername")
        mNature001 = rsmain.Fields("Nature001")
        mnTfatset = rsmain.Fields("nTfatset")
        mPassword = IIf(IsNull(rsmain.Fields("Password")) = True, "", rsmain.Fields("Password"))
        gBranch = rsmain.Fields("Branch")
    End If

    Cnndatabase.Close
'
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + mserver + ";Initial Catalog=" + mNature001
    Dim msql As String
    txtDate.Text = ""
    txtDate.StartDate = Format(Now, "dd-mmm-yyyy")
    txtDate.Text = Format(txtDate.StartDate, "dd-mmm-yyyy")
    txtDateto.Text = ""
    txtDateto.StartDate = Format(Now, "dd-mmm-yyyy")
    txtDateto.Text = Format(txtDateto.StartDate, "dd-mmm-yyyy")
    
    txtDateFrom.Text = ""
    txtDateFrom.StartDate = Format(Now, "dd-mmm-yyyy")
    txtDateFrom.Text = Format(txtDateFrom.StartDate, "dd-mmm-yyyy")
    
    mDate = Format(txtDate.Text, "dd-mmm-yyyy")
    msql = "Select Empid,Name, Branch,Employee.Empid as  EmpCompID "
    msql = msql & " from Employee Where Left(Authorise,1)='A' And DOJ <= '" + MMddYY(CDate(mDate)) + "' And Status = 'W'"
    msql = msql & " order by Empid;"
    
    datEmp.ConnectionString = mconnstr
    datEmp.RecordSource = msql
    datEmp.Refresh
    Set datEmp.Recordset.ActiveConnection = Nothing
    rsEply.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If datEmp.Recordset.RecordCount > 0 Then
       Do While Not datEmp.Recordset.EOF
          If datEmp.Recordset!Branch <> Xmain.gsCurBranch Then
             If rsEply.RecordCount > 0 Then
                rsEply.MoveFirst
                rsEply.Find "EmpId = '" & datEmp.Recordset!Empid & "'"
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
    
    
    msql = "Select * From Leave Order By Leave "
     
    
   'CmbLeave.ConnectionString = Xmain.gsDbDbf.ConnectionString
    'CmbLeave.RecordSource = msql
    'CmbLeave.Refresh
    'Set CmbLeave.Recordset.ActiveConnection = Nothing
    rsEply.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If rsEply.RecordCount > 0 Then
        Do While rsEply.EOF <> True
            CmbLeave.AddItem rsEply.Fields("Leave")
            rsEply.MoveNext
        Loop
    End If
    If rsEply.State = adStateOpen Then rsEply.Close
    lblMode.Caption = "Add Mode"
    lblMode.Visible = True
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
    Dim mRow As Integer, mcol As Integer
    mRow = GridData.RowSel
    mcol = GridData.ColSel
    GridData.Col = mcol
    GridData.Row = mRow
    If GridData.CellBackColor = vbWhite Then
       Dim i As Integer
       For i = 0 To GridData.Cols - 1
            GridData.Row = mRow
            GridData.Col = i
            GridData.CellBackColor = vbGreen
       Next
    Else
       For i = 0 To GridData.Cols - 1
            GridData.Row = mRow
            GridData.Col = i
            GridData.CellBackColor = vbWhite
       Next
    End If
End Sub
