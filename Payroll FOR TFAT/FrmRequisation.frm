VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmRequisation 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6255
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9930
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6255
   ScaleWidth      =   9930
   Begin MSComCtl2.DTPicker Docdate 
      Height          =   375
      Left            =   1800
      TabIndex        =   33
      Top             =   720
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   125566977
      CurrentDate     =   43622
   End
   Begin VB.TextBox TxtRemark 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFEEEE&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   1800
      MultiLine       =   -1  'True
      TabIndex        =   30
      Top             =   4560
      Width           =   7815
   End
   Begin VB.TextBox TxtReqBy 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFEEEE&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6480
      TabIndex        =   27
      Top             =   4080
      Width           =   3135
   End
   Begin VB.PictureBox CrystalReport1 
      Height          =   480
      Left            =   -360
      ScaleHeight     =   420
      ScaleWidth      =   1140
      TabIndex        =   31
      Top             =   6480
      Width           =   1200
   End
   Begin VB.TextBox txtNos 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFEEEE&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1800
      TabIndex        =   8
      Top             =   4080
      Width           =   735
   End
   Begin VB.ComboBox CmbPost 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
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
      Index           =   0
      Left            =   1800
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   2760
      Width           =   2895
   End
   Begin VB.ComboBox CmbPlant 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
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
      Left            =   1800
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1320
      Width           =   2895
   End
   Begin VB.ComboBox CmbShift 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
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
      Left            =   1800
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2280
      Width           =   1455
   End
   Begin VB.ComboBox CmbDepartment 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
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
      Left            =   6480
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1320
      Width           =   3135
   End
   Begin VB.ComboBox CmbDivision 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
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
      Left            =   6480
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1800
      Width           =   3135
   End
   Begin VB.ComboBox CmbDyDivision 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0C0FF&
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
      Left            =   6480
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2295
      Width           =   3135
   End
   Begin VB.ComboBox CmbSection 
      BackColor       =   &H00C0C0FF&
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
      Left            =   1800
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1800
      Width           =   2895
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      ScaleHeight     =   465
      ScaleWidth      =   11985
      TabIndex        =   13
      Top             =   5760
      Width           =   12015
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   8715
         TabIndex        =   14
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmRequisation.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   5050262
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   7680
         TabIndex        =   9
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmRequisation.frx":07BE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   5050262
      End
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Index           =   0
         Left            =   6600
         TabIndex        =   35
         Top             =   0
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         Caption         =   "Print"
         Picture         =   "FrmRequisation.frx":0D10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   5050262
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   11985
      TabIndex        =   10
      Top             =   0
      Width           =   12015
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   9390
         TabIndex        =   11
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmRequisation.frx":134A
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   594412
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Requirement Entry"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   12
         Top             =   120
         Width           =   4215
      End
   End
   Begin XButtons.XButton cmdRefresh 
      Height          =   465
      Left            =   8520
      TabIndex        =   7
      ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
      Top             =   2760
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Refresh"
      Picture         =   "FrmRequisation.frx":1B08
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   659368
   End
   Begin VB.Label lblSrl 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8400
      TabIndex        =   34
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Docdate"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   32
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Remarks"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   29
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Require BY"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   2
      Left            =   4920
      TabIndex        =   28
      Top             =   4080
      Width           =   1335
   End
   Begin VB.Label lblApp 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   6480
      TabIndex        =   26
      Top             =   3480
      Width           =   735
   End
   Begin VB.Label LblReq 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   1800
      TabIndex        =   25
      Top             =   3480
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "New Require"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   24
      Top             =   4080
      Width           =   1335
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Appointed"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4920
      TabIndex        =   23
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Req. Workers"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   22
      Top             =   3480
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   10200
      Y1              =   3960
      Y2              =   3960
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   10200
      Y1              =   3360
      Y2              =   3360
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Post"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   21
      Top             =   2760
      Width           =   735
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Plant"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   20
      Top             =   1320
      Width           =   855
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Shift"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   19
      Top             =   2280
      Width           =   855
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Department"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4920
      TabIndex        =   18
      Top             =   1320
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Division"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4920
      TabIndex        =   17
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Section"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   16
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label Label24 
      BackStyle       =   0  'Transparent
      Caption         =   "Dy Division"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4920
      TabIndex        =   15
      Top             =   2280
      Width           =   1215
   End
End
Attribute VB_Name = "FrmRequisation"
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

Private Sub cmdPrint_Click(Index As Integer)
    Dim mrs As New ADODB.Recordset
    mrs.Open "Select * from Requisation Where Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "' And Section = '" + CmbSection.Text + "' And Shift =  '" + CmbShift.Text + "' And Post = '" + CmbPost(0).Text + "' And Docdate ='" + Format(Docdate.Value, "DD-MMM-YYYY") + "' ", Cnndatabase, adOpenDynamic, adLockReadOnly
    If mrs.EOF <> True Then
        Dim i As Integer
        i = 0
        Set Requisation.DataSource = mrs
        Requisation.Show
    Else
        'LblReq.Caption = 0
        MsgBox "Requirement not entered", vbOKOnly + vbInformation
       ' cmdSave.Enabled = False
    End If
    mrs.Close
End Sub

Private Sub cmdRefresh_Click()
    Dim mrs As New ADODB.Recordset
    cmdSave.Enabled = True
    mrs.Open "Select * from Requisation Where Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "' And Section = '" + CmbSection.Text + "' And Shift =  '" + CmbShift.Text + "' And Post = '" + CmbPost(0).Text + "' And Docdate ='" + Format(Docdate.Value, "DD-MMM-YYYY") + "'", Cnndatabase, adOpenDynamic, adLockReadOnly
    If mrs.EOF <> True Then
        Dim i As Integer
        i = 0
        Do While mrs.EOF <> True
            If mrs!Department <> "" Then ComboDataSelect CmbDepartment, mrs!Department
            If mrs!Plant <> "" Then ComboDataSelect CmbPlant, mrs!Plant
            If mrs!Division <> "" Then ComboDataSelect CmbDivision, mrs!Division
            If mrs!Section <> "" Then ComboDataSelect CmbSection, mrs!Section
            If mrs!Post <> "" Then ComboDataSelect CmbPost(0), mrs!Post
            LblReq.Caption = Val(mrs!Noofworkers)
            LblSrl.Caption = mrs!Srl
            txtNos.Text = Val(mrs!Required)
            Docdate.Value = mrs!Docdate
            i = i + 1
            mrs.MoveNext
        Loop
    Else
        LblReq.Caption = 0
        MsgBox "Requirement not entered", vbOKOnly + vbInformation
       ' cmdSave.Enabled = False
    End If
    mrs.Close
    If LblSrl.Caption = "" Then LblSrl.Caption = "0"
    mrs.Open "Select isnull(Count(*),0) as A from Employee Inner Join Addon@E ON Addon@E.CODE = Employee.EMpid Inner JOin Dept ON Dept.code = EMployee.DeptNO Inner Join Shift on Shift.code = Employee.Shift Inner Join POst on Post.Code = EMployee.PostNo Where F007 = '" + CmbPlant.Text + "' And Dept.Name  = '" + CmbDepartment.Text + "' And F002 = '" + CmbDivision.Text + "' And f004 = '" + CmbSection.Text + "' And Shift.Name =  '" + CmbShift.Text + "'", Cnndatabase, adOpenDynamic, adLockReadOnly
    If mrs.EOF <> True Then
        lblApp.Caption = Val(mrs.Fields(0))
    Else
        lblApp.Caption = 0
    End If
    mrs.Close
End Sub

Private Sub cmdSave_Click()
'    If Val(LblReq.Caption) = 0 Then Exit Sub
'    If Val(LblReq.Caption) >= Val(lblApp.Caption) Then Exit Sub
    
'    If Val(txtNos.Text) > Val(lblApp.Caption) Then
'        MsgBox "You can not add more than Appointed", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    If FindValue("Select Plant from Requisation Where Srl ='" + LblSrl.Caption + "' and Docdate ='" + Format(Docdate.Value, "DD-MMM-YYYY") + "' and  Post = '" + CmbPost(0).Text + "' And Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "' And  Section = '" + CmbSection.Text + "' And  Shift =  '" + CmbShift.Text + "' And DyDivision = '" + CmbDyDivision.Text + "'") <> "" Then
        If Val(FindValue("Select pending from Requisation Where Srl ='" + LblSrl.Caption + "' and Docdate ='" + Format(Docdate.Value, "DD-MMM-YYYY") + "' and  Post = '" + CmbPost(0).Text + "' And Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "' And  Section = '" + CmbSection.Text + "' And  Shift =  '" + CmbShift.Text + "' And DyDivision = '" + CmbDyDivision.Text + "'")) <= 0 Then
            MsgBox "Already adjusted,Can't Edit", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
            Dim rsstk As New ADODB.Recordset
            Dim mstr As String
            rsstk.CursorLocation = adUseClient
            Dim rsAtten As New ADODB.Recordset
            Dim MCompid As String
            Dim i As Integer
            Dim mSrl
            'For i = 0 To 3
                If CmbPost(0).Text <> "" Then
                        If LblSrl.Caption = "0" Then
                            LblSrl.Caption = FindValue("Select isnull(Max(Srl),0) From Requisation")
                            LblSrl.Caption = GetSnoIncrease(LblSrl.Caption, 6)
                        End If
                        
                        MCompid = FindValue("Select Plant from Requisation Where Docdate ='" + Format(Docdate.Value, "DD-MMM-YYYY") + "' and  Post = '" + CmbPost(0).Text + "' And Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "' And  Section = '" + CmbSection.Text + "' And  Shift =  '" + CmbShift.Text + "' And DyDivision = '" + CmbDyDivision.Text + "'")
                        
                        If MCompid <> "" Then
                            Cnndatabase.Execute "Delete from Requisation Where Docdate ='" + Format(Docdate.Value, "DD-MMM-YYYY") + "' and  Post = '" + CmbPost(0).Text + "' And  Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "'  And Section = '" + CmbSection.Text + "' And Shift =  '" + CmbShift.Text + "'  And DyDivision = '" + CmbDyDivision.Text + "'"
                        Else
                            LblSrl.Caption = FindValue("Select isnull(Max(Srl),0) From Requisation")
                            LblSrl.Caption = GetSnoIncrease(LblSrl.Caption, 6)
                        End If
                        
                        OpenRsAdd rsAtten, "Requisation"
                        With rsAtten
                            .AddNew
                            NullValueCheck rsAtten
                            !Docdate = Format(Docdate.Value, "DD-MMM-YYYY")
                            !Plant = CmbPlant.Text
                            !Department = CmbDepartment.Text
                            !Division = CmbDivision.Text
                            !DyDivision = CmbDyDivision.Text
                            !Section = CmbSection.Text
                            !Noofworkers = Val(LblReq.Caption)
                            !Shift = CmbShift.Text
                            !Post = CmbPost(0).Text
                            !NosOfEmp = Val(lblApp.Caption)
                            !Required = Val(txtNos.Text)
                            !Remark = TxtRemark.Text
                            !ReqBy = TxtReqBy.Text
                            !Pending = Val(txtNos.Text)
                            !Srl = LblSrl.Caption
                            .Update
                        End With
                        rsAtten.Close
                        
                        'Cnndatabase.Execute "Update Crewsize Set NosofWorkers = NosofWorkers + " & Val(txtNos.Text) & " Where Post = '" + CmbPost(0).Text + "' And Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "' And  Section = '" + CmbSection.Text + "' And  Shift =  '" + CmbShift.Text + "' And DyDivision = '" + CmbDyDivision.Text + "'"
                        
                End If
            'Next
        'Unload Me
        MsgBox "Succesfully saved", vbOKOnly + vbInformation
        ComboDataSelect CmbPlant, ""
        ComboDataSelect CmbDepartment, ""
        ComboDataSelect CmbShift, ""
        ComboDataSelect CmbDivision, ""
        ComboDataSelect CmbDyDivision, ""
        ComboDataSelect CmbSection, ""
       
        Cnndatabase.Close
        Form_Load
        LblSrl.Caption = "0"
        txtNos.Text = ""
    
'    Dim strReportName As String
'    Dim intReportDestination As Integer
'    strReportName = "{Post = '" + CmbPost(0).Text + "' And Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "' And  Section = '" + CmbSection.Text + "' And  Shift =  '" + CmbShift.Text + "' And DyDivision = '" + CmbDyDivision.Text + "'}"
'    intReportDestination = crptToWindow
'    With CrystalReport1
'        .ReportFileName = App.Path & "\Crewsize.rpt"
'        .Destination = crptToWindow
'        .PrintFileType = crptCrystal
'        .SelectionFormula = strReportName
'        .Action = 1
'    End With
End Sub

Private Sub Form_Load()
    Set Cnndatabase = Nothing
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
        'mTargetpass@Erd = rsmain.Fields("TargetPass@Erd")
       ' mPassword = rsmain.Fields("Password")
        'mTargetUser = rsmain.Fields("TargetUser")
        gBranch = rsmain.Fields("Branch")
    End If
    
    Cnndatabase.Close
    Docdate.Value = Now
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + mserver + ";Initial Catalog=" + mNature001
    Cnndatabase.CommandTimeout = 0
    Cnndatabase.ConnectionString = mconnstr
    Cnndatabase.Open
    Dim rsFind As New ADODB.Recordset
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F007' order by DFT", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        CmbPlant.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbPlant.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F002' order by DFT", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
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
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F003' order by DFT", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        CmbDyDivision.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbDyDivision.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With

    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F004' order by DFT", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        CmbSection.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbSection.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Name From Dept Order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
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
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Name From Shift Order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        CmbShift.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbShift.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation'") = "" Then
        Cnndatabase.Execute "Create Table Requisation (Post varchar(100),Plant Varchar(254),Shift varchar(10),Department varchar(254), Division varchar(254),DyDivision varchar(254),Section varchar(254),Noofworkers Int,NosofEmp Money,Required Money ,Remark Varchar(254),ReqBy Varchar(100))"
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation' And Column_Name='Pending'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Requisation Add Pending Money"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation' And Column_Name='Srl'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Requisation Add Srl varchar(100)"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Requisation' And Column_Name='Docdate'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Requisation Add Docdate Datetime"
    End If
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Name From Post Order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        CmbPost(0).Clear
        'CmbPost(1).Clear
        'CmbPost(2).Clear
        'CmbPost(3).Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbPost(0).AddItem .Fields(0)
                'CmbPost(1).AddItem .Fields(0)
                'CmbPost(2).AddItem .Fields(0)
                'CmbPost(3).AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
   

End Sub
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
End Function
Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), CnndatabaseTarget, adOpenStatic, adLockReadOnly, adCmdText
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
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    Rs.Close
End Function

Public Function ComboDataSelect(mCombo As ComboBox, mstr As String)
    Dim i As Integer, mFind  As Boolean
    mFind = False
    For i = 0 To mCombo.ListCount - 1
        mCombo.ListIndex = i
        If mCombo.Text = mstr Then
            mFind = True
            Exit For
        End If
    Next
    If mFind = False Then mCombo.ListIndex = -1
End Function

Public Function GetSnoIncrease(mSno As String, mLength As Integer, Optional mtable As String = "", Optional mField As String = "", Optional mCond As String = "", Optional mSkipLengthFill As Boolean = False)
    If mtable = "" Then
        mSno = CStr(Val(mSno) + 1)
    Else
        mSno = CStr(Val(FindData(mtable, "IsNull(Max(Cast(" + mField + " as int)),0)", mCond)) + 1)
    End If
    If Len(mSno) < mLength And mSkipLengthFill = False Then
        mSno = Replace(Space(mLength - Len(mSno)), " ", "0") + mSno
    End If
    GetSnoIncrease = mSno
End Function
Public Function FindData(mtable As String, mField As String, Optional mCond As String = "", Optional mdatatype As String = "T", Optional mSqlStr As String = "", Optional mTSGeneral As Boolean = False)
    On Error GoTo mError
    If mdatatype = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mtable = "TSGeneral.Dbo." + mtable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(mSqlStr <> "", mSqlStr, "Select " + mField + " From " + mtable + IIf(mCond <> "", " Where " + mCond, "")), Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

