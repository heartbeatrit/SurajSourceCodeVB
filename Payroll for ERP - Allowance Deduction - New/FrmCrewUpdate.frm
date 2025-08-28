VERSION 5.00
Object = "{143BC727-C2E3-11D3-8405-008048CACFAA}#1.1#0"; "Etched.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmCrewUpdate 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6495
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   6540
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Trebuchet MS"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   6540
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      ScaleHeight     =   465
      ScaleWidth      =   6705
      TabIndex        =   33
      Top             =   6000
      Width           =   6735
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   5415
         TabIndex        =   34
         Top             =   0
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmCrewUpdate.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   266248
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   4320
         TabIndex        =   35
         Top             =   0
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         Caption         =   "&Save"
         Picture         =   "FrmCrewUpdate.frx":07BE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   266248
      End
   End
   Begin VB.TextBox txtNosofWorker 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   3
      Left            =   5880
      TabIndex        =   20
      Top             =   5280
      Width           =   495
   End
   Begin VB.ComboBox CmbPost 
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
      Index           =   3
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   19
      Top             =   5280
      Width           =   2415
   End
   Begin VB.TextBox txtNosofWorker 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   2
      Left            =   5880
      TabIndex        =   18
      Top             =   4800
      Width           =   495
   End
   Begin VB.TextBox txtNosofWorker 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   1
      Left            =   5880
      TabIndex        =   16
      Top             =   4320
      Width           =   495
   End
   Begin VB.ComboBox CmbPost 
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
      Index           =   2
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   17
      Top             =   4800
      Width           =   2415
   End
   Begin VB.ComboBox CmbPost 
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
      Index           =   1
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   4320
      Width           =   2415
   End
   Begin VB.ComboBox CmbPost 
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
      Index           =   0
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   3840
      Width           =   2415
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   -120
      ScaleHeight     =   525
      ScaleWidth      =   6825
      TabIndex        =   22
      Top             =   5
      Width           =   6855
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   6120
         TabIndex        =   24
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmCrewUpdate.frx":0D10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   855974
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Section wise Nos of Worker Require Entry"
         BeginProperty Font 
            Name            =   "Cambria"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   240
         TabIndex        =   23
         Top             =   105
         Width           =   4215
      End
   End
   Begin VB.TextBox txtNosofWorker 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   0
      Left            =   5880
      TabIndex        =   14
      Top             =   3840
      Width           =   495
   End
   Begin VB.ComboBox CmbSection 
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
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   2760
      Width           =   3135
   End
   Begin VB.ComboBox CmbDyDivision 
      Appearance      =   0  'Flat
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
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   7680
      Width           =   3375
   End
   Begin VB.ComboBox CmbDivision 
      Appearance      =   0  'Flat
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
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   2280
      Width           =   3135
   End
   Begin VB.ComboBox CmbDepartment 
      Appearance      =   0  'Flat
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
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1800
      Width           =   3135
   End
   Begin VB.ComboBox CmbShift 
      Appearance      =   0  'Flat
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
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   1320
      Width           =   1935
   End
   Begin VB.ComboBox CmbPlant 
      Appearance      =   0  'Flat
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
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   840
      Width           =   3135
   End
   Begin Etched.EtchedLine EtchedLine1 
      Height          =   30
      Index           =   0
      Left            =   0
      TabIndex        =   21
      Top             =   3360
      Width           =   7665
      _ExtentX        =   13520
      _ExtentY        =   53
   End
   Begin Etched.EtchedLine EtchedLine1 
      Height          =   30
      Index           =   1
      Left            =   0
      TabIndex        =   32
      Top             =   3360
      Width           =   7665
      _ExtentX        =   13520
      _ExtentY        =   53
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Nos of Workers"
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
      Left            =   4200
      TabIndex        =   31
      Top             =   5280
      Width           =   1575
   End
   Begin VB.Label Label14 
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
      Left            =   120
      TabIndex        =   30
      Top             =   5280
      Width           =   1095
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Nos of Workers"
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
      Left            =   4200
      TabIndex        =   29
      Top             =   4800
      Width           =   1575
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Nos of Workers"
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
      Left            =   4200
      TabIndex        =   28
      Top             =   4320
      Width           =   1575
   End
   Begin VB.Label Label11 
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
      Left            =   120
      TabIndex        =   27
      Top             =   4800
      Width           =   1095
   End
   Begin VB.Label Label10 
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
      Left            =   120
      TabIndex        =   26
      Top             =   4320
      Width           =   1095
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
      Left            =   120
      TabIndex        =   25
      Top             =   3840
      Width           =   1095
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Nos of Workers"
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
      Left            =   4200
      TabIndex        =   6
      Top             =   3840
      Width           =   1575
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
      Left            =   120
      TabIndex        =   5
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Dy. Division"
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
      Left            =   120
      TabIndex        =   4
      Top             =   7680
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
      Left            =   120
      TabIndex        =   3
      Top             =   2280
      Width           =   1215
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
      Left            =   120
      TabIndex        =   2
      Top             =   1800
      Width           =   1215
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
      Left            =   120
      TabIndex        =   1
      Top             =   1320
      Width           =   855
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
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   855
   End
End
Attribute VB_Name = "FrmCrewUpdate"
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
Private Sub CmdUpdate_Click()
    
End Sub



Private Sub CmbDepartment_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmbDivision.SetFocus
End Sub

Private Sub CmbDivision_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmbSection.SetFocus
End Sub

Private Sub CmbDyDivision_KeyPress(KeyAscii As Integer)
    'If KeyAscii = 13 Then CmbSection.SetFocus
End Sub

Private Sub CmbPlant_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmbShift.SetFocus
End Sub

Private Sub CmbPost_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index = 0 And KeyAscii = 13 Then
        txtNosofWorker(0).SetFocus
        txtNosofWorker(0).Text = txtNosofWorker(0).SelText
    End If
    If Index = 1 And KeyAscii = 13 Then
        txtNosofWorker(1).SetFocus
        txtNosofWorker(1).Text = txtNosofWorker(1).SelText
    End If
    If Index = 2 And KeyAscii = 13 Then
        txtNosofWorker(2).SetFocus
        txtNosofWorker(2).Text = txtNosofWorker(2).SelText
    End If
    If Index = 3 And KeyAscii = 13 Then
        txtNosofWorker(3).SetFocus
        txtNosofWorker(3).Text = txtNosofWorker(3).SelText
    End If
End Sub

Private Sub CmbSection_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmbPost(0).SetFocus
End Sub

Private Sub CmbSection_Lostfocus()
    Dim mRs As New ADODB.Recordset
    mRs.Open "Select * from CrewSize Where Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "' And Section = '" + CmbSection.Text + "' And Shift =  '" + CmbShift.Text + "'", Cnndatabase, adOpenDynamic, adLockReadOnly
    If mRs.EOF <> True Then
        Dim i As Integer
        i = 0
        Do While mRs.EOF <> True
            If mRs!Department <> "" Then ComboDataSelect CmbDepartment, mRs!Department
            If mRs!Plant <> "" Then ComboDataSelect CmbPlant, mRs!Plant
            If mRs!Division <> "" Then ComboDataSelect CmbDivision, mRs!Division
            'If mRs!DyDivision <> "" Then ComboDataSelect CmbDyDivision, mRs!DyDivision
            If mRs!Section <> "" Then ComboDataSelect CmbSection, mRs!Section
            If mRs!Post <> "" Then ComboDataSelect CmbPost(i), mRs!Post
            txtNosofWorker(i).Text = mRs!Noofworkers
            i = i + 1
            mRs.MoveNext
        Loop
    Else
        txtNosofWorker(0).Text = 0
        txtNosofWorker(1).Text = 0
        txtNosofWorker(2).Text = 0
        txtNosofWorker(3).Text = 0
    End If
    mRs.Close
End Sub

Private Sub CmbShift_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CmbDepartment.SetFocus
End Sub

Private Sub cmdCancel_Click()
    Cnndatabase.Close
    Form_Load
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub cmdSave_Click()
            Dim rsstk As New ADODB.Recordset
            Dim mstr As String
            rsstk.CursorLocation = adUseClient
            Dim rsAtten As New ADODB.Recordset
            Dim MCompid As String
        Dim i As Integer
        For i = 0 To 3
            If Val(txtNosofWorker(i).Text) <> 0 Then
                MCompid = FindValue("Select * from CrewSize Where Post = '" + CmbPost(i).Text + "' And Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "' And  Section = '" + CmbSection.Text + "' And  Shift =  '" + CmbShift.Text + "'")
                If MCompid <> "" Then
                    Xmain.gsDbDbf.Execute "Delete from CrewSize Where Post = '" + CmbPost(i).Text + "' And  Plant = '" + CmbPlant.Text + "' And Department  = '" + CmbDepartment.Text + "' And Division = '" + CmbDivision.Text + "'  And Section = '" + CmbSection.Text + "' And Shift =  '" + CmbShift.Text + "'"
                End If
                        OpenRsAdd rsAtten, "Crewsize"
                        With rsAtten
                            .AddNew
                            NullValueCheck rsAtten
                            !Plant = CmbPlant.Text
                            !Department = CmbDepartment.Text
                            !Division = CmbDivision.Text
                            '!DyDivision = CmbDyDivision.Text
                            !DyDivision = ""
                            !Section = CmbSection.Text
                            !Noofworkers = Val(txtNosofWorker(i).Text)
                            !Shift = CmbShift.Text
                            !Post = CmbPost(i).Text
                            .Update
                        End With
                        rsAtten.Close
            End If
         Next
        'Unload Me
        MsgBox "Succesfully saved", vbOKOnly + vbInformation
        ComboDataSelect CmbPlant, ""
        ComboDataSelect CmbDepartment, ""
        ComboDataSelect CmbShift, ""
        ComboDataSelect CmbDivision, ""
        ComboDataSelect CmbSection, ""
        ComboDataSelect CmbPost(0), "": txtNosofWorker(0).Text = 0
        ComboDataSelect CmbPost(1), "": txtNosofWorker(1).Text = 0
        ComboDataSelect CmbPost(2), "": txtNosofWorker(2).Text = 0
        ComboDataSelect CmbPost(3), "": txtNosofWorker(3).Text = 0
        Cnndatabase.Close
        Form_Load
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
        'mTargetpass@Erd = rsmain.Fields("TargetPass@Erd")
       ' mPassword = rsmain.Fields("Password")
        'mTargetUser = rsmain.Fields("TargetUser")
        gBranch = rsmain.Fields("Branch")
    End If
    
    Cnndatabase.Close
    
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;server=" + mserver + ";Initial Catalog=" + mNature001
    Cnndatabase.CommandTimeout = 0
    Cnndatabase.ConnectionString = mconnstr
    Cnndatabase.Open
    Dim rsFind As New ADODB.Recordset
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F003' order by DFT", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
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
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F007' order by DFT", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbDivision.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    
'    With rsFind
'        .CursorLocation = adUseClient
'        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F003' order by DFT", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
'        If .EOF = False Then
'            .MoveFirst
'            Do While .EOF = False
'                CmbDyDivision.AddItem .Fields(0)
'                .MoveNext
'            Loop
'        End If
'        .Close
'    End With
'
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F004' order by DFT", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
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
        .Open "Select Distinct DEPT From Dept Order by DEPT", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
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
        .Open "Select Distinct Shift From Shift Order by Shift", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbShift.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Crewsize'") = "" Then
        Xmain.gsDbDbf.Execute "Create Table CrewSize (Post varchar(100),Plant Varchar(254),Shift varchar(10),Department varchar(254), Division varchar(254),DyDivision varchar(254),Section varchar(254),Noofworkers Int)"
    End If
    txtNosofWorker(0).Text = 0
    txtNosofWorker(1).Text = 0
    txtNosofWorker(2).Text = 0
    txtNosofWorker(3).Text = 0
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Post From Post Order by Post", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbPost(0).AddItem .Fields(0)
                CmbPost(1).AddItem .Fields(0)
                CmbPost(2).AddItem .Fields(0)
                CmbPost(3).AddItem .Fields(0)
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
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSERial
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
Private Sub txtNosofWorker_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index = 0 And KeyAscii = 13 Then CmbPost(1).SetFocus
    If Index = 1 And KeyAscii = 13 Then CmbPost(2).SetFocus
    If Index = 2 And KeyAscii = 13 Then CmbPost(3).SetFocus
End Sub
