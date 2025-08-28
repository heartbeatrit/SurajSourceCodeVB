VERSION 5.00
Object = "{9B3511F7-7F9B-44C4-B34A-3A04E018851B}#1.0#0"; "XButtons69.ocx"
Begin VB.Form FrmPassWord 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5490
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9555
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5490
   ScaleWidth      =   9555
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameBranch 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "FrameBranch"
      Height          =   5295
      Left            =   4680
      TabIndex        =   10
      Top             =   120
      Visible         =   0   'False
      Width           =   4815
      Begin VB.PictureBox tvwBranch 
         Appearance      =   0  'Flat
         Height          =   4095
         Left            =   0
         ScaleHeight     =   4065
         ScaleWidth      =   4785
         TabIndex        =   3
         Top             =   240
         Width           =   4815
      End
      Begin VB.PictureBox ImageList 
         BackColor       =   &H80000005&
         Height          =   480
         Left            =   4320
         ScaleHeight     =   420
         ScaleWidth      =   1140
         TabIndex        =   15
         Top             =   720
         Width           =   1200
      End
      Begin XButtons69.XButton69 cmdCancel 
         Height          =   495
         Left            =   3240
         TabIndex        =   12
         Top             =   4560
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Discard"
         Picture         =   "FrmPassWord1.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   263270
      End
      Begin XButtons69.XButton69 cmdSelect 
         Height          =   495
         Left            =   1920
         TabIndex        =   11
         Top             =   4560
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "FrmPassWord1.frx":0452
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   263270
      End
   End
   Begin VB.Frame FramePassWord 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5055
      Left            =   4680
      TabIndex        =   4
      Top             =   240
      Width           =   4575
      Begin VB.TextBox txtUser 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   1560
         TabIndex        =   0
         Top             =   2400
         Width           =   1695
      End
      Begin VB.TextBox txtPwd 
         Appearance      =   0  'Flat
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   1560
         PasswordChar    =   "+"
         TabIndex        =   1
         Top             =   3000
         Width           =   1695
      End
      Begin XButtons69.XButton69 CmdDiscard 
         Height          =   495
         Left            =   1920
         TabIndex        =   14
         Top             =   3960
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Discard"
         Picture         =   "FrmPassWord1.frx":076C
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   197732
      End
      Begin XButtons69.XButton69 CmdAccept 
         Height          =   495
         Left            =   600
         TabIndex        =   13
         Top             =   3960
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "FrmPassWord1.frx":0BBE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   197732
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "XXXXX-XXX-XXXXXX"
         Height          =   375
         Left            =   1800
         TabIndex        =   9
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Searial No."
         Height          =   375
         Left            =   0
         TabIndex        =   8
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "User Authority"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1680
         TabIndex        =   7
         Top             =   1680
         Width           =   1335
      End
      Begin VB.Image ImageUser 
         Height          =   975
         Left            =   600
         Picture         =   "FrmPassWord1.frx":0ED8
         Stretch         =   -1  'True
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "User Name"
         Height          =   375
         Left            =   240
         TabIndex        =   6
         Top             =   2400
         Width           =   1335
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Password"
         Height          =   375
         Left            =   240
         TabIndex        =   5
         Top             =   3000
         Width           =   1215
      End
   End
   Begin VB.Image Image1 
      Height          =   4455
      Left            =   3120
      Picture         =   "FrmPassWord1.frx":195A
      Stretch         =   -1  'True
      Top             =   840
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lblheading 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "T.fat"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   2
      Top             =   240
      Width           =   4335
   End
   Begin VB.Line Line1 
      X1              =   4560
      X2              =   4560
      Y1              =   0
      Y2              =   5520
   End
End
Attribute VB_Name = "FrmPassWord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public xLib As New TfatStdLib
    
Private Sub cmdAccept_Click()
    Dim mpass As String

    'mpass = xLib.DeCrypt(FindData(gnTfatsetstr + "TfatPass", "PassWords", "Ids='" + txtUser.Text + "'"))
    If txtPwd.Text <> xLib.DeCrypt(FindData(gnTfatsetstr + "TfatPass", "PassWords", "Ids='" + txtUser.Text + "'")) Then
   ' If txtPwd.Text <> mpass Then
        'MsgBox "Password Is wrong Plz Enter Right Id And Password", vbOKCancel + vbInformation, "Tera Cable"
        Exit Sub
    End If
    gUser = FindData(gnTfatsetstr + "TfatPass", "Ids", "Ids='" + txtUser.Text + "'")
    FramePassWord.Visible = False
    FrameBranch.Visible = True
    BranchCollect
End Sub

Private Sub cmdCancel_Click()
    Me.Tag = ""
    Me.Hide
    Unload Me
End Sub

Private Sub cmdDiscard_Click()
    Me.Tag = ""
    Me.Hide
    Unload Me
End Sub

Private Sub cmdSelect_Click()
    If gBranch = "" Or gBranchName = "" Then
        gBranch = FindData(gnTfatsetstr + "TfatBranch", "Code", "Name='" + tvwBranch.SelectedItem.Text + "'")
        gBranchName = tvwBranch.SelectedItem.Text
    End If
    
    If gBranch = "" Then Exit Sub
   ' FrmMain.Caption = FrmMain.Caption + gBranchName
    'FrmMain.StatusBar.Panels(1).Text = gBranch
    Me.Tag = "S"
    Me.Hide
    'FrmGatePass.Show
    FrmIndentAuthorise.Show
End Sub

Private Sub Form_Load()
    'cmdSelect.cap , "Select"
    'cmdCancel.ImageSetup "Cancel", "Cancel"
    'cmdaccept.ImageSetup "Select", "Accept"
    ''cmddiscard.ImageSetup "Cancel", "Discard"
    'cmdDefineNew.ImageSetup "Add", "Define New"
    'lblheading.Caption = "T.fat " + gSoftwareHeading
    gBranch = ""
End Sub
    
Private Sub BranchCollect()
    Dim mUserBranch As String
    If UCase(gUser) <> "SUPER" Then
        Dim rsUser As New ADODB.Recordset
        If Trim(Dir(App.Path + "\TfatVisual.Inf")) <> "" Then
            OpenRsView rsUser, gnTfatsetstr + "TfatBranch", "CharIndex('" + gUser + "',Users)<>0", "Code"
        Else
            OpenRsView rsUser, gnTfatsetstr + "TfatBranch", "CharIndex('" + gUser + "',Users)<>0", "Code"
        End If
        
        If rsUser.EOF = False Then
            rsUser.MoveFirst
            Do While rsUser.EOF = False
                mUserBranch = mUserBranch + "'" + rsUser!Code + "',"
                rsUser.MoveNext
            Loop
        End If
        rsUser.Close
        If mUserBranch = "" Then Exit Sub
        mUserBranch = Mid(mUserBranch, 1, Len(mUserBranch) - 1)
    End If
    
    tvwBranch.Nodes.Clear
    Dim mBranch As String, Rootitem As Node, mSno As Integer, mRoot As Integer
    Dim mStr As String
    mRoot = 0
    
    mBranch = ReadFile(App.Path + "\NatureActive.Inf")
    Dim mBranchArr() As String, i As Integer
    mBranchArr = Split(mBranch, "#")
    If mBranch <> "" Then
        mBranch = ""
        For i = 0 To UBound(mBranchArr())
            If Trim(mBranchArr(i)) <> "" Then
                mBranch = mBranch + "'" + mBranchArr(i) + "',"
            End If
        Next
        If mBranch <> "" Then mBranch = Mid(mBranch, 1, Len(mBranch) - 1)
    End If
    
    mRoot = mRoot + 1
    Set Rootitem = tvwBranch.Nodes.Add(, , "root" + Trim(Str(mRoot)), "Business Location", 1)
    If InStr(mBranch, "#") <> 0 Then mBranch = Mid(mBranch, 2)
    Dim rsBranch As New ADODB.Recordset
    rsBranch.CursorLocation = adUseClient
    If UCase(gUser) <> "SUPER" Then
        If InStr(UCase(mUserBranch), "ALL") <> 0 Then
            rsBranch.Open "Select Name from " + gnTfatsetstr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mBranch + ")", "") + " order by Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rsBranch.Open "Select Name from " + gnTfatsetstr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mUserBranch + ")", "") + " order by Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    Else
        rsBranch.Open "Select Name from " + gnTfatsetstr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mBranch + ")", "") + " order by Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    End If
    If rsBranch.EOF = False Then
        rsBranch.MoveFirst
        mStr = rsBranch.Fields("name")
        With tvwBranch.Nodes
            Do Until rsBranch.EOF
                Set Rootitem = .Add("root" + Trim(Str(mRoot)), tvwChild, , rsBranch.Fields("name"), 2)
                rsBranch.MoveNext
            Loop
        End With
    End If
    rsBranch.Close
    
    For i = 1 To tvwBranch.Nodes.Count
        tvwBranch.Nodes.Item(i).Selected = True
    Next
    tvwBranch.SetFocus
End Sub

Private Sub tvwBranch_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub tvwBranch_NodeClick(ByVal Node As MSComctlLib.Node)
    Dim mBranch As String
    mBranch = tvwBranch.SelectedItem.Text
    If mBranch <> "" Then
        gBranch = FindData(gnTfatsetstr + "TfatBranch", "Code", "Name='" + mBranch + "'")
        gBranchName = mBranch
    End If
End Sub

Private Sub txtPWD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtUser_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub
