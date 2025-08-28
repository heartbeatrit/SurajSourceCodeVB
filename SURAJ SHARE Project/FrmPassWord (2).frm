VERSION 5.00
Object = "{9B3511F7-7F9B-44C4-B34A-3A04E018851B}#1.0#0"; "XButtons69.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmPassWord 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3960
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9105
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
   ScaleHeight     =   3960
   ScaleWidth      =   9105
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   240
      Picture         =   "FrmPassWord.frx":0000
      ScaleHeight     =   1185
      ScaleWidth      =   3405
      TabIndex        =   16
      Top             =   240
      Width           =   3435
   End
   Begin VB.Frame FrameBranch 
      BackColor       =   &H00FFFFFF&
      Height          =   3855
      Left            =   4080
      TabIndex        =   10
      Top             =   0
      Visible         =   0   'False
      Width           =   4935
      Begin MSComctlLib.TreeView tvwBranch 
         Height          =   2895
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   4695
         _ExtentX        =   8281
         _ExtentY        =   5106
         _Version        =   393217
         Indentation     =   404
         LabelEdit       =   1
         Style           =   5
         HotTracking     =   -1  'True
         ImageList       =   "ImageList"
         BorderStyle     =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSComctlLib.ImageList ImageList 
         Left            =   4320
         Top             =   720
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   32
         ImageHeight     =   32
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   2
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmPassWord.frx":7359
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmPassWord.frx":77AB
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin XButtons69.XButton69 cmdCancel 
         Height          =   495
         Left            =   3240
         TabIndex        =   11
         Top             =   3240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Discard"
         Picture         =   "FrmPassWord.frx":7BFD
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   591496
      End
      Begin XButtons69.XButton69 cmdSelect 
         Height          =   495
         Left            =   1920
         TabIndex        =   12
         Top             =   3240
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "FrmPassWord.frx":804F
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   591496
      End
   End
   Begin VB.Frame FramePassWord 
      BackColor       =   &H00FFFFFF&
      Height          =   3855
      Left            =   4080
      TabIndex        =   4
      Top             =   0
      Width           =   4935
      Begin VB.TextBox txtUser 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   2280
         TabIndex        =   0
         Top             =   2160
         Width           =   1935
      End
      Begin VB.TextBox txtPwd 
         Appearance      =   0  'Flat
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   2280
         PasswordChar    =   "+"
         TabIndex        =   1
         Top             =   2640
         Width           =   1935
      End
      Begin XButtons69.XButton69 CmdDiscard 
         Height          =   495
         Left            =   3360
         TabIndex        =   14
         Top             =   3240
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Discard"
         Picture         =   "FrmPassWord.frx":8369
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   198378
      End
      Begin XButtons69.XButton69 CmdAccept 
         Height          =   495
         Left            =   2040
         TabIndex        =   13
         Top             =   3240
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "FrmPassWord.frx":87BB
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   198378
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Register to : POPULAR WHEELERS (INDIA) PVT. LTD."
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
         Left            =   120
         TabIndex        =   15
         Top             =   720
         Width           =   5055
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "XXXXX-XXX-XXXXXX"
         Height          =   375
         Left            =   2160
         TabIndex        =   9
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Searial No."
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
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   1815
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
         Left            =   1800
         TabIndex        =   7
         Top             =   1560
         Width           =   1335
      End
      Begin VB.Image ImageUser 
         Height          =   975
         Left            =   720
         Picture         =   "FrmPassWord.frx":8AD5
         Stretch         =   -1  'True
         Top             =   1200
         Width           =   975
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "User Name"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   840
         TabIndex        =   6
         Top             =   2160
         Width           =   1335
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Password"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   840
         TabIndex        =   5
         Top             =   2640
         Width           =   1215
      End
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   120
      Picture         =   "FrmPassWord.frx":9557
      Stretch         =   -1  'True
      Top             =   6360
      Visible         =   0   'False
      Width           =   1335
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
      Visible         =   0   'False
      Width           =   4335
   End
   Begin VB.Line Line1 
      X1              =   3960
      X2              =   3960
      Y1              =   0
      Y2              =   5520
   End
End
Attribute VB_Name = "FrmPassWord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public xlib As New TfatStdLib
    
Private Sub cmdaccept_Click()
    If FindData(gDataBaseGenStr + "TfatPass", "Ids", "Ids='" + TxtUser.Text + "'") = "" Then Exit Sub
    If txtPwd.Text <> xlib.DeCrypt(FindData(gDataBaseGenStr + "TfatPass", "PassWords", "Ids='" + TxtUser.Text + "'")) Then
        Exit Sub
    End If
    gUser = FindData(gDataBaseGenStr + "TfatPass", "Ids", "Ids='" + TxtUser.Text + "'")
    FramePassWord.Visible = False
    FrameBranch.Visible = True
    BranchCollect
End Sub

Private Sub cmdCancel_Click()
    Me.Tag = ""
    Me.Hide
    Unload Me
End Sub

Private Sub cmddiscard_Click()
    Me.Tag = ""
    Me.Hide
    Unload Me
End Sub

Private Sub cmdSelect_Click()
    If gBranch = "" Or gBranchName = "" Then
        gBranch = FindData(gDataBaseGenStr + "TfatBranch", "Code", "Name='" + tvwBranch.SelectedItem.Text + "'")
        'gBranch = FindData(gDataBaseGenStr + "TfatBranch", "Code", "Code='HO0000' And CompCode='004'")
        gBranchName = tvwBranch.SelectedItem.Text
    End If
    
    If gBranch = "" Then Exit Sub
   ' FrmMain.Caption = FrmMain.Caption + gBranchName
    'FrmMain.StatusBar.Panels(1).Text = gBranch
    Me.Tag = "S"
    Me.Hide
    If gSubType = "AAA" Then
        'FrmChassisUpdate.Show
        FrmOpening.Show
        'FrmLedgerReport.Show
    Else
        frmGatePass.Show
    End If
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
            OpenRsView rsUser, gDataBaseGenStr + "TfatBranch", "CharIndex('" + gUser + "',Users)<>0 And Code = 'HO0000' And CompCode = '004'", "Code"
        Else
            OpenRsView rsUser, gDataBaseGenStr + "TfatUseropt", "IDs='" + gUser + "'", "Distinct Branch"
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
            rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mBranch + ")", "") + " order by Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mUserBranch + ")", "") + " order by Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    Else
        rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mBranch + ")", "") + " order by Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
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
        gBranch = FindData(gDataBaseGenStr + "TfatBranch", "Code", "Name='" + mBranch + "'")
        gBranchName = mBranch
    End If
End Sub

Private Sub txtPwd_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtUser_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub
