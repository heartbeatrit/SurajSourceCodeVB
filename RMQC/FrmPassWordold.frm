VERSION 5.00
Object = "{9B3511F7-7F9B-44C4-B34A-3A04E018851B}#1.0#0"; "XButtons69.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.ocx"
Begin VB.Form FrmPassWordOLD 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   ClientHeight    =   3750
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7995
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
   Picture         =   "FrmPassWord.frx":0000
   ScaleHeight     =   3750
   ScaleWidth      =   7995
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameBranch 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "FrameBranch"
      Height          =   3495
      Left            =   3600
      TabIndex        =   9
      Top             =   120
      Visible         =   0   'False
      Width           =   4095
      Begin MSComctlLib.TreeView tvwBranch 
         Height          =   2895
         Left            =   0
         TabIndex        =   2
         Top             =   0
         Width           =   4095
         _ExtentX        =   7223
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
               Picture         =   "FrmPassWord.frx":FCEA
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmPassWord.frx":1013C
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin XButtons69.XButton69 cmdCancel 
         Height          =   495
         Left            =   2760
         TabIndex        =   11
         Top             =   3000
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Discard"
         Picture         =   "FrmPassWord.frx":1058E
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   657126
      End
      Begin XButtons69.XButton69 cmdSelect 
         Height          =   495
         Left            =   1440
         TabIndex        =   10
         Top             =   3000
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "FrmPassWord.frx":109E0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   657126
      End
   End
   Begin VB.Frame FramePassWord 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   3495
      Left            =   3720
      TabIndex        =   3
      Top             =   120
      Width           =   4095
      Begin VB.TextBox txtUser 
         Appearance      =   0  'Flat
         BackColor       =   &H80000002&
         Height          =   375
         Left            =   2280
         TabIndex        =   0
         Top             =   1560
         Width           =   1695
      End
      Begin VB.TextBox txtPwd 
         Appearance      =   0  'Flat
         BackColor       =   &H80000002&
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   2280
         PasswordChar    =   "+"
         TabIndex        =   1
         Top             =   2160
         Width           =   1695
      End
      Begin XButtons69.XButton69 CmdDiscard 
         Height          =   495
         Left            =   2640
         TabIndex        =   13
         Top             =   3000
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Discard"
         Picture         =   "FrmPassWord.frx":10CFA
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3474262
      End
      Begin XButtons69.XButton69 CmdAccept 
         Height          =   495
         Left            =   1320
         TabIndex        =   12
         Top             =   3000
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   873
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "FrmPassWord.frx":1114C
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3474262
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "XXXXX-XXX-XXXXXX"
         Height          =   375
         Left            =   2040
         TabIndex        =   8
         Top             =   0
         Width           =   2175
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Searial No."
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   0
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
         Left            =   2160
         TabIndex        =   6
         Top             =   840
         Width           =   1695
      End
      Begin VB.Image ImageUser 
         Height          =   975
         Left            =   720
         Picture         =   "FrmPassWord.frx":11466
         Stretch         =   -1  'True
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "User Name"
         Height          =   375
         Left            =   720
         TabIndex        =   5
         Top             =   1560
         Width           =   1335
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Password"
         Height          =   375
         Left            =   720
         TabIndex        =   4
         Top             =   2160
         Width           =   1215
      End
   End
   Begin VB.Shape Shape1 
      Height          =   3735
      Left            =   0
      Top             =   0
      Width           =   7935
   End
   Begin VB.Image Image1 
      Height          =   1050
      Left            =   0
      Picture         =   "FrmPassWord.frx":11EE8
      Top             =   2760
      Width           =   3420
   End
   Begin VB.Line Line1 
      X1              =   3420
      X2              =   3420
      Y1              =   -3000
      Y2              =   3840
   End
End
Attribute VB_Name = "FrmPassWordOLD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public xLib As New TfatStdLib
    
Private Sub cmdAccept_Click()
    Dim mpass As String

    mpass = xLib.DeCrypt(FindData(gnTfatsetstr + "TfatPass", "PassWords", "Ids='" + txtUser.Text + "'"))
    If txtPwd.Text <> xLib.DeCrypt(FindData(gnTfatsetstr + "TfatPass", "PassWords", "Ids='" + txtUser.Text + "'")) Then
        MsgBox "Password Is wrong Plz Enter Right Id And Password", vbOKCancel + vbInformation, "Tera Cable"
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
    'FrmGRNAuthorisation.Show
    'FrmQC.Show
    FrmMain.Show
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
            rsBranch.Open "Select Name from " + gnTfatsetstr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mBranch + ")", "") + " order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rsBranch.Open "Select Name from " + gnTfatsetstr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mUserBranch + ")", "") + " order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    Else
        rsBranch.Open "Select Name from " + gnTfatsetstr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mBranch + ")", "") + " order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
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
