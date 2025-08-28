VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmPassWordOLD1 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5415
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9975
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
   ScaleHeight     =   5415
   ScaleWidth      =   9975
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      Caption         =   "FrameBranch"
      ForeColor       =   &H80000008&
      Height          =   5175
      Left            =   4320
      TabIndex        =   16
      Top             =   120
      Visible         =   0   'False
      Width           =   5415
      Begin ReportCenter.xpcmdbutton cmdCompAccept 
         Height          =   735
         Left            =   2040
         TabIndex        =   17
         Top             =   4320
         Width           =   1695
         _extentx        =   2990
         _extenty        =   1296
         font            =   "FrmPassWordOld1.frx":0000
      End
      Begin MSComctlLib.TreeView TreeViewCompany 
         Height          =   3975
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   5295
         _ExtentX        =   9340
         _ExtentY        =   7011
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
      Begin MSComctlLib.ImageList ImageList1 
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
               Picture         =   "FrmPassWordOld1.frx":0028
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmPassWordOld1.frx":047A
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin ReportCenter.xpcmdbutton CmdCompDiscard 
         Height          =   735
         Left            =   3840
         TabIndex        =   19
         Top             =   4320
         Width           =   1575
         _extentx        =   2778
         _extenty        =   1296
         font            =   "FrmPassWordOld1.frx":08CC
      End
      Begin ReportCenter.xpcmdbutton CompNew 
         Height          =   735
         Left            =   120
         TabIndex        =   20
         Top             =   4320
         Width           =   1575
         _extentx        =   2778
         _extenty        =   1296
         font            =   "FrmPassWordOld1.frx":08F4
      End
   End
   Begin VB.Frame FrameBranch 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "FrameBranch"
      Height          =   5175
      Left            =   4440
      TabIndex        =   14
      Top             =   120
      Visible         =   0   'False
      Width           =   5295
      Begin ReportCenter.xpcmdbutton cmdSelect 
         Height          =   735
         Left            =   1680
         TabIndex        =   6
         Top             =   4440
         Width           =   1815
         _extentx        =   3201
         _extenty        =   1296
         font            =   "FrmPassWordOld1.frx":091C
      End
      Begin MSComctlLib.TreeView tvwBranch 
         Height          =   3975
         Left            =   360
         TabIndex        =   5
         Top             =   240
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   7011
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
               Picture         =   "FrmPassWordOld1.frx":0944
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "FrmPassWordOld1.frx":0D96
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin ReportCenter.xpcmdbutton cmdCancel 
         Height          =   735
         Left            =   3600
         TabIndex        =   7
         Top             =   4440
         Width           =   1695
         _extentx        =   2990
         _extenty        =   1296
         font            =   "FrmPassWordOld1.frx":11E8
      End
      Begin ReportCenter.xpcmdbutton cmdDefineNew 
         Height          =   735
         Left            =   0
         TabIndex        =   15
         Top             =   4440
         Width           =   1455
         _extentx        =   2566
         _extenty        =   1296
         font            =   "FrmPassWordOld1.frx":1210
      End
   End
   Begin VB.Frame FramePassWord 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   5175
      Left            =   4920
      TabIndex        =   8
      Top             =   120
      Width           =   4935
      Begin VB.TextBox txtUser 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   2040
         TabIndex        =   0
         Top             =   3000
         Width           =   1935
      End
      Begin VB.TextBox txtPwd 
         Appearance      =   0  'Flat
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   2040
         PasswordChar    =   "+"
         TabIndex        =   1
         Top             =   3600
         Width           =   1935
      End
      Begin ReportCenter.xpcmdbutton cmdAccept 
         Height          =   735
         Left            =   720
         TabIndex        =   3
         Top             =   4320
         Width           =   1575
         _extentx        =   2778
         _extenty        =   1296
         font            =   "FrmPassWordOld1.frx":1238
      End
      Begin ReportCenter.xpcmdbutton cmdDiscard 
         Height          =   735
         Left            =   2400
         TabIndex        =   4
         Top             =   4320
         Width           =   1575
         _extentx        =   2778
         _extenty        =   1296
         font            =   "FrmPassWordOld1.frx":1260
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "XXXXX-XXX-XXXXXX"
         Height          =   375
         Left            =   2400
         TabIndex        =   13
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Searial No."
         Height          =   375
         Left            =   600
         TabIndex        =   12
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
         Left            =   2280
         TabIndex        =   11
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Image ImageUser 
         Height          =   975
         Left            =   1200
         Picture         =   "FrmPassWordOld1.frx":1288
         Stretch         =   -1  'True
         Top             =   960
         Width           =   975
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "User Name"
         Height          =   375
         Left            =   600
         TabIndex        =   10
         Top             =   3000
         Width           =   1335
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Password"
         Height          =   375
         Left            =   600
         TabIndex        =   9
         Top             =   3600
         Width           =   1215
      End
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   3135
      Left            =   2640
      Picture         =   "FrmPassWordOld1.frx":1D0A
      Stretch         =   -1  'True
      Top             =   840
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lblheading 
      BackStyle       =   0  'Transparent
      Caption         =   "T.fat Report Centre"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   360
      TabIndex        =   2
      Top             =   240
      Width           =   4335
   End
   Begin VB.Line Line1 
      X1              =   4200
      X2              =   4200
      Y1              =   0
      Y2              =   5520
   End
End
Attribute VB_Name = "FrmPassWordOLD1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mUserComp As String
Private Sub cmdAccept_Click()
    If FindData(gDataBaseGenStr + "TfatPass", "Ids", "Ids='" + txtUser.Text + "'") = "" Then Exit Sub
    If txtPwd.Text <> xLib.DeCrypt(FindData(gDataBaseGenStr + "TfatPass", "PassWords", "Ids='" + txtUser.Text + "'")) Then
        Exit Sub
    End If
    FrmPassWord.gUser = FindData(gDataBaseGenStr + "TfatPass", "Ids", "Ids='" + txtUser.Text + "'")
    FramePassWord.Visible = False
    'Changes By Ritesh for Popular on 03-Apr-2013
    Frame1.Visible = True
    CompCollect
End Sub

Private Sub cmdCancel_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub cmdCompAccept_Click()
    Frame1.Visible = False
    FrameBranch.Visible = True
    BranchCollect
End Sub

Private Sub CmdCompDiscard_Click()
        Me.Tag = ""
    Me.Hide

End Sub

Private Sub cmdDiscard_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub cmdSelect_Click()
    If gBranch = "" Or gBranchName = "" Then
        gBranch = FindData(gDataBaseGenStr + "TfatBranch", "Code", "Name='" + tvwBranch.SelectedItem.Text + "'")
        gBranchName = tvwBranch.SelectedItem.Text
    End If
    
    If gBranch = "" Then Exit Sub
    'FrmMain.Caption = FrmMain.Caption + gBranchName
    FrmMain.Caption = "Report Desktop " + gBranchName
    FrmMain.StatusBar1.Panels(1).Text = gBranch
    'FrmPassWord.Show
    Me.Tag = "S"
    Me.Hide
End Sub

Private Sub Form_Load()
    FormSetup Me, False
    cmdSelect.ImageSetup "Select", "Select"
    cmdCancel.ImageSetup "Cancel", "Cancel"
    cmdAccept.ImageSetup "Select", "Accept"
    cmdDiscard.ImageSetup "Cancel", "Discard"
    cmdDefineNew.ImageSetup "Add", "Define New"
    cmdDefineNew.Visible = False
    CompNew.Visible = False
    cmdCompAccept.ImageSetup "Select", "Accept"
    CmdCompDiscard.ImageSetup "Cancel", "Discard"
    'lblHeading.Caption = "T.fat " + gSoftwareHeading
    FrmMain.Caption = "Tfat - Report Centre"
    lblheading.Caption = "Tfat-Report Desktop"
    gBranch = ""
End Sub
    
Private Sub BranchCollect()
    Dim mUserBranch As String
    If UCase(FrmPassWord.gUser) = "SUPER" Then mUserComp = FindValue("Select Code From " + gDataBaseGenStr + "TfatComp Where name = '" + TreeViewCompany.SelectedItem.Text + "'")
    If UCase(FrmPassWord.gUser) <> "SUPER" Then
        Dim rsUser As New ADODB.Recordset
        If Trim(Dir(App.Path + "\TfatVisual.Inf")) <> "" Then
            OpenRsView rsUser, gDataBaseGenStr + "TfatBranch", "CharIndex('" + FrmPassWord.gUser + "',Users)<>0 And CompCode in  (" + mUserComp + ") ", "Code"
            'OpenRsView rsUser, gDataBaseGenStr + "TfatBranch", "CharIndex('" + FrmPassword.GUser + "',Users)<>0 And CompCode in  ('001') ", "Code"
        Else
            OpenRsView rsUser, gDataBaseGenStr + "TfatUseropt", "IDs='" + FrmPassWord.gUser + "'", "Distinct Branch"
        End If
        
        If rsUser.EOF = False Then
            rsUser.MoveFirst
            Do While rsUser.EOF = False
                mUserBranch = mUserBranch + "'" + rsUser!Code + "',"
                rsUser.MoveNext
            Loop
        End If
        rsUser.Close
        If mUserBranch = "" Then
            MsgBox "You have no right's in any branch", vbOKOnly + vbInformation
            Exit Sub
        End If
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
    Set Rootitem = tvwBranch.Nodes.Add(, , "root" + Trim(Str(mRoot)), "Location", 1)
    If InStr(mBranch, "#") <> 0 Then mBranch = Mid(mBranch, 2)
    Dim rsbranch As New ADODB.Recordset
    rsbranch.CursorLocation = adUseClient
    If UCase(FrmPassWord.gUser) <> "SUPER" Then
        If InStr(UCase(mUserBranch), "ALL") <> 0 Then
            rsbranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch Where CompCode in  (" + mUserComp + ") order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
            'rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch Where CompCode in  ('001') order by Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rsbranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch Where CompCode in  (" + mUserComp + ")  order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
           'rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch Where CompCode in  ('001')   order by Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    Else
        rsbranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch Where CompCode in  (" + mUserComp + ") order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        'rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch Where CompCode in  ('001') order by Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    End If
    If rsbranch.EOF = False Then
        rsbranch.MoveFirst
        mStr = rsbranch.Fields("name")
        With tvwBranch.Nodes
            Do Until rsbranch.EOF
                Set Rootitem = .Add("root" + Trim(Str(mRoot)), tvwChild, , rsbranch.Fields("name"), 2)
                rsbranch.MoveNext
            Loop
        End With
    End If
    rsbranch.Close
    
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

Private Sub txtPWD_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtUser_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub
Private Sub CompCollect()
    If UCase(FrmPassWord.gUser) <> "SUPER" Then
        Dim rsUser As New ADODB.Recordset
        If Trim(Dir(App.Path + "\TfatVisual.Inf")) <> "" Then
            OpenRsView rsUser, gDataBaseGenStr + "TfatComp", "CharIndex('" + FrmPassWord.gUser + "',Users)<>0", "Code"
        Else
            OpenRsView rsUser, gDataBaseGenStr + "TfatUseropt", "IDs='" + FrmPassWord.gUser + "'", "Distinct Branch"
        End If
        
        If rsUser.EOF = False Then
            rsUser.MoveFirst
            Do While rsUser.EOF = False
                mUserComp = mUserComp + "'" + rsUser!Code + "',"
                rsUser.MoveNext
            Loop
        End If
        rsUser.Close
        If mUserComp = "" Then Exit Sub
        mUserComp = Mid(mUserComp, 1, Len(mUserComp) - 1)
    End If
    
    TreeViewCompany.Nodes.Clear
    Dim mCompany As String, Rootitem As Node, mSno As Integer, mRoot As Integer
    Dim mStr As String
    mRoot = 0
    
'    'mBranch = ReadFile(App.Path + "\NatureActive.Inf")
'    Dim mCompArr() As String, i As Integer
'    mCompArr = Split(mCompany, "#")
'    If mCompany <> "" Then
'        mCompany = ""
'        For i = 0 To UBound(mCompArr())
'            If Trim(mCompArr(i)) <> "" Then
'                mCompany = mCompany + "'" + mCompArr(i) + "',"
'            End If
'        Next
'        If mCompany <> "" Then mCompany = Mid(mCompany, 1, Len(mCompany) - 1)
'    End If
'
    mRoot = mRoot + 1
    Set Rootitem = TreeViewCompany.Nodes.Add(, , "root" + Trim(Str(mRoot)), "Company", 1)
    If InStr(mCompany, "#") <> 0 Then mCompany = Mid(mCompany, 2)
    Dim rsComp As New ADODB.Recordset
    rsComp.CursorLocation = adUseClient
    If UCase(FrmPassWord.gUser) <> "SUPER" Then
        If InStr(UCase(mUserComp), "ALL") <> 0 Then
            rsComp.Open "Select Name from " + gDataBaseGenStr + "TfatComp " + IIf(mUserComp <> "", " Where Code in (" + mUserComp + ")", "") + " order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rsComp.Open "Select Name from " + gDataBaseGenStr + "TfatComp " + IIf(mUserComp <> "", " Where Code in (" + mUserComp + ")", "") + " order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    Else
        rsComp.Open "Select Name from " + gDataBaseGenStr + "TfatComp order by Name", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    End If
    If rsComp.EOF = False Then
        rsComp.MoveFirst
        mStr = rsComp.Fields("name")
        With TreeViewCompany.Nodes
            Do Until rsComp.EOF
                   Set Rootitem = .Add("root" + Trim(Str(mRoot)), tvwChild, , rsComp.Fields("name"), 2)
                rsComp.MoveNext
            Loop
        End With
    End If
    rsComp.Close
    Dim i As Integer
    For i = 1 To TreeViewCompany.Nodes.Count
       TreeViewCompany.Nodes.Item(i).Selected = True
    Next
    TreeViewCompany.SetFocus
End Sub

