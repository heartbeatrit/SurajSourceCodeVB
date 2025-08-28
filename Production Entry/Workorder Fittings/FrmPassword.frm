VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmPassWord 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   3285
   ClientLeft      =   120
   ClientTop       =   120
   ClientWidth     =   6795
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
   LockControls    =   -1  'True
   ScaleHeight     =   3285
   ScaleWidth      =   6795
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   735
      Left            =   3720
      Picture         =   "FrmPassword.frx":0000
      ScaleHeight     =   705
      ScaleWidth      =   705
      TabIndex        =   9
      Top             =   360
      Width           =   735
   End
   Begin VB.TextBox txtPwd 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Height          =   375
      IMEMode         =   3  'DISABLE
      Left            =   5040
      PasswordChar    =   "+"
      TabIndex        =   2
      Top             =   1920
      Width           =   1575
   End
   Begin VB.TextBox txtUser 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      Height          =   375
      Left            =   5040
      TabIndex        =   1
      Top             =   1440
      Width           =   1575
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   5520
      TabIndex        =   4
      Top             =   2520
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmPassword.frx":1872
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   984604
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   465
      Left            =   4440
      TabIndex        =   3
      Top             =   2520
      Width           =   1095
      _ExtentX        =   0
      _ExtentY        =   0
      ForeColor       =   0
      Caption         =   "&Log IN"
      Picture         =   "FrmPassword.frx":2030
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   984604
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "SURAJ LTD."
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   11
      Top             =   2760
      Width           =   1815
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Registered To :"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   2400
      Width           =   1815
   End
   Begin VB.Image Image2 
      Height          =   1110
      Left            =   0
      Picture         =   "FrmPassword.frx":25AA
      Top             =   120
      Width           =   3360
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "&Password :"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3720
      TabIndex        =   8
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "&User ID :"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3720
      TabIndex        =   7
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Product Searial No."
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   1920
      Width           =   1815
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "SPL076"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2040
      TabIndex        =   5
      Top             =   1920
      Width           =   1095
   End
   Begin VB.Line Line1 
      X1              =   3360
      X2              =   3360
      Y1              =   0
      Y2              =   3600
   End
   Begin VB.Image Image1 
      Height          =   975
      Left            =   120
      Stretch         =   -1  'True
      Top             =   6360
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label lblheading 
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
      TabIndex        =   0
      Top             =   240
      Visible         =   0   'False
      Width           =   4335
   End
End
Attribute VB_Name = "FrmPassWord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public xlib As New TfatStdLib
Public gUser As String
    
Private Sub cmdaccept_Click()
    If FindValue("Select Ids from " + gDataBaseGenStr + "TfatPass Where Ids='" + txtUser.text + "'") = "" Then
        MsgBox "Invalid User Name, Please try again", vbCritical + vbInformation, "Tfat ERP"
        Exit Sub
    End If
    
    'txtPwd.text = xlib.DeCrypt("780880980941701881021951980641701871380871380811801790980001080380801201880511601280901511080380880380601880731980890011431401741601561780371880911280")
    
    If txtPwd.text <> xlib.DeCrypt(FindValue("Select Passwords from " + gDataBaseGenStr + "TfatPass Where Ids='" + txtUser.text + "'")) Then
        MsgBox "Invalid Password, Please try again", vbCritical + vbInformation, "Tfat ERP"
        Exit Sub
    End If
    gUser = FindValue("Select Ids from " + gDataBaseGenStr + "Tfatpass Where Ids='" + txtUser.text + "'")
    
    Unload FrmPassWord
    frmmain.Enabled = True
    frmmain.Show
    'FrameBranch.Visible = True
    'BranchCollect
    
'If UCase(gUser) <> "SUPER" Then
'    If UCase(gUser) = UCase(FindValue("Select ids from " + gDataBaseGenStr + "TfatUserAudit Where Branch = 'HO' And Type in (Select Code From " + mDataBase + ".dbo.Doctypes where Subtype ='IC') And Ids ='" + gUser + "'")) Then
'        FrmGRNAuthorisation.Show
'        FrmGRNAuthorisation.mUserid = gUser
'        FrmDocumentManagement.Show
'    Else
'        MsgBox "You have no rights of GRN authorisation"
'        Unload Me
'    End If
'Else:
'        FrmGRNAuthorisation.Show
'        FrmGRNAuthorisation.mUserid = gUser
'        FrmDocumentManagement.Show
'End If
    'for gate pass
    
   If UCase(gUser) <> "SUPER" Then
        If UCase(FindValue("Select xcess from " + gDataBaseGenStr + "TfatUserOpt Where Branch = 'HO' And xcess ='Y' And ids = '" + gUser + "' And Descr = '%Type%IAD'")) = "Y" Then
            FrmGatePass.Show
            FrmGatePass.mUserID = gUser
            'FrmDocumentManagement.Show
        Else
            MsgBox "You have no rights of Gate pass entry"
            Unload Me
        End If
    Else
           FrmGatePass.Show
           FrmGatePass.mUserID = gUser
    End If

'Document status management
'    If UCase(gUser) <> "SUPER" Then
'         FrmDocumentManagement.Show
'    Else
'         FrmDocumentManagement.Show
'    End If
'FrmDocumentManagement.Show
'FrmPayslip.Show
End Sub

Private Sub cmdcancel_Click()
    Me.Tag = ""
    Me.Hide
    Unload Me
    Unload frmmain
End Sub

Private Sub cmddiscard_Click()
    Me.Tag = ""
    Me.Hide
    Unload Me
End Sub

Private Sub cmdSelect_Click()
    If gBranch = "" Or gBranchName = "" Then
        'gBranch = FindData(gDataBaseGenStr + "TfatBranch", "Code", "Name='" + tvwBranch.SelectedItem.Text + "'")
        'gBranch = FindData(gDataBaseGenStr + "TfatBranch", "Code", "Code='HO0000' And CompCode='004'")
        gBranchName = tvwBranch.SelectedItem.text
    End If
    
    If gBranch = "" Then Exit Sub
   ' FrmMain.Caption = FrmMain.Caption + gBranchName
    'FrmMain.StatusBar.Panels(1).Text = gBranch
    Me.Tag = "S"
    frmmain.Show
    Me.Hide
    
End Sub

Private Sub Form_Load()
    'cmdSelect.cap , "Select"
    'cmdCancel.ImageSetup "Cancel", "Cancel"
    'cmdaccept.ImageSetup "Select", "Accept"
    ''cmddiscard.ImageSetup "Cancel", "Discard"
    'cmdDefineNew.ImageSetup "Add", "Define New"
    'lblheading.Caption = "T.fat " + gSoftwareHeading
    frmmain.Enabled = False
    gBranch = "HO"
End Sub
    
Private Sub BranchCollect()
    Dim mUserBranch As String
    
    If UCase(gUser) <> "SUPER" Then
        Dim rsUser As New ADODB.Recordset
        'If Trim(Dir(App.Path + "\TfatVisual.Inf")) <> "" Then
            OpenRsView rsUser, gDataBaseGenStr + "TfatBranch", "CharIndex('" + gUser + "',Users)<>0 And Code = 'HO0000' And CompCode = '004'", "Code"
        'Else
        '    OpenRsView rsUser, gDataBaseGenStr + "TfatUseropt", "IDs='" + gUser + "'", "Distinct Branch"
        'End If
        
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
    
    'mBranch = ReadFile(App.Path + "\NatureActive.Inf")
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
    Set Rootitem = tvwBranch.Nodes.Add(, , "root" + Trim(Str(mRoot)), "Bussiness Location", 3)
    If InStr(mBranch, "#") <> 0 Then mBranch = Mid(mBranch, 2)
    Dim rsBranch As New ADODB.Recordset
    rsBranch.CursorLocation = adUseClient
    If UCase(gUser) <> "SUPER" Then
        If InStr(UCase(mUserBranch), "ALL") <> 0 Then
            rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mBranch + ")", "") + " order by Name", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mUserBranch + ")", "") + " order by Name", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        End If
    Else
        rsBranch.Open "Select Name from " + gDataBaseGenStr + "TfatBranch " + IIf(mBranch <> "", " Where Code in (" + mBranch + ")", "") + " order by Name", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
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
    mBranch = tvwBranch.SelectedItem.text
    If mBranch <> "" Then
        'gBranch = FindData(gDataBaseGenStr + "TfatBranch", "Code", "Name='" + mBranch + "'")
        gBranchName = mBranch
    End If
End Sub

Private Sub txtPwd_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub

Private Sub txtUser_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then SendKeys "{Tab}"
End Sub
Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal msqlstr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(msqlstr) <> "", msqlstr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
End Function

