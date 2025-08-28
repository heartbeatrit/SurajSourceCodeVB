VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmRePrint 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4335
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   4995
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4335
   ScaleWidth      =   4995
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbNo 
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
      Left            =   1290
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1545
      Width           =   2000
   End
   Begin VB.ComboBox cmbTableNo 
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
      Left            =   1290
      Sorted          =   -1  'True
      TabIndex        =   2
      Top             =   1155
      Width           =   2000
   End
   Begin VB.OptionButton optKOT 
      BackColor       =   &H00FFFFFF&
      Caption         =   "KOT"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   1290
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   720
      Value           =   -1  'True
      Width           =   1000
   End
   Begin VB.OptionButton optBill 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Bill"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   2295
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   720
      Width           =   1000
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   1320
      TabIndex        =   7
      ToolTipText     =   "Output to Printer"
      Top             =   3000
      Width           =   1755
      _ExtentX        =   3096
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmRePrint.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1705478
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Table No.:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   1
      Left            =   360
      TabIndex        =   6
      Top             =   1185
      Width           =   900
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "No.:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   2
      Left            =   360
      TabIndex        =   5
      Top             =   1590
      Width           =   360
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Print:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Index           =   0
      Left            =   360
      TabIndex        =   4
      Top             =   750
      Width           =   465
   End
End
Attribute VB_Name = "FrmRePrint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mType As String, mPrefix As String, mLocation As String

Private Sub cmbTableNo_Click()
    If optKOT.Value = True Then
        Call FillKOT(cmbNo, , cmbTableNo.Text)
    ElseIf optBill.Value = True Then
        Call FillBills(cmbNo, , cmbTableNo.Text)
    End If
End Sub

Private Sub cmbTableNo_KeyUp(KeyCode As Integer, Shift As Integer)
    Call AutoSel(cmbTableNo, KeyCode)
End Sub

Private Sub cmbTableNo_Validate(Cancel As Boolean)
    Dim Coupon As String
    If CheckTable(cmbTableNo.Text) = False Then
        SendKeys "{Home}+{End}"
        Cancel = True
        Exit Sub
    End If
    '
    mLocation = TableLocation(cmbTableNo.Text)
    '
    If optKOT.Value = True Then
        mType = KOTType(mLocation)
        mPrefix = ""
        Call FillKOT(cmbNo, , cmbTableNo.Text)
    ElseIf optBill.Value = True Then
        mType = BillType(mLocation)
        mPrefix = ""
        Call FillBills(cmbNo, , cmbTableNo.Text)
    End If
End Sub

Private Sub cmdClose_Click()
    Unload FrmRePrint
    Set FrmRePrint = Nothing
End Sub

Private Sub cmdPrint_Click()
    Dim mValidate As Boolean, mSub As String
    '
    If Me.ActiveControl.Name = cmbTableNo.Name Then Call cmbTableNo_Validate(mValidate)     ' If hotkey press directly after inserting table no. this event is not fired.
    If mValidate = True Then Exit Sub
    '
    If cmbNo.ListIndex = -1 Then
        MsgBox "No " & IIf(optKOT.Value, "KOT", "Bill") & " found for Printing.", vbCritical
        Exit Sub
    End If
    '
    mSub = "KT"
    Dim mFile As String
    mFile = xLib.ReadFile(IIf(optKOT.Value, "KotPrint.Inf", "BillPrint.Inf"), 1)
    If optKOT.Value = True Then         '   To print KOT
        If Dir(App.Path + "\" + mFile) <> "" Then
            Shell App.Path + "\" + mFile + " " & gActiveDate & gBranch + "^" + gHWSerial + "^" + gUser + "^" + "gsWorkStation" + "^" + gSQLServer + "^" + mType + "^" + Replace(cmbNo.Text, mType, "") & "^" & GetFormat("KOTFormat", mLocation), vbMinimizedNoFocus
        Else
 '           GetDocPrint mSub + mType & gBranch & Replace(cmbNo.Text, mType, ""), "", "", "KOT", False, , False
            GetDocPrint mSub + mType & Mid(cmbNo.Text, 4), "", "", "KOT", False, , False
        End If
    ElseIf optBill.Value = True Then    '   To print Bill
        If Dir(App.Path + "\" + mFile) <> "" Then
            Shell App.Path + "\" + mFile + " " & gActiveDate & gBranch + "^" + gHWSerial + "^" + gUser + "^" + "gsWorkStation" + "^" + gSQLServer + "^" + mType + "^" + Replace(cmbNo.Text, mType, "") & "^" & GetFormat("BillFormat", mLocation), vbMinimizedNoFocus
            'Shell App.Path + "\mfile " + mType + "^" + Replace(cmbNo.Text, mType, "") & "^" & mFormat, vbMinimizedNoFocus
        Else
            GetDocPrint "RS" + mType & Mid(cmbNo.Text, 4), "", "", "rStock", False, , False, "", " And BillNo='" + cmbNo.Text + "' Group by Code,Rate"
        End If
    End If
    Exit Sub
mError:
    Screen.MousePointer = vbNormal
    cnnDataBase.RollbackTrans
    MsgBox IIf(optKOT.Value, "KOT", "Bill") & " Not Print." & vbCrLf & Err.Description, vbCritical
End Sub

Private Sub Form_Load()
'    Me.Width = tfatmain.ScaleWidth * 90 / 100
'    Me.Height = tfatmain.ScaleHeight * 90 / 100
    FormSetup Me, False
'    FormResize Me, False
    UpdateAuditTrail "Kot Reprint"
    '
''    Call FillRunningTables(cmbTableNo)
    Call FillTables(cmbTableNo)
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim mCancel As Boolean      '   Use for TableNo Validation is Cancel or not.
    mCancel = False
    '
    If KeyCode = vbKeyF2 Then
        KeyCode = vbKeyF4
    ElseIf Shift = 4 And KeyCode = vbKeyX Then
        Call cmdClose_Click
    ElseIf KeyCode = vbKeyF7 Or KeyCode = vbKeyInsert Then
        If Me.ActiveControl.Name = cmbTableNo.Name Then Call cmbTableNo_Validate(mCancel)
        KeyCode = 0
        If mCancel = False Then Call cmdPrint_Click
    End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{Tab}"
    End If
End Sub

Private Sub Form_Resize()
    On Error Resume Next
'    SSPanel2.Top = Me.ScaleHeight - SSPanel2.Height - 96
'    SSPanel1.Height = SSPanel2.Top - SSPanel1.Top
End Sub

Private Sub optBill_Click()
''    Call FillPendingTables(cmbTableNo)
''    Call FillTables(cmbTableNo)
    cmbNo.Clear
    cmbTableNo.SetFocus
End Sub

Private Sub optKOT_Click()
''    Call FillRunningTables(cmbTableNo)
''    Call FillTables(cmbTableNo)
    cmbNo.Clear
    cmbTableNo.SetFocus
End Sub

