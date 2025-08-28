VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form frmworkdate 
   BackColor       =   &H00FF8080&
   ClientHeight    =   5445
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10110
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   5445
   ScaleWidth      =   10110
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtReason 
      Appearance      =   0  'Flat
      Height          =   615
      Left            =   1800
      TabIndex        =   11
      Top             =   3480
      Width           =   7575
   End
   Begin VB.OptionButton optRelease 
      BackColor       =   &H00FF8080&
      Caption         =   "Release"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2880
      TabIndex        =   10
      Top             =   2880
      Width           =   1095
   End
   Begin VB.OptionButton optHold 
      BackColor       =   &H00FF8080&
      Caption         =   "&Hold"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1800
      TabIndex        =   9
      Top             =   2880
      Value           =   -1  'True
      Width           =   1095
   End
   Begin VB.TextBox txtParty 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   2040
      Width           =   7575
   End
   Begin VB.ComboBox cmborder 
      Height          =   360
      Left            =   1800
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1320
      Width           =   3255
   End
   Begin XButtons.XButton cmdClose 
      Height          =   435
      Left            =   9600
      TabIndex        =   0
      Top             =   120
      Width           =   405
      _ExtentX        =   714
      _ExtentY        =   767
      ForeColor       =   0
      ImageLeft       =   3.467
      Picture         =   "frmworkdate.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   7.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   660890
   End
   Begin XButtons.XButton cmdSave 
      Height          =   585
      Left            =   4200
      TabIndex        =   1
      Top             =   4680
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1032
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "frmworkdate.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   660890
   End
   Begin VB.Line Line1 
      X1              =   -120
      X2              =   10080
      Y1              =   4440
      Y2              =   4440
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Action"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   360
      TabIndex        =   12
      Top             =   2880
      Width           =   1335
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Reason"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   360
      TabIndex        =   8
      Top             =   3480
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Party Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   360
      TabIndex        =   6
      Top             =   2040
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Order No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   360
      TabIndex        =   4
      Top             =   1320
      Width           =   1695
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Order Hold"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   120
      Width           =   3495
   End
   Begin VB.Label Label3 
      BackColor       =   &H00000000&
      Caption         =   "Label3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   10095
   End
End
Attribute VB_Name = "frmworkdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim GUser As String
    Dim CnnData As New ADODB.Connection
    Dim RsType As New ADODB.Recordset
    Dim rsord As New ADODB.Recordset
    Dim gBranch As String
    Dim gYearCode As String
    Dim gType As String
    Dim mType As String, mPrefix As String, mSrl As String

Private Sub cmborder_Click()
    rsord.CursorLocation = adUseClient
    rsord.Open "Select IsNull((Select Top 1 Name from Master where Code=orders.Code),'') from orders where YearCode='" + gYearCode + "' and Branch='" + gBranch + "' and Type+' '+Srl+' '+Prefix='" + cmborder.Text + "'", CnnData, adOpenStatic, adLockReadOnly, adCmdText
    txtParty.Text = IIf(rsord.EOF = False, rsord.Fields(0), "")
    rsord.Close
End Sub

Private Sub cmdClose_Click()
    CnnData.Close
    Unload Me
End Sub

Private Sub cmdSave_Click()
    If gType = "" Or txtParty.Text = "" Or cmborder.ListIndex = -1 Or GUser = "" Then
        MsgBox "Dear User, Please check " + Chr(10) + "Party name is Blank /" + Chr(10) + "Type is not Define /" + Chr(10) + "order is not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    CnnData.Execute "Update ordersStk " _
        & " set HoldFlag=" + IIf(optHold.Value = True, "1", "0") + "," _
        & " HoldReason='" + IIf(txtReason.Text <> "", txtReason.Text, "") + "'" _
        & " Where YearCode='" + gYearCode + "' and Branch='" + gBranch + "' and Type+' '+Srl+' '+Prefix='" + cmborder.Text + "'"
    Unload Me
End Sub

Private Sub Form_Load()
    gBranch = Trim(Mid(Command(), 12, 2))
    GUser = Trim(Mid(Command(), 14, 10))
    gYearCode = Mid(Command(), 1, 11)
    CnnData.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb"
    Dim mConnstr As String
    Dim rsmain As New ADODB.Recordset
    Dim mserver  As String
    Dim mDataBaseName As String
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", CnnData, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
       mserver = rsmain.Fields("servername")
       mDataBaseName = rsmain!DatabaseName
    End If
    CnnData.Close
    mConnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" + mserver + ";Initial Catalog=" + mDataBaseName
    CnnData.ConnectionString = mConnstr
    CnnData.Open
    GetType
    If gType <> "" Then
        rsord.CursorLocation = adUseClient
        rsord.Open "Select Type+' '+Srl+' '+Prefix from orders where YearCode='" + gYearCode + "' And  Type in (" + gType + ")", CnnData, adOpenStatic, adLockReadOnly, adCmdText
        If rsord.EOF = False Then
            rsord.MoveFirst
            Do While rsord.EOF = False
                cmborder.AddItem rsord.Fields(0)
                rsord.MoveNext
            Loop
        End If
        rsord.Close
    Else
        Unload Me
    End If
End Sub
Private Function GetType()
    'ABC-SOR^NPO^~ATUL-SAL^SOR^~
    'User1-Type1^Type2^~User2-Type1^Type2~
    Dim mStr As String
    gType = ""
    mStr = ReadFile(App.Path + "\TFATORDERHOLD.INF")
    If InStr(1, mStr, GUser) <> 0 Then
        mStr = Mid(mStr, InStr(1, mStr, GUser), Len(mStr))
        If InStr(1, mStr, "~") <> 0 And InStr(1, mStr, "-") <> 0 Then
            mStr = Mid(mStr, 1, InStr(1, mStr, "~") - 1)
            mStr = Mid(mStr, InStr(1, mStr, "-") + 1)
            Do While mStr <> ""
                If InStr(1, mStr, "^") <> 0 Then
                    gType = gType + "'" + Mid(mStr, 1, InStr(1, mStr, "^") - 1) + "',"
                    mStr = Mid(mStr, InStr(1, mStr, "^") + 1, Len(mStr))
                Else
                    mStr = ""
                End If
            Loop
        End If
    End If
    If gType <> "" Then gType = Mid(gType, 1, Len(gType) - 1)
End Function

Private Function ReadFile(ByVal xFile As String) As String
    ReadFile = ""
    Dim MyChar
    MyChar = ""
    'On Error GoTo mfilenotfound
    Open xFile For Input As #1  ' Open file.
    Do While Not EOF(1)   ' Loop until end of file.
       MyChar = Input(1, #1)   ' Get one character.
       ReadFile = ReadFile + MyChar
       'Debug.Print MyChar   ' Print to the Immediate window.
    Loop
    Close #1   ' Close file.
End Function

