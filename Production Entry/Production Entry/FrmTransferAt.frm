VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmTransferAt 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Transfer"
   ClientHeight    =   3720
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9300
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
   LinkTopic       =   "Form1"
   ScaleHeight     =   3720
   ScaleWidth      =   9300
   StartUpPosition =   3  'Windows Default
   Begin SSLProd.numtxt txtQty 
      Height          =   375
      Index           =   0
      Left            =   4920
      TabIndex        =   12
      Top             =   840
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
   End
   Begin VB.ComboBox cmbType 
      Height          =   360
      Index           =   2
      Left            =   7800
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   2040
      Width           =   1335
   End
   Begin VB.ComboBox cmbType 
      Height          =   360
      Index           =   1
      Left            =   7800
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1440
      Width           =   1335
   End
   Begin VB.ComboBox cmbType 
      Height          =   360
      Index           =   0
      Left            =   7800
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   840
      Width           =   1335
   End
   Begin VB.ComboBox cmbStore 
      Height          =   360
      Index           =   2
      Left            =   360
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2040
      Width           =   4335
   End
   Begin VB.ComboBox cmbStore 
      Height          =   360
      Index           =   1
      Left            =   360
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1440
      Width           =   4335
   End
   Begin VB.ComboBox cmbStore 
      Height          =   360
      Index           =   0
      Left            =   360
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   840
      Width           =   4335
   End
   Begin XButtons.XButton cmdaccept 
      Height          =   465
      Left            =   6960
      TabIndex        =   5
      Top             =   3120
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmTransferAt.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   462462
   End
   Begin XButtons.XButton cmddiscard 
      Height          =   465
      Left            =   8040
      TabIndex        =   6
      Top             =   3120
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "FrmTransferAt.frx":03D2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   462462
   End
   Begin SSLProd.numtxt txtQty2 
      Height          =   375
      Index           =   0
      Left            =   6360
      TabIndex        =   13
      Top             =   840
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt txtQty 
      Height          =   375
      Index           =   1
      Left            =   4920
      TabIndex        =   14
      Top             =   1440
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt txtQty 
      Height          =   375
      Index           =   2
      Left            =   4920
      TabIndex        =   15
      Top             =   2040
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt txtQty2 
      Height          =   375
      Index           =   1
      Left            =   6360
      TabIndex        =   16
      Top             =   1440
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
   End
   Begin SSLProd.numtxt txtQty2 
      Height          =   375
      Index           =   2
      Left            =   6360
      TabIndex        =   17
      Top             =   2040
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   9360
      Y1              =   3000
      Y2              =   3000
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "2nd Qty."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6480
      TabIndex        =   11
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Tr. Type"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8040
      TabIndex        =   8
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Qty."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5280
      TabIndex        =   2
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Transfer At Store"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1440
      TabIndex        =   1
      Top             =   240
      Width           =   2775
   End
End
Attribute VB_Name = "FrmTransferAt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mQty As Currency, mtype As String, mqty2 As Double
    Public mFixType As String
Private Sub cmbStore_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 And Index = 0 Then txtqty(0).SetFocus
    If KeyAscii = 13 And Index = 1 Then txtqty(1).SetFocus
    If KeyAscii = 13 And Index = 2 Then txtqty(2).SetFocus
End Sub

Private Sub cmbStore_LostFocus(Index As Integer)
    If mFixType = "" Then
        Dim mStore As String, mFromStore As String
        mStore = FindValue("Select Code from Stores where Name='" + cmbStore(Index).text + "' and Branch='" + gBranch + "'")
        mFromStore = FindValue("Select Code from Stores where Name='" + frmmfg.cmbgodown.text + "' and Branch='" + gBranch + "'")
        If FindValue("Select Code from DocTypes where SubType='GT' and DefaultStoreto='" + mStore + "' And DefaultStore='" + mFromStore + "'") <> "" Then
        ComboDataSelect CmbType(Index), FindValue("Select Code from DocTypes where SubType='GT' and DefaultStoreto='" + mStore + "' And DefaultStore='" + mFromStore + "'")
        End If
        CmbType(Index).Enabled = False
    End If
    If mFixType <> "" Then CmbType(Index).text = mFixType
End Sub
Private Sub cmdaccept_Click()
        Dim i As Integer
        If Val(txtqty(0).text) = 0 Then
             MsgBox gUser + " Qty not entered", vbOKOnly + vbInformation
             Exit Sub
        End If
        
        If Val(txtqty(0).text) <> 0 Then
            If cmbStore(0).text = "" Then
                MsgBox gUser + " Store not selected", vbOKOnly + vbInformation
                Exit Sub
            End If
            If CmbType(0).text = "" Then
                MsgBox gUser + " Type not selected properly", vbOKOnly + vbInformation
                Exit Sub
            End If
       End If
       If Val(txtqty(1).text) <> 0 Then
            If cmbStore(1).text = "" Then
                MsgBox gUser + " Store not selected", vbOKOnly + vbInformation
                Exit Sub
            End If
            If CmbType(1).text = "" Then
                MsgBox gUser + " Type not selected properly", vbOKOnly + vbInformation
                Exit Sub
            End If
       End If
        If Val(txtqty(1).text) <> 0 Then
            If cmbStore(1).text = "" Then
                MsgBox gUser + " Store not selected", vbOKOnly + vbInformation
                Exit Sub
            End If
            If CmbType(1).text = "" Then
                MsgBox gUser + " Type not selected properly", vbOKOnly + vbInformation
                Exit Sub
            End If
       End If
       
    
    If Val(txtqty(0).text + txtqty(1).text + txtqty(2).text) > mQty Then
        MsgBox "Entered Qty. is greater than manufacturing qty.", vbOKOnly + vbInformation
        Exit Sub
    End If
    If Val((txtqty2(0).text + txtqty2(1).text + txtqty2(2).text)) > mqty2 Then
        MsgBox "Entered Qty. is greater than manufacturing qty.", vbOKOnly + vbInformation
        Exit Sub
    End If
    Me.Tag = ""
        
    mFixType = ""
    
    For i = 0 To 2
        If cmbStore(i).text <> "" Then
            Me.Tag = Me.Tag + FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbStore(i).text + "' and Branch='" + gBranch + "'") + "^" + CStr(txtqty(i).text) + "#" + CStr(txtqty2(i).text) + "*" + CmbType(i).text + "~"
        End If
    Next
    Me.Hide
End Sub
Private Sub cmddiscard_Click()
    Me.Tag = ""
    mFixType = ""
    Me.Hide
End Sub
Private Sub Form_Activate()
    Dim i As Integer
    For i = 0 To 2
        cmbStore(i).ListIndex = -1
        CmbType(i).ListIndex = -1
    Next
    txtqty(0).GetData frmmfg.txtqty.text
    txtqty2(0).GetData frmmfg.txtqty2.text
    If Me.Tag <> "" Then
       '100002^23.233*GTN~100032^1000.33*GTX~
        Dim mStr() As String, mQtyStr As String
        mStr = Split(Me.Tag, "~")
        For i = 0 To UBound(mStr())
            If mStr(i) <> "" Then
                ComboDataSelect cmbStore(i), FindValue("Select IsNull(Name,'') from Stores where  Code='" + Left(Trim(mStr(i)), 6) + "' and Branch='" + gBranch + "'")
                ComboDataSelect CmbType(i), Trim(Mid(mStr(i), InStr(mStr(i), "*") + 1, 3))
                mQtyStr = Mid(mStr(i), InStr(mStr(i), "^") + 1)
                mQtyStr = Mid(mQtyStr, 1, InStr(mQtyStr, "*") - 1)
                txtqty(i).text = Val(mQtyStr)
                If mFixType <> "" Then ComboDataSelect CmbType(i), mFixType
            End If
        Next
    End If
End Sub
Private Sub Form_Load()
    formcenter Me
    Dim i As Integer
    For i = 0 To 2
        comboboxaddfromdata cmbStore(i), "Select Name from Stores where Branch='" + gBranch + "' " + IIf(frmmfg.mToStore <> "", " And Code in (" + frmmfg.mToStore + ")", ""), "Name"
        comboboxaddfromdata CmbType(i), "Select Code from DocTypes where Branch='" + gBranch + "' and SubType='GT' and Left(Code,1)<>'%' ", "Code"
    Next
    txtqty(0).GetData frmmfg.txtqty.text
    txtqty2(0).GetData frmmfg.txtqty2.text
End Sub
Private Sub txtQty_nextsetfocus(Index As Integer)
    'Call frmmfg.allocation.UnitConvertion(frmmfg.cmbitemcode.text, frmmfg.mType, "", "", frmmfg.txtsno.text, txtqty(0), txtqty2(0), frmmfg.lblunit.Caption, frmmfg.cmbunit2.text, frmmfg.mTempAlloc, True)
    If Index = 0 Then txtqty2(0).SetFocus
    If Index = 1 Then txtqty2(1).SetFocus
    If Index = 2 Then txtqty2(2).SetFocus
End Sub
Private Sub txtqty_Validate(Index As Integer, Cancel As Boolean)
    'Call frmmfg.allocation.UnitConvertion(frmmfg.cmbitemcode.text, frmmfg.mtype, "", "", frmmfg.txtsno.text, txtqty(0), txtqty2(0), frmmfg.lblunit.Caption, frmmfg.cmbunit2.text, frmmfg.mTempAlloc, True)
End Sub

Private Sub txtqty2_nextsetfocus(Index As Integer)
    cmdAccept.SetFocus
End Sub
