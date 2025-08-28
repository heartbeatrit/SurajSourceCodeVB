VERSION 5.00
Begin VB.UserControl docno 
   BackColor       =   &H00C0FFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   2190
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3030
   ScaleHeight     =   2190
   ScaleWidth      =   3030
   Begin VB.TextBox txtlastsrl 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1680
      TabIndex        =   5
      Top             =   1080
      Width           =   1095
   End
   Begin VB.TextBox txtsrl 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1680
      TabIndex        =   4
      Top             =   600
      Width           =   1095
   End
   Begin VB.CommandButton cmddiscard 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Discard"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1920
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1680
      Width           =   855
   End
   Begin VB.CommandButton cmdaccept 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Accept"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   960
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1680
      Width           =   855
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   3000
      Y1              =   1560
      Y2              =   1560
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Document Serial Number"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   2775
   End
   Begin VB.Shape Shape2 
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   3015
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Last Doc.No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   1080
      Width           =   1335
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Document No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   1335
   End
   Begin VB.Shape Shape1 
      Height          =   2175
      Left            =   0
      Top             =   0
      Width           =   3015
   End
End
Attribute VB_Name = "docno"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
    Public Event CmdAccept()
    Public Event CmdDiscard()
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    Public mvauto As String
    Dim mtable As String
Public Function getdocno(xdocdate As String, xtype As String, xtable As String)
       mtable = xtable
       mtype = xtype
       mprefix = getprefix("M", xdocdate)
       txtsrl.Text = FindDocno("select IsNull(MAX(CAST(Srl AS Int)),0)  as srl from " + xtable + " where yearcode='" + gYearcode + "' and type='" + mtype + "' And Branch='" + gBranch + "'")
       msrl = txtsrl.Text
       txtlastsrl.Text = FindValue("select isnull(max(srl),'') as srl from " + xtable + " where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' And Branch='" + gBranch + "'")
       Dim rstrtype As New ADODB.Recordset
End Function
Private Sub cmdaccept_Click()
        msrl = txtsrl.Text
        Dim mdupsrl As String
        mdupsrl = FindValue("select rtrim(ltrim(srl)) from " + mtable + " where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "' And Branch='" + gBranch + "'")
        If mdupsrl <> "" Then
           MsgBox "Dear " + gUser + ", This doc. no. is already exist. Please change it", vbOKOnly + vbInformation
           Exit Sub
        End If
        RaiseEvent CmdAccept
End Sub
Private Sub cmddiscard_Click()
        RaiseEvent CmdDiscard
End Sub

Private Sub UserControl_Resize()
        UserControl.Height = Shape1.Height
        UserControl.Width = Shape1.Width
End Sub
Public Function getdefaultvar()
       Dim rstrtype As New ADODB.Recordset
       rstrtype.CursorLocation = adUseClient
       rstrtype.Open "select * from doctypes where code='" + mtype + "' and branch='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
       If rstrtype.EOF = False Then
          mvauto = UCase(rstrtype.Fields("vauto"))
       End If
       rstrtype.Close
End Function
