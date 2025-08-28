VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.UserControl docno 
   BackColor       =   &H00E0E0E0&
   ClientHeight    =   2190
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4710
   ScaleHeight     =   2190
   ScaleWidth      =   4710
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
      Height          =   330
      Left            =   1920
      TabIndex        =   3
      Top             =   1080
      Width           =   2655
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
      Height          =   330
      Left            =   1920
      TabIndex        =   2
      Top             =   600
      Width           =   2655
   End
   Begin XButtons.XButton cmdaccept 
      Height          =   375
      Left            =   2280
      TabIndex        =   5
      Top             =   1680
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "docno.ctx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   200270
   End
   Begin XButtons.XButton cmddiscard 
      Height          =   375
      Left            =   3480
      TabIndex        =   6
      Top             =   1680
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "docno.ctx":03D2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   200270
   End
   Begin VB.Shape Shape1 
      Height          =   2175
      Left            =   0
      Top             =   0
      Width           =   4695
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   4680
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
      Left            =   960
      TabIndex        =   4
      Top             =   120
      Width           =   2775
   End
   Begin VB.Shape Shape2 
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   4695
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Last Doc. No."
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
      Left            =   240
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
      Left            =   240
      TabIndex        =   0
      Top             =   600
      Width           =   1335
   End
End
Attribute VB_Name = "docno"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
    Public Event cmdaccept()
    Public Event cmddiscard()
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    Public mvauto As String
    Public mlfrom As String
    Public mlto As String
    Public ABCSRL As String
    Dim mtable As String
Public Function getdocno(xdocdate As String, xtype As String, xtable As String)
       mtable = xtable
       mtype = xtype
       mprefix = getprefix("M", xdocdate)
       txtsrl.text = FindDocno("select isnull(max(srl),'') as srl from  Stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + mtype + "'")
       msrl = txtsrl.text
       TxtLastSrl.text = FindValue("select isnull(max(srl),'') as srl from Stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
       Dim rstrtype As New ADODB.Recordset
End Function
Private Sub cmdaccept_Click()
        msrl = txtsrl.text
        Dim mdupsrl As String
        mdupsrl = FindValue("select rtrim(ltrim(srl)) from Stock where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'")
        If mdupsrl <> "" Then
           MsgBox "Dear " + gUser + "! This Doc. No. is Already Exist, Please Change It", vbOKOnly + vbInformation
           Exit Sub
        End If
        msrl = txtsrl.text
        RaiseEvent cmdaccept
End Sub
Private Sub cmddiscard_Click()
        RaiseEvent cmddiscard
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
          mvauto = rstrtype.Fields("vauto")
          mlfrom = rstrtype.Fields("limitfrom")
          mlto = rstrtype.Fields("limitto")
       End If
       rstrtype.Close
End Function
