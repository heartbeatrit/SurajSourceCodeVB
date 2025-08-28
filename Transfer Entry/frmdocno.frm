VERSION 5.00
Begin VB.Form frmdocno 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   2235
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   3600
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2235
   ScaleWidth      =   3600
   StartUpPosition =   3  'Windows Default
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
      Left            =   1560
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1680
      Width           =   855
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
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1680
      Width           =   855
   End
   Begin VB.TextBox TxtSrl 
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
      TabIndex        =   1
      Top             =   600
      Width           =   1695
   End
   Begin VB.TextBox TxtLastSrl 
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
      TabIndex        =   0
      Top             =   1080
      Width           =   1695
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   3960
      Y1              =   480
      Y2              =   480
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
      TabIndex        =   6
      Top             =   600
      Width           =   1335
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
      TabIndex        =   5
      Top             =   1080
      Width           =   1335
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
      TabIndex        =   4
      Top             =   120
      Width           =   2775
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   3960
      Y1              =   1560
      Y2              =   1560
   End
End
Attribute VB_Name = "frmdocno"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public Event cmdAccept()
    Public Event cmdAiscard()
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    Public mvauto As String
    Public mtable As String
    Public mlfrom As String
    Public mlto As String
    Public mDocDate As String

Private Sub cmdaccept_Click()
    msrl = txtsrl.text
    Dim mdupsrl As String
    mdupsrl = FindValue("select rtrim(ltrim(srl)) from " + mtable + " where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'")
    Call getdefaultvar
    If mdupsrl <> "" Then
        MsgBox "Dear " + gUser + ", This doc. no. is already exist. Please change it", vbOKOnly + vbInformation
        Exit Sub
    End If
    'Added on 22-Dec-2011 By Ritesh for Suraj
    If txtsrl.text < mlfrom And txtsrl.text > mlto And gCompany = "SURAJ" Then
        MsgBox "Dear " + gUser + ", This doc. no. is not allowed in this type. Please change it", vbOKOnly + vbInformation
        Exit Sub
    End If
    Me.Tag = txtsrl.text
    Me.Hide
End Sub

Private Sub cmddiscard_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Public Function getdefaultvar()
    Dim rstrtype As New ADODB.Recordset
    rstrtype.CursorLocation = adUseClient
    rstrtype.Open "select * from doctypes where code='" + mtype + "' and branch='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rstrtype.EOF = False Then
        mvauto = rstrtype.Fields("vauto")
        'Added on 22-Dec-2011 By Ritesh for Suraj
        mlfrom = rstrtype.Fields("limitfrom")
        mlto = rstrtype.Fields("limitto")
    End If
    rstrtype.Close
End Function

Private Sub Form_Load()
    formcenter Me
    mprefix = getprefix("M", mDocDate)
    TxtLastSrl.text = FindValue("select isnull(max(srl),'') as srl from " + mtable + " where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
    'txtSrl.text = FindDocno("select isnull(max(srl),'') as srl from " + mtable + " where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
    txtsrl.text = FindValue("select isnull(LimitFrom,'') as srl from Doctypes where Code='" + mtype + "' and branch='" + gBranch + "'")
    If txtsrl.text = TxtLastSrl.text Then
       txtsrl.text = FindDocno("select isnull(max(srl),'') as srl from " + mtable + " where yearcode='" + gYearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
       'TxtSrl.text = TxtSrl.text + 1
    End If
    msrl = txtsrl.text
End Sub

