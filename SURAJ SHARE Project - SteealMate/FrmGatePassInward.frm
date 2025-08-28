VERSION 5.00
Begin VB.Form FrmGatePassInward 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Getepass Inward"
   ClientHeight    =   4485
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7485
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
   MaxButton       =   0   'False
   ScaleHeight     =   4485
   ScaleWidth      =   7485
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdGenerate 
      Caption         =   "Generate New Inward No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   480
      TabIndex        =   0
      Top             =   1560
      Width           =   3615
   End
   Begin VB.Label lblGpNo 
      BackStyle       =   0  'Transparent
      Caption         =   "Label2"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1800
      TabIndex        =   2
      Top             =   240
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Last Doc. No."
      Height          =   255
      Left            =   480
      TabIndex        =   1
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "FrmGatePassInward"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    '*****  Put below query in SubType IC Transaction Addons F002 or F003 or F004
    '(Select Srl From GatePassNo where Ltrim(Rtrim(ChlnNumber))='')
    '*****  Put below query in Post save query in any goods inward not (ICL) docment types
    'Update GatePassNo Set ChlnNumber='~Type~Prefix~Srl' where   Srl=IsNull((Select Top 1 F002 From AddonIC where     Type='~Type'   And Prefix='~Prefix' And Srl='~Srl'),'')
    '
    
Private Sub cmdGenerate_Click()
    Dim mSrl As String, mTouchValue As String, mPrefix As String
    mTouchValue = Now
    mPrefix = Right(gYearStDate, 2) + Mid(gYearStDate, 4, 2) + Right(gYearEDDate, 2) + Mid(gYearEDDate, 4, 2)
    
    mSrl = Val(FindValue("Select IsNull(Max(Cast(Srl as Int)),0) From GatePassNo")) + 1
    MsgBox "New Gatepass inward no is " + mSrl
    cnnDataBase.Execute "Insert Into GatePassNo (Srl,ChlnNumber,Touchvalue,Prefix) Values ('" + mSrl + "','','" + mTouchValue + "','" + mPrefix + "')"
    FindLastDocNo
End Sub

Private Sub Form_Load()
    If Val(FindValue("Select count(*) From SysObjects where Name='GatePassNo'")) = 0 Then
        cnnDataBase.Execute "Create Table GatePassNo (Srl Varchar(25),ChlnNumber Varchar(40),TouchValue datetime,Prefix varchar(8))"
    End If
    FindLastDocNo
End Sub

Private Sub FindLastDocNo()
    lblGpNo.Caption = Val(FindValue("Select IsNull(Max(Cast(Srl as Int)),0) From GatePassNo"))
End Sub
