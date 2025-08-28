VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmReportNameChange 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"FrmReportNameChange.frx":0000
   ClientHeight    =   3015
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7755
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3015
   ScaleWidth      =   7755
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CmbReportName 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2400
      Sorted          =   -1  'True
      TabIndex        =   1
      Text            =   "CmbReportName"
      Top             =   1080
      Width           =   4935
   End
   Begin VB.TextBox TxtNewReport 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2400
      MaxLength       =   30
      TabIndex        =   2
      Top             =   1680
      Width           =   4935
   End
   Begin XButtons.XButton cmdexit 
      Height          =   405
      Left            =   7335
      TabIndex        =   4
      Top             =   75
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "FrmReportNameChange.frx":00AB
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   133366
   End
   Begin XButtons.XButton Cmdsave 
      Height          =   585
      Left            =   6000
      TabIndex        =   3
      Top             =   2280
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   1032
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmReportNameChange.frx":0605
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   133366
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "New Report Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   7
      Top             =   1680
      Width           =   2175
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Current Report Name"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   6
      Top             =   1080
      Width           =   2175
   End
   Begin VB.Shape Shape2 
      Height          =   2535
      Left            =   0
      Top             =   480
      Width           =   7755
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "My Menu Report Rename"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   4335
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   13335
   End
   Begin VB.Label LblHeading 
      BackStyle       =   0  'Transparent
      Caption         =   "Sales Challan Entry"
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
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   5415
   End
End
Attribute VB_Name = "FrmReportNameChange"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim mRs As New ADODB.Recordset

Private Sub CmbReportName_Click()
        cmdSave.Enabled = True
End Sub

Private Sub cmdexit_Click()
        Unload Me
        Unload frmmain
End Sub

Private Sub cmdSave_Click()
        If CmbReportName.text = "" Then
            MsgBox "Dear " + gUser + ", No Report Name selected", vbOKOnly + vbInformation
            CmbReportName.SetFocus
            Exit Sub
        End If
        If TxtNewReport.text = "" Then
            MsgBox "Dear " + gUser + ", Report Name not entered", vbOKOnly + vbInformation
            TxtNewReport.SetFocus
            Exit Sub
        End If
        
        CnnDatabase.Execute "Update " + gnTfatSet + ".Dbo.MyOwnreports Set Code = '" + TxtNewReport.text + "' Where Code = '" + CmbReportName.text + "'"
        CnnDatabase.Execute "Update " + gnTfatSet + ".Dbo.TfatSearch Set Code = '" + TxtNewReport.text + "' Where Code = '" + CmbReportName.text + "'"
        
        cmdSave.Enabled = False
        MsgBox "Dear " + gUser + ", Report Name changed sucessfully", vbOKOnly + vbInformation
        TxtNewReport.text = ""
End Sub

Private Sub Form_Load()
        Call comboboxaddfromdata(CmbReportName, "Select Code From " + gnTfatSet + ".DBO.MyOwnReports Order BY Code", "Code")
End Sub

Private Sub TxtNewReport_Change()
        If Len(TxtNewReport.text) > 30 Then
            MsgBox "Dear " + gUser + ", Only 30 character's name accpeted", vbOKOnly + vbInformation
            TxtNewReport.SetFocus
        End If
End Sub

Private Sub TxtNewReport_KeyPress(KeyAscii As Integer)
        If Len(TxtNewReport.text) >= 30 Then
            MsgBox "Dear " + gUser + ", Only 30 character's name accpeted", vbOKOnly + vbInformation
            TxtNewReport.SetFocus
        End If
End Sub
