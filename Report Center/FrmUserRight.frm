VERSION 5.00
Begin VB.Form FrmUserRight 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   4050
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   6240
   ClipControls    =   0   'False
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
   MinButton       =   0   'False
   ScaleHeight     =   4050
   ScaleWidth      =   6240
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox ListUser 
      Appearance      =   0  'Flat
      Height          =   3000
      Left            =   360
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   600
      Width           =   2535
   End
   Begin ReportCenter.xpcmdbutton cmdAccept 
      Height          =   735
      Left            =   4200
      TabIndex        =   1
      Top             =   1320
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1296
      Caption         =   "Accept"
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
   Begin ReportCenter.xpcmdbutton cmdDiscard 
      Height          =   735
      Left            =   4200
      TabIndex        =   2
      Top             =   2280
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1296
      Caption         =   "Discard"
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
End
Attribute VB_Name = "FrmUserRight"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mUser As String, i As Integer
Private Sub cmdAccept_Click()
    mUser = ""
    For i = 0 To ListUser.ListCount - 1
        ListUser.ListIndex = i
        If ListUser.Selected(i) = True Then
            mUser = mUser + ListUser.Text + "^"
        End If
    Next
    'mUser = FindValue("Select Users From " + gDataBaseGen + ".dbo.MyownReports Where Code='" + Me.Tag + "'")
    'If mUser <> "" Then cnnDataBase.Execute "Update " + gDataBaseGen + ".Dbo.TfatSearch where Code='" + Me.Tag + "' And Sno=0"
    cnnDataBase.Execute "Update " + gDataBaseGen + ".Dbo.MyOwnReports Set Users='" + mUser + "' where Code='" + Me.Tag + "'"
    Me.Hide
End Sub

Private Sub cmdDiscard_Click()
    Me.Hide
End Sub

Private Sub Form_Load()
    ListAdd ListUser, "Select Distinct Ids from " + gDataBaseGenStr + "TfatPass order by Ids"
    
    cmdAccept.ImageSetup "Save", "Save"
    cmdDiscard.ImageSetup "Exit", "Exit"
    Me.Caption = Me.Tag
    Me.Tag = FrmRepCenter.Grid.TextMatrix(FrmRepCenter.Grid.RowSel, 0)
    mUser = FindData(gDataBaseGenStr + "MyOwnReports", "Users", "Code='" + FrmUserRight.Tag + "'")
    
    If mUser <> "" Then
        For i = 0 To ListUser.ListCount - 1
            ListUser.ListIndex = i
            If InStr(mUser, ListUser.Text) <> 0 Then
                ListUser.Selected(i) = True
            End If
        Next
    End If


End Sub
