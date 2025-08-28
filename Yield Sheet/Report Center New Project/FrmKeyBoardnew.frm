VERSION 5.00
Begin VB.Form FrmKeyBoard 
   BackColor       =   &H00FFFFC0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6720
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13365
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6720
   ScaleWidth      =   13365
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FrameCharacter 
      BackColor       =   &H00FFFFC0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   3615
      Left            =   120
      TabIndex        =   3
      Top             =   960
      Width           =   10575
   End
   Begin VB.Frame FrameNumeric 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   4215
      Left            =   10920
      TabIndex        =   4
      Top             =   720
      Width           =   2175
      Begin VB.TextBox txtString 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   0
         TabIndex        =   5
         Tag             =   "NN"
         Top             =   0
         Width           =   2175
      End
   End
   Begin VB.TextBox txtKey 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   360
      Locked          =   -1  'True
      TabIndex        =   2
      Tag             =   "NN"
      Top             =   6000
      Width           =   3495
   End
   Begin VB.Line Line2 
      X1              =   -240
      X2              =   13680
      Y1              =   5160
      Y2              =   5160
   End
   Begin VB.Label lblTyping 
      BackStyle       =   0  'Transparent
      Caption         =   "Typing Text"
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
      Left            =   360
      TabIndex        =   1
      Tag             =   "NN"
      Top             =   5640
      Width           =   1455
   End
   Begin VB.Line Line1 
      X1              =   10800
      X2              =   10800
      Y1              =   480
      Y2              =   5160
   End
   Begin VB.Label lblHeading 
      BackStyle       =   0  'Transparent
      Caption         =   "Key Board"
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
      Left            =   4560
      TabIndex        =   0
      Tag             =   "NN"
      Top             =   120
      Width           =   2535
   End
   Begin VB.Image ImageBar 
      Height          =   495
      Left            =   -120
      Picture         =   "FrmKeyBoardnew.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   18975
   End
End
Attribute VB_Name = "FrmKeyBoard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdBackSapce_Click()
    If Len(txtKey.Text) > 0 Then txtKey.Text = Mid(txtKey.Text, 1, Len(txtKey.Text) - 1)
End Sub

Private Sub cmdBut_Click(Index As Integer)
    If Me.Tag = "N" Then
        MsgBox gSal + "You have to select numeric key only", vbOKOnly + vbInformation
        Exit Sub
    End If
    If cmdBut(Index).Tag = "" Then
        txtKey.Text = txtKey.Text + cmdBut(Index).Caption
    Else
        If cmdCaps.Tag <> "" Then
            txtKey.Text = txtKey.Text + Left(cmdBut(Index).Caption, 1)
        Else
            txtKey.Text = txtKey.Text + Right(cmdBut(Index).Caption, 1)
        End If
    End If
End Sub

Private Sub cmdCaps_Click()
    If InStr(cmdCaps.Caption, "on") <> 0 Then
        cmdCaps.Caption = "Caps Lock off"
        cmdCaps.Tag = ""
    Else
        cmdCaps.Caption = "Caps Lock on"
        cmdCaps.Tag = "C"
    End If
End Sub

Private Sub cmdEnter_Click()
    Me.Hide
End Sub

Private Sub cmdNum_Click(Index As Integer)
    If Me.Tag = "N" Then
        txtString.Text = txtString.Text + cmdNum(Index).Caption
    Else
        txtKey.Text = txtKey.Text + cmdNum(Index).Caption
    End If
End Sub

Private Sub cmdNumBackSpace_Click()
    If Len(txtString.Text) > 0 Then txtString.Text = Mid(txtString.Text, 1, Len(txtString.Text) - 1)
End Sub

Private Sub cmdNumSelect_Click()
    Me.Hide
End Sub

Private Sub cmdSapce_Click()
    txtKey.Text = txtKey.Text + " "
End Sub

Private Sub Form_Activate()
    If Me.Tag = "N" Then
        cmdBackSapce.Visible = False
        cmdEnter.Visible = False
        lblTyping.Visible = False
        txtKey.Visible = False
        FrameCharacter.Visible = False
        FrameNumeric.Left = 100
        Me.Height = ImageBar.Top + ImageBar.Height + 200 + FrameNumeric.Height
        Me.Width = FrameNumeric.Width + 200
        FrameNumeric.Top = ImageBar.Top + ImageBar.Height + 50
        lblHeading.Left = 100
        FormSetup Me
    End If
End Sub

Private Sub Form_Load()
    'FormSetup Me
End Sub

