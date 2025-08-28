VERSION 5.00
Begin VB.UserControl AcceptDiscard 
   BackStyle       =   0  'Transparent
   ClientHeight    =   645
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1590
   ScaleHeight     =   645
   ScaleWidth      =   1590
   Begin VB.Image cmdDiscard1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   720
      Picture         =   "AcceptDiscard.ctx":0000
      Stretch         =   -1  'True
      Top             =   840
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Image cmdAccept1 
      Appearance      =   0  'Flat
      Height          =   495
      Left            =   120
      Picture         =   "AcceptDiscard.ctx":3F10
      Stretch         =   -1  'True
      Top             =   720
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Image cmdAccept 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   615
      Left            =   120
      Picture         =   "AcceptDiscard.ctx":6879
      Stretch         =   -1  'True
      Top             =   0
      Width           =   615
   End
   Begin VB.Image cmdDiscard 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   615
      Left            =   810
      Picture         =   "AcceptDiscard.ctx":91E2
      Stretch         =   -1  'True
      Top             =   0
      Width           =   615
   End
End
Attribute VB_Name = "AcceptDiscard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
    Public Event cmdAccept()
    Public Event cmdDiscard()

Private Sub cmdDiscard_Click()
    RaiseEvent cmdDiscard
End Sub

Private Sub cmdDiscard_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If cmdDiscard1.Visible = False Then
        SetColor
        cmdDiscard1.Move cmdDiscard.Left + 50, cmdDiscard.Top + 50
        cmdDiscard1.Visible = True
    End If
End Sub

Private Sub cmdDiscard1_Click()
    cmdDiscard_Click
End Sub
Private Sub cmdAccept_Click()
    RaiseEvent cmdAccept
End Sub

Private Function SetColor()
    cmdDiscard1.Visible = False
    cmdAccept1.Visible = False
End Function

Private Sub cmdAccept_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If cmdAccept1.Visible = False Then
        SetColor
        cmdAccept1.Move cmdAccept.Left + 50, cmdAccept.Top + 50
        cmdAccept1.Visible = True
    End If
End Sub

Private Sub cmdAccept1_Click()
    cmdAccept_Click
End Sub

