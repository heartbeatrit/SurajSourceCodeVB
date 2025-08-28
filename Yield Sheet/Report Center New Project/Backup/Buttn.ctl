VERSION 5.00
Begin VB.UserControl Buttn 
   ClientHeight    =   945
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1140
   ScaleHeight     =   945
   ScaleWidth      =   1140
   Begin VB.Shape Shape1 
      Height          =   855
      Left            =   0
      Shape           =   4  'Rounded Rectangle
      Top             =   0
      Width           =   1095
   End
End
Attribute VB_Name = "Buttn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    UserControl.BackColor = vbBlue
End Sub
