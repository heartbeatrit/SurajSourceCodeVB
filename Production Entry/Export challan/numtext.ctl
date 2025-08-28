VERSION 5.00
Begin VB.UserControl numtxt 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1095
   ScaleHeight     =   300
   ScaleWidth      =   1095
   Begin VB.TextBox txtNum 
      Alignment       =   1  'Right Justify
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
      Height          =   285
      Left            =   0
      TabIndex        =   0
      Top             =   5
      Width           =   1095
   End
End
Attribute VB_Name = "numtxt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
    Public mmax As Currency
    Public mmin As Currency
    Public mdec As Integer
    Public Event nextsetfocus()
    Public text As Currency
Private Sub txtnum_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then RaiseEvent nextsetfocus
    
    If Val(txtNum.text) = 0 Then
        If InStr(1, txtNum.text, ".") = 0 Then txtNum.text = ""
    End If
    'If Val(txtnum.Text) > mmax And Val(txtnum.Text) < mmin Then KeyAscii = 0
    If KeyAscii = 8 Then
       If txtNum.text <> "" Then
          If Len(txtNum.text) <= 1 Then
             txtNum.text = ""
          Else
             txtNum.text = Mid(txtNum, 1, Len(txtNum.text) - 1)
             txtNum.SelStart = Len(txtNum.text) + 1
          End If
       End If
    End If
    If KeyAscii >= 48 And KeyAscii <= 57 Then
       KeyAscii = KeyAscii
    Else
       If KeyAscii = 46 Then
          KeyAscii = KeyAscii
       Else
          KeyAscii = 0
       End If
    End If
End Sub
Private Sub txtnum_LostFocus()
    text = Val(txtNum.text)
End Sub
Private Sub UserControl_Resize()
    txtNum.Height = UserControl.Height
    txtNum.Width = UserControl.Width
End Sub
Public Function GetData(xvalue As Currency)
    txtNum.text = xvalue
    text = xvalue
End Function
Public Function enableyesno(xenable As Boolean)
    
End Function
