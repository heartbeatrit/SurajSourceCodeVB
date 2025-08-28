VERSION 5.00
Begin VB.UserControl ProductPict 
   BackStyle       =   0  'Transparent
   ClientHeight    =   2070
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2970
   ScaleHeight     =   2070
   ScaleWidth      =   2970
   Begin VB.Label lblItem 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   840
      Width           =   1575
   End
   Begin VB.Image ImageItem 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   735
      Left            =   0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1575
   End
   Begin VB.Shape Shape1 
      BackStyle       =   1  'Opaque
      Height          =   1455
      Left            =   0
      Top             =   0
      Width           =   1575
   End
End
Attribute VB_Name = "ProductPict"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Public Event Click()

Private Sub ImageItem_Click()
    UserControl_Click
End Sub

Private Sub lblItem_Click()
    UserControl_Click
End Sub

Private Sub UserControl_Click()
    RaiseEvent Click
End Sub

Private Sub UserControl_Resize()
    Shape1.Height = UserControl.Height
    ImageItem.Height = UserControl.Height / 2
    ImageItem.Width = UserControl.Width
    lblItem.Width = ImageItem.Width - 30
    lblItem.Height = ImageItem.Width - 10
    lblItem.Left = Shape1.Left + 15
    lblItem.Top = ImageItem.Top + ImageItem.Height + 15
End Sub

Public Function GetImage(mName As String, mPicture As String)
    lblItem.Caption = mName
    If mPicture <> "" Then
        On Error Resume Next
        Set ImageItem.Picture = LoadPicture(App.Path + "\ItemPicture\" + mPicture)
    Else
        Set ImageItem.Picture = LoadPicture()
    End If
End Function
