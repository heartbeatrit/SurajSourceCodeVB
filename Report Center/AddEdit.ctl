VERSION 5.00
Begin VB.UserControl AddEdit 
   BackColor       =   &H00FFFFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   1575
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5280
   ScaleHeight     =   1575
   ScaleWidth      =   5280
   Begin VB.Image cmdCancel 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   615
      Left            =   2970
      Picture         =   "AddEdit.ctx":0000
      Stretch         =   -1  'True
      ToolTipText     =   "Cancel"
      Top             =   0
      Width           =   615
   End
   Begin VB.Image cmdClose 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   615
      Left            =   3720
      MouseIcon       =   "AddEdit.ctx":3F10
      MousePointer    =   13  'Arrow and Hourglass
      Picture         =   "AddEdit.ctx":4352
      Stretch         =   -1  'True
      ToolTipText     =   "Exit"
      Top             =   0
      Width           =   615
   End
   Begin VB.Image cmdDelete 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   615
      Left            =   1485
      Picture         =   "AddEdit.ctx":AB17
      Stretch         =   -1  'True
      ToolTipText     =   "Delete Record"
      Top             =   0
      Width           =   615
   End
   Begin VB.Image cmdEdit 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   615
      Left            =   750
      Picture         =   "AddEdit.ctx":AF59
      Stretch         =   -1  'True
      ToolTipText     =   "Change Record"
      Top             =   0
      Width           =   615
   End
   Begin VB.Image cmdAdd 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   615
      Left            =   0
      Picture         =   "AddEdit.ctx":D949
      Stretch         =   -1  'True
      ToolTipText     =   "Add New Record"
      Top             =   0
      Width           =   615
   End
   Begin VB.Image cmdSave 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   615
      Left            =   2235
      Picture         =   "AddEdit.ctx":F0FC
      Stretch         =   -1  'True
      ToolTipText     =   "Save"
      Top             =   0
      Width           =   615
   End
   Begin VB.Image cmdSave1 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   500
      Left            =   2235
      Picture         =   "AddEdit.ctx":11A65
      Stretch         =   -1  'True
      ToolTipText     =   "Save"
      Top             =   760
      Visible         =   0   'False
      Width           =   500
   End
   Begin VB.Image cmdAdd1 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   500
      Left            =   0
      Picture         =   "AddEdit.ctx":143CE
      Stretch         =   -1  'True
      ToolTipText     =   "Add New Record"
      Top             =   760
      Visible         =   0   'False
      Width           =   500
   End
   Begin VB.Image cmdEdit1 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   500
      Left            =   750
      Picture         =   "AddEdit.ctx":189A9
      Stretch         =   -1  'True
      ToolTipText     =   "Change Record"
      Top             =   760
      Visible         =   0   'False
      Width           =   500
   End
   Begin VB.Image cmdDelete1 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   500
      Left            =   1605
      Picture         =   "AddEdit.ctx":1B399
      Stretch         =   -1  'True
      ToolTipText     =   "Delete Record"
      Top             =   760
      Visible         =   0   'False
      Width           =   500
   End
   Begin VB.Image cmdClose1 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   500
      Left            =   3720
      MouseIcon       =   "AddEdit.ctx":1B7DB
      Picture         =   "AddEdit.ctx":1BC1D
      Stretch         =   -1  'True
      ToolTipText     =   "Exit"
      Top             =   760
      Visible         =   0   'False
      Width           =   500
   End
   Begin VB.Image cmdCancel1 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   500
      Left            =   2970
      Picture         =   "AddEdit.ctx":223E2
      Stretch         =   -1  'True
      ToolTipText     =   "Cancel"
      Top             =   760
      Visible         =   0   'False
      Width           =   500
   End
End
Attribute VB_Name = "AddEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
    Public Event cmdAdd()
    Public Event cmdEdit()
    Public Event cmdDelete()
    Public Event cmdSave()
    Public Event cmdCancel()
    Public Event cmdClose()

Private Sub cmdAdd_Click()
    RaiseEvent cmdAdd
End Sub

Private Sub cmdAdd_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If cmdAdd1.Visible = False Then
        SetColor
        cmdAdd1.Move cmdAdd.Left + 50, cmdAdd.Top + 50
        cmdAdd1.Visible = True
        cmdAdd.Visible = False
    End If
End Sub

Private Sub cmdAdd1_Click()
    RaiseEvent cmdAdd
End Sub

Private Sub cmdClose_Click()
    RaiseEvent cmdClose
End Sub

Private Sub cmdClose_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If cmdClose1.Visible = False Then
        SetColor
        cmdClose1.Move cmdClose.Left + 50, cmdClose.Top + 50
        cmdClose1.Visible = True
        cmdClose.Visible = False
    End If
End Sub

Private Sub cmdClose1_Click()
    RaiseEvent cmdClose
End Sub

Private Sub cmdDelete_Click()
    RaiseEvent cmdDelete
End Sub

Private Sub cmdDelete_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If cmdDelete1.Visible = False Then
        SetColor
        cmdDelete1.Move cmdDelete.Left + 50, cmdDelete.Top + 50
        cmdDelete1.Visible = True
        cmdDelete.Visible = False
    End If
End Sub

Private Sub cmdDelete1_Click()
    RaiseEvent cmdDelete
End Sub

Private Sub cmdEdit_Click()
    RaiseEvent cmdEdit
End Sub

Private Sub cmdEdit_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If cmdEdit1.Visible = False Then
        SetColor
        cmdEdit1.Move cmdEdit.Left + 50, cmdEdit.Top + 50
        cmdEdit1.Visible = True
        cmdEdit.Visible = False
    End If
End Sub

Private Sub cmdEdit1_Click()
    RaiseEvent cmdEdit
End Sub

Private Sub cmdCancel_Click()
    RaiseEvent cmdCancel
End Sub

Private Sub cmdCancel_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If cmdCancel1.Visible = False Then
        SetColor
        cmdCancel1.Move cmdCancel.Left + 50, cmdCancel.Top + 50
        cmdCancel1.Visible = True
        
        
        cmdCancel.Visible = False
    End If
End Sub

Private Sub cmdCancel1_Click()
    RaiseEvent cmdCancel
End Sub

Private Sub cmdSave_Click()
    RaiseEvent cmdSave
End Sub

Private Function SetColor()
    cmdAdd.Visible = True
    cmdEdit.Visible = True
    cmdDelete.Visible = True
    cmdSave.Visible = True
    cmdClose.Visible = True
    cmdCancel.Visible = True
    
    cmdAdd1.Visible = False
    cmdEdit1.Visible = False
    cmdDelete1.Visible = False
    cmdSave1.Visible = False
    cmdClose1.Visible = False
    cmdCancel1.Visible = False
End Function

Private Sub cmdSave_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If cmdSave1.Visible = False Then
        SetColor
        cmdSave1.Move cmdSave.Left + 50, cmdSave.Top + 50
        cmdSave1.Visible = True
        
        cmdSave.Visible = False
    End If
End Sub

Private Sub cmdSave1_Click()
    RaiseEvent cmdSave
End Sub

