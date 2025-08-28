VERSION 5.00
Begin VB.UserControl MastMenu 
   BackStyle       =   0  'Transparent
   ClientHeight    =   1215
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12330
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ScaleHeight     =   1215
   ScaleWidth      =   12330
   Begin VB.PictureBox PictStock 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   10560
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   11
      Top             =   0
      Width           =   975
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Stock Adjust."
         Height          =   495
         Left            =   120
         TabIndex        =   23
         Top             =   600
         Width           =   735
      End
   End
   Begin VB.PictureBox PictKot 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   9600
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   10
      Top             =   0
      Width           =   975
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Kot"
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   600
         Width           =   735
      End
   End
   Begin VB.PictureBox PictPurchase 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   8640
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   9
      Top             =   0
      Width           =   975
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Purchase Entry"
         Height          =   495
         Left            =   120
         TabIndex        =   21
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.PictureBox Picture9 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   7680
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   8
      Top             =   0
      Width           =   975
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Table "
         Height          =   255
         Left            =   120
         TabIndex        =   20
         Top             =   600
         Width           =   735
      End
   End
   Begin VB.PictureBox Picture8 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   6720
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   7
      Top             =   0
      Width           =   975
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Table "
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   720
         Width           =   735
      End
   End
   Begin VB.PictureBox PictEmployee 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   5760
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   6
      Top             =   0
      Width           =   975
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Emloyee"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   720
         Width           =   735
      End
   End
   Begin VB.PictureBox Pictoutlet 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   4800
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   5
      Top             =   0
      Width           =   975
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "outlet"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   720
         Width           =   735
      End
   End
   Begin VB.PictureBox PictMenu 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   3840
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   4
      Top             =   0
      Width           =   975
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Menu Defne"
         Height          =   495
         Left            =   120
         TabIndex        =   16
         Top             =   600
         Width           =   735
      End
   End
   Begin VB.PictureBox PictTax 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   2880
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   3
      Top             =   0
      Width           =   975
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Tax Structure"
         Height          =   495
         Left            =   0
         TabIndex        =   15
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.PictureBox PictTable 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   1920
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   2
      Top             =   0
      Width           =   975
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Table "
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   720
         Width           =   735
      End
   End
   Begin VB.PictureBox PictItem 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   960
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   1
      Top             =   0
      Width           =   975
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Product "
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   720
         Width           =   735
      End
   End
   Begin VB.PictureBox PictGrp 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   0
      ScaleHeight     =   1185
      ScaleWidth      =   945
      TabIndex        =   0
      Top             =   0
      Width           =   975
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Product Group"
         Height          =   495
         Left            =   120
         TabIndex        =   12
         Top             =   600
         Width           =   735
      End
   End
End
Attribute VB_Name = "MastMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Private Sub cmdItemGrp_Click()

End Sub

Private Sub PictGrp_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If PictItem.BackColor = vbWhite Then
        setcolor
        PictGrp.BackColor = vbYellow
    End If
End Sub

Private Sub PictItem_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If PictGrp.BackColor = vbWhite Then
        setcolor
        PictItem.BackColor = vbYellow
    End If
End Sub

Private Sub PictTable_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If PictTable.BackColor = vbWhite Then
        setcolor
        PictTable.BackColor = vbYellow
    End If
End Sub

Public Function setcolor()
    PictEmployee.BackColor = vbWhite
    PictGrp.BackColor = vbWhite
    PictItem.BackColor = vbWhite
    PictKot.BackColor = vbWhite
    PictMenu.BackColor = vbWhite
    Pictoutlet.BackColor = vbWhite
    PictPurchase.BackColor = vbWhite
    PictStock.BackColor = vbWhite
    PictTable.BackColor = vbWhite
    PictTax.BackColor = vbWhite
End Function
