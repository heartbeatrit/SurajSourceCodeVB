VERSION 5.00
Begin VB.Form FrmDeskTop 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "s"
   ClientHeight    =   9735
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   9915
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9735
   ScaleWidth      =   9915
   Visible         =   0   'False
   Begin VB.Frame ImageToolBar 
      Caption         =   "Toolbar Image"
      Height          =   8055
      Left            =   4320
      TabIndex        =   0
      Top             =   720
      Width           =   4335
      Begin VB.Image Image37 
         Height          =   615
         Left            =   3120
         Stretch         =   -1  'True
         Top             =   6240
         Width           =   855
      End
      Begin VB.Image Image36 
         Height          =   615
         Left            =   3120
         Stretch         =   -1  'True
         Top             =   5400
         Width           =   855
      End
      Begin VB.Image Image35 
         Height          =   615
         Left            =   3120
         Stretch         =   -1  'True
         Top             =   4680
         Width           =   855
      End
      Begin VB.Image Image34 
         Height          =   615
         Left            =   3120
         Stretch         =   -1  'True
         Top             =   3960
         Width           =   855
      End
      Begin VB.Image Image33 
         Height          =   615
         Left            =   3120
         Stretch         =   -1  'True
         Top             =   3240
         Width           =   855
      End
      Begin VB.Image Image32 
         Height          =   615
         Left            =   3120
         Stretch         =   -1  'True
         Top             =   2520
         Width           =   855
      End
      Begin VB.Image Image31 
         Height          =   615
         Left            =   3120
         Stretch         =   -1  'True
         Top             =   1800
         Width           =   855
      End
      Begin VB.Image Image30 
         Height          =   615
         Left            =   3120
         Stretch         =   -1  'True
         Top             =   1080
         Width           =   855
      End
      Begin VB.Image Image29 
         Height          =   615
         Left            =   3120
         Stretch         =   -1  'True
         Top             =   360
         Width           =   855
      End
      Begin VB.Image ImageSelect 
         Height          =   615
         Left            =   2160
         Picture         =   "FrmDeskTop.frx":0000
         Stretch         =   -1  'True
         Top             =   6240
         Width           =   855
      End
      Begin VB.Image Image27 
         Height          =   615
         Left            =   2160
         Stretch         =   -1  'True
         Top             =   5400
         Width           =   855
      End
      Begin VB.Image Image26 
         Height          =   615
         Left            =   2160
         Stretch         =   -1  'True
         Top             =   4680
         Width           =   855
      End
      Begin VB.Image Image25 
         Height          =   615
         Left            =   2160
         Stretch         =   -1  'True
         Top             =   3960
         Width           =   855
      End
      Begin VB.Image Image24 
         Height          =   615
         Left            =   2160
         Stretch         =   -1  'True
         Top             =   3240
         Width           =   855
      End
      Begin VB.Image Image23 
         Height          =   615
         Left            =   2160
         Stretch         =   -1  'True
         Top             =   2520
         Width           =   855
      End
      Begin VB.Image Image22 
         Height          =   615
         Left            =   2160
         Stretch         =   -1  'True
         Top             =   1800
         Width           =   855
      End
      Begin VB.Image Image21 
         Height          =   615
         Left            =   2160
         Stretch         =   -1  'True
         Top             =   1080
         Width           =   855
      End
      Begin VB.Image Image20 
         Height          =   615
         Left            =   2160
         Stretch         =   -1  'True
         Top             =   360
         Width           =   855
      End
      Begin VB.Image ImageOther 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":030A
         Stretch         =   -1  'True
         Top             =   6240
         Width           =   855
      End
      Begin VB.Image ImageLess 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":074C
         Stretch         =   -1  'True
         Top             =   5400
         Width           =   855
      End
      Begin VB.Image ImageSetup 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":0B8E
         Stretch         =   -1  'True
         Top             =   4680
         Width           =   855
      End
      Begin VB.Image ImageNum 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":6370
         Stretch         =   -1  'True
         Top             =   3960
         Width           =   855
      End
      Begin VB.Image ImagePick 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":667A
         Stretch         =   -1  'True
         Top             =   3240
         Width           =   855
      End
      Begin VB.Image ImageDiscCoupons 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":6ABC
         Stretch         =   -1  'True
         Top             =   2520
         Width           =   855
      End
      Begin VB.Image ImageFoodCoupons 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":636DE
         Stretch         =   -1  'True
         Top             =   1800
         Width           =   855
      End
      Begin VB.Image ImageAccount 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":63B20
         Stretch         =   -1  'True
         Top             =   1080
         Width           =   855
      End
      Begin VB.Image ImageRecipy 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":63F62
         Stretch         =   -1  'True
         Top             =   360
         Width           =   855
      End
      Begin VB.Image ImageToutlet 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":643A4
         Stretch         =   -1  'True
         Top             =   6240
         Width           =   855
      End
      Begin VB.Image ImageTItem 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":647E6
         Stretch         =   -1  'True
         Top             =   5400
         Width           =   855
      End
      Begin VB.Image ImageTEmployee 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":69FC8
         Stretch         =   -1  'True
         Top             =   4680
         Width           =   855
      End
      Begin VB.Image ImageTTax 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":6C33A
         Stretch         =   -1  'True
         Top             =   3960
         Width           =   855
      End
      Begin VB.Image ImageTCurrency 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":C8F5C
         Stretch         =   -1  'True
         Top             =   3240
         Width           =   855
      End
      Begin VB.Image ImageTAasdf 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":CA5A6
         Stretch         =   -1  'True
         Top             =   2520
         Width           =   855
      End
      Begin VB.Image ImageTCoins 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":CA9E8
         Stretch         =   -1  'True
         Top             =   1800
         Width           =   855
      End
      Begin VB.Image ImageTMenu 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":12760A
         Stretch         =   -1  'True
         Top             =   1080
         Width           =   855
      End
      Begin VB.Image ImageTTable 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":127A4C
         Stretch         =   -1  'True
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.Image ImagePicture 
      Height          =   495
      Left            =   2880
      Stretch         =   -1  'True
      Top             =   480
      Width           =   615
   End
   Begin VB.Image ImageCashCount 
      Height          =   615
      Left            =   1080
      Picture         =   "FrmDeskTop.frx":127E8E
      Stretch         =   -1  'True
      Top             =   240
      Width           =   855
   End
   Begin VB.Image ImageRefresh 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":184AB0
      Stretch         =   -1  'True
      Top             =   6120
      Width           =   735
   End
   Begin VB.Image ImageExit 
      Height          =   615
      Left            =   1440
      Picture         =   "FrmDeskTop.frx":18A292
      Stretch         =   -1  'True
      Top             =   3840
      Width           =   855
   End
   Begin VB.Image ImageCustInf 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":190A57
      Stretch         =   -1  'True
      Top             =   9120
      Width           =   855
   End
   Begin VB.Image ImageGraph 
      Height          =   615
      Left            =   1320
      Picture         =   "FrmDeskTop.frx":192DC9
      Stretch         =   -1  'True
      Top             =   4680
      Width           =   855
   End
   Begin VB.Image ImageAdd 
      Height          =   615
      Left            =   1320
      Picture         =   "FrmDeskTop.frx":19320B
      Stretch         =   -1  'True
      Top             =   5520
      Width           =   855
   End
   Begin VB.Image ImageSync 
      Height          =   495
      Left            =   1560
      Picture         =   "FrmDeskTop.frx":193AD5
      Stretch         =   -1  'True
      Top             =   7080
      Width           =   495
   End
   Begin VB.Image ImagePrintRep 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":19FB2C
      Stretch         =   -1  'True
      Top             =   8400
      Width           =   855
   End
   Begin VB.Image ImageSettlement 
      Height          =   615
      Left            =   1440
      Picture         =   "FrmDeskTop.frx":1AE6F0
      Stretch         =   -1  'True
      Top             =   3000
      Width           =   855
   End
   Begin VB.Image ImageDelete 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":20B312
      Stretch         =   -1  'True
      Top             =   5280
      Width           =   735
   End
   Begin VB.Image ImagePrint 
      Height          =   615
      Left            =   240
      Picture         =   "FrmDeskTop.frx":20B754
      Stretch         =   -1  'True
      Top             =   3960
      Width           =   855
   End
   Begin VB.Image ImageInvoice 
      Height          =   615
      Left            =   480
      Picture         =   "FrmDeskTop.frx":210F36
      Stretch         =   -1  'True
      Top             =   7680
      Width           =   855
   End
   Begin VB.Image ImageView 
      Height          =   615
      Left            =   240
      Picture         =   "FrmDeskTop.frx":26DB58
      Stretch         =   -1  'True
      Top             =   4680
      Width           =   855
   End
   Begin VB.Image ImageEdit 
      Height          =   615
      Left            =   1440
      Stretch         =   -1  'True
      Top             =   6240
      Width           =   855
   End
   Begin VB.Image ImageSave 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":26E422
      Stretch         =   -1  'True
      Top             =   6960
      Width           =   855
   End
   Begin VB.Image ImagePax 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":273C04
      Stretch         =   -1  'True
      Top             =   3000
      Width           =   615
   End
   Begin VB.Image ImageBearer 
      Height          =   615
      Left            =   1440
      Picture         =   "FrmDeskTop.frx":274046
      Stretch         =   -1  'True
      Top             =   1920
      Width           =   615
   End
   Begin VB.Image ImageTable 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":274488
      Stretch         =   -1  'True
      Top             =   1920
      Width           =   615
   End
   Begin VB.Image ImageCaptain 
      Height          =   495
      Left            =   1200
      Picture         =   "FrmDeskTop.frx":2748CA
      Stretch         =   -1  'True
      Top             =   1080
      Width           =   495
   End
   Begin VB.Image ImageSelection 
      Height          =   495
      Left            =   240
      Picture         =   "FrmDeskTop.frx":274D0C
      Stretch         =   -1  'True
      Top             =   960
      Width           =   855
   End
End
Attribute VB_Name = "FrmDeskTop"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdDelete_Click()

End Sub

Private Sub Form_Load()
    Me.Height = 10
    Me.Width = 10
    Me.BackColor = FrmMain.BackColor
End Sub
