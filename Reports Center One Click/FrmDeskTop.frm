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
      Begin VB.Image ImageVehicle 
         Height          =   615
         Left            =   2160
         Picture         =   "FrmDeskTop.frx":030A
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
         Picture         =   "FrmDeskTop.frx":5AEC
         Stretch         =   -1  'True
         Top             =   6240
         Width           =   855
      End
      Begin VB.Image ImageLess 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":5F2E
         Stretch         =   -1  'True
         Top             =   5400
         Width           =   855
      End
      Begin VB.Image ImageSetup 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":6370
         Stretch         =   -1  'True
         Top             =   4680
         Width           =   855
      End
      Begin VB.Image ImageNum 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":BB52
         Stretch         =   -1  'True
         Top             =   3960
         Width           =   855
      End
      Begin VB.Image ImagePick 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":BE5C
         Stretch         =   -1  'True
         Top             =   3240
         Width           =   855
      End
      Begin VB.Image ImageDiscCoupons 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":C29E
         Stretch         =   -1  'True
         Top             =   2520
         Width           =   855
      End
      Begin VB.Image ImageFoodCoupons 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":68EC0
         Stretch         =   -1  'True
         Top             =   1800
         Width           =   855
      End
      Begin VB.Image ImageAccount 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":69302
         Stretch         =   -1  'True
         Top             =   1080
         Width           =   855
      End
      Begin VB.Image ImageRecipy 
         Height          =   615
         Left            =   1200
         Picture         =   "FrmDeskTop.frx":69744
         Stretch         =   -1  'True
         Top             =   360
         Width           =   855
      End
      Begin VB.Image ImageToutlet 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":69B86
         Stretch         =   -1  'True
         Top             =   6240
         Width           =   855
      End
      Begin VB.Image ImageTItem 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":69FC8
         Stretch         =   -1  'True
         Top             =   5400
         Width           =   855
      End
      Begin VB.Image ImageTEmployee 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":6F7AA
         Stretch         =   -1  'True
         Top             =   4680
         Width           =   855
      End
      Begin VB.Image ImageTTax 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":71B1C
         Stretch         =   -1  'True
         Top             =   3960
         Width           =   855
      End
      Begin VB.Image ImageTCurrency 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":CE73E
         Stretch         =   -1  'True
         Top             =   3240
         Width           =   855
      End
      Begin VB.Image ImageTAasdf 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":CFD88
         Stretch         =   -1  'True
         Top             =   2520
         Width           =   855
      End
      Begin VB.Image ImageTCoins 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":D01CA
         Stretch         =   -1  'True
         Top             =   1800
         Width           =   855
      End
      Begin VB.Image ImageTMenu 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":12CDEC
         Stretch         =   -1  'True
         Top             =   1080
         Width           =   855
      End
      Begin VB.Image ImageTTable 
         Height          =   615
         Left            =   240
         Picture         =   "FrmDeskTop.frx":12D22E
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
      Picture         =   "FrmDeskTop.frx":12D670
      Stretch         =   -1  'True
      Top             =   240
      Width           =   855
   End
   Begin VB.Image ImageRefresh 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":18A292
      Stretch         =   -1  'True
      Top             =   6120
      Width           =   735
   End
   Begin VB.Image ImageExit 
      Height          =   615
      Left            =   1440
      Picture         =   "FrmDeskTop.frx":18FA74
      Stretch         =   -1  'True
      Top             =   3840
      Width           =   855
   End
   Begin VB.Image ImageCustInf 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":196239
      Stretch         =   -1  'True
      Top             =   9120
      Width           =   855
   End
   Begin VB.Image ImageGraph 
      Height          =   615
      Left            =   1320
      Picture         =   "FrmDeskTop.frx":1985AB
      Stretch         =   -1  'True
      Top             =   4680
      Width           =   855
   End
   Begin VB.Image ImageAdd 
      Height          =   615
      Left            =   1320
      Picture         =   "FrmDeskTop.frx":1989ED
      Stretch         =   -1  'True
      Top             =   5520
      Width           =   855
   End
   Begin VB.Image ImageSync 
      Height          =   495
      Left            =   1560
      Picture         =   "FrmDeskTop.frx":1992B7
      Stretch         =   -1  'True
      Top             =   7080
      Width           =   495
   End
   Begin VB.Image ImagePrintRep 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":1A530E
      Stretch         =   -1  'True
      Top             =   8400
      Width           =   855
   End
   Begin VB.Image ImageSettlement 
      Height          =   615
      Left            =   1440
      Picture         =   "FrmDeskTop.frx":1B3ED2
      Stretch         =   -1  'True
      Top             =   3000
      Width           =   855
   End
   Begin VB.Image ImageDelete 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":210AF4
      Stretch         =   -1  'True
      Top             =   5280
      Width           =   735
   End
   Begin VB.Image ImagePrint 
      Height          =   615
      Left            =   240
      Picture         =   "FrmDeskTop.frx":210F36
      Stretch         =   -1  'True
      Top             =   3960
      Width           =   855
   End
   Begin VB.Image ImageInvoice 
      Height          =   615
      Left            =   480
      Picture         =   "FrmDeskTop.frx":216718
      Stretch         =   -1  'True
      Top             =   7680
      Width           =   855
   End
   Begin VB.Image ImageView 
      Height          =   615
      Left            =   240
      Picture         =   "FrmDeskTop.frx":27333A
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
      Picture         =   "FrmDeskTop.frx":273C04
      Stretch         =   -1  'True
      Top             =   6960
      Width           =   855
   End
   Begin VB.Image ImagePax 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":2793E6
      Stretch         =   -1  'True
      Top             =   3000
      Width           =   615
   End
   Begin VB.Image ImageBearer 
      Height          =   615
      Left            =   1440
      Picture         =   "FrmDeskTop.frx":279828
      Stretch         =   -1  'True
      Top             =   1920
      Width           =   615
   End
   Begin VB.Image ImageTable 
      Height          =   615
      Left            =   360
      Picture         =   "FrmDeskTop.frx":279C6A
      Stretch         =   -1  'True
      Top             =   1920
      Width           =   615
   End
   Begin VB.Image ImageCaptain 
      Height          =   495
      Left            =   1200
      Picture         =   "FrmDeskTop.frx":27A0AC
      Stretch         =   -1  'True
      Top             =   1080
      Width           =   495
   End
   Begin VB.Image ImageSelection 
      Height          =   495
      Left            =   240
      Picture         =   "FrmDeskTop.frx":27A4EE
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
