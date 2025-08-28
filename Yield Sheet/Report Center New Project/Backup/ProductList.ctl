VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.UserControl ProductList 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   9390
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10725
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ScaleHeight     =   9390
   ScaleWidth      =   10725
   Begin VB.Frame FramePicture 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   13935
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5175
      Begin VB.OptionButton optItemAdd 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Add "
         Height          =   255
         Left            =   3120
         TabIndex        =   2
         Top             =   2040
         Value           =   -1  'True
         Width           =   735
      End
      Begin VB.OptionButton optItemLess 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Less"
         Height          =   255
         Left            =   3960
         TabIndex        =   1
         Top             =   2040
         Width           =   1215
      End
      Begin MSComctlLib.ImageList ImageListGrp 
         Left            =   2280
         Top             =   0
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         MaskColor       =   12632256
         _Version        =   393216
      End
      Begin MSComctlLib.ListView lvGrp 
         Height          =   1335
         Left            =   240
         TabIndex        =   3
         Top             =   600
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   2355
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         _Version        =   393217
         Icons           =   "ImageListGrp"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
      Begin MSComctlLib.ListView lvProd 
         Height          =   4455
         Left            =   240
         TabIndex        =   4
         Top             =   2400
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   7858
         Arrange         =   2
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         PictureAlignment=   3
         TextBackground  =   -1  'True
         _Version        =   393217
         Icons           =   "ImageListProd"
         SmallIcons      =   "ImageListProd"
         ColHdrIcons     =   "ImageListProd"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         NumItems        =   0
      End
      Begin MSComctlLib.ImageList ImageListProd 
         Left            =   3000
         Top             =   0
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         MaskColor       =   12632256
         _Version        =   393216
      End
      Begin VB.Line Line1 
         X1              =   120
         X2              =   120
         Y1              =   0
         Y2              =   9640
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Group"
         Height          =   255
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Product "
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   2040
         Width           =   1215
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   375
         Left            =   3000
         Stretch         =   -1  'True
         Top             =   0
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Line Line2 
         X1              =   120
         X2              =   10000
         Y1              =   120
         Y2              =   120
      End
   End
End
Attribute VB_Name = "ProductList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
