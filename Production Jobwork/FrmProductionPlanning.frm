VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "Mscomct2.ocx"
Begin VB.Form FrmProductionPlanning 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8505
   ClientLeft      =   780
   ClientTop       =   585
   ClientWidth     =   13335
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8505
   ScaleWidth      =   13335
   Begin VB.ComboBox cmbMachine 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   10200
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   75
      Tag             =   "PROD"
      Top             =   1080
      Visible         =   0   'False
      Width           =   2895
   End
   Begin VB.TextBox txtsrl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2160
      TabIndex        =   68
      Top             =   1500
      Width           =   1455
   End
   Begin VB.TextBox TxtLastSrl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2160
      TabIndex        =   67
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Frame frameproduct 
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4815
      Left            =   1560
      TabIndex        =   17
      Top             =   2280
      Visible         =   0   'False
      Width           =   10575
      Begin VB.CheckBox ChkClose 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "Close"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   4560
         TabIndex        =   72
         Top             =   3360
         Width           =   975
      End
      Begin VB.CheckBox ChkHold 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "On Hold"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   3000
         TabIndex        =   71
         Top             =   3360
         Width           =   975
      End
      Begin VB.CheckBox ChkCancel 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         Caption         =   "Cancel"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1440
         TabIndex        =   70
         Top             =   3360
         Width           =   975
      End
      Begin VB.Frame FrameCycle 
         BackColor       =   &H00CCB828&
         BorderStyle     =   0  'None
         Caption         =   "Frame3"
         Height          =   375
         Left            =   1800
         TabIndex        =   20
         Top             =   9480
         Visible         =   0   'False
         Width           =   3255
         Begin VB.Label lblcycle 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   12
               Charset         =   0
               Weight          =   900
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   2760
            TabIndex        =   22
            Top             =   480
            Width           =   615
         End
         Begin VB.Label Label27 
            BackStyle       =   0  'Transparent
            Caption         =   "Current Process Cycle"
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
            TabIndex        =   21
            Top             =   480
            Width           =   2535
         End
      End
      Begin VB.TextBox txtprodnarr 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   6240
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Tag             =   "PROD"
         Top             =   2760
         Width           =   4095
      End
      Begin VB.ComboBox cmbitemname 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1440
         Sorted          =   -1  'True
         TabIndex        =   1
         Tag             =   "PROD"
         Top             =   1200
         Width           =   5775
      End
      Begin VB.ComboBox cmbItemCode 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1440
         Sorted          =   -1  'True
         TabIndex        =   0
         Tag             =   "PROD"
         Top             =   720
         Width           =   2655
      End
      Begin VB.TextBox txtsno 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   19
         Tag             =   "PROD"
         Top             =   240
         Width           =   1335
      End
      Begin VB.ComboBox cmbunit2 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   4080
         TabIndex        =   18
         Tag             =   "PROD"
         Top             =   1680
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.ComboBox cmbreason 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4920
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Tag             =   "PROD"
         Top             =   8280
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.TextBox txtprodwonumber 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1440
         TabIndex        =   4
         Tag             =   "PROD"
         Top             =   2760
         Width           =   3495
      End
      Begin VB.PictureBox txtamt 
         Height          =   375
         Left            =   8640
         ScaleHeight     =   315
         ScaleWidth      =   1275
         TabIndex        =   23
         Tag             =   "PROD"
         Top             =   8280
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.PictureBox txtper 
         Height          =   375
         Left            =   4680
         ScaleHeight     =   315
         ScaleWidth      =   915
         TabIndex        =   24
         Tag             =   "PROD"
         Top             =   7920
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.PictureBox txtrate 
         Height          =   375
         Left            =   1800
         ScaleHeight     =   315
         ScaleWidth      =   1275
         TabIndex        =   2
         Tag             =   "PROD"
         Top             =   8280
         Visible         =   0   'False
         Width           =   1335
      End
      Begin XButtons.XButton cmdaccept 
         Height          =   465
         Left            =   8160
         TabIndex        =   43
         Top             =   4080
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "FrmProductionPlanning.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   460852
      End
      Begin XButtons.XButton cmddiscard 
         Height          =   465
         Left            =   9240
         TabIndex        =   44
         Top             =   4080
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Discard"
         Picture         =   "FrmProductionPlanning.frx":03D2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   460852
      End
      Begin SSLProd.numtxt txtqty2 
         Height          =   360
         Left            =   6000
         TabIndex        =   45
         Tag             =   "PROD"
         Top             =   1680
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   635
      End
      Begin SSLProd.numtxt txtconverter 
         Height          =   360
         Left            =   3480
         TabIndex        =   46
         Tag             =   "PROD"
         Top             =   1680
         Visible         =   0   'False
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   635
      End
      Begin SSLProd.allocation allocation 
         Height          =   2055
         Left            =   7320
         TabIndex        =   48
         Top             =   600
         Width           =   3015
         _ExtentX        =   4895
         _ExtentY        =   2990
      End
      Begin MSComCtl2.DTPicker DateSchedule 
         Height          =   375
         Left            =   1440
         TabIndex        =   62
         Top             =   2280
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Trebuchet MS"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   91750401
         CurrentDate     =   41290
      End
      Begin XButtons.XButton cmdProdAddon 
         Height          =   465
         Left            =   240
         TabIndex        =   74
         Top             =   4080
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&AddOn"
         Picture         =   "FrmProductionPlanning.frx":092C
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   460852
      End
      Begin SSLProd.numtxt TxtQty 
         Height          =   360
         Left            =   1440
         TabIndex        =   76
         Tag             =   "PROD"
         Top             =   1680
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   635
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   360
         TabIndex        =   69
         Top             =   3360
         Width           =   540
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Schedule"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   360
         TabIndex        =   63
         Top             =   2280
         Width           =   780
      End
      Begin VB.Label lblunit 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ".."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2760
         TabIndex        =   47
         Top             =   1700
         Width           =   120
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Cl.Stock"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4680
         TabIndex        =   39
         Top             =   240
         Width           =   735
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000007&
         X1              =   165
         X2              =   10410
         Y1              =   3960
         Y2              =   3960
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Narration"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5280
         TabIndex        =   37
         Top             =   2760
         Width           =   1095
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "Reason"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3480
         TabIndex        =   36
         Top             =   8280
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Rate"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   360
         TabIndex        =   35
         Top             =   8280
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Quantity"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   360
         TabIndex        =   34
         Top             =   1680
         Width           =   705
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   360
         TabIndex        =   33
         Top             =   1200
         Width           =   495
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Product"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   360
         TabIndex        =   32
         Top             =   720
         Width           =   645
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Serial No."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   360
         TabIndex        =   31
         Top             =   240
         Width           =   840
      End
      Begin VB.Label lblstock 
         BackStyle       =   0  'Transparent
         Caption         =   "...."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   5520
         TabIndex        =   30
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label labelqty 
         BackStyle       =   0  'Transparent
         Caption         =   "Qty 2"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5400
         TabIndex        =   29
         Top             =   1680
         Width           =   615
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Value"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7800
         TabIndex        =   28
         Top             =   8280
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "SO No."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   360
         TabIndex        =   27
         Top             =   2760
         Width           =   735
      End
      Begin VB.Label Label30 
         BackStyle       =   0  'Transparent
         Caption         =   "Per"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3960
         TabIndex        =   26
         Top             =   7920
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Allocation"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7320
         TabIndex        =   25
         Top             =   240
         Width           =   1935
      End
      Begin VB.Shape Shape11 
         BackStyle       =   1  'Opaque
         Height          =   3830
         Left            =   150
         Top             =   150
         Width           =   1215
      End
      Begin VB.Shape Shape10 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         BorderWidth     =   5
         FillColor       =   &H00FFFFFF&
         Height          =   4575
         Left            =   120
         Top             =   120
         Width           =   10335
      End
   End
   Begin VB.TextBox txtParentBatch 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   10080
      TabIndex        =   16
      Text            =   "Text1"
      Top             =   240
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.Frame framefooter 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   650
      Left            =   0
      TabIndex        =   13
      Top             =   7875
      Width           =   13425
      Begin XButtons.XButton cmdAddon 
         Height          =   420
         Left            =   120
         TabIndex        =   49
         Top             =   100
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   741
         ForeColor       =   0
         Caption         =   "Addon"
         Picture         =   "FrmProductionPlanning.frx":34C6
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   460822
      End
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   9960
         TabIndex        =   50
         Top             =   80
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "FrmProductionPlanning.frx":6060
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   460822
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12150
         TabIndex        =   51
         Top             =   80
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmProductionPlanning.frx":65BA
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   460822
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   11040
         TabIndex        =   52
         Top             =   75
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmProductionPlanning.frx":6B14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   460822
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   11040
         TabIndex        =   53
         Top             =   75
         Visible         =   0   'False
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "FrmProductionPlanning.frx":706E
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   460822
      End
      Begin VB.Line Line3 
         BorderColor     =   &H00000000&
         X1              =   -480
         X2              =   15000
         Y1              =   0
         Y2              =   0
      End
   End
   Begin VB.TextBox txtquickprod 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   5280
      TabIndex        =   12
      Text            =   "Text1"
      Top             =   120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.CommandButton cmdproddelete 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Delete"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2160
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   7500
      Width           =   975
   End
   Begin VB.CommandButton cmdprodchange 
      BackColor       =   &H00FFFFFF&
      Caption         =   "C&hange"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1200
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   7500
      Width           =   975
   End
   Begin VB.CommandButton cmdprodadd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&New Entry"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   0
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   7500
      Width           =   1215
   End
   Begin MSComCtl2.DTPicker DateDoc 
      Height          =   375
      Left            =   2160
      TabIndex        =   54
      Top             =   600
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   91750401
      CurrentDate     =   41290
   End
   Begin SSLProd.printdoc printdoc 
      Height          =   3735
      Left            =   6840
      TabIndex        =   60
      Top             =   3360
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   6588
   End
   Begin VB.TextBox TxtWoNumber 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   5280
      TabIndex        =   65
      Top             =   1080
      Width           =   3615
   End
   Begin VB.ComboBox CmbProcess 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   10200
      Style           =   2  'Dropdown List
      TabIndex        =   64
      Top             =   600
      Width           =   2895
   End
   Begin VB.ComboBox CmbStore 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   5280
      Style           =   2  'Dropdown List
      TabIndex        =   61
      Top             =   600
      Width           =   3615
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridproduct 
      Height          =   5415
      Left            =   0
      TabIndex        =   42
      Top             =   2040
      Width           =   13335
      _ExtentX        =   23521
      _ExtentY        =   9551
      _Version        =   393216
      FixedCols       =   0
      RowHeightMin    =   400
      BackColorFixed  =   12632256
      BackColorSel    =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton CmdExit1 
      Height          =   495
      Left            =   12860
      TabIndex        =   73
      Top             =   0
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   873
      ForeColor       =   0
      ImageLeft       =   5
      Picture         =   "FrmProductionPlanning.frx":75C8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   460962
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "Machine"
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
      Left            =   9240
      TabIndex        =   66
      Top             =   1080
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label28 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Last Serial Number"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   59
      Top             =   1080
      Width           =   1815
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Serial Number"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   58
      Top             =   1500
      Width           =   1335
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Planning Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   57
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label22 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sales Order"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   3960
      TabIndex        =   56
      Top             =   1080
      Width           =   1125
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Process"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   9240
      TabIndex        =   55
      Top             =   600
      Width           =   765
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Total Qty "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6840
      TabIndex        =   41
      Top             =   7560
      Width           =   1095
   End
   Begin VB.Label lblQty2 
      BackStyle       =   0  'Transparent
      Caption         =   "/ "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9480
      TabIndex        =   40
      Tag             =   "Total"
      Top             =   7560
      Width           =   1575
   End
   Begin VB.Shape Shape9 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape8 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape7 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape6 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape5 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape4 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape3 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Shape Shape1 
      Height          =   495
      Left            =   6120
      Top             =   4560
      Width           =   1215
   End
   Begin VB.Label lblQty 
      BackStyle       =   0  'Transparent
      Caption         =   ":- "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8160
      TabIndex        =   38
      Tag             =   "Total"
      Top             =   7560
      Width           =   1215
   End
   Begin VB.Line Line2 
      X1              =   3720
      X2              =   3720
      Y1              =   480
      Y2              =   2040
   End
   Begin VB.Label lblheading 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Production Planning"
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
      Height          =   270
      Left            =   120
      TabIndex        =   15
      Top             =   120
      Width           =   2250
   End
   Begin VB.Label lblentrymode 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Label25"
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
      Height          =   255
      Left            =   9600
      TabIndex        =   14
      Top             =   120
      Width           =   3015
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   13455
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Store"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   3960
      TabIndex        =   10
      Top             =   600
      Width           =   540
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Process/Operation"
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
      Left            =   2280
      TabIndex        =   6
      Top             =   240
      Width           =   2295
   End
   Begin VB.Label Label23 
      BackStyle       =   0  'Transparent
      Caption         =   "Quick Product"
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
      Left            =   3480
      TabIndex        =   11
      Top             =   120
      Visible         =   0   'False
      Width           =   1695
   End
End
Attribute VB_Name = "FrmProductionPlanning"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mDocNarr As String
    Dim mPQty As Double, mPQty2 As Double, mStore As String
    Dim msqlstr As String
    Dim rsStock As New ADODB.Recordset, rsItemCode As New ADODB.Recordset, rstemp As New ADODB.Recordset
    Dim rsAllocation As New ADODB.Recordset
    Dim rsAddon As New ADODB.Recordset
    Dim entrymodep As String
    Dim mRow As Integer, mRowSel As Integer, mColSel As Integer
        
    Public EntryMode As String, mprefix As String, mtype As String, mTxtQty1 As String, mTxtQty2 As String, mTxtQty3 As String, mLinkDocno1 As String
    Public mYearCode As String, msrl As String, mTempAlloc As String, mtempaddon As String, mBranch As String
    Dim mSno As String, i As Integer, x As Integer, mX As Integer
    Dim mProcess As String, mMachine As String, mLabour As String
    Dim mreason As String, mGodown As String, mDefGodown As String
    Dim mdefprocess As String, mdefgodowncode As String
    Dim mTempStock As String
    Dim mLastCycleStage As String, mCurrCycle As Integer
    Dim mLastCycle As Boolean, mWoParent As String
    Dim msOd As String, msThk As String, msLength As String
    Dim moOd As String, moThk As String, moLength As String
    Dim mLotQty As Currency, mLotQty2 As Currency, mWOReq As Boolean
    Dim mNegStock As String, mQcRequire As Boolean, mQcCheck As Boolean, mFetchWO As String
    Public mUnit2 As String
    
    'Printing
    Dim mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign1 As New ADODB.Recordset, rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency, mtable As String
    Dim mTableStk As String, mBatch As String, mFinalStore As String
    Dim mQtyLock As Boolean, mInkType As Boolean
    Dim mAutoTransfer As Boolean
    Public mToStore As String
    
    Public mTempItemAddon As String
    Dim mFinishItem As String
    'Private Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long

Private Sub allocation_LostFocus()
    lblstock.Caption = GetStock(cmbItemCode.text, CmbStore.text, "", allocation.AllocationString, TxtWoNumber.text)
End Sub

Private Sub cmbgodown_LostFocus()
    lblstock.Caption = GetStock(cmbItemCode.text, CmbStore.text, "", allocation.AllocationString, TxtWoNumber.text)
End Sub

Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
            Call comboboxaddfromdata(cmbitemname, "select name from itemmaster where flag='L' and Code = '" + cmbItemCode.text + "' order by name", "name")
            OpenRsView rsItemCode, "ItemMaster", "Code='" + cmbItemCode.text + "'", , "Name,Unit,Code"
            If rsItemCode.EOF = False Then
                cmbitemname.text = rsItemCode!Name
                lblunit.Caption = rsItemCode.Fields("unit")
                'If rsItemCode!QCReqd = True Then 'mQcCheck = True
                If UCase(entrymodep) = "ADD" Then
                    cmbitemname.text = rsItemCode.Fields("name")
                    Call allocation.GetData(cmbItemCode.text)
                    If allocation.mGridRow > 0 Then
                        allocation.GetFirstRow
                    Else
                        If mQtyLock = False Then TxtQty.SetFocus
                    End If
                End If
                FrmItemAddon.mItemCode = cmbItemCode.text
                FrmItemAddon.mSno = txtsno.text
                FrmItemAddon.SetData
            End If
            rsItemCode.Close
            cmbitemcode_Validate True
End Sub

Private Sub cmbitemcode_LostFocus()
            Call comboboxaddfromdata(cmbitemname, "select name from itemmaster where flag='L' and Code = '" + cmbItemCode.text + "' order by name", "name")
            OpenRsView rsItemCode, "ItemMaster", "Code='" + cmbItemCode.text + "'", , "Name,Unit,Code"
            If rsItemCode.EOF = False Then
                cmbitemname.text = rsItemCode!Name
                lblunit.Caption = rsItemCode.Fields("unit")
                'If rsItemCode!QCReqd = True Then 'mQcCheck = True
                If UCase(entrymodep) = "ADD" Then
                    cmbitemname.text = rsItemCode.Fields("name")
                    Call allocation.GetData(cmbItemCode.text)
                    If allocation.mGridRow > 0 Then
                        allocation.GetFirstRow
                    Else
                        If mQtyLock = False Then TxtQty.SetFocus
                    End If
                End If
                FrmItemAddon.mItemCode = cmbItemCode.text
                FrmItemAddon.mSno = txtsno.text
                FrmItemAddon.SetData
            End If
            rsItemCode.Close
            cmbitemcode_Validate True
End Sub

Private Sub cmbitemcode_Validate(Cancel As Boolean)
    lblstock.Caption = GetStock(cmbItemCode.text, CmbStore.text, "", allocation.AllocationString, TxtWoNumber.text)
    Dim mFindSecond As String
    mFindSecond = FindValue("select unit1code from unitconversion where code='" + cmbItemCode.text + "'")
    If mFindSecond <> "" Then
        Call comboboxaddfromdata(cmbunit2, "select unit1code from unitconversion where code='" + cmbItemCode.text + "'", "unit1code")
        txtconverter.Visible = True
        txtqty2.Visible = True
        labelqty.Visible = True
        cmbunit2.Visible = True
        cmbunit2.ListIndex = 0
    Else
        txtconverter.Visible = False
        txtqty2.Visible = True
        labelqty.Visible = False
        cmbunit2.Visible = True
    End If
    
End Sub

Private Sub cmbitemname_Click()
    'If gKnack = False Then Exit Sub
    cmbItemCode.text = FindValue("Select IsNull(Code,'') From ItemMaster where Name='" + cmbitemname.text + "'")
    'If cmbItemCode.text <> "" Then cmbitemcode_Click
End Sub

Private Sub cmbitemname_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And gKnack = False Then
        cmbitemcode_Validate True
    End If
End Sub


Private Sub cmbStore_Click()
    Dim mDefStr As String
    mDefStr = FindValue("select code from Stores where name='" + CmbStore.text + "' and branch='" + gBranch + "'")
    'CmbProcess.text = ("select Name from ProcessMas where Store='" + mDefStr + "'")
    'Call comboboxaddfromdata(CmbProcess, "Select name from ProcessMas where Store='" + mDefStr + "' order by Name", "Name")
    ComboDataSelect CmbProcess, FindValue("Select Name from ProcessMaster Where Store  = '" + mDefStr + "'")
    Call comboboxaddfromdata(cmbMachine, "Select name from machines where branch='" + gBranch + "' order by Name", "Name")
End Sub

Private Sub cmbunit2_KeyPress(KeyAscii As Integer)
    cmbunit2.text = ""
    Call allocation.UnitConvertion(cmbItemCode.text, mtype, mprefix, msrl, txtsno.text, TxtQty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, False)
End Sub

Private Sub cmdaddon_Click()
    FrmAddon.Show vbModal
End Sub

Private Sub cmdcancel_Click()
    CmbStore.Enabled = True
    'CmbProcess.Enabled = False
    TxtWoNumber.Enabled = True
    TxtWoNumber.text = ""
    DeleteData mTempStock, ""
    DeleteData mTempItemAddon, ""
    Call griddataentrysetting("Production", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code order by a.sno", gridproduct)
End Sub

Private Sub CmdExit1_Click()
    DropTable mTempItemAddon
    DropTable mTempStock
    DropTable mTempAlloc
    Unload FrmTimeValidate
    Unload FrmItemAddon
    Unload frmmain
    Unload FrmAddon
    Unload frmpickdata
    Unload FrmProductionPlanning
    
End Sub

Private Sub cmdprint_Click()
    printdoc.getdesigndata gSubtype
    printdoc.Top = (FrmProductionPlanning.Height - printdoc.Height) / 2
    printdoc.Left = (FrmProductionPlanning.Width - printdoc.Width) / 2
    printdoc.Visible = True
End Sub

Private Sub cmdprodaddon_Click()
    If cmbItemCode.text = "" Then
        MsgBox gSal + " Please select item code first", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    With FrmItemAddon
        .mItemCode = cmbItemCode.text
        .mSno = txtsno.text
        .SetData
        .mQty = Val(TxtQty.text)
        .mqty2 = Val(txtqty2.text)
        .mAllocStr = allocation.AllocationValue
        .mAllocWithUpdate = ""
        
        .Show vbModal
        If .mUpdateQty <> 0 Then TxtQty.text = .mUpdateQty
        If .mUpdateQty2 <> 0 Then txtqty2.text = .mUpdateQty2
        If .mAllocWithUpdate <> "" Then allocation.SetAllocationValue .mAllocWithUpdate
    End With
End Sub
Private Sub cmdprodchange_Click()
    mSno = gridproduct.TextMatrix(gridproduct.RowSel, 1)
    If mSno = "" Then Exit Sub
    Dim rsstockMore As New ADODB.Recordset
    Dim rsItemAddon As New ADODB.Recordset
    
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select * from " + mTempStock + " where sno='" + mSno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    rsItemAddon.Open "select * from " + mTempItemAddon + " where sno='" + mSno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    
    If rsStock.EOF = False Then
        entrymodep = "Edit"
        frameproduct.Visible = True
        txtsno.text = rsStock!sno
        cmbItemCode.text = rsStock!Code
'        If rsstockMore.EOF <> True Then
'            ComboDataSelect CmbProMachine, rsstockMore!Machinecode
'        End If
        cmbItemCode.Locked = True
        cmbItemCode.Enabled = False
        Call allocation.GetData(cmbItemCode.text)
        cmbitemcode_Validate False
        Call allocation.editdata(rsStock)
        cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
        
        Call TxtQty.GetData(Abs(rsStock!Qty))
        Call txtqty2.GetData(Abs(rsStock!Qty2))
        lblunit.Caption = FindValue("Select IsNull(Unit,'') From ItemMaster where Code='" + rsStock!Code + "'")
     
        mGodown = FindValue("select name from stores where code='" + rsStock!Store + "' and branch='" + gBranch + "'")
        If mGodown <> "" Then CmbStore.text = mGodown
        txtprodnarr.text = rsStock!Narr
        
        txtprodwonumber.text = rsStock!Wonumber
        
        If mQtyLock = True Then TxtQty.enableyesno False
        'If mAutoTransfer = True Then cmdTransfer.Tag = rsStock!QtyEqsn
        allocation.PickDataFromTable rsStock
        'If mAutoTransfer = True Then cmdTransfer.Enabled = True
        'If gCompany = "PARIKH" Or gCompany = "KNACK" Then cmdbatch.Enabled = False
        lblstock.Caption = GetStock(rsStock!Code, "", rsStock!Store, allocation.AllocationString, TxtWoNumber.text)
    End If
    rsStock.Close
    mTxtQty1 = Val(TxtQty.text)
End Sub

Private Sub cmdProdDelete_Click()
    mSno = gridproduct.TextMatrix(gridproduct.RowSel, 1)
    DeleteData mTempStock, "", " Sno='" + mSno + "'"
    Call griddataentrysetting("DataEntry - MFG Process", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code inner join stores on stores.code=a.store and stores.branch='" + gBranch + "' order by sno", gridproduct)
End Sub

Private Sub cmdProductDetail_Click()
    FrmProductionPlanning.Tag = TxtWoNumber.text
    FrmProductionPlanning.Show vbModal
End Sub

Private Sub DateDoc_Validate(Cancel As Boolean)
    'DateDoc.GetmDate
'    If CheckPeriodLock(mType, Format(DateDoc.mDate, "dd-mmm-yyyy")) = True Then
'        DateDoc.datesetfocus
'        Exit Sub
'    End If
End Sub

Private Sub Form_Load()
    frmmain.MousePointer = vbDefault
    formcenter FrmProductionPlanning
    DateDoc.Value = Format(Now, "dd-mmm-yyyy")
    DateSchedule.Value = Format(Now, "dd-mmm-yyyy")
    mToStore = GetToStoreCode(gType)
    mtype = gType
    mprefix = gPrefix
    mprefix = gPrefix
    EntryMode = gEntrymode
    
    mAutoTransfer = False
    If UCase(gEntrymode) = "EDIT" Then
        msrl = gSrl
        mprefix = gPrefix
        mYearCode = gYearcode
        mBranch = gBranch
        mtype = gType
    ElseIf UCase(gEntrymode) = "DELETE" Then
        cmdSave.Caption = "Delete"
    End If
    
    'Modify by Ritesh on 27-Jul-2011
    Call comboboxaddfromdata(CmbStore, "Select name from stores where branch='" + gBranch + "'  order by Name", "Name")
    Call comboboxaddfromdata(CmbProcess, "Select name from ProcessMaster order by Name", "Name")
    
    Call txtboxtextblank(FrmProductionPlanning)
    Call griddataentryheadingset("Production", gridproduct)
    ' add by pankaj for
    TxtLastSrl.text = FindValue("Select Max(Srl) from Production where Branch='" + gBranch + "' and Prefix='" + gPrefix + "' and Type='" + gType + "'")
    
    defaultvariable
    
    
    'If cmbprocess.ListCount <> 0 Then cmbprocess.ListIndex = 0
    mTempStock = TempFileCreate("Production", "")
    mTempAlloc = tempfileallocation
    mTempItemAddon = TempFileCreate("Addon@D", "")
    FrmItemAddon.mtempaddon = mTempItemAddon
    
    Load FrmAddon
    FrmAddon.msubtype = gSubtype
    FrmAddon.mtype = gType
    FrmAddon.SetData
    
    'mTempStockMore = TempFileCreate("StockMore", "")
    'cmbshift.ListIndex = 0
    If UCase(gEntrymode) <> "ADD" Then GetDataEdit
    frmmain.MousePointer = vbDefault
    mInkType = False
    If Dir(App.Path + "\TfatInkType.Inf") <> "" Then
        Dim mStr As String
        mStr = ReadFile(App.Path + "\TfatInkType.Inf", "")
        If InStr(mStr, mtype) <> 0 Then mInkType = True
    End If
        
    If Dir(App.Path + "\TfatMfgTimeValidate.Inf") <> "" Then
        Dim mFile As String
        mFile = ReadFile(App.Path + "\TfatMfgTimeValidate.Inf", "")
        'If InStr(mFile, gType) <> 0 Then cmdTimeValidate.Visible = True
        'Load frmTimeValidate
    End If
    
'     Load FrmItemAddon
'    FrmItemAddon.mtempaddon = mTempItemAddon
'    FrmItemAddon.msubtype = gSubtype
'    FrmItemAddon.mType = gType
'
'    Load FrmAddon
'    FrmAddon.msubtype = gSubtype
'    FrmAddon.mType = gType
'    FrmAddon.SetData
    
    If lblQty.Caption = ":- " Then lblQty.Caption = "--Not Calc--"
    If lblQty2.Caption = "/ " Then lblQty2.Caption = "--Not Calc--"
       
End Sub

Private Sub Form_Activate()
    
    'If gCompany = "PARIKH" Or gCompany = "KNACK" Then cmdTransfer.Visible = True
    'If gCompany = "PARIKH" Then optwastage.Enabled = False
    lblentrymode.Caption = gEntrymode + " Mode"
    DateDoc.SetFocus
    'cmdTimeValidate.Visible = False
End Sub
Private Sub allocation_nextsetfocus()
    If mQtyLock = False Then TxtQty.SetFocus
End Sub

Private Sub cmdaccept_Click()
    If Val(TxtQty.text) = 0 Then
        MsgBox "Dear " + gUser + ",Qty not entered", vbOKOnly + vbInformation
        TxtQty.SetFocus
        Exit Sub
    End If
    
    If cmbItemCode.text = "" Then
        cmbItemCode.SetFocus
        Exit Sub
    End If
    If cmbitemname.text = "" Then
        cmbitemname.SetFocus
        Exit Sub
    End If
    
    If TxtQty.text = 0 Then
        If mQtyLock = False Then TxtQty.SetFocus
    End If
    If lblunit.Caption = "" Then
        MsgBox "Dear User, Please check product unit not found", vbOKOnly + vbInformation
        Exit Sub
    End If
        
    allocation.CheckBlankGrid
    
    If allocation.mblankgrid = True Then
        MsgBox "Dear User, Allocation not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If mFetchWO = "True" Then
        If txtprodwonumber.text = "" And gCompany <> "SURAJ" Then
            MsgBox gUser + ", Workorder not selected", vbOKOnly + vbInformation
            TxtWoNumber.SetFocus
            Exit Sub
        End If
    End If
    If mInkType = False Then
        If gCompany = "PARIKH" And Val(txtParentBatch.ToolTipText) < Val(TxtQty.text) And mAutoTransfer = False And gKnack = False Then
            MsgBox "Dear " + gUser + ", You can not produce more then qty. then mother qty.", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    mTxtQty1 = FindValue("Select Isnull(Qty,0) from Ordersstk where Branch='" + gBranch + "' and Yearcode+Type+prefix+sno+srl='" + txtprodwonumber.text + "'")
    mTxtQty2 = FindValue("Select Isnull(SUM(Qty),0) from Production where Branch='" + gBranch + "' and WONumber='" + txtprodwonumber.text + "'")
    mTxtQty3 = Val(mTxtQty1) - Val(mTxtQty2)
    If TxtWoNumber.text <> "" Then
        If UCase(gEntrymode) = "ADD" Then
            If Val(TxtQty.text) > Val(mTxtQty3) Then
                MsgBox "Entered Qty More then Orders Pending", vbOKOnly + vbInformation
                TxtQty.SetFocus
                Exit Sub
            End If
        Else
            If Val(TxtQty.text) > Val(mTxtQty3 + TxtQty.text) Then
                MsgBox "Entered Qty More then Orders Pending", vbOKOnly + vbInformation
                TxtQty.SetFocus
                Exit Sub
            End If
        End If
    End If
    If FrmItemAddon.CheckValidations() = False Then Exit Sub
    
    Dim mdec As Integer
    Dim mdec2 As Integer
    mdec = Val(FindValue("select NoOfDecimal from unitmaster where ShortName='" + lblunit.Caption + "'"))
    mdec2 = Val(FindValue("select NoOfDecimal from unitmaster where ShortName='" + cmbunit2.text + "'"))
    If entrymodep = "Add" Then
        gridproduct.Rows = gridproduct.Rows + 1
        mRowSel = gridproduct.Rows - 2
    End If
    Call lockcontroltagwise(FrmProductionPlanning, True, "")
        Dim mProc As String, mStor As String
        rsStock.CursorLocation = adUseClient
        If entrymodep = "Add" Then
            rsStock.Open "select * from " + mTempStock + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            rsStock.AddNew
        Else
            rsStock.Open "select * from " + mTempStock + " where sno='" + txtsno.text + "'", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
            If rsStock.RecordCount = 0 Then
                rsStock.Close
                rsStock.CursorLocation = adUseClient
                rsStock.Open "select * from " + mTempStock + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
                rsStock.AddNew
            End If
        End If
        Dim rsBatch As New ADODB.Recordset
        OpenRsView rsBatch, "", "", "Select * From Ordersstk where Branch='" + gBranch + "' and Yearcode+Type+prefix+sno+srl in ('" + txtprodwonumber.text + "') And Left(Authorise,1)='A'"
        msrl = FindDocno("select isnull(max(srl),'') as srl from Production where Branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "'")
        mStor = FindValue("Select Code from Stores where Branch='" + gBranch + "' and name = '" + CmbStore.text + "'")
        With rsStock
            
           
                                Call NullValueChange(rsStock)
                                !Qty2 = Val(txtqty2.text)
                                !rATEON = 0
                                !srl = msrl
                                !sno = txtsno.text
                                !Docdate = Format(DateDoc.Value, "dd-mmm-yyyy")
                                !Store = mStor
                                !Qty = Val(TxtQty.text)
                                !MainType = "IV"
                                !SubType = "PP"
                                !Type = gType
                                !Prefix = gPrefix
                                !Narr = txtprodnarr.text
                                !Branch = gBranch
                                !zQty = Val(TxtQty.text)
                                !DelyDate = Format(DateSchedule.Value, "dd-mmm-yyyy")
                                !CancFlag = "N"
                                !Code = cmbItemCode.text
                                !allocation = ""
                                !LastUpdateOn = Format(DateDoc.Value, "dd-mmm-yyyy")
                                !CreatedOn = Format(DateDoc.Value, "dd-mmm-yyyy")
                                !Authorise = "A00"
                                !AuthIds = gUser
                                '!xColurs = rsBatch!xColurs
                                '!xClrcat = rsBatch!xClrcat
                                '!xQlty = rsBatch!xQlty
                                '!xcatno = rsBatch!xcatno
                                '!xQuality = rsBatch!xQuality
                                '!xColours = rsBatch!xColours
                                !CloseFlag = IIf(ChkClose.Value = True, 1, 0)
                                !HoldFlag = IIf(ChkHold.Value = True, 1, 0)
                                !CycleNo = IIf(ChkCancel.Value = True, 1, 0)
                                !Deleted = 0
                                !EndDt = Format(DateDoc.Value, "dd-mmm-yyyy")
                                !StartDt = Format(DateDoc.Value, "dd-mmm-yyyy")
                                If TxtWoNumber.text <> "" Then
                                    !TotalAmt = Val(TxtQty.text) * Val(rsBatch!Rate)
                                Else
                                    !TotalAmt = 0
                                End If
                                !TotalQty = Val(TxtQty.text)
                                !CancReason = ""
                                !CloseReason = ""
                                !HoldReason = ""
                                !TouchValue = TouchValueGet
                                !Yearcode = gYearcode
                                '!xRST = rsBatch!xRST
                                !factor = 1
                                !HWSerial = gHWSerial
                                !ShortNote = ""
                                !ChgPer1 = 0
                                !ChgAmt1 = 0
                                !ChgPer2 = 0
                                !ChgAmt2 = 0
                                !ChgPer3 = 0
                                !ChgAmt3 = 0
                                !ChgPer4 = 0
                                !ChgAmt4 = 0
                                !ChgPer5 = 0
                                !ChgAmt5 = 0
                                '!xGrade = rsBatch!xGrade
                                '!xCategory = rsBatch!xCategory
                                !Dim1 = 0
                                !Dim2 = 0
                                !Dim3 = 0
                                !touchdate = Format(DateDoc.Value, "dd-mmm-yyyy")
                                !Wonumber = txtprodwonumber.text
                                !HWSerial2 = gHWSerial2
                                !Locked = 0
                                !ZQty1 = !zQty
                                !zQty2 = !zQty
                                !zQty3 = !zQty
                                !FirstSNo = "1"
                                !QtyEqsn = ""
                                !Unit = FindValue("Select Unit from ItemMaster where Code='" + cmbItemCode.text + "'")
                                !Unit2 = !Unit
                                If TxtWoNumber.text <> "" Then
                                    !DeliveryDate = rsBatch!DeliveryDate
                                Else
                                    !DeliveryDate = Format(DateDoc.Value, "dd-mmm-yyyy")
                                End If
                                !EnteredBy = gUser
                                !Planned = True
                                '!xBrand = rsBatch!xBrand
                                !RevDate = Format(DateDoc.Value, "dd-mmm-yyyy")
                                !RevNo = ""
                                
            Call allocation.SaveData(rsStock)
            
            .Update
        End With
        rsStock.Close
            
        Call griddataentrysetting("Production", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code order by a.sno", gridproduct)
        frameproduct.Visible = False
   
    lblQty.Caption = ":- "
    lblQty2.Caption = "/ "
    lblQty.Caption = lblQty.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
    lblQty2.Caption = lblQty2.Caption + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
    CmbStore.Enabled = False
    CmbProcess.Enabled = False
    TxtWoNumber.Enabled = False
End Sub

Private Sub cmddiscard_Click()
    frameproduct.Visible = False
    If UCase(gEntrymode) = "ADD" Then
        Call lockcontroltagwise(FrmProductionPlanning, True, "")
    End If
    cmdprodadd.SetFocus
End Sub

Private Sub cmdexit_Click()
    DropTable mTempItemAddon
    DropTable mTempStock
    DropTable mTempAlloc
    
    
    Unload frmpickdata
    Unload FrmAddon
    Unload FrmItemAddon
    Unload FrmProductionPlanning
    Unload frmmain
End Sub
Private Sub cmdprodadd_Click()
    
    Dim mR1Code As String, mN1Code As String
    cmbItemCode.Enabled = True
    cmbItemCode.Locked = False
    
    If TxtWoNumber.text <> "" Then
        Call comboboxaddfromdata(cmbItemCode, "select code from itemmaster where flag='L' And Left(GroupTree,6)  in ('000004','000001','000003','000005') And Code in (Select Code From Workorder Where Type+Prefix+Sno+Srl = '" + TxtWoNumber.text + "') Order by Code", "code")
        Call comboboxaddfromdata(cmbitemname, "select Name from itemmaster where flag='L' And Left(GroupTree,6)  in ('000004','000001','000003','000005') And Code in (Select Code From Workorder Where Type+Prefix+Sno+Srl = '" + TxtWoNumber.text + "') Order by Name", "Name")
    Else
    
        Call comboboxaddfromdata(cmbItemCode, "select code from itemmaster where flag='L' Order by Code", "code")
        Call comboboxaddfromdata(cmbitemname, "select Name from itemmaster where flag='L' Order by Name", "Name")
        
    End If
    allocation.BlankGrid
    mQcCheck = False
    
    Call lockcontroltagwise(FrmProductionPlanning, False, "")
     'This Validation Added BY ritesh for atlas plastic Qc Check from workorder addon On Date 30th Dec 2012
    
    entrymodep = "Add"
    frameproduct.Top = (FrmProductionPlanning.Height - frameproduct.Height) / 2
    frameproduct.Left = (FrmProductionPlanning.Width - frameproduct.Width) / 2
    frameproduct.Visible = True
    Call txtboxtextblanktagwise(FrmProductionPlanning, "PROD")
   
    mSno = FindValue("select isnull(max(sno),'') as sno from " + mTempStock)
    txtsno.text = FindSno(mSno)
   
    If mQtyLock = True Then TxtQty.enableyesno False
    
    If gCompany <> "SURAJ" Then
        If TxtWoNumber.text <> "" Then txtprodwonumber.text = TxtWoNumber.text
        If txtprodnarr.text = "" Then txtprodnarr.text = mLinkDocno1
    End If
    
    If mFetchWO = "False" And TxtWoNumber.text = "" Then
        Call comboboxaddfromdata(cmbItemCode, "select code from itemmaster where flag='L' order by code", "Code")
        ComboDataSelect cmbitemname, FindValue("Select Name from Itemmaster where Code = ('" + cmbItemCode.text + "')")
        cmbItemCode = ""
        cmbitemname = ""
    ElseIf TxtWoNumber.text <> "" Then
        ComboDataSelect cmbItemCode, FindValue("Select Code from Workorder where Type+Prefix+Sno+srl in ('" + TxtWoNumber.text + "')")
        ComboDataSelect cmbitemname, FindValue("Select Name from Itemmaster where Code = ('" + cmbItemCode.text + "')")
    End If
        cmdProdAddon.Visible = True
        cmbunit2.text = ""
        Call TxtQty.GetData(0)
        Call txtqty2.GetData(0)
        cmbItemCode.SetFocus
End Sub
Private Sub cmdSave_Click()
    If cmdSave.Caption = "Delete" Then
        cmdprodadd.Enabled = False
        cmdprodchange.Enabled = False
        cmdproddelete.Enabled = False
        cmdPrint.Enabled = False
        cmdCancel.Enabled = False
        cmdAddon.Enabled = False
        DeleteTransaction
        Exit Sub
    End If
       
'    If CheckPeriodLock(mType, DateDoc.mDate) = True Then
'        DateDoc.datesetfocus
'        Exit Sub
'    End If
'
    If CmbProcess.text = "" Then
        MsgBox "Dear " + gUser + ", Please select Process & Machine No.", vbOKOnly + vbInformation
        Exit Sub
    End If
    
'    If cmbMachine.ListIndex = -1 Then
'        MsgBox "Dear " + gUser + ", Machine Not selected", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    
    If gridproduct.Rows > 1 And gridproduct.TextMatrix(1, 1) = "" Then
        MsgBox "Dear " + gUser + ", No product detail entered", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    
    
    If FrmAddon.CheckValidations() = False Then Exit Sub
    
    If gCompany = "PARIKH" Then
        Dim mNo As Integer
        mNo = Val(FindValue("Select count(*) from " + mTempStock + " where Ltrim(Rtrim(Batch))='' And Qty<0"))
        If mNo > 0 Then
            MsgBox "Batch no. not entered in sr." + CStr(mNo) + ". Can't Accept", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    
    If mNegStock = "R" And gCompany <> "SURAJ" Then
        Dim mAllocStr As String
        OpenRsView rsStock, mTempStock, "1=2"
        If rsStock.Fields.Count <> 0 Then
            For i = 0 To rsStock.Fields.Count - 1
                If Left(UCase(rsStock.Fields(i).Name), 1) = "X" Then mAllocStr = mAllocStr + rsStock.Fields(i).Name + ","
            Next
        End If
        rsStock.Close
        If mAllocStr <> "" Then mAllocStr = "," + Mid(mAllocStr, 1, Len(mAllocStr) - 1)
        
        OpenRsView rsStock, "", , "Select Code,Store,sum(Abs(Qty)) as Qty " + mAllocStr + " from " + mTempStock + " Where Qty<0 group by Code,Store" + mAllocStr + " order by Code"
        With rsStock
            If .EOF = False Then
                .MoveFirst
                Do While .EOF = False
                    If GetNegStockItem(mNegStock, rsStock!Code) <> "" Then
                        mAllocStr = ""
                        For i = 0 To rsStock.Fields.Count - 1
                            If Left(UCase(rsStock.Fields(i).Name), 1) = "X" Then mAllocStr = mAllocStr + rsStock.Fields(i).Name + "='" + rsStock.Fields(i).Value + "' And "
                        Next
                        If mAllocStr <> "" Then mAllocStr = Mid(mAllocStr, 1, Len(mAllocStr) - 4)
                        
                        If Val(rsStock!Qty) > GetStock(!Code, "", !Store, mAllocStr, TxtWoNumber.text) Then
                            MsgBox "Dear " + gUser + ", Stock goes Negative(-) in Code " + !Code, vbOKOnly + vbInformation
                            If mNegStock = "R" Then Exit Sub
                        End If
                    End If
                    .MoveNext
                Loop
            End If
        End With
        rsStock.Close
    End If
    'Stock Reservation
    If Dir(App.Path + "\TfatStockReservation.Inf") <> "" Then
        OpenRsView rsStock, mTempStock, " Qty<0"
        If rsStock.RecordCount > 0 Then
            If FindValue("Select IsNull(Batch,'') from StockReserveBatch where Code='" + rsStock!Code + "' and Batch='" + rsStock!Batch + "' and Branch='" + gBranch + "' and Prefix='" + Left(rsStock!Wonumber, 11) + "' and Type='" + Mid(rsStock!Wonumber, 12, 3) + "' and Prefix='" + Mid(rsStock!Wonumber, 15, 8) + "' and Srl='" + Right(rsStock!Wonumber, 6) + "'") = "" Then
                MsgBox "Batch No." + rsStock!Batch + " is not reserve for selected work order no. Can't Accept...", vbOKOnly + vbInformation
                rsStock.Close
                Exit Sub
            End If
        End If
        rsStock.Close
    End If
    
    If gCompany = "PARIKH" And mInkType = True And UCase(mtype) <> "MIC" And gKnack = False Then
        If Val(FindValue("Select Abs(sum(Qty)) from " + mTempStock + " where Qty<0")) <> Val(FindValue("Select Abs(sum(Qty)) from " + mTempStock + " where Qty>0")) Then
            MsgBox gUser + ", Mfg & Consume qty. not match. Can't Accept", vbOKOnly + vbInformation
            Exit Sub
        End If
    ElseIf gCompany = "PARIKH" And mInkType = True And UCase(mtype) = "MIC" And gKnack = False Then
        If Val(FindValue("Select Abs(sum(Qty)) from " + mTempStock + " where Qty>0")) <> Val(FindValue("Select Abs(sum(Qty)) from " + mTempStock + " where Qty>0")) <> 0 Then
            MsgBox gUser + ", Mfg Entry not allowed in this type. Can't Accept", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
           
    If UCase(EntryMode) = "ADD" Then
        mprefix = gPrefix
        'mprefix = getprefix("M", DateDoc.mDocDate)
        txtsrl.text = FindDocno("select isnull(max(srl),'') as srl from Production where Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
        msrl = txtsrl.text
    End If
    SaveData
    If UCase(EntryMode) = "ADD" Then
        TxtWoNumber.text = ""
        'cmbprodmachine.ListIndex = -1
        TxtWoNumber.Enabled = True
        mLinkDocno1 = ""
        'TxtStartSrNo.text = ""
        'TxtEndSrNo.text = ""
        txtsrl.text = ""
        CmbStore.Enabled = True
        
    ElseIf UCase(EntryMode) = "EDIT" Then
        cmdexit_Click
    End If
End Sub
Private Sub datedoc_nextsetfocus()
        TxtWoNumber.SetFocus
End Sub

Private Function SaveData()
    Dim mTouchValue As String
    Dim mTouchdate As String
    Dim mTime As String
    
    Me.MousePointer = vbDefault
    rsStock.CursorLocation = adUseClient
    rsStock.Open "select getdate() as touchdate", CnnDatabase, adOpenStatic, adLockReadOnly
    mTouchdate = Format(rsStock.Fields("touchdate"), "dd/mm/yyyy")
    mTouchValue = Format(rsStock.Fields("touchdate"), "hh:mm:ss")
    mTouchValue = Mid(mTouchdate, 7, 4) + Mid(mTouchdate, 4, 2) + Mid(mTouchdate, 1, 2) + Mid(mTouchValue, 1, 2) + Mid(mTouchValue, 4, 2)
    mTouchdate = rsStock.Fields("touchdate")
    rsStock.Close
    
    Dim mDate As String, msqlstr1 As String, mSqlStr2 As String
    mDate = Format(DateDoc.Value, "dd-mmm-yyyy")
    
    msqlstr = ""
    msqlstr1 = ""
    If gCompany = "PARIKH" Then
        'msqlstr = "update " + mTempStock + " set srl='" + msrl + "',prefix='" + mprefix + "',docdate='" + mDate + "',touchvalue=" + Trim(Str(mTouchValue)) + ",authids='" + gUser + "',billdate='" + mDate + "',mcserial='" + msrl + "',MfgDate='" + MMddYY(FrmTimeValidate.txtDateFrom.mDocDate) + " " + Format(FrmTimeValidate.txtStartTime.Value, "hh:mm:ss") + "',ordDate='" + MMddYY(FrmTimeValidate.txtDateTo.mDocDate) + " " + Format(FrmTimeValidate.txtEndTime.Value, "hh:mm:ss") + "'"
    Else
        If UCase(gEntrymode) = "ADD" Then
            msqlstr = "update " + mTempStock + " set srl='" + msrl + "',yearcode='" + gYearcode + "',prefix='" + mprefix + "',type='" + mtype + "',docdate='" + mDate + "',authids='" + gUser + "'"
            msqlstr1 = "update " + mTempItemAddon + " set srl='" + msrl + "',yearcode='" + gYearcode + "',prefix='" + mprefix + "',type='" + mtype + "',docdate='" + mDate + "',authids='" + gUser + "'"
        Else
            msqlstr = "update " + mTempStock + " set srl='" + gSrl + "',yearcode='" + gYearcode + "',prefix='" + mprefix + "',type='" + mtype + "',docdate='" + mDate + "',authids='" + gUser + "'"
            msqlstr1 = "update " + mTempItemAddon + " set srl='" + gSrl + "',yearcode='" + gYearcode + "',prefix='" + mprefix + "',type='" + mtype + "',docdate='" + mDate + "',authids='" + gUser + "'"
        End If
    End If
    
    CnnDatabase.Execute msqlstr
    CnnDatabase.Execute msqlstr1
    CnnDatabase.Execute "update " + mTempStock + " set firstsno=1 where sno=(select top 1 sno from " + mTempStock + " as a order by sno)"
    
   
    'If gCompany = "PARIKH" Then
    'Modify on 15-Aug for knack packaging
    
    CnnDatabase.BeginTrans
    If UCase(gEntrymode) <> "ADD" Then
        DeleteData "Production", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' And Prefix='" + gPrefix + "' and type='" + gType + "' and srl='" + gSrl + "'"
        DeleteData "Addon@D", "", " Branch='" + gBranch + "' And yearcode='" + gYearcode + "' And Prefix='" + gPrefix + "' And type='" + gType + "' and srl='" + gSrl + "'"
        DeleteData "AddonPP", "", " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        'mSqlStr2 = "update " + mTempItemAddon + " set F026='" + cmbMachine.text + "',Branch='" + gBranch + "',prefix='" + mprefix + "',type='" + mtype + "',Srl='" + msrl + "'"
        'CnnDatabase.Execute mSqlStr2
    End If
    
    
    'Stock Table Posting
    CnnDatabase.Execute "insert into Production select * from " + mTempStock
    CnnDatabase.Execute "insert into Addon@D select * from " + mTempItemAddon
    FrmAddon.SaveData gYearcode, "IV", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.Value)
    Dim rslabour As New ADODB.Recordset
    Dim rsqc As New ADODB.Recordset, rsstock2 As New ADODB.Recordset
    'FrmAddon.SaveData "IV", gSubtype, mtype, mprefix, msrl, GetTouchValue, MMddYY(DateDoc.Value)
    
    CnnDatabase.CommitTrans
    
    'PostSaveQuery gBranch, mtype, mprefix, msrl
       
    If UCase(EntryMode) = "ADD" Then
        DeleteData mTempStock, ""
        DeleteData mTempItemAddon, ""
        
        gridproduct.Rows = 1
        gridproduct.Rows = 2
        gridproduct.FixedRows = 1
        FrmAddon.BlankGrid
        TxtLastSrl.Enabled = False
        If lblQty.Caption = ":- " Then lblQty.Caption = "--Not Calc--"
        If lblQty2.Caption = "/ " Then lblQty2.Caption = "--Not Calc--"
        TxtLastSrl.text = FindValue("select max(Srl) from production where branch='" + gBranch + "' and yearcode='" + gYearcode + "' and type='" + gType + "'")
    End If
    MsgBox "Entry saved", vbOKOnly + vbInformation
    
End Function
Private Function defaultvariable()
    Dim rsType As New ADODB.Recordset
    With rsType
        .CursorLocation = adUseClient
        .Open "Select * from doctypes where code='" + mtype + "' and ltrim(rtrim(branch))='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            mQtyLock = IIf(!LockQty = 0, False, True)
            lblheading.Caption = !Name + "-" + !Code
            If InStr(lblheading.Caption, "..-") <> 0 Then mAutoTransfer = True
            lblentrymode.Caption = gEntrymode + " Mode"
            mdefgodowncode = !DefaultStore
            mDefGodown = FindValue("select name from stores where code='" + !DefaultStore + "' and branch='" + gBranch + "'")
            'mdefprocess = FindValue("select Name from ProcessMaster where Code='" + !DefProcess + "'")
            mdefprocess = !Defprocess
            Dim mMachineCode As String, mMachineName As String
            
            mMachineCode = FindValue("Select Isnull(Machine,'') from ProcessMaster where Name='" + !Defprocess + "' and Store='" + !DefaultStore + "'")
            mMachineName = FindValue("Select Isnull(Name,'') from Machines where Code='" + mMachineCode + "' and Store='" + !DefaultStore + "' and Branch='" + gBranch + "'")
            Call comboboxaddfromdata(cmbMachine, "Select Name from Machines where branch='" + gBranch + "' order by Name", "Name")
            
            If mdefprocess <> "" Then
                ComboDataSelect CmbStore, mDefGodown
                'ComboDataSelect cmbprodprocess, mdefprocess
            End If
            
            If mDefGodown <> "" And !LockStore = True Then
                mDefGodown = CmbStore.text
                'cmbgodown.Enabled = False
            End If
        End If
          
            'mWOReq = rsType!FetchWoNo
            mNegStock = "R"
        
        .Close
    End With
    mNegStock = GetNegStock(mNegStock)
End Function

Private Sub gridproduct_DblClick()
    cmdprodchange_Click
    txtprodnarr.Locked = False
    CmbStore.Enabled = False
    TxtWoNumber.Enabled = False
End Sub

Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
End Sub
Private Sub PrintDoc_PrintDoc()
    pointerglass
    Call PrintVoucher(gPrefix, gType, gSrl, printdoc.mdesignname)
    printdoc.Visible = False
    pointerdefault
End Sub
Private Sub txtprodnarr_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       cmdaccept.SetFocus
    End If
End Sub
Public Function PickWorkOrder()
    lblcycle.Caption = FindValue("Select IsNull(Max(ProcessStage),0) from Stock where Store='" + mdefgodowncode + "' and WoNumber='" + txtprodwonumber.text + "'")
    
    mGodown = FindValue("Select code from Stores where Branch='" + gBranch + "' and name='" + CmbStore.text + "'")
    mLastCycle = False
    mCurrCycle = 0
    mWoParent = ""
    mLotQty = 0
    mLotQty2 = 0
    mWoParent = txtprodwonumber.text
    
        Dim mPassCycle As String
            
            Dim rsworkorder As New ADODB.Recordset
            rsworkorder.CursorLocation = adUseClient
            rsworkorder.Open "select * from workorder where Branch='" + gBranch + "' And Yearcode+Prefix+type+prefix+srl='" + txtprodwonumber.text + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            If rsworkorder.EOF = False Then
                mWoParent = rsworkorder!Yearcode + rsworkorder!Prefix + rsworkorder!Type + rsworkorder!Prefix + rsworkorder!srl
                TxtQty.GetData rsworkorder!Qty
                txtqty2.GetData rsworkorder!Qty2
                cmbItemCode.text = rsworkorder!Code
                cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
                lblunit.Caption = FindValue("Select IsNull(Unit,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
                cmbitemcode_Validate False
                Call allocation.GetData(rsworkorder!Code)
                Call allocation.PickDataFromTable(rsworkorder)
                Call TxtQty.GetData(rsworkorder!Qty)
            End If
            rsworkorder.Close
            
            Dim rsGTN As New ADODB.Recordset
            OpenRsView rsGTN, "Stock", "WoNumber='" + txtprodwonumber.text + "' and Store='" + mGodown + "' and SubType='GT' and Qty>0 order by ProcessStage desc"
            If rsGTN.EOF = False Then
                mCurrCycle = rsGTN!ProcessStage
                lblcycle.Caption = mCurrCycle
                FrameCycle.Visible = True
                TxtQty.GetData rsGTN!Qty
                txtqty2.GetData rsGTN!Qty2
                cmbItemCode.text = rsGTN!Code
                cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
                lblunit.Caption = FindValue("Select IsNull(Unit,'') from ItemMaster where Code='" + cmbItemCode.text + "'")
                cmbitemcode_Validate False
                cmbunit2.text = rsGTN!Unit2
                Call allocation.GetData(rsGTN!Code)
                Call allocation.PickDataFromTable(rsGTN)
                Call TxtQty.GetData(rsGTN!Qty)
            End If
            rsGTN.Close
End Function
Private Function GetDataEdit()
    rsStock.CursorLocation = adUseClient
    msrl = gSrl
    Dim rsstockMore As New ADODB.Recordset
    Dim rsItemAddon As New ADODB.Recordset
    rsStock.Open "select * from Production where Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    rsItemAddon.Open "select * from Addon@D where Yearcode='" + gYearcode + "' and branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    
    txtsrl.Enabled = False
    
    If rsStock.EOF = False Then
        rsStock.MoveFirst
        DateDoc.Value = rsStock!Docdate
        txtsrl.text = msrl
        'TxtWoNumber.text = rsstock!Wonumber
        TxtWoNumber.Enabled = False
        TxtWoNumber.Locked = True
        ComboDataSelect CmbStore, FindValue("Select Name From Stores where Branch='" + rsStock!Branch + "' and Code ='" + rsStock!Store + "'")
    End If
    'rsstock.Close
    If rsStock!Wonumber <> "" Then
        If rsStock.RecordCount > 0 Then
            rsStock.MoveFirst
            Do While rsStock.EOF = False
                TxtWoNumber.text = TxtWoNumber.text + "'" + rsStock!Wonumber + "',"
                rsStock.MoveNext
            Loop
        End If
    Else
        TxtWoNumber.text = ""
    End If
    rsStock.Close
    
    If TxtWoNumber.text <> "" Then
        TxtWoNumber.text = Mid(TxtWoNumber.text, 1, Len(TxtWoNumber.text) - 1)
    End If
        
    
    'CmbMachine.Enabled = True
    If rsItemAddon.EOF = False Then
        rsItemAddon.MoveFirst
        'ComboDataSelect cmbMachine, FindValue("Select name from machines where branch='" + gBranch + "' order by Name ")
    End If
    
    
    CnnDatabase.Execute "insert into " + mTempStock + " select * from Production where  branch='" + gBranch + "' and Yearcode='" + gYearcode + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
    CnnDatabase.Execute "Insert into " + mTempItemAddon + " Select * From Addon@D where Branch='" + gBranch + "' and Yearcode='" + gYearcode + "' And Type='" + gType + "' And Prefix='" + gPrefix + "' And Srl='" + gSrl + "'"
    
    Call griddataentrysetting("Production", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code order by a.sno", gridproduct)
    lblQty.Caption = ":- " + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
    lblQty2.Caption = "/ " + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
    
        
    If gEntrymode = "Print" Then
        cmdSave.Enabled = False
        printdoc.getdesigndata gSubtype
        printdoc.Top = (FrmProductionPlanning.Height - printdoc.Height) / 2
        printdoc.Left = (FrmProductionPlanning.Width - printdoc.Width) / 2
        printdoc.Visible = True
    End If
    FrmAddon.GetDataEdit
End Function

Private Sub txtWoNumber_DblClick()
    'Edit by ritesh on 02-July-2011
    
    Dim mStoreCode As String
    mStoreCode = FindValue("Select Code from Stores Where Branch = '" + gBranch + "' And Name ='" + mDefGodown + "'")
    If CmbStore.text = "" And UCase(gCompany) <> "ATLAS" Then
       MsgBox "Store not Selected", vbOKOnly + vbInformation
       CmbStore.SetFocus
       Exit Sub
    End If
        mQcCheck = False
        TxtWoNumber.text = ""
        If TxtWoNumber.text = "" Then
            With frmpickdata
                If gCompany <> "SURAJ" Then
                    Dim mProCode As String
                    'mProCode = FindValue("Select Code from ProcessMas where Name='" + CmbProcess.text + "'")
                    Dim MRit As New ADODB.Recordset
    
                   .mRepStr = "Select W.Type,W.Srl,W.Sno,convert(Char(10),W.DocDate, 103) As DocDate,I.code as PCode,I.Name as ProductName,W.Qty as Qty," & _
                        " W.Qty-(Select Isnull(SUM(Qty),0) from Production where Branch=W.Branch and WONumber=W.Yearcode+W.Type+W.Prefix+W.Sno+W.Srl and SubType='PP') as Pending,W.Yearcode,W.Prefix FROM OrdersStk W " & _
                        " Inner Join ItemMaster I On I.Code=W.Code and I.Flag='L'" & _
                        " WHERE W.Branch='" + gBranch + "' And W.YearCode='" + gYearcode + "' And W.Subtype='OS' And Left(W.Authorise,1)='A' and " & _
                        " W.Qty-(Select Isnull(SUM(Qty),0) from Production where Branch=W.Branch and WONumber=W.Yearcode+W.Type+W.Prefix+W.Sno+W.Srl and SubType='PP' )>0 " & _
                        " Order By W.Type,W.Srl,w.sno"
    
                    .mRepCode = "WORKORDERFETCHNEW"
                    .mFormOpen = FrmProductionPlanning.Name
                    .lblheading.Caption = "Pick from Sales Order"
                    .Tag = "Planning"
                    .mMultiSelect = True
                End If
                .Show vbModal
                Dim mLink As String
                TxtWoNumber.text = .Tag
                mLink = Mid(.Tag, 1, Len(.Tag))
                
                If TxtWoNumber.text <> "" And TxtWoNumber.text <> "C" Then
                    If .Tag <> "" Then
                        Dim rsBatch As New ADODB.Recordset
                        Dim mSno As String, Y As Integer, mQty As String, mPro As String, mStore As String
                        DeleteData mTempStock, ""
                        OpenRsAdd rsStock, mTempStock, ""
                        OpenRsView rsBatch, "", "", "Select * From Ordersstk where Branch='" + gBranch + "' and Yearcode+Type+prefix+sno+srl in (" + mLink + ") And Left(Authorise,1)='A'"
                        If rsBatch.EOF = False Then
                            rsBatch.MoveFirst
                            Do While rsBatch.EOF = False
                                'mPro = FindValue("Select Code from ProcessMas where name = '" + CmbProcess.text + "'")
                                mStore = FindValue("Select Code from Stores where Branch='" + gBranch + "' and name = '" + CmbStore.text + "'")
                                mSno = FindValue("Select IsNull(Max(sno),'') from " + mTempStock)
                                mSno = FindSno(mSno)
                                rsStock.AddNew
                                Call NullValueChange(rsStock)
                                rsStock!Qty2 = Val(rsBatch!Qty2) - FindValue("Select Isnull(SUM(Qty2),0) from Production where Branch='" + gBranch + "' and WONumber='" + rsBatch!Yearcode + "'+'" + rsBatch!Type + "'+'" + rsBatch!Prefix + "'+'" + rsBatch!sno + "'+'" + rsBatch!srl + "' and SubType='PP' ")
                                rsStock!rATEON = 0
                                rsStock!srl = msrl
                                rsStock!sno = mSno
                                rsStock!Docdate = Format(DateDoc.Value, "dd-mmm-yyyy")
                                rsStock!Store = mStore
                                rsStock!Qty = Val(rsBatch!Qty) - FindValue("Select Isnull(SUM(Qty),0) from Production where Branch='" + gBranch + "' and WONumber='" + rsBatch!Yearcode + "'+'" + rsBatch!Type + "'+'" + rsBatch!Prefix + "'+'" + rsBatch!sno + "'+'" + rsBatch!srl + "' and SubType='PP' ")
                                rsStock!MainType = "IV"
                                rsStock!SubType = "PP"
                                rsStock!Type = gType
                                rsStock!Prefix = gPrefix
                                rsStock!Narr = txtprodnarr.text
                                rsStock!Branch = gBranch
                                rsStock!zQty = Val(rsBatch!Qty) - FindValue("Select Isnull(SUM(Qty),0) from Production where Branch='" + gBranch + "' and WONumber='" + rsBatch!Yearcode + "'+'" + rsBatch!Type + "'+'" + rsBatch!Prefix + "'+'" + rsBatch!sno + "'+'" + rsBatch!srl + "' and SubType='PP' ")
                                rsStock!DelyDate = Format(DateSchedule.Value, "dd-mmm-yyyy")
                                rsStock!CancFlag = "N"
                                rsStock!Code = rsBatch!Code
                                rsStock!allocation = ""
                                rsStock!LastUpdateOn = Format(DateDoc.Value, "dd-mmm-yyyy")
                                rsStock!CreatedOn = Format(DateDoc.Value, "dd-mmm-yyyy")
                                rsStock!Authorise = "A00"
                                rsStock!AuthIds = gUser
                                rsStock!xColurs = rsBatch!xColurs
                                rsStock!xClrcat = rsBatch!xClrcat
                                rsStock!xQlty = rsBatch!xQlty
                                rsStock!xcatno = rsBatch!xcatno
                                rsStock!xQuality = rsBatch!xQuality
                                rsStock!xColours = rsBatch!xColours
                                rsStock!CloseFlag = IIf(ChkClose.Value = True, 1, 0)
                                rsStock!HoldFlag = IIf(ChkHold.Value = True, 1, 0)
                                rsStock!CycleNo = IIf(ChkCancel.Value = True, 1, 0)
                                rsStock!Deleted = 0
                                rsStock!EndDt = Format(DateDoc.Value, "dd-mmm-yyyy")
                                rsStock!StartDt = Format(DateDoc.Value, "dd-mmm-yyyy")
                                rsStock!TotalAmt = rsBatch!Amt
                                rsStock!TotalQty = rsBatch!Qty
                                rsStock!CancReason = ""
                                rsStock!CloseReason = ""
                                rsStock!HoldReason = ""
                                rsStock!TouchValue = TouchValueGet
                                rsStock!Yearcode = rsBatch!Yearcode
                                rsStock!xRST = rsBatch!xRST
                                rsStock!factor = 1
                                rsStock!HWSerial = gHWSerial
                                rsStock!ShortNote = ""
                                rsStock!ChgPer1 = 0
                                rsStock!ChgAmt1 = 0
                                rsStock!ChgPer2 = 0
                                rsStock!ChgAmt2 = 0
                                rsStock!ChgPer3 = 0
                                rsStock!ChgAmt3 = 0
                                rsStock!ChgPer4 = 0
                                rsStock!ChgAmt4 = 0
                                rsStock!ChgPer5 = 0
                                rsStock!ChgAmt5 = 0
                                rsStock!xGrade = rsBatch!xGrade
                                rsStock!xCategory = rsBatch!xCategory
                                rsStock!Dim1 = 0
                                rsStock!Dim2 = 0
                                rsStock!Dim3 = 0
                                rsStock!touchdate = Format(DateDoc.Value, "dd-mmm-yyyy")
                                rsStock!Wonumber = rsStock!Yearcode + rsBatch!Type + rsBatch!Prefix + rsBatch!sno + rsBatch!srl
                                rsStock!HWSerial2 = gHWSerial2
                                rsStock!Locked = 0
                                rsStock!ZQty1 = rsStock!zQty
                                rsStock!zQty2 = rsStock!zQty
                                rsStock!zQty3 = rsStock!zQty
                                rsStock!FirstSNo = "1"
                                rsStock!QtyEqsn = ""
                                rsStock!Unit = FindValue("Select Unit from ItemMaster where Code='" + rsBatch!Code + "'")
                                rsStock!Unit2 = rsStock!Unit
                                rsStock!DeliveryDate = rsBatch!DeliveryDate
                                rsStock!EnteredBy = gUser
                                rsStock!Planned = True
                                rsStock!xBrand = rsBatch!xBrand
                                rsStock!RevDate = Format(DateDoc.Value, "dd-mmm-yyyy")
                                rsStock!RevNo = ""
                                
                                rsStock.Update
                                
                                rsBatch.MoveNext
                            Loop
                            
                        End If
                        rsBatch.Close
                    End If
                    rsStock.Close
                End If
                
                ' Addon@D table
                If TxtWoNumber.text <> "" And TxtWoNumber.text <> "C" Then
                    If .Tag <> "" Then
                        Dim rsBatch1 As New ADODB.Recordset
                        Dim mSno1 As String
                        DeleteData mTempItemAddon, ""
                        OpenRsAdd rsStock, mTempItemAddon, ""
                        OpenRsView rsBatch1, "", "", "Select * From Ordersstk where Branch='" + gBranch + "' and Yearcode+Type+prefix+sno+srl in (" + mLink + ") And Left(Authorise,1)='A'"
                        If rsBatch1.EOF = False Then
                            rsBatch1.MoveFirst
                            Do While rsBatch1.EOF = False
                                mSno1 = FindValue("Select IsNull(Max(sno),'') from " + mTempItemAddon)
                                mSno1 = FindSno(mSno1)
                                rsStock.AddNew
                                Call NullValueChange(rsStock)
                                rsStock!AuthIds = gUser
                                rsStock!Authorise = "A00"
                                rsStock!CheckedAddOns = ""
                                rsStock!Code = rsBatch1!Code
                                rsStock!HWSerial = gHWSerial
                                rsStock!HWSerial2 = gHWSerial2
                                rsStock!Branch = gBranch
                                rsStock!Type = mtype
                                rsStock!Yearcode = gYearcode
                                rsStock!Prefix = mprefix
                                rsStock!srl = msrl
                                rsStock!Docdate = Format(DateDoc.Value, "dd-mmm-yyyy")
                                rsStock!sno = mSno1
                                rsStock!EnteredBy = gUser
                                'rsStock!F026 = cmbMachine.text
                                rsStock.Update
                                
                                rsBatch1.MoveNext
                            Loop
                            
                        End If
                        rsBatch1.Close
                    End If
                    rsStock.Close
                End If
                
            End With
      End If
            
            Unload frmpickdata
            Call griddataentrysetting("Production", " from " + mTempStock + " as a inner join itemmaster on itemmaster.code=a.code order by a.sno", gridproduct)
            lblQty.Caption = ":- " + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty),0) from " + mTempStock + " where Qty>0")))
            lblQty2.Caption = "/ " + " " + CStr(Val(FindValue("Select IsNull(Sum(Qty2),0) from " + mTempStock + " where Qty>0")))
            gridproduct.TopRow = gridproduct.Rows - 1
        'End If
'    End If
    Unload frmpickdata
    If TxtWoNumber.text = "C" Then TxtWoNumber.text = ""
    'TxtWoNumber.Locked = False
    TxtWoNumber.Enabled = False '
    CmbStore.Enabled = False
    CmbProcess.Enabled = False
    'cmbMachine.Enabled = False
End Sub
    
Private Sub txtWonumber_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF4 Then
        txtWoNumber_DblClick
    End If
End Sub

Private Sub txtwonumber_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub ParikhBarCodePrint()
    Dim mPrinter As Printer
    Dim mDesign As String
    Dim mprintername As String
    'If cmbDesign.text = "" Then
    '    MsgBox "Dear " + gUser + ", Barcode design not selected. You can't print Barcode sticker", vbOKOnly + vbInformation
    '    Exit Sub
    'End If
    'mDesign = cmbdesign.text
    If FindValue("SELECT Ltrim(rTrim(Code)) From " + gnTfatSet + ".Dbo.TfatFormats WHERE Code = '" + mDesign + "'") = "" Then Exit Sub
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatformats where code='" + mDesign + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsDocDesign.EOF = False Then
        '04483 05585 09783 09798 14982
        '1     7     13    19    25
        '  ColHeader
        '         BodyStart
        '               ChargesHeader
        '                     Footer
        '                           End.
        mBodyTop = Val(Mid(rsDocDesign.Fields("Dividers"), 7, 5))
        mBodyBottom = Val(Mid(rsDocDesign.Fields("Dividers"), 13, 5))
        mTopMargin = 100
        mLeftMargin = 100
        mHeader = 0
        mColHeader = Val(Mid(rsDocDesign.Fields("Dividers"), 1, 5))
        mFooter = Val(Mid(rsDocDesign.Fields("Dividers"), 19, 5))
        mEnd = Val(Mid(rsDocDesign.Fields("Dividers"), 25, 5))
        mprintername = rsDocDesign.Fields("DocCond")
        Printer.Orientation = 1
    End If
    rsDocDesign.Close
    
    For Each mPrinter In Printers
        If mPrinter.DeviceName = mprintername Then
           Set Printer = mPrinter
        End If
    Next
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + mDesign + "' and y1<" + Trim(Str(mColHeader)) + " Order by x1,y1", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from Stock a" & _
            " inner join itemmaster on itemmaster.code=a.code" & _
            " left outer join " + mTempItemAddon + " as b on b.sno=a.sno" & _
            " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'" & _
            " where a.Prefix='" + gPrefix + "' And a.Branch='" + gBranch + "' and a.Type='" + mtype + "' And a.Prefix='" + mprefix + "' and a.Sno='00001' and a.Srl='" + msrl + "'"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Sub

Private Function PrintVoucher(xPrefix As String, xtype As String, xsrl As String, xdesignname As String)
    mtable = "stock"
    mTableStk = "stock"
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatformats where code='" + xdesignname + "'", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        '04483 05585 09783 09798 14982
        '1     7     13    19    25
        '  ColHeader
        '         BodyStart
        '               ChargesHeader
        '                     Footer
        '                           End.
        mBodyTop = Val(Mid(rsDocDesign.Fields("Dividers"), 7, 5))
        mBodyBottom = Val(Mid(rsDocDesign.Fields("Dividers"), 13, 5))
        mBase1 = "ordersstk"
        mTopMargin = 100
        mLeftMargin = 100
        mHeader = 0
        mColHeader = Val(Mid(rsDocDesign.Fields("Dividers"), 1, 5))
        mFooter = Val(Mid(rsDocDesign.Fields("Dividers"), 19, 5))
        mEnd = Val(Mid(rsDocDesign.Fields("Dividers"), 25, 5))
    End If
    rsDocDesign.Close
       
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmp on addonmp.Prefix=stock.Prefix and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where stock.Prefix='" + xPrefix + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' And Qty>0 order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmp on addonmp.Prefix=stock.Prefix and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where stock.Prefix='" + xPrefix + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    'Body Part Print
    Dim rsData As New ADODB.Recordset
    Dim rsdata1 As New ADODB.Recordset
    Dim mtop As Integer
    mbodylinetop = 0
    mtop = 0
    mxTop = 0
    mtopbody = 0
    rsData.CursorLocation = adUseClient
    If gCompany = "SURAJ" Then
        rsData.Open "select * from stock where Prefix='" + xPrefix + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "select * from stock where Prefix='" + xPrefix + "' and  type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xsrl + "' And Stock.Qty>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
            msqlstr = " from stock"
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
            msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].Prefix+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("Prefix") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
            msqlstr = msqlstr + " where  stock.Prefix='" + rsData.Fields("Prefix") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "'  order by stock.sno"
            
            'If (mtop + mBodyTop) >= mBodyBottom Then
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                'rsDocDesign1.Close
                mtop = 0
                PageBreak xdesignname, xPrefix, xtype, xsrl
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from stock"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
                msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].Prefix='" + rsData.Fields("Prefix") + "' And[addon@d].type='" + rsData.Fields("Type") + "' And [addon@d].prefix='" + rsData.Fields("Prefix") + "' And [addon@d].Srl='" + rsData.Fields("Srl") + "' And [addon@d].sno='" + rsData.Fields("Sno") + "'"
                msqlstr = msqlstr + " where  stock.Prefix='" + rsData.Fields("Prefix") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "' order by stock.sno"
                'transferintextfile msqlstr
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            Else
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            End If
            If blanktext = False Then mtop = mtop + mtopbody
            'Base1 Print
            rsData.MoveNext
            If mxTop <> 0 Then
                If mtop < mxTop Then
                    mtop = mxTop
                Else
                    mxTop = mtop
                End If
            End If
        Loop
        rsDocDesign.Close
    End If
    rsData.Close
    
    lastpage = True
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmp on addonmp.Prefix=stock.Prefix and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where stock.Prefix='" + xPrefix + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

Private Sub DeleteTransaction()
    Dim mDeleans As Integer
    mDeleans = MsgBox("Are you sure to Delete", vbYesNo)
    If mDeleans = vbYes Then
        DeleteData "Production", "", " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "Addon@D", "", " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
        DeleteData "AddonPP", "", " Yearcode='" + gYearcode + "' and Branch='" + gBranch + "' and type='" + gType + "' and prefix='" + gPrefix + "' and srl='" + gSrl + "'"
    End If
    cmdexit_Click
End Sub


Private Function PageBreak(xdesignname As String, xPrefix As String, xtype As String, xsrl As String)
    multiplepage = True
    lastpage = False
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmp on addonmp.Prefix=stock.Prefix and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where stock.Prefix='" + xPrefix + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.NewPage
    pageno = pageno + 1
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmp on addonmp.Prefix=stock.Prefix and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where stock.Prefix='" + xPrefix + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join addonmp on addonmp.Prefix=stock.Prefix and addonmp.type=stock.type and addonmp.prefix=stock.prefix and addonmp.srl=stock.srl"
        msqlstr = msqlstr + " where stock.Prefix='" + xPrefix + "' and stock.type='" + xtype + "' and stock.prefix='" + xPrefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Function

