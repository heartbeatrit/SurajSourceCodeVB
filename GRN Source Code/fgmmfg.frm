VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmmfg 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   8910
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11910
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8910
   ScaleWidth      =   11910
   ShowInTaskbar   =   0   'False
   Begin nApplication.datecontrol datedoc 
      Height          =   375
      Left            =   2040
      TabIndex        =   46
      Top             =   360
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   661
   End
   Begin VB.Frame frameaddon 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      Caption         =   "Frame2"
      ForeColor       =   &H80000008&
      Height          =   4335
      Left            =   10800
      TabIndex        =   33
      Top             =   6000
      Visible         =   0   'False
      Width           =   7095
      Begin VB.ComboBox cmbaddon 
         Height          =   315
         Left            =   240
         TabIndex        =   39
         Tag             =   "ADDON"
         Top             =   1560
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.CommandButton cmdaddonok 
         BackColor       =   &H00FFFFFF&
         Caption         =   "OK"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   5160
         Picture         =   "fgmmfg.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   37
         Tag             =   "ADDON"
         Top             =   3600
         Width           =   735
      End
      Begin VB.CommandButton cmdaddoncancel 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Cancel"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   6120
         Picture         =   "fgmmfg.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   36
         Tag             =   "ADDON"
         Top             =   3600
         Width           =   735
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridaddon 
         Height          =   2895
         Left            =   240
         TabIndex        =   35
         Tag             =   "ADDON"
         Top             =   600
         Width           =   6615
         _ExtentX        =   11668
         _ExtentY        =   5106
         _Version        =   393216
         RowHeightMin    =   350
         BackColorFixed  =   14737632
         BackColorBkg    =   16777215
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
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Addon Field"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   360
         TabIndex        =   38
         Top             =   120
         Width           =   3495
      End
      Begin VB.Shape Shape2 
         Height          =   4335
         Left            =   0
         Top             =   0
         Width           =   7095
      End
   End
   Begin VB.Frame frameproduct 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   7215
      Left            =   1800
      TabIndex        =   12
      Top             =   -240
      Visible         =   0   'False
      Width           =   10455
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
         Left            =   6600
         Style           =   2  'Dropdown List
         TabIndex        =   45
         Tag             =   "PROD"
         Top             =   6000
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.ComboBox cmblabcheck 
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
         Left            =   7440
         TabIndex        =   44
         Tag             =   "PROD"
         Top             =   6000
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.ComboBox cmblabglaze 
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
         Left            =   7560
         TabIndex        =   43
         Tag             =   "PROD"
         Top             =   6000
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.ComboBox cmblabcast 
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
         Left            =   8400
         TabIndex        =   42
         Tag             =   "PROD"
         Top             =   6000
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.TextBox txtqty 
         Alignment       =   1  'Right Justify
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
         Height          =   375
         Left            =   8760
         TabIndex        =   41
         Tag             =   "PROD"
         Top             =   5400
         Visible         =   0   'False
         Width           =   855
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid griddata 
         Height          =   2775
         Left            =   480
         TabIndex        =   40
         Tag             =   "PROD"
         Top             =   2880
         Width           =   9615
         _ExtentX        =   16960
         _ExtentY        =   4895
         _Version        =   393216
         RowHeightMin    =   450
         BackColorFixed  =   14737632
         BackColorBkg    =   16777215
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
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.CommandButton cmdaddon 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Add&on Field"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   32
         Tag             =   "PROD"
         Top             =   6600
         Width           =   1095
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
         Height          =   350
         Left            =   6360
         TabIndex        =   30
         Tag             =   "PROD"
         Top             =   360
         Width           =   735
      End
      Begin VB.ComboBox cmbgodown 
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
         Left            =   2280
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Tag             =   "PROD"
         Top             =   1560
         Width           =   4815
      End
      Begin VB.Frame Frame1 
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   350
         Left            =   2280
         TabIndex        =   18
         Tag             =   "PROD"
         Top             =   2160
         Width           =   3255
         Begin VB.OptionButton optmfg 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Caption         =   "&Mfg."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   325
            Left            =   0
            Style           =   1  'Graphical
            TabIndex        =   20
            TabStop         =   0   'False
            Tag             =   "PROD"
            Top             =   0
            Value           =   -1  'True
            Width           =   1575
         End
         Begin VB.OptionButton optconsume 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Caption         =   "&Consume"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   325
            Left            =   1560
            Style           =   1  'Graphical
            TabIndex        =   19
            TabStop         =   0   'False
            Tag             =   "PROD"
            Top             =   0
            Width           =   1695
         End
      End
      Begin VB.ComboBox cmbprocessprod 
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
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Tag             =   "PROD"
         Top             =   5880
         Width           =   3135
      End
      Begin VB.CommandButton cmddiscard 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Discard"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   9120
         Picture         =   "fgmmfg.frx":064C
         Style           =   1  'Graphical
         TabIndex        =   16
         Tag             =   "SAVE"
         Top             =   6600
         Width           =   975
      End
      Begin VB.CommandButton cmdaccept 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Accept"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   7920
         Picture         =   "fgmmfg.frx":0856
         Style           =   1  'Graphical
         TabIndex        =   34
         Tag             =   "SAVE"
         Top             =   6600
         Width           =   975
      End
      Begin VB.ComboBox cmbitemcode 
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
         Left            =   2280
         Sorted          =   -1  'True
         TabIndex        =   15
         Tag             =   "PROD"
         Top             =   360
         Width           =   2655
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
         Left            =   2280
         Sorted          =   -1  'True
         TabIndex        =   14
         Tag             =   "PROD"
         Top             =   960
         Width           =   4815
      End
      Begin VB.ComboBox cmballocation 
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
         Left            =   8520
         TabIndex        =   13
         Tag             =   "PROD"
         Top             =   1080
         Visible         =   0   'False
         Width           =   1500
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridallocation 
         Height          =   1935
         Left            =   7560
         TabIndex        =   21
         Tag             =   "PROD"
         Top             =   600
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   3413
         _Version        =   393216
         BackColor       =   16777215
         FixedRows       =   0
         RowHeightMin    =   350
         BackColorBkg    =   16777215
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
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin VB.Label lblunit 
         BackStyle       =   0  'Transparent
         Caption         =   "."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4080
         TabIndex        =   31
         Top             =   2880
         Width           =   735
      End
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Sno."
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
         Left            =   5280
         TabIndex        =   29
         Top             =   360
         Width           =   855
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00E0E0E0&
         Height          =   7215
         Left            =   360
         Top             =   120
         Width           =   10455
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Code"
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
         Left            =   480
         TabIndex        =   28
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Product Name"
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
         Left            =   480
         TabIndex        =   27
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label Label10 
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
         Height          =   375
         Left            =   480
         TabIndex        =   26
         Top             =   1560
         Width           =   1695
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
         Top             =   360
         Width           =   1935
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Entry mode"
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
         Left            =   480
         TabIndex        =   24
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label Label17 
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
         Height          =   375
         Left            =   480
         TabIndex        =   23
         Top             =   5880
         Width           =   2175
      End
      Begin VB.Line Line1 
         X1              =   0
         X2              =   10320
         Y1              =   6480
         Y2              =   6480
      End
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
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   7440
      Width           =   1095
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
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   7440
      Width           =   1095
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
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   7440
      Width           =   1095
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridproduct 
      Height          =   5895
      Left            =   240
      TabIndex        =   8
      Top             =   1440
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   10398
      _Version        =   393216
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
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
   Begin VB.ComboBox cmbprocess 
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
      Left            =   6360
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   360
      Width           =   5175
   End
   Begin VB.TextBox txtsrl 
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
      Height          =   350
      Left            =   2040
      TabIndex        =   6
      Text            =   "Text2"
      Top             =   840
      Width           =   1575
   End
   Begin VB.CommandButton cmdcancel 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   5400
      Picture         =   "fgmmfg.frx":0C98
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "SAVE"
      Top             =   8040
      Width           =   735
   End
   Begin VB.CommandButton cmdsave 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Save"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   4200
      Picture         =   "fgmmfg.frx":0EA2
      Style           =   1  'Graphical
      TabIndex        =   1
      Tag             =   "SAVE"
      Top             =   8040
      Width           =   735
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "E&xit"
      DownPicture     =   "fgmmfg.frx":12E4
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   6600
      Picture         =   "fgmmfg.frx":17C8
      Style           =   1  'Graphical
      TabIndex        =   0
      Tag             =   "SAVE"
      ToolTipText     =   "Exit "
      Top             =   8040
      Width           =   735
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   11880
      Y1              =   7920
      Y2              =   7920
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
      Left            =   4200
      TabIndex        =   5
      Top             =   360
      Width           =   2295
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Doc.No."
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
      TabIndex        =   4
      Top             =   840
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Doc. Date"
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
      TabIndex        =   3
      Top             =   360
      Width           =   1935
   End
End
Attribute VB_Name = "frmmfg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
    Dim msqlstr As String
    Dim rsstock As New ADODB.Recordset
    Dim rsitemcode As New ADODB.Recordset
    Dim rsitemname As New ADODB.Recordset
    Dim rsallocation As New ADODB.Recordset
    Dim rsaddon As New ADODB.Recordset
    Public entrymode As String
    Dim entrymodep As String
    Dim mrow As Integer
    Dim mrowsel As Integer
    Dim mcolsel As Integer
    Public myearcode As String
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    Dim msno As String
    Dim i As Integer
    Dim x As Integer
    Dim mx As Integer
    Dim mprocess As String
    Dim mmachine As String
    Dim mlabour As String
    Dim mreason As String
    Dim mgodown As String
    Dim mdefgodown As String
    Dim mdefprocess As String
    Dim mlastquality As String
    Dim mlastitemcode As String
    Dim mlastqty As Currency
Private Sub cmballocation_Click()
        rsallocation.CursorLocation = adUseClient
        rsallocation.Open "select * from allocations where name='" + gridallocation.TextMatrix(mrow, 0) + "' and Dft='" + cmballocation.Text + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rsallocation.EOF = False Then
           If rsallocation.Fields("RelatedTo") <> "" Then
              Dim mrelatedto  As String
              Dim mrelatedto1 As String
              mrelatedto = rsallocation.Fields("RelatedTo")
              If InStr(1, mrelatedto, "~") <> 0 Then
                 Do While mrelatedto <> ""
                    mrelatedto1 = Mid(mrelatedto, 1, InStr(1, mrelatedto, "~") - 1)
                    For i = 0 To gridallocation.Rows - 1
                        If gridallocation.TextMatrix(i, 0) = Mid(mrelatedto1, 1, InStr(1, mrelatedto1, "^") - 1) Then
                           gridallocation.TextMatrix(i, 1) = Mid(mrelatedto1, InStr(1, mrelatedto1, "^") + 1, Len(mrelatedto1))
                        End If
                    Next
                    mrelatedto = Mid(mrelatedto, InStr(1, mrelatedto, "~") + 1, Len(mrelatedto))
                 Loop
              End If
           End If
        End If
        rsallocation.Close
End Sub
Private Sub cmballocation_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           gridallocation.TextMatrix(mrow, 1) = cmballocation.Text
           cmballocation.Visible = False
           If mrow = gridallocation.Rows - 1 Then
              cmbgodown.SetFocus
              Exit Sub
           End If
           If mrow < gridallocation.Rows - 1 Then
              mrow = mrow + 1
              gridallocation.RowSel = mrow
              gridallocation.ColSel = 1
              gridallocation.Row = mrow
              gridallocation_Click
           End If
        End If
End Sub
Private Sub cmbaddon_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           gridaddon.TextMatrix(mrow, 2) = cmbaddon.Text
           cmbaddon.Visible = False
           If mrow = gridaddon.Rows - 1 Then
              cmdaddonok.SetFocus
              Exit Sub
           End If
           If mrow < gridaddon.Rows - 1 Then
              mrow = mrow + 1
              gridaddon.RowSel = mrow
              gridaddon.ColSel = 2
              gridaddon.Row = mrow
              gridaddon_Click
           End If
        End If
End Sub
Private Sub cmbgodown_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           If entrymode = "Add" Then
              optmfg.SetFocus
           Else
              txtqty.SetFocus
           End If
        End If
End Sub
Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           rsitemcode.MoveFirst
           rsitemcode.Find ("code='" & cmbitemcode.Text & "'")
           If rsitemcode.EOF = False Then
              If entrymode = "Add" And mlastitemcode <> cmbitemcode.Text Then
                 cmbitemname.Text = rsitemcode.Fields("name")
                 lblunit.Caption = rsitemcode.Fields("unit")
                 allocationsetingrid
              End If
              If gridallocation.Rows <> 0 And gridallocation.Cols <> 0 Then
                 gridallocation.Row = 0
                 gridallocation.RowSel = 0
                 gridallocation_Click
              Else
                 cmbgodown.SetFocus
              End If
           End If
        End If
End Sub
Private Sub cmbmachine_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then cmdprodadd.SetFocus
End Sub
Private Sub cmbmachineprod_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then cmbreason.SetFocus
End Sub
Private Sub cmblabcast_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           griddata.TextMatrix(mrowsel, mcolsel) = cmblabcast.Text
           cmblabcast.Visible = False
           griddata.ColSel = 6
           griddata_DblClick
        End If
End Sub
Private Sub cmblabcheck_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           griddata.TextMatrix(mrowsel, mcolsel) = cmblabcheck.Text
           cmblabcheck.Visible = False
           cmdaccept.SetFocus
        End If
End Sub
Private Sub cmblabglaze_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           griddata.TextMatrix(mrowsel, mcolsel) = cmblabglaze.Text
           cmblabglaze.Visible = False
           griddata.ColSel = 7
           griddata_DblClick
        End If
End Sub
Private Sub cmbprocess_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then cmdprodadd.SetFocus
End Sub
Private Sub cmbreason_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           griddata.TextMatrix(mrowsel, mcolsel) = cmbreason.Text
           If griddata.TextMatrix(mrowsel, 1) = "UTI" Or optconsume.Value = True Then
              griddata.ColSel = 5
              griddata_DblClick
           End If
        End If
End Sub
Private Sub cmdaccept_Click()
        If cmbitemcode.Text = "" Then
           cmbitemcode.SetFocus
           Exit Sub
        End If
        If cmbitemname.Text = "" Then
           cmbitemname.SetFocus
           Exit Sub
        End If
        If cmbgodown.Text = "" Then
           cmbgodown.SetFocus
           Exit Sub
        End If
        
        'Qty Checking
        Dim mqty As Currency
        For i = 1 To griddata.Rows - 1
            If Val(griddata.TextMatrix(i, 2)) <> 0 Then mqty = Val(griddata.TextMatrix(i, 2))
        Next
        If mqty = 0 Then
           MsgBox "Dear " + guser + ", No qty. entered", vbOKOnly + vbInformation
           Exit Sub
        End If
        
        If entrymodep = "Add" Then
           gridproduct.Rows = gridproduct.Rows + 1
           mrowsel = gridproduct.Rows - 2
        End If
        Call lockcontroltagwise(frmmfg, True, "")
        With gridproduct
             .TextMatrix(mrowsel, 1) = txtsno.Text
             .TextMatrix(mrowsel, 2) = cmbitemcode.Text
             .TextMatrix(mrowsel, 3) = cmbitemname.Text
             .TextMatrix(mrowsel, 4) = cmbgodown.Text
             .TextMatrix(mrowsel, 5) = IIf(optmfg.Value = True, "M", IIf(optconsume.Value = True, "C", "W"))
             .TextMatrix(mrowsel, 9) = "1"
             .TextMatrix(mrowsel, 13) = cmbprocessprod.Text
             .TextMatrix(mrowsel, 18) = lblunit.Caption
             For i = 1 To griddata.Rows - 1
                 If Val(griddata.TextMatrix(i, 2)) <> 0 Then
                    .TextMatrix(mrowsel, 6) = Val(griddata.TextMatrix(i, 2))
                    .TextMatrix(mrowsel, 15) = griddata.TextMatrix(i, 4)
                    .TextMatrix(mrowsel, 20) = griddata.TextMatrix(i, 1)
                    .TextMatrix(mrowsel, 21) = griddata.TextMatrix(i, 5)
                    .TextMatrix(mrowsel, 22) = griddata.TextMatrix(i, 6)
                    .TextMatrix(mrowsel, 23) = griddata.TextMatrix(i, 7)
                    Exit For
                  End If
             Next
             
             mx = 26
             For i = 0 To gridallocation.Rows - 1
                 '.Cols = .Cols + 1
                 For x = 0 To gridproduct.Cols - 1
                     If .TextMatrix(0, x) = gridallocation.TextMatrix(i, 0) Then
                        .TextMatrix(mrowsel, x) = gridallocation.TextMatrix(i, 1)
                     End If
                 Next
             Next
             
             mx = 46
             For i = 1 To gridaddon.Rows - 1
                 '.Cols = .Cols + 1
                 .TextMatrix(mrowsel, mx) = gridaddon.TextMatrix(i, 2)
                 mx = mx + 1
             Next
             mlastqty = Val(.TextMatrix(mrowsel, 6))
        End With
        mlastitemcode = cmbitemcode.Text
        frameproduct.Visible = False
        If entrymode = "Add" Then cmdprodadd_Click
End Sub
Private Sub cmdaddon_Click()
        Call lockcontroltagwise(frmmfg, False, "PROD")
        frameaddon.Top = frameproduct.Top + ((frameproduct.Height - frameaddon.Height) / 2)
        frameaddon.Left = frameproduct.Left + ((frameproduct.Width - frameaddon.Width) / 2)
        frameaddon.Visible = True
        gridaddon.Row = 1
        gridaddon.RowSel = 1
        gridaddon.Col = 2
        gridaddon.ColSel = 2
        gridaddon_Click
End Sub
Private Sub cmdaddoncancel_Click()
        frameaddon.Visible = False
        Call lockcontroltagwise(frmmfg, True, "PROD")
End Sub
Private Sub cmdaddonok_Click()
        frameaddon.Visible = False
        Call lockcontroltagwise(frmmfg, True, "PROD")
        cmdaccept.SetFocus
End Sub
Private Sub cmddiscard_Click()
        frameproduct.Visible = False
        Call lockcontroltagwise(frmmfg, True, "")
        cmdprodadd.SetFocus
End Sub
Private Sub cmdexit_Click()
        rsitemcode.Close
        rsitemname.Close
        Unload frmmfg
End Sub
Private Sub cmdprodadd_Click()
        If cmbprocess.Text = "" Then
           MsgBox "Dear " + guser + ", Please select Process & Machine No.", vbOKOnly + vbInformation
           Exit Sub
        End If
        Call lockcontroltagwise(frmmfg, False, "")
        entrymodep = "Add"
        frameproduct.Top = (frmmfg.Height - frameproduct.Height) / 2
        frameproduct.Left = (frmmfg.Width - frameproduct.Width) / 2
        frameproduct.Visible = True
        Call txtboxtextblanktagwise(frmmfg, "PROD")
        msno = gridproduct.TextMatrix(gridproduct.Rows - 2, 1)
        txtsno.Text = findsno(msno)
        If mdefprocess <> "" Then cmbprocessprod.Text = mdefprocess
        If mdefgodown <> "" Then cmbgodown.Text = mdefgodown
        griddataclear
        totalofquantity
        If Val(txtsno.Text) = 1 Then
           cmbitemcode.SetFocus
        Else
           optmfg.Value = True
           mrowsel = 1
           griddata.RowSel = 1
           griddata.ColSel = 2
           griddata_DblClick
           txtqty.Text = mlastqty
        End If
End Sub
Private Sub cmdprodchange_Click()
        mrowsel = gridproduct.RowSel
        If Val(gridproduct.TextMatrix(mrowsel, 6)) = 0 Then Exit Sub
        entrymodep = "Edit"
        frameproduct.Visible = True
        griddataclear
        totalofquantity
        With gridproduct
             txtsno.Text = .TextMatrix(mrowsel, 1)
             cmbitemcode.Text = .TextMatrix(mrowsel, 2)
             cmbitemname.Text = .TextMatrix(mrowsel, 3)
             cmbgodown.Text = .TextMatrix(mrowsel, 4)
             If .TextMatrix(mrowsel, 5) = "M" Then optmfg.Value = True
             If .TextMatrix(mrowsel, 5) = "C" Then optconsume.Value = True
             txtqty.Text = Val(.TextMatrix(mrowsel, 6))
             cmbprocessprod.Text = .TextMatrix(mrowsel, 13)
             cmbreason.Text = .TextMatrix(mrowsel, 15)
             lblunit.Caption = .TextMatrix(mrowsel, 18)
             mx = 26
             For i = 0 To gridallocation.Rows - 1
                 gridallocation.TextMatrix(i, 1) = .TextMatrix(mrowsel, mx)
                 mx = mx + 1
             Next
             
             mx = 46
             For i = 1 To gridaddon.Rows - 1
                 gridaddon.TextMatrix(i, 2) = .TextMatrix(mrowsel, mx)
                 mx = mx + 1
             Next
             
             For i = 1 To griddata.Rows - 1
                 If gridproduct.TextMatrix(mrowsel, 20) = griddata.TextMatrix(i, 1) Then
                    griddata.TextMatrix(i, 2) = Val(.TextMatrix(mrowsel, 6))
                    griddata.TextMatrix(i, 4) = .TextMatrix(mrowsel, 15)
                    griddata.TextMatrix(i, 1) = .TextMatrix(mrowsel, 20)
                    griddata.TextMatrix(i, 5) = .TextMatrix(mrowsel, 21)
                    griddata.TextMatrix(i, 6) = .TextMatrix(mrowsel, 22)
                    griddata.TextMatrix(i, 7) = .TextMatrix(mrowsel, 23)
                    Exit For
                 End If
             Next
        End With
        cmbitemcode.SetFocus
End Sub
Private Sub cmdsave_Click()
        If cmbprocess.Text = "" Then
           MsgBox "Dear " + guser + ", Please select Process & Machine No.", vbOKOnly + vbInformation
           Exit Sub
        End If
        If gridproduct.Rows = 2 Then
           MsgBox "Dear " + guser + ", No product detail entered", vbOKOnly + vbInformation
           Exit Sub
        End If
        If entrymode = "Add" Then
           'myearcode = findyearcode(datedoc.mdocdate)
           myearcode = gyearcode
           mprefix = getprefix("M", datedoc.mdocdate)
           txtsrl.Text = finddocno("select isnull(max(srl),'') as srl from stock where yearcode='" + myearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "'")
           msrl = txtsrl.Text
        End If
        savedata
End Sub
Private Sub datedoc_nextsetfocus()
        cmbprocess.SetFocus
End Sub
Private Sub Form_Activate()
        datedoc.datesetfocus
End Sub
Private Sub Form_Load()
        Call formsetting(frmmfg)
        Call datedoc.getdate(Date)
        datedoc.periodcheck = ""
        Call comboboxaddfromdata(cmbprocess, "select ProcessCode from ProcessMaster where branch='" + gbranch + "' order by code", "ProcessCode")
        Call comboboxaddfromdata(cmbgodown, "select name from stores order by name", "name")
        Call comboboxaddfromdata(cmbprocessprod, "select Processcode from ProcessMaster where branch='" + gbranch + "'  order by code", "ProcessCode")
        Call comboboxaddfromdata(cmbitemcode, "select code from itemmaster order by code", "code")
        Call comboboxaddfromdata(cmbitemname, "select name from itemmaster order by name", "name")
        Call comboboxaddfromdata(cmbreason, "select reason from reasonmas where type='Stock Adjustment Reasons' order by reason", "reason")
        
        Call comboboxaddfromdata(cmblabcast, "select F007 from addonmas where ltrim(rtrim(f007))<>''", "f007")
        Call comboboxaddfromdata(cmblabglaze, "select F008 from addonmas where ltrim(rtrim(f008))<>''", "f008")
        Call comboboxaddfromdata(cmblabcheck, "select F009 from addonmas where ltrim(rtrim(f009))<>''", "f009")
        
        Call txtboxtextblank(frmmfg)
        
        rsitemcode.CursorLocation = adUseClient
        rsitemcode.Open "select code,name,unit from itemmaster order by code", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        rsitemname.CursorLocation = adUseClient
        rsitemname.Open "select code,name,unit from itemmaster order by name", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        addonsetting
        gridheadingsetting
        defvartrtype
        mlastitemcode = ""
        myearcode = gyearcode
        If cmbprocess.ListCount <> 0 Then cmbprocess.ListIndex = 0
        If entrymode = "Edit" Then getdataedit
End Sub
Private Function allocationsetingrid()
        rsallocation.CursorLocation = adUseClient
        rsallocation.Open "select allocation from allocated  where code='" + cmbitemcode.Text + "' and allocation<>'Quality'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rsallocation.EOF = False Then
           rsallocation.MoveFirst
           gridallocation.Rows = 0
           gridallocation.Cols = 2
           Do Until rsallocation.EOF
              gridallocation.Rows = gridallocation.Rows + 1
              mrow = gridallocation.Rows - 1
              gridallocation.TextMatrix(mrow, 0) = rsallocation.Fields("allocation")
              rsallocation.MoveNext
           Loop
           gridallocation.ColWidth(0) = 800
           gridallocation.ColWidth(1) = 1900
           gridallocation.FixedCols = 1
        Else
           gridallocation.Rows = 0
           gridallocation.Cols = 0
        End If
        rsallocation.Close
End Function
Private Sub gridaddon_Click()
        If gridaddon.ColSel <> 2 Then Exit Sub
        mrow = gridaddon.RowSel
        Dim rsaddon As New ADODB.Recordset
        rsaddon.CursorLocation = adUseClient
        rsaddon.Open "select * from addons where subtype='@D'  and fld='" + gridaddon.TextMatrix(mrow, 0) + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If Trim(rsaddon.Fields("QueryText")) <> "" Then
           Call comboboxaddfromdata(cmbaddon, rsaddon.Fields("QueryText"), "")
        End If
        rsaddon.Close
        With gridaddon
             .Row = mrow
             .Col = 2
             cmbaddon.Top = .Top + .CellTop
             cmbaddon.Left = .Left + .CellLeft
             cmbaddon.Width = .CellWidth
             cmbaddon.Text = .TextMatrix(mrow, 2)
             cmbaddon.Visible = True
        End With
        cmbaddon.SetFocus
End Sub
Private Sub gridallocation_Click()
        If gridallocation.ColSel = 0 Then Exit Sub
        mrow = gridallocation.RowSel
        Call comboboxaddfromdata(cmballocation, "select dft from allocations where name='" + gridallocation.TextMatrix(mrow, 0) + "'", "dft")
        With gridallocation
             .Row = mrow
             .Col = 1
             cmballocation.Top = .Top + .CellTop
             cmballocation.Left = .Left + .CellLeft
             cmballocation.Width = .CellWidth - 250
             cmballocation.Text = .TextMatrix(mrow, 1)
             cmballocation.Visible = True
        End With
        cmballocation.SetFocus
End Sub
Private Function gridheadingsetting()
        With gridproduct
             .Rows = 2
             .Cols = 26
             mrow = 0
             .TextMatrix(mrow, 1) = "Sno."
             .TextMatrix(mrow, 2) = "Product Code"
             .TextMatrix(mrow, 3) = "Product Name"
             .TextMatrix(mrow, 4) = "Store"
             .TextMatrix(mrow, 5) = "Entry Mode"
             .TextMatrix(mrow, 6) = "Qty."
             .TextMatrix(mrow, 9) = "Rate"
             .TextMatrix(mrow, 10) = "Per"
             .TextMatrix(mrow, 11) = "Value"
             .TextMatrix(mrow, 12) = "Labour"
             .TextMatrix(mrow, 13) = "Process"
             .TextMatrix(mrow, 14) = "Machine"
             .TextMatrix(mrow, 15) = "Reason"
             .TextMatrix(mrow, 16) = "WO no."
             .TextMatrix(mrow, 17) = "Narration"
             .TextMatrix(mrow, 18) = "Unit"
             .TextMatrix(mrow, 20) = "Quality"
             .TextMatrix(mrow, 21) = "labCast"
             .TextMatrix(mrow, 22) = "Glaze"
             .TextMatrix(mrow, 23) = "Check"
             
             'Allocation Setting
             rsallocation.CursorLocation = adUseClient
             rsallocation.Open "select name,'' from allocations group by name order by name", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
             If rsallocation.EOF = False Then
                rsallocation.MoveFirst
                mx = 26
                Do Until rsallocation.EOF
                   .Cols = .Cols + 1
                   gridproduct.TextMatrix(0, mx) = rsallocation.Fields("name")
                   mx = mx + 1
                   rsallocation.MoveNext
                Loop
             End If
             rsallocation.Close
             
             If gridproduct.Cols < 46 Then
                For i = gridproduct.Cols To 45
                    gridproduct.Cols = gridproduct.Cols + 1
                    gridproduct.ColWidth(i) = 0
                Next
             End If
                   
             mx = 46
             For i = 1 To gridaddon.Rows - 1
                 .Cols = .Cols + 1
                 .TextMatrix(mrow, mx) = gridaddon.TextMatrix(i, 0)
                 mx = mx + 1
             Next
             
             .FixedRows = 1
             .ColWidth(0) = 0
             .ColWidth(1) = 500
             .ColWidth(2) = 1500
             .ColWidth(3) = 3000
             .ColWidth(4) = 2000
             .ColWidth(5) = 1000
             .ColWidth(6) = 1200
             .ColWidth(7) = 0
             .ColWidth(8) = 0
             .ColWidth(9) = 1200
             .ColWidth(10) = 800
             .ColWidth(11) = 1500
             .ColWidth(12) = 3000
             .ColWidth(13) = 3000
             .ColWidth(14) = 3000
             .ColWidth(15) = 3000
             .ColWidth(16) = 3000
             .ColWidth(17) = 3000
        End With
        
        With griddata
             .Cols = 9
             .TextMatrix(0, 1) = "Quality"
             .TextMatrix(0, 2) = "Qty."
             .TextMatrix(0, 3) = "Total(+)"
             .TextMatrix(0, 4) = "Reason"
             .TextMatrix(0, 5) = "Caster"
             .TextMatrix(0, 6) = "Glazer"
             .TextMatrix(0, 7) = "Checker"
             .TextMatrix(0, 8) = "Total(-)"
             
             
             .ColWidth(0) = 0
             .ColWidth(1) = 1000
             .ColWidth(2) = 800
             .ColWidth(3) = 1000
             .ColWidth(4) = 2000
             .ColWidth(5) = 1000
             .ColWidth(6) = 1000
             .ColWidth(7) = 1000
             .ColWidth(8) = 1000
                   
             rsallocation.CursorLocation = adUseClient
             rsallocation.Open "select * from allocations where name='Quality' order by dft", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
             If rsallocation.EOF = False Then
                .Rows = 1
                rsallocation.MoveFirst
                rsallocation.Find ("dft='SUP'")
                If rsallocation.EOF = False Then
                   .Rows = .Rows + 1
                   mrow = .Rows - 1
                   .TextMatrix(mrow, 1) = rsallocation.Fields("dft")
                End If
                
                rsallocation.MoveFirst
                rsallocation.Find ("dft='COM'")
                If rsallocation.EOF = False Then
                   .Rows = .Rows + 1
                   mrow = .Rows - 1
                   .TextMatrix(mrow, 1) = rsallocation.Fields("dft")
                End If
                
                rsallocation.MoveFirst
                rsallocation.Find ("dft='UTI'")
                If rsallocation.EOF = False Then
                   .Rows = .Rows + 1
                   mrow = .Rows - 1
                   .TextMatrix(mrow, 1) = rsallocation.Fields("dft")
                End If
                
                rsallocation.Close
                
                rsallocation.CursorLocation = adUseClient
                rsallocation.Open "select * from allocations where name='Quality' and (dft not in ('SUP','COM','UTI')) order by dft", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
                If rsallocation.EOF = False Then
                   rsallocation.MoveFirst
                   Do Until rsallocation.EOF
                      .Rows = .Rows + 1
                      mrow = .Rows - 1
                      .TextMatrix(mrow, 1) = rsallocation.Fields("dft")
                      rsallocation.MoveNext
                   Loop
                End If
                rsallocation.Close
             Else
                rsallocation.Close
             End If
                   
             .FixedRows = 1
        End With
End Function
Private Function addonsetting()
        Dim rsaddon As New ADODB.Recordset
        rsaddon.CursorLocation = adUseClient
        rsaddon.Open "select * from addons where subtype='@d' and hide<>'Y' order by fld", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rsaddon.EOF = False Then
           gridaddon.Rows = 1
           gridaddon.Cols = 3
           mx = 46
           rsaddon.MoveFirst
           Do Until rsaddon.EOF
              gridaddon.Rows = gridaddon.Rows + 1
              mrow = gridaddon.Rows - 1
              gridaddon.TextMatrix(mrow, 0) = rsaddon.Fields("fld")
              gridaddon.TextMatrix(mrow, 1) = rsaddon.Fields("Head")
              mx = mx + 1
              rsaddon.MoveNext
           Loop
           gridaddon.ColWidth(0) = 500
           gridaddon.ColWidth(1) = 2500
           gridaddon.ColWidth(2) = 2500
           gridaddon.TextMatrix(0, 1) = "Heading"
           gridaddon.TextMatrix(0, 2) = "Value"
           gridaddon.FixedRows = 1
        End If
        rsaddon.Close
End Function
Private Sub griddata_DblClick()
        mrowsel = griddata.RowSel
        mcolsel = griddata.ColSel
        If griddata.ColSel = 2 Then
           griddata.Col = griddata.ColSel
           griddata.Row = mrowsel
           txtqty.Top = griddata.Top + griddata.CellTop
           txtqty.Left = griddata.Left + griddata.CellLeft
           txtqty.Height = griddata.CellHeight
           txtqty.Width = griddata.CellWidth
           If Val(griddata.TextMatrix(griddata.Row, griddata.Col)) <> 0 Then txtqty.Text = Val(griddata.TextMatrix(griddata.Row, griddata.Col))
           txtqty.Visible = True
           txtqty.SetFocus
        End If
        If griddata.ColSel = 4 Then
           griddata.Col = griddata.ColSel
           griddata.Row = mrowsel
           cmbreason.Top = griddata.Top + griddata.CellTop
           cmbreason.Left = griddata.Left + griddata.CellLeft
           cmbreason.Width = griddata.CellWidth
           If griddata.TextMatrix(griddata.Row, griddata.Col) <> "" Then cmbreason.Text = griddata.TextMatrix(griddata.Row, griddata.Col)
           cmbreason.Visible = True
           cmbreason.SetFocus
        End If
        If griddata.TextMatrix(mrowsel, 1) = "UTI" Or optconsume.Value = True Then
           If griddata.ColSel = 5 Then
              griddata.Col = griddata.ColSel
              griddata.Row = mrowsel
              cmblabcast.Top = griddata.Top + griddata.CellTop
              cmblabcast.Left = griddata.Left + griddata.CellLeft
              cmblabcast.Width = griddata.CellWidth
              If griddata.TextMatrix(griddata.Row, griddata.Col) <> "" Then cmblabcast.Text = griddata.TextMatrix(griddata.Row, griddata.Col)
              cmblabcast.Visible = True
              cmblabcast.SetFocus
           End If
           If griddata.ColSel = 6 Then
              griddata.Col = griddata.ColSel
              griddata.Row = mrowsel
              cmblabglaze.Top = griddata.Top + griddata.CellTop
              cmblabglaze.Left = griddata.Left + griddata.CellLeft
              cmblabglaze.Width = griddata.CellWidth
              If griddata.TextMatrix(griddata.Row, griddata.Col) <> "" Then cmblabglaze.Text = griddata.TextMatrix(griddata.Row, griddata.Col)
              cmblabglaze.Visible = True
              cmblabglaze.SetFocus
           End If
           If griddata.ColSel = 7 Then
              griddata.Col = griddata.ColSel
              griddata.Row = mrowsel
              cmblabcheck.Top = griddata.Top + griddata.CellTop
              cmblabcheck.Left = griddata.Left + griddata.CellLeft
              cmblabcheck.Width = griddata.CellWidth
              If griddata.TextMatrix(griddata.Row, griddata.Col) <> "" Then cmblabglaze.Text = griddata.TextMatrix(griddata.Row, griddata.Col)
              cmblabcheck.Visible = True
              cmblabcheck.SetFocus
           End If
        End If
End Sub
Private Sub optmfg_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           If entrymodep = "Add" Then
              mrowsel = 1
              griddata.RowSel = 1
              griddata.ColSel = 2
              griddata_DblClick
           End If
        End If
End Sub
Private Sub optconsume_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           If entrymodep = "Add" Then
              mrowsel = 0
              For i = 0 To griddata.Rows - 1
                  If griddata.TextMatrix(i, 1) = "UTI" Then mrowsel = i
              Next
              If mrowsel = 0 Then mrowsel = 3
              griddata.RowSel = mrowsel
              griddata.ColSel = 2
              griddata_DblClick
           End If
        End If
End Sub
Private Sub txtnarr_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then cmdaddon.SetFocus
End Sub
Private Sub txtper_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then cmbprocessprod.SetFocus
End Sub
Private Function savedata()
        Dim mtouchvalue As String
        Dim mtouchdate As String
        Dim mtime As String
        rsstock.CursorLocation = adUseClient
        rsstock.Open "select getdate() as touchdate", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        mtouchdate = Format(rsstock.Fields("touchdate"), "dd/mm/yyyy")
        mtouchvalue = Format(rsstock.Fields("touchdate"), "hh:mm:ss")
        mtouchvalue = Mid(mtouchdate, 7, 4) + Mid(mtouchdate, 4, 2) + Mid(mtouchdate, 1, 2) + Mid(mtouchvalue, 1, 2) + Mid(mtouchvalue, 4, 2)
        mtouchdate = rsstock.Fields("touchdate")
        rsstock.Close
        
        Dim mdate As String
        mdate = Format(datedoc.mdocdate, "mm/dd/yyyy")
        
        If entrymode = "Edit" Then
           rsstock.CursorLocation = adUseClient
           rsstock.Open "delete from stock where yearcode='" + myearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
           rsstock.CursorLocation = adUseClient
           rsstock.Open "delete from [addon@d] where yearcode='" + myearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
           rsstock.CursorLocation = adUseClient
           rsstock.Open "delete from HPCRLabour where yearcode='" + myearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
        End If
        
        For i = 1 To gridproduct.Rows - 1
            If Val(gridproduct.TextMatrix(i, 6)) <> 0 Then
               mprocess = gridproduct.TextMatrix(i, 13)
               mmachine = gridproduct.TextMatrix(i, 14)
               'findvalue("select code from Machines where Branch='" + gbranch + "' and name='" + gridproduct.TextMatrix(i, 14) + "'", "code")
               mlabour = Findvalue("select empid from employee where branch='" + gbranch + "' and ename+' '+esname='" + gridproduct.TextMatrix(i, 12) + "'", "empid")
               mreason = Findvalue("select code from reasonmas where type='Stock Adjustment Reasons' and reason='" + gridproduct.TextMatrix(i, 15) + "'", "code")
               mgodown = Findvalue("select code from stores where name='" + gridproduct.TextMatrix(i, 4) + "'", "code")
               
               'Stock Table Append
               rsstock.CursorLocation = adUseClient
               rsstock.Open "select * from stock where 1=2", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
               With rsstock
                    .AddNew
                    .Fields("Srl") = msrl
                    .Fields("Sno") = gridproduct.TextMatrix(i, 1)
                    .Fields("currName") = "INR"
                    .Fields("currrate") = 1
                    .Fields("DocDate") = datedoc.mdocdate
                    .Fields("Code") = gridproduct.TextMatrix(i, 2)
                    If gridproduct.TextMatrix(i, 5) = "M" Or gridproduct.TextMatrix(i, 5) = "W" Then
                       .Fields("Qty") = Val(gridproduct.TextMatrix(i, 6))
                    Else
                       .Fields("Qty") = Val(gridproduct.TextMatrix(i, 6)) * -1
                    End If
                    .Fields("Rate") = Val(gridproduct.TextMatrix(i, 9))
                    .Fields("Amt") = Val(gridproduct.TextMatrix(i, 11))
                    .Fields("Store") = mgodown
                    .Fields("Machine") = mmachine
                    .Fields("MainType") = "IV"
                    .Fields("SubType") = "MP"
                    .Fields("Type") = mtype
                    .Fields("Prefix") = mprefix
                    .Fields("Narr") = IIf(gridproduct.TextMatrix(i, 17) <> "", gridproduct.TextMatrix(i, 17), "")
                    .Fields("NotInStock") = 0
                    .Fields("Branch") = gbranch
                    .Fields("zQty") = Trim(gridproduct.TextMatrix(i, 6))
                    .Fields("RatePer") = Val(gridproduct.TextMatrix(i, 10))
                    .Fields("ExpDate") = datedoc.mdocdate
                    .Fields("MfgDate") = datedoc.mdocdate
                    .Fields("ChlnDate") = datedoc.mdocdate
                    .Fields("OrdDate") = datedoc.mdocdate
                    .Fields("NewRate") = Val(gridproduct.TextMatrix(i, 9))
                    .Fields("WasteFlag") = IIf(gridproduct.TextMatrix(i, 5) = "W", "W", "")
                    .Fields("ExciseAs") = 1
                    .Fields("WorkOrder") = IIf(gridproduct.TextMatrix(i, 16) <> "", gridproduct.TextMatrix(i, 16), "")
                    .Fields("Qty2") = Val(gridproduct.TextMatrix(i, 6))
                    .Fields("CreatedOn") = datedoc.mdocdate
                    .Fields("LastUpdateOn") = datedoc.mdocdate
                    .Fields("Authorise") = "A00"
                    .Fields("AuthIds") = guser
                    .Fields("ReasonCode") = mreason
                    .Fields("ProDate") = datedoc.mdocdate
                    .Fields("QCDone") = 1
                    .Fields("TouchValue") = mtouchvalue
                    .Fields("YearCode") = myearcode
                    .Fields("Factor") = 1
                    .Fields("HWSerial") = "SPL111"
                    .Fields("UnitRate") = Val(gridproduct.TextMatrix(i, 9))
                    .Fields("TouchDate") = mtouchdate
                    .Fields("WONumber") = IIf(gridproduct.TextMatrix(i, 16) <> "", gridproduct.TextMatrix(i, 16), "")
                    .Fields("EmpID") = mlabour
                    .Fields("HWSERIAL2") = "SPL111"
                    .Fields("MCSerial") = msrl
                    .Fields("FirstSno") = IIf(i = 1, 1, 0)
                    .Fields("PerUnit") = gridproduct.TextMatrix(i, 18)
                    .Fields("PolicyH") = ""
                    .Fields("ProcessCode") = mprocess
                    .Fields("QtyEqsn") = ""
                    .Fields("Unit") = gridproduct.TextMatrix(i, 18)
                    .Fields("Unit2") = gridproduct.TextMatrix(i, 18)
                    .Fields("Batch") = myearcode + mtype + gridproduct.TextMatrix(i, 1) + msrl
                    .Fields("BillDate") = datedoc.mdocdate
                    .Fields("enteredby") = guser
                    Dim x As Integer
                    For x = 26 To 44
                        If gridproduct.TextMatrix(0, x) <> "" Then
                           .Fields("X" + Trim(gridproduct.TextMatrix(0, x))) = IIf(gridproduct.TextMatrix(i, x) <> "", gridproduct.TextMatrix(i, x), "")
                        Else
                           Exit For
                        End If
                    Next
                    .Fields("XQuality") = IIf(gridproduct.TextMatrix(i, 20) <> "", gridproduct.TextMatrix(i, 20), "")
                    .Update
               End With
               rsstock.Close
               
               'HPCRLabour Table Append
               Dim rshpcrlabour As New ADODB.Recordset
               rshpcrlabour.CursorLocation = adUseClient
               rshpcrlabour.Open "select * from HPCRLabour where 1=2", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
               With rshpcrlabour
                    .AddNew
                    .Fields("AuthIds") = guser
                    .Fields("Authorise") = "A00"
                    .Fields("Branch") = gbranch
                    .Fields("Code") = gridproduct.TextMatrix(i, 2)
                    .Fields("Desgn") = ""
                    .Fields("DocDate") = datedoc.mdocdate
                    .Fields("EmpID") = mlabour
                    .Fields("Machine") = mmachine
                    .Fields("Mould") = ""
                    .Fields("Rate") = 0
                    .Fields("Shift") = 1
                    .Fields("YCOLURS") = 0
                    .Fields("YCLRCAT") = ""
                    .Fields("YQLTY") = ""
                    .Fields("YCATNO") = ""
                    .Fields("YColours") = ""
                    .Fields("TouchValue") = mtouchvalue
                    .Fields("YearCode") = myearcode
                    .Fields("HWSerial") = "SPL111"
                    .Fields("Prefix") = mprefix
                    .Fields("Srl") = msrl
                    .Fields("Type") = mtype
                    .Fields("SrlInStock") = ""
                    .Fields("Qty") = Val(gridproduct.TextMatrix(i, 6))
                    .Fields("Sno") = gridproduct.TextMatrix(i, 1)
                    .Fields("Store") = mgodown
                    .Fields("HWSERIAL2") = "SPL111"
                    .Fields("YCategory") = ""
                    .Fields("HoursWorked") = 0
                    .Fields("MCSerial") = ""
                    .Fields("FirstSno") = IIf(i = 1, 1, 0)
                    .Fields("ProcessCode") = mprocess
                    .Fields("QtyEqsn") = ""
                    .Fields("EnteredBy") = guser
                    .Update
               End With
               rshpcrlabour.Close
               
               'Addon@d
               Dim mlabcastcode As String
               Dim mlabglazecode As String
               Dim mlabcheckcode As String
               mlabcastcode = Findvalue("select empid from addonmas where f007='" + gridproduct.TextMatrix(i, 21) + "'", "empid")
               mlabglazecode = Findvalue("select empid from addonmas where f008='" + gridproduct.TextMatrix(i, 22) + "'", "empid")
               mlabcheckcode = Findvalue("select empid from addonmas where f009='" + gridproduct.TextMatrix(i, 23) + "'", "empid")
               
               rsaddon.CursorLocation = adUseClient
               rsaddon.Open "select * from [addon@d] where 1=2", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
               With rsaddon
                    .AddNew
                    .Fields("AuthIds") = guser
                    .Fields("Authorise") = "A00"
                    .Fields("Branch") = gbranch
                    .Fields("CheckedAddOns") = ""
                    .Fields("DocDate") = datedoc.mdocdate
                    .Fields("Prefix") = mprefix
                    .Fields("Sno") = gridproduct.TextMatrix(i, 1)
                    .Fields("Srl") = msrl
                    .Fields("Type") = mtype
                    .Fields("TouchValue") = mtouchvalue
                    .Fields("YearCode") = myearcode
                    .Fields("HWSerial") = "SPL111"
                    .Fields("TouchDate") = mtouchdate
                    .Fields("Code") = gridproduct.TextMatrix(i, 2)
                    .Fields("HWSERIAL2") = "SPL111"
                    .Fields("REVDATE") = datedoc.mdocdate
                    .Fields("RevNo") = ""
                    .Fields("EnteredBy") = guser
                    .Fields("F006") = IIf(gridproduct.TextMatrix(i, 21) <> "", gridproduct.TextMatrix(i, 21), "")
                    .Fields("F007") = IIf(mlabcastcode <> "", mlabcastcode, "")
                    .Fields("F008") = IIf(gridproduct.TextMatrix(i, 22) <> "", gridproduct.TextMatrix(i, 22), "")
                    .Fields("F009") = IIf(mlabcheckcode <> "", mlabcheckcode, "")
                    .Fields("F010") = IIf(gridproduct.TextMatrix(i, 23) <> "", gridproduct.TextMatrix(i, 23), "")
                    .Fields("F011") = IIf(mlabglazecode <> "", mlabglazecode, "")
                    For x = 1 To gridaddon.Rows - 1
                        .Fields(gridaddon.TextMatrix(x, 0)) = IIf(gridaddon.TextMatrix(x, 2) <> "", gridaddon.TextMatrix(x, 2), "")
                    Next
                    .Update
               End With
               rsaddon.Close
               
               'Audit Trail
               rsstock.CursorLocation = adUseClient
               rsstock.Open "select * from " + gntfatset + ".dbo.audittrail where 1=2", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
               With rsstock
                    .AddNew
                    .Fields("Ids") = guser
                    .Fields("EntryDate") = mtouchdate
                    .Fields("Type") = mtype
                    .Fields("Prefix") = mprefix
                    .Fields("Srl") = msrl
                    .Fields("Docdate") = datedoc.mdocdate
                    .Fields("Amt") = 0
                    .Fields("Branch") = gbranch
                    .Fields("CompCode") = "001"
                    .Fields("Opmode") = ""
                    .Fields("OptionName") = "Direct Manufacturing Entry"
                    .Fields("WorkStation") = "MFGENTRY"
                    .Fields("Authorise") = "A00"
                    .Fields("AuthIds") = guser
                    .Fields("TouchValue") = Trim(Str(mtouchvalue))
                    .Fields("HWSerial") = "SPL111"
                    .Fields("TouchDate") = mtouchdate
                    .Update
               End With
               rsstock.Close
               
            End If
        Next
        Call nullvalueupdloop("select * from stock where yearcode='" + myearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'")
        Call nullvalueupdloop("select * from HPCRLabour where yearcode='" + myearcode + "' and type='" + mtype + "' and srl='" + msrl + "'")
        Call nullvalueupdloop("select * from [addon@d] where yearcode='" + myearcode + "' and type='" + mtype + "' and srl='" + msrl + "'")
        If entrymode = "Edit" Then
           Unload frmmfg
        Else
           gridproduct.Rows = 1
           gridproduct.Rows = 2
           gridproduct.FixedRows = 1
        End If
End Function
Private Function getdataedit()
        rsstock.CursorLocation = adUseClient
        rsstock.Open "select * from stock where yearcode='" + myearcode + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rsstock.EOF = False Then
           rsstock.MoveFirst
           Call datedoc.getdate(rsstock.Fields("docdate"))
           gridproduct.Rows = 1
           Do Until rsstock.EOF
              With gridproduct
                   .Rows = .Rows + 1
                   mrow = .Rows - 1
                   mprocess = rsstock.Fields("processcode")
                   mmachine = rsstock.Fields("machine")
                   mlabour = Findvalue("select ename+' '+esname as name from employee where branch='" + gbranch + "' and empid='" + rsstock.Fields("empid") + "'", "name")
                   mreason = Findvalue("select reason from reasonmas where code='" + rsstock.Fields("reasoncode") + "' and type='Stock Adjustment Reasons'", "reason")
                   mgodown = Findvalue("select name from stores where code='" + rsstock.Fields("store") + "'", "name")
                   .TextMatrix(mrow, 1) = rsstock.Fields("sno")
                   .TextMatrix(mrow, 2) = rsstock.Fields("code")
                   rsitemcode.MoveFirst
                   rsitemcode.Find ("code='" & rsstock.Fields("code") & "'")
                   If rsitemcode.EOF = False Then
                      .TextMatrix(mrow, 3) = rsitemcode.Fields("name")
                   End If
                   .TextMatrix(mrow, 4) = mgodown
                   If rsstock.Fields("qty") > 0 Then
                      .TextMatrix(mrow, 5) = "M"
                   Else
                      If rsstock.Fields("WasteFlag") = "W" Then
                         .TextMatrix(mrow, 5) = "W"
                      Else
                         .TextMatrix(mrow, 5) = "C"
                      End If
                   End If
                   .TextMatrix(mrow, 6) = Abs(rsstock.Fields("QTY"))
                   .TextMatrix(mrow, 9) = rsstock.Fields("rate")
                   .TextMatrix(mrow, 10) = rsstock.Fields("rateper")
                   .TextMatrix(mrow, 11) = Abs(rsstock.Fields("amt"))
                   .TextMatrix(mrow, 12) = mlabour
                   .TextMatrix(mrow, 13) = mprocess
                   .TextMatrix(mrow, 14) = mmachine
                   .TextMatrix(mrow, 15) = mreason
                   .TextMatrix(mrow, 16) = rsstock.Fields("wonumber")
                   .TextMatrix(mrow, 17) = rsstock.Fields("narr")
                   .TextMatrix(mrow, 18) = rsstock.Fields("unit")
                   .TextMatrix(mrow, 20) = rsstock.Fields("xquality")
                   
                   mx = 26
                   For i = 0 To gridallocation.Rows - 1
                       .TextMatrix(mrow, mx) = rsstock.Fields("X" + .TextMatrix(0, mx))
                       mx = mx + 1
                   Next
                   
                   rsallocation.CursorLocation = adUseClient
                   rsallocation.Open "select * from [addon@d] where yearcode='" + rsstock.Fields("yearcode") + "' and type='" + rsstock.Fields("type") + "' and prefix='" + rsstock.Fields("prefix") + "' and srl='" + rsstock.Fields("srl") + "' and sno='" + rsstock.Fields("sno") + "'", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
                   If rsallocation.EOF = False Then
                      .TextMatrix(mrow, 21) = rsallocation.Fields("f006")
                      .TextMatrix(mrow, 22) = rsallocation.Fields("f008")
                      .TextMatrix(mrow, 23) = rsallocation.Fields("f010")
                      mx = 46
                      For i = 1 To gridaddon.Rows - 1
                          .TextMatrix(mrow, mx) = rsallocation.Fields(.TextMatrix(0, mx))
                          mx = mx + 1
                      Next
                   End If
                   rsallocation.Close
              End With
              rsstock.MoveNext
           Loop
        End If
        rsstock.Close
        gridproduct.Rows = gridproduct.Rows + 1
        gridproduct.FixedRows = 1
End Function
Private Function defvartrtype()
        mdefgodown = ""
        rsstock.CursorLocation = adUseClient
        rsstock.Open "select name from stores where code=(select defaultstore from doctypes where code='" + mtype + "')", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rsstock.EOF = False Then
           mdefgodown = rsstock.Fields("name")
        End If
        rsstock.Close
        
        mdefprocess = ""
        rsstock.CursorLocation = adUseClient
        rsstock.Open "select processcode from ProcessMaster where ProcessCode=(select DefProcess from doctypes where code='" + mtype + "')", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rsstock.EOF = False Then
           mdefprocess = rsstock.Fields("processcode")
        End If
        rsstock.Close
End Function
Private Function a123allocationsetingrid()
        rsallocation.CursorLocation = adUseClient
        rsallocation.Open "select name,'' from allocations group by name order by name", frmmain.cnndatabase, adOpenStatic, adLockReadOnly
        If rsallocation.EOF = False Then
           rsallocation.MoveFirst
           gridallocation.Rows = 0
           gridallocation.Cols = 2
           Do Until rsallocation.EOF
              gridallocation.Rows = gridallocation.Rows + 1
              mrow = gridallocation.Rows - 1
              gridallocation.TextMatrix(mrow, 0) = rsallocation.Fields("name")
              rsallocation.MoveNext
           Loop
           gridallocation.ColWidth(0) = 800
           gridallocation.ColWidth(1) = 1900
        End If
        rsallocation.Close
        gridallocation.FixedCols = 1
End Function
Private Sub txtqty_GotFocus()
        txtqty.SelLength = Len(txtqty.Text)
End Sub
Private Sub txtqty_KeyDown(KeyCode As Integer, Shift As Integer)
        If KeyCode = 38 Then
           txtqty.Visible = False
           If mrowsel > 1 Then
              mrowsel = mrowsel - 1
              griddata.RowSel = mrowsel
              griddata.ColSel = 2
              griddata_DblClick
           End If
        End If
        If KeyCode = 40 Then
           txtqty.Visible = False
           If mrowsel < griddata.Rows - 1 Then
              mrowsel = mrowsel + 1
              griddata.RowSel = mrowsel
              griddata.ColSel = 2
              griddata_DblClick
           End If
        End If
End Sub
Private Sub txtqty_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           griddata.TextMatrix(mrowsel, 2) = Val(txtqty.Text)
           txtqty.Visible = False
           If Val(txtqty.Text) <> 0 Then
              If entrymodep = "Add" Then
                 griddata.TextMatrix(mrowsel, 4) = Findvalue("select reason from reasonmas where code='0000000001' and type='Stock Adjustment Reasons'", "reason")
              End If
           End If
           If optconsume.Value = True Or griddata.TextMatrix(mrowsel, 1) = "UTI" Then
              griddata.ColSel = 4
              griddata_DblClick
           Else
              cmdaccept.SetFocus
           End If
        End If
        Call numtxtnodec(KeyAscii, txtqty)
End Sub
Private Function totalofquantity()
        For i = 1 To griddata.Rows - 1
             For x = 1 To gridproduct.Rows - 1
                 If gridproduct.TextMatrix(x, 20) = griddata.TextMatrix(i, 1) And gridproduct.TextMatrix(x, 2) = cmbitemcode.Text Then
                    If gridproduct.TextMatrix(x, 5) = "M" Then
                       griddata.TextMatrix(i, 3) = Val(griddata.TextMatrix(i, 3)) + Val(gridproduct.TextMatrix(x, 6))
                    Else
                       griddata.TextMatrix(i, 8) = Val(griddata.TextMatrix(i, 8)) + Val(gridproduct.TextMatrix(x, 6))
                    End If
                 End If
             Next
        Next
End Function
Private Function griddataclear()
        For i = 1 To griddata.Rows - 1
            For x = 2 To griddata.Cols - 1
                griddata.TextMatrix(i, x) = ""
            Next
        Next
End Function
