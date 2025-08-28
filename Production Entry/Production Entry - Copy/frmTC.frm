VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmTc 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   ClientHeight    =   10350
   ClientLeft      =   2265
   ClientTop       =   1845
   ClientWidth     =   11655
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   10350
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin SSLProd.printdoc PrintDoc 
      Height          =   3735
      Left            =   3240
      TabIndex        =   118
      Top             =   3360
      Visible         =   0   'False
      Width           =   5175
      _extentx        =   9128
      _extenty        =   6588
   End
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   4320
      Locked          =   -1  'True
      MaxLength       =   8
      TabIndex        =   121
      TabStop         =   0   'False
      Text            =   "Copies :"
      Top             =   5400
      Visible         =   0   'False
      Width           =   700
   End
   Begin VB.TextBox txtcopy 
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
      Height          =   315
      Left            =   5040
      TabIndex        =   119
      Text            =   "1"
      Top             =   5400
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox txtob16 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   40
      Top             =   9240
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txtspec16 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   39
      Top             =   9240
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.TextBox txtSrl 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   9840
      TabIndex        =   46
      TabStop         =   0   'False
      Top             =   600
      Width           =   1575
   End
   Begin VB.TextBox txtob2 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   12
      Top             =   4200
      Width           =   2055
   End
   Begin VB.TextBox txtob3 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   14
      Top             =   4560
      Width           =   2055
   End
   Begin VB.TextBox txtob4 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   16
      Top             =   4920
      Width           =   2055
   End
   Begin VB.TextBox txtob5 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   18
      Top             =   5280
      Width           =   2055
   End
   Begin VB.TextBox txtob7 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   22
      Top             =   6000
      Width           =   2055
   End
   Begin VB.TextBox txtob8 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   24
      Top             =   6360
      Width           =   2055
   End
   Begin VB.TextBox txtob9 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   26
      Top             =   6720
      Width           =   2055
   End
   Begin VB.TextBox txtob10 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   28
      Top             =   7080
      Width           =   2055
   End
   Begin VB.TextBox txtob11 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   30
      Top             =   7440
      Width           =   2055
   End
   Begin VB.TextBox txtob1 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   10
      Top             =   3840
      Width           =   2055
   End
   Begin VB.TextBox txtob12 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   32
      Top             =   7800
      Width           =   2055
   End
   Begin VB.TextBox txtob15 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   38
      Top             =   8880
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txtob13 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   34
      Top             =   8160
      Width           =   2055
   End
   Begin VB.TextBox txtob14 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   36
      Top             =   8520
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txtspec13 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   33
      Top             =   8160
      Width           =   2775
   End
   Begin VB.TextBox txtspec14 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   35
      Top             =   8520
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.TextBox txtspec15 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   37
      Top             =   8880
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.TextBox txtSpec12 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   31
      Top             =   7800
      Width           =   2775
   End
   Begin VB.TextBox txtspec1 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   9
      Top             =   3840
      Width           =   2775
   End
   Begin VB.TextBox txtspec11 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   29
      Top             =   7440
      Width           =   2775
   End
   Begin VB.TextBox txtspec10 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   27
      Top             =   7080
      Width           =   2775
   End
   Begin VB.TextBox txtspec9 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   25
      Top             =   6720
      Width           =   2775
   End
   Begin VB.TextBox txtspec8 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   23
      Top             =   6360
      Width           =   2775
   End
   Begin VB.TextBox txtspec7 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   21
      Top             =   6000
      Width           =   2775
   End
   Begin VB.TextBox txtspec5 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   17
      Top             =   5280
      Width           =   2775
   End
   Begin VB.TextBox txtspec4 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   15
      Top             =   4920
      Width           =   2775
   End
   Begin VB.TextBox txtspec3 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   13
      Top             =   4560
      Width           =   2775
   End
   Begin VB.TextBox txtspec2 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   11
      Top             =   4200
      Width           =   2775
   End
   Begin VB.TextBox txtparty 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   360
      Left            =   2040
      TabIndex        =   96
      Top             =   600
      Width           =   6135
   End
   Begin VB.TextBox txtSpec 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2040
      TabIndex        =   4
      Top             =   2040
      Width           =   6135
   End
   Begin VB.TextBox txtchlnno 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   6720
      TabIndex        =   8
      Top             =   2520
      Width           =   1455
   End
   Begin VB.TextBox txtnetqty 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   9840
      TabIndex        =   5
      Top             =   2040
      Width           =   1575
   End
   Begin VB.TextBox txtbatch 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2040
      TabIndex        =   7
      Top             =   2520
      Visible         =   0   'False
      Width           =   3015
   End
   Begin VB.TextBox txtiName 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   360
      Left            =   2040
      TabIndex        =   51
      Top             =   1080
      Width           =   6135
   End
   Begin VB.TextBox txtWoNumber 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   2040
      TabIndex        =   2
      Top             =   1560
      Width           =   3015
   End
   Begin MSComCtl2.DTPicker txtDate 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "dd/MM/yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   3
      EndProperty
      Height          =   375
      Left            =   9840
      TabIndex        =   1
      Top             =   1080
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   2555905
      CurrentDate     =   40642
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   8160
      TabIndex        =   100
      Top             =   9720
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "frmTC.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   655824
   End
   Begin XButtons.XButton cmdcancel 
      Height          =   465
      Left            =   10320
      TabIndex        =   47
      Top             =   9720
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "frmTC.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   655824
   End
   Begin XButtons.XButton cmdSave1 
      Height          =   465
      Left            =   9240
      TabIndex        =   45
      Top             =   9720
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "frmTC.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   655824
   End
   Begin XButtons.XButton cmdEditItem 
      Height          =   465
      Left            =   120
      TabIndex        =   101
      Top             =   9720
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Edit"
      Picture         =   "frmTC.frx":100E
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   655824
   End
   Begin XButtons.XButton cmdclose 
      Height          =   390
      Index           =   1
      Left            =   11250
      TabIndex        =   102
      Top             =   0
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   688
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "frmTC.frx":148C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   655824
   End
   Begin VB.ComboBox cbou3 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmTC.frx":19E6
      Left            =   4440
      List            =   "frmTC.frx":19F0
      TabIndex        =   107
      Text            =   "GM/15 MM"
      Top             =   4560
      Width           =   1335
   End
   Begin VB.ComboBox cbou4 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmTC.frx":1A08
      Left            =   4440
      List            =   "frmTC.frx":1A12
      TabIndex        =   108
      Text            =   "GM/15 MM"
      Top             =   4920
      Width           =   1335
   End
   Begin VB.ComboBox cbou5 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmTC.frx":1A2A
      Left            =   4440
      List            =   "frmTC.frx":1A34
      TabIndex        =   109
      Text            =   "GM/15 MM"
      Top             =   5280
      Width           =   1335
   End
   Begin VB.ComboBox cbou7 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmTC.frx":1A4C
      Left            =   4440
      List            =   "frmTC.frx":1A56
      TabIndex        =   110
      Text            =   "KG/15 MM"
      Top             =   6000
      Width           =   1335
   End
   Begin VB.ComboBox cbou12 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmTC.frx":1A6E
      Left            =   4440
      List            =   "frmTC.frx":1A78
      TabIndex        =   111
      Text            =   "MM"
      Top             =   7800
      Width           =   1335
   End
   Begin VB.TextBox txtjobcard 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   9840
      TabIndex        =   3
      Top             =   1560
      Width           =   1575
   End
   Begin VB.TextBox txtgrossqty 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   9840
      TabIndex        =   6
      Top             =   2520
      Width           =   1575
   End
   Begin VB.ComboBox cbou6 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmTC.frx":1A85
      Left            =   4440
      List            =   "frmTC.frx":1A8F
      TabIndex        =   116
      Text            =   "GM/15 MM"
      Top             =   5640
      Width           =   1335
   End
   Begin VB.TextBox txtspec6 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6360
      TabIndex        =   19
      Top             =   5640
      Width           =   2775
   End
   Begin VB.TextBox txtob6 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   9360
      TabIndex        =   20
      Top             =   5640
      Width           =   2055
   End
   Begin VB.CheckBox chkbatch 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Caption         =   "Check1"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1680
      TabIndex        =   41
      TabStop         =   0   'False
      Top             =   2520
      Width           =   255
   End
   Begin VB.CheckBox chk14 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Caption         =   "Check1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   230
      Left            =   6000
      TabIndex        =   42
      TabStop         =   0   'False
      Top             =   8520
      Width           =   230
   End
   Begin VB.CheckBox chk15 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Caption         =   "Check1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   230
      Left            =   6000
      TabIndex        =   43
      TabStop         =   0   'False
      Top             =   8880
      Width           =   230
   End
   Begin VB.CheckBox chk16 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      Caption         =   "Check1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   230
      Left            =   6000
      TabIndex        =   44
      TabStop         =   0   'False
      Top             =   9240
      Width           =   230
   End
   Begin XButtons.XButton cmdsaveas 
      Height          =   465
      Left            =   1320
      TabIndex        =   117
      Top             =   9720
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "Save As"
      Picture         =   "frmTC.frx":1AA7
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   655824
   End
   Begin VB.ComboBox cbopara2 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmTC.frx":1F25
      Left            =   960
      List            =   "frmTC.frx":1F2F
      TabIndex        =   120
      Text            =   "Coil Width"
      Top             =   4200
      Width           =   3255
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Gross Qty."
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
      Left            =   8520
      TabIndex        =   113
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Job Cord No."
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
      Left            =   8520
      TabIndex        =   112
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label sr15 
      BackStyle       =   0  'Transparent
      Caption         =   "16"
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
      Left            =   360
      TabIndex        =   106
      Top             =   9240
      Width           =   375
   End
   Begin VB.Label para15 
      BackStyle       =   0  'Transparent
      Caption         =   "COF"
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
      Left            =   960
      TabIndex        =   105
      Top             =   9240
      Width           =   3735
   End
   Begin VB.Label u15 
      BackStyle       =   0  'Transparent
      Caption         =   "NA"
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
      Left            =   4440
      TabIndex        =   104
      Top             =   9240
      Width           =   1575
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Para1"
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
      Left            =   11400
      TabIndex        =   103
      Top             =   14880
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "TC No."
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
      Left            =   8520
      TabIndex        =   99
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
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
      Left            =   8520
      TabIndex        =   98
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Test Certificate"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   345
      Left            =   240
      TabIndex        =   97
      Top             =   0
      Width           =   2190
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   375
      Left            =   0
      Top             =   0
      Width           =   11655
   End
   Begin VB.Label u1 
      BackStyle       =   0  'Transparent
      Caption         =   "GM/Meter²"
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
      Left            =   4440
      TabIndex        =   95
      Top             =   3840
      Width           =   1575
   End
   Begin VB.Label u2 
      BackStyle       =   0  'Transparent
      Caption         =   "MM"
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
      Left            =   4440
      TabIndex        =   94
      Top             =   4200
      Width           =   1575
   End
   Begin VB.Label u7 
      BackStyle       =   0  'Transparent
      Caption         =   "Visual"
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
      Left            =   4440
      TabIndex        =   93
      Top             =   6360
      Width           =   1575
   End
   Begin VB.Label u8 
      BackStyle       =   0  'Transparent
      Caption         =   "Visual"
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
      Left            =   4440
      TabIndex        =   92
      Top             =   6720
      Width           =   1575
   End
   Begin VB.Label u9 
      BackStyle       =   0  'Transparent
      Caption         =   "Visual"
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
      Left            =   4440
      TabIndex        =   91
      Top             =   7080
      Width           =   1575
   End
   Begin VB.Label u10 
      BackStyle       =   0  'Transparent
      Caption         =   "Visual"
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
      Left            =   4440
      TabIndex        =   90
      Top             =   7440
      Width           =   1575
   End
   Begin VB.Label u12 
      BackStyle       =   0  'Transparent
      Caption         =   "Visual"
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
      Left            =   4440
      TabIndex        =   89
      Top             =   8160
      Width           =   1575
   End
   Begin VB.Label u13 
      BackStyle       =   0  'Transparent
      Caption         =   "GM/M²/24 hr."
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
      Left            =   4440
      TabIndex        =   88
      Top             =   8520
      Width           =   1575
   End
   Begin VB.Label u14 
      BackStyle       =   0  'Transparent
      Caption         =   "CC/M²/24 hr."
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
      Left            =   4440
      TabIndex        =   87
      Top             =   8880
      Width           =   1575
   End
   Begin VB.Label sr1 
      BackStyle       =   0  'Transparent
      Caption         =   "1"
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
      TabIndex        =   86
      Top             =   3840
      Width           =   375
   End
   Begin VB.Label sr2 
      BackStyle       =   0  'Transparent
      Caption         =   "2"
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
      TabIndex        =   85
      Top             =   4200
      Width           =   375
   End
   Begin VB.Label sr3 
      BackStyle       =   0  'Transparent
      Caption         =   "3"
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
      TabIndex        =   84
      Top             =   4560
      Width           =   375
   End
   Begin VB.Label sr4 
      BackStyle       =   0  'Transparent
      Caption         =   "4"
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
      TabIndex        =   83
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label sr5 
      BackStyle       =   0  'Transparent
      Caption         =   "5"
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
      TabIndex        =   82
      Top             =   5280
      Width           =   375
   End
   Begin VB.Label sr6 
      BackStyle       =   0  'Transparent
      Caption         =   "7"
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
      TabIndex        =   81
      Top             =   6000
      Width           =   375
   End
   Begin VB.Label sr7 
      BackStyle       =   0  'Transparent
      Caption         =   "8"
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
      TabIndex        =   80
      Top             =   6360
      Width           =   375
   End
   Begin VB.Label sr8 
      BackStyle       =   0  'Transparent
      Caption         =   "9"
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
      TabIndex        =   79
      Top             =   6720
      Width           =   375
   End
   Begin VB.Label sr9 
      BackStyle       =   0  'Transparent
      Caption         =   "10"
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
      TabIndex        =   78
      Top             =   7080
      Width           =   255
   End
   Begin VB.Label sr10 
      BackStyle       =   0  'Transparent
      Caption         =   "11"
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
      TabIndex        =   77
      Top             =   7440
      Width           =   375
   End
   Begin VB.Label sr11 
      BackStyle       =   0  'Transparent
      Caption         =   "12"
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
      TabIndex        =   76
      Top             =   7800
      Width           =   375
   End
   Begin VB.Label sr12 
      BackStyle       =   0  'Transparent
      Caption         =   "13"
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
      TabIndex        =   75
      Top             =   8160
      Width           =   375
   End
   Begin VB.Label sr13 
      BackStyle       =   0  'Transparent
      Caption         =   "14"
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
      TabIndex        =   74
      Top             =   8520
      Width           =   375
   End
   Begin VB.Label sr14 
      BackStyle       =   0  'Transparent
      Caption         =   "15"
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
      TabIndex        =   73
      Top             =   8880
      Width           =   375
   End
   Begin VB.Label para14 
      BackStyle       =   0  'Transparent
      Caption         =   "OTR at 22° C / 0% RH"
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
      Left            =   960
      TabIndex        =   72
      Top             =   8880
      Width           =   3735
   End
   Begin VB.Line Line7 
      X1              =   120
      X2              =   11520
      Y1              =   9600
      Y2              =   9600
   End
   Begin VB.Line Line6 
      X1              =   840
      X2              =   840
      Y1              =   3240
      Y2              =   9600
   End
   Begin VB.Line Line5 
      X1              =   11520
      X2              =   11520
      Y1              =   3360
      Y2              =   9600
   End
   Begin VB.Line Line4 
      X1              =   9240
      X2              =   9240
      Y1              =   3240
      Y2              =   9600
   End
   Begin VB.Line Line3 
      X1              =   6240
      X2              =   6240
      Y1              =   3240
      Y2              =   9600
   End
   Begin VB.Line Line1 
      X1              =   4320
      X2              =   4320
      Y1              =   3240
      Y2              =   9600
   End
   Begin VB.Label Para13 
      BackStyle       =   0  'Transparent
      Caption         =   "MVTR at 38° C / 90% RH"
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
      Left            =   960
      TabIndex        =   71
      Top             =   8520
      Width           =   3735
   End
   Begin VB.Label Para12 
      BackStyle       =   0  'Transparent
      Caption         =   "Type of Core / I.D."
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
      Left            =   960
      TabIndex        =   70
      Top             =   8160
      Width           =   3735
   End
   Begin VB.Label Para11 
      BackStyle       =   0  'Transparent
      Caption         =   "Coil OD / Coil Weight"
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
      Left            =   960
      TabIndex        =   69
      Top             =   7800
      Width           =   3735
   End
   Begin VB.Label Para10 
      BackStyle       =   0  'Transparent
      Caption         =   "Unwind Direction"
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
      Left            =   960
      TabIndex        =   68
      Top             =   7440
      Width           =   3735
   End
   Begin VB.Label Para9 
      BackStyle       =   0  'Transparent
      Caption         =   "Shade"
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
      Left            =   960
      TabIndex        =   67
      Top             =   7080
      Width           =   3735
   End
   Begin VB.Label para8 
      BackStyle       =   0  'Transparent
      Caption         =   "Printing Text Matter"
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
      Left            =   960
      TabIndex        =   66
      Top             =   6720
      Width           =   3615
   End
   Begin VB.Label Para7 
      BackStyle       =   0  'Transparent
      Caption         =   "Winding"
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
      Left            =   960
      TabIndex        =   65
      Top             =   6360
      Width           =   3735
   End
   Begin VB.Label Para6 
      BackStyle       =   0  'Transparent
      Caption         =   "Seal Strength"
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
      Left            =   960
      TabIndex        =   64
      Top             =   6000
      Width           =   3735
   End
   Begin VB.Label Para5 
      BackStyle       =   0  'Transparent
      Caption         =   "Bond Strength (3rd ply - 4th ply)"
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
      Left            =   960
      TabIndex        =   63
      Top             =   5280
      Width           =   3735
   End
   Begin VB.Label Para4 
      BackStyle       =   0  'Transparent
      Caption         =   "Bond Strength (2nd ply - 3rd ply)"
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
      Left            =   960
      TabIndex        =   62
      Top             =   4920
      Width           =   3735
   End
   Begin VB.Label Para3 
      BackStyle       =   0  'Transparent
      Caption         =   "Bond Strength (1st ply - 2nd ply)"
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
      Left            =   960
      TabIndex        =   61
      Top             =   4560
      Width           =   3735
   End
   Begin VB.Label para1 
      BackStyle       =   0  'Transparent
      Caption         =   "Total Grammage of Laminate"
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
      Left            =   960
      TabIndex        =   60
      Top             =   3840
      Width           =   3735
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   120
      Y1              =   3240
      Y2              =   9600
   End
   Begin VB.Shape Shape1 
      Height          =   495
      Left            =   120
      Top             =   3240
      Width           =   11415
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Observation"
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
      Left            =   9840
      TabIndex        =   59
      Top             =   3360
      Width           =   1215
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Specification"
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
      Left            =   7080
      TabIndex        =   58
      Top             =   3360
      Width           =   1215
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Unit of Measure"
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
      Left            =   4440
      TabIndex        =   57
      Top             =   3360
      Width           =   1815
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Test Parameteres"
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
      Left            =   1680
      TabIndex        =   56
      Top             =   3360
      Width           =   2055
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Sr. No."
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
      Left            =   240
      TabIndex        =   55
      Top             =   3360
      Width           =   735
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Net Qty."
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
      Left            =   8520
      TabIndex        =   54
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Invoice No."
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
      Left            =   5520
      TabIndex        =   53
      Top             =   2520
      Width           =   1095
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Batch No"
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
      TabIndex        =   52
      Top             =   2520
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Specification"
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
      TabIndex        =   50
      Top             =   2040
      Width           =   1575
   End
   Begin VB.Label lbwono 
      BackStyle       =   0  'Transparent
      Caption         =   "Wo No."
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
      TabIndex        =   49
      Top             =   1560
      Width           =   1095
   End
   Begin VB.Label lblProduct 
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
      Height          =   495
      Left            =   240
      TabIndex        =   48
      Top             =   1080
      Width           =   1575
   End
   Begin VB.Label lblParty 
      BackStyle       =   0  'Transparent
      Caption         =   "Customer Name"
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
      TabIndex        =   0
      Top             =   600
      Width           =   1575
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "Bond Strength (4rd ply - 5th ply)"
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
      Left            =   960
      TabIndex        =   115
      Top             =   5640
      Width           =   3735
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "6"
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
      TabIndex        =   114
      Top             =   5640
      Width           =   375
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      Height          =   9975
      Left            =   0
      Top             =   360
      Width           =   11655
   End
End
Attribute VB_Name = "FrmTc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mEntrymode As String, msqlstr As String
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
    '*************** For Last 3 TextBox Visible *********
Private Sub chk14_Click()
    Dim a As String
    a = 1
    If chk14.Value = a Then
        txtspec14.Visible = True
        txtob14.Visible = True
    Else
        txtspec14.Visible = False
        txtob14.Visible = False
    End If
End Sub

Private Sub chk15_Click()
    Dim b As String
    b = 1
    If chk15.Value = b Then
        txtspec15.Visible = True
        txtob15.Visible = True
    Else
        txtspec15.Visible = False
        txtob15.Visible = False
    End If
End Sub

Private Sub chk16_Click()
    Dim c As String
    c = 1
    If chk16.Value = c Then
        txtspec16.Visible = True
        txtob16.Visible = True
    Else
        txtspec16.Visible = False
        txtob16.Visible = False
    End If
End Sub
 '*************** For Batch TextBox Visible *********
Private Sub chkbatch_Click()
    Dim abc As String
    abc = 1
    If chkbatch.Value = abc Then
        txtbatch.Visible = True
    Else
        txtbatch.Visible = False
    End If
End Sub

Private Sub cmdclose_Click(Index As Integer)
    Unload Me
    Unload frmmain
    Unload FrmTc
End Sub

Private Sub cmdEditItem_Click()
    '***** For Edit Exesting TC *****
    cmdSave1.Enabled = True
    cmdPrint.Enabled = False
    cmdCancel.Enabled = False
    cmdEditItem.Enabled = False
    cmdsaveas.Enabled = True
    Call textenable
End Sub

Private Sub cmdPrint_Click()
    printdoc.getdesigndata "DI"
    printdoc.Top = (Me.Height - printdoc.Height) / 2
    printdoc.Left = (Me.Width - printdoc.Width) / 2
    txtcopy.Visible = True
    Text1.Visible = True
    printdoc.Visible = True
End Sub
Private Sub cmdSave1_Click()
    'check of black record Data
    If txtWonumber.text = "" Then
        MsgBox "Please Select Workorder and Fill Record !", vbOKOnly + vbInformation
    Else
    
    Dim mConn As New ADODB.Connection
    Dim mTc As New ADODB.Recordset
    Dim mRs As New ADODB.Recordset
    Dim mTc1 As New ADODB.Recordset
    Dim rsdata1 As New ADODB.Recordset
    Dim mParty As String, mItem As String, msrl As String, mEntrymode As String
        
        
        mTc.Open "Select Count(*) From Sysobjects Where Name = 'TCMaster'", CnnDatabase, adOpenDynamic, adLockReadOnly
        
        If mTc.Fields(0) = 0 Then
            CnnDatabase.Execute "Create Table TCMaster (Srl Varchar(10),DocDate Datetime,Jobcard varchar(25),Yearcode varchar(12),Party Varchar(10),Code varchar(10),NetQty Money,GrossQty Money,Wono Varchar(50),Batch Varchar(25),Chlnno Varchar(50),MainSpec Varchar(100),Spec1 varchar(200),Spec2 varchar(200),Spec3 varchar(200),Spec4 varchar(200),Spec5 varchar(200),Spec6 varchar(200),Spec7 varchar(200),Spec8 varchar(200),Spec9 varchar(200),Spec10 varchar(200),Spec11 varchar(200),Spec12 varchar(200),Spec13 varchar(200),spec14 varchar(200),Spec15 varchar(200),Spec16 varchar(200),Obsrv1 varchar(200),Obsrv2 varchar(200),Obsrv3 varchar(200),Obsrv4 varchar(200),Obsrv5 varchar(200),Obsrv6 varchar(200),Obsrv7 varchar(200),Obsrv8 varchar(200),Obsrv9 varchar(200),Obsrv10 varchar(200),Obsrv11 varchar(200),Obsrv12 varchar(200),Obsrv13 varchar(200),Obsrv14 varchar(200),Obsrv15 Varchar(200),Obsrv16 Varchar(200),Mes3 varchar(20),Mes4 varchar(20),Mes5 varchar(20),Mes6 varchar(20),Mes7 varchar(20),Mes12 varchar(20))"
        End If
        
        mParty = FindValue("Select Isnull(Code,'') as PartyName From Master Where Name = '" + txtparty.text + "' and Name <>''")
        mItem = FindValue("Select Isnull(Code,'') as PartyName From ItemMaster Where Name = '" + txtiName.text + "' and Name <>''")
        'mDate = Format(datedoc.mDocDate, "dd/mm/yyyy")
        
        If txtsrl.text <> "" Then mEntrymode = "EDIT"
        
        mTc1.Open "Select Count(*) From TcMaster", CnnDatabase, adOpenDynamic, adLockReadOnly
        If mEntrymode <> "EDIT" Then
            If mTc1.Fields(0) = 0 Then
               msrl = "1"
            Else
               msrl = FindDocno("select isnull(max(srl),'') as srl from TcMaster")
            End If
        End If
        
        If mEntrymode = "EDIT" Then
            DeleteData "TCMaster", "", "srl='" + txtsrl.text + "'"
        End If
        
        OpenRsAdd rsdata1, "TCMaster", ""
        With rsdata1
            .AddNew
            NullValueChange rsdata1
            !Party = mParty
            !Code = mItem
            !Wono = txtWonumber.text
            !MainSpec = txtSpec.text
            !Batch = txtbatch.text
            !Docdate = Format(txtDate.Value, "dd/mm/yyyy")
            !Chlnno = txtchlnno.text
            !JobCard = txtjobcard.text
            !NetQty = Val(txtnetqty.text)
            !GrossQty = Val(txtgrossqty.text)
            !Spec1 = txtspec1.text
            !Spec2 = txtspec2.text
            !Spec3 = txtspec3.text
            !Spec4 = txtspec4.text
            !Spec5 = txtspec5.text
            !Spec6 = txtspec6.text
            !Spec7 = txtspec7.text
            !Spec8 = txtspec8.text
            !Spec9 = txtspec9.text
            !Spec10 = txtspec10.text
            !Spec11 = txtspec11.text
            !Spec12 = txtSpec12.text
            !Spec13 = txtspec13.text
            !Spec14 = txtspec14.text
            !Spec15 = txtspec15.text
            !Spec16 = txtspec16.text
            !Obsrv1 = txtob1.text
            !Obsrv2 = txtob2.text
            !Obsrv3 = txtob3.text
            !Obsrv4 = txtob4.text
            !Obsrv5 = txtob5.text
            !Obsrv6 = txtob6.text
            !Obsrv7 = txtob7.text
            !Obsrv8 = txtob8.text
            !Obsrv9 = txtob9.text
            !Obsrv10 = txtob10.text
            !Obsrv11 = txtob11.text
            !Obsrv12 = txtob12.text
            !Obsrv13 = txtob13.text
            !Obsrv14 = txtob14.text
            !Obsrv15 = txtob15.text
            !Obsrv16 = txtob16.text
            !Mes3 = cbou3.text
            !Mes4 = cbou4.text
            !Mes5 = cbou5.text
            !Mes6 = cbou6.text
            !Mes7 = cbou7.text
            !Mes12 = cbou12.text
            !Para2 = cbopara2.text
            !YearCode = "00101042011"
             
            If mEntrymode = "EDIT" Then
               !srl = txtsrl.text
            Else
                If Len(msrl) = "1" Then
                   !srl = "00000" + msrl
                End If
                If Len(msrl) = "2" Then
                   !srl = "0000" + msrl
                End If
                If Len(msrl) = "3" Then
                   !srl = "000" + msrl
                End If
                If Len(msrl) = "4" Then
                   !srl = "00" + msrl
                End If
                If Len(msrl) = "5" Then
                   !srl = "0" + msrl
                End If
                If Len(msrl) = "6" Then
                   !srl = msrl
                End If
            End If
            msqlstr = "Update AddonRs Set F022 = 'YES' Where Srl = '" + txtchlnno.text + "' And Yearcode = '00101042011' "
            mRs.Open msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
        .Update
        End With
        mTc.Close
        mTc1.Close
        TextBoxBlank Me
        MsgBox "Record Saved Successfully", vbOKOnly + vbInformation
        
        cmdEditItem.Enabled = False
        cmdPrint.Enabled = False
        cmdCancel.Enabled = True
        cmdSave1.Enabled = False
        cmdsaveas.Enabled = False

    End If

End Sub

Private Sub cmdcancel_Click()
    TextBoxBlank Me

    cmdSave1.Enabled = False
    cmdsaveas.Enabled = True
    cmdPrint.Enabled = False
    cmdCancel.Enabled = False
    
End Sub

Private Sub cmdsaveas_Click()
    
    '***** Edit Exesting TC and Create New Using Save As ****
    
    Dim Response As String
    Response = MsgBox("Are You Sure Want To Create New TC ?", vbYesNo + vbQuestion)
    
    If Response = "6" Then
        Dim mConn As New ADODB.Connection
        Dim mTc As New ADODB.Recordset
        Dim mRs As New ADODB.Recordset
        Dim mTc1 As New ADODB.Recordset
        Dim rsdata1 As New ADODB.Recordset
        Dim mParty As String, mItem As String, msrl As String, mEntrymode As String
        Dim lastsrl As String
        
        mTc.Open "Select Count(*) From Sysobjects Where Name = 'TCMaster'", CnnDatabase, adOpenDynamic, adLockReadOnly
        
        mParty = FindValue("Select Isnull(Code,'') as PartyName From Master Where Name = '" + txtparty.text + "' and Name <>''")
        mItem = FindValue("Select Isnull(Code,'') as PartyName From ItemMaster Where Name = '" + txtiName.text + "' and Name <>''")
            
        lastsrl = FindDocno("select isnull(max(srl),'') as srl from TcMaster")
            
        OpenRsAdd rsdata1, "TCMaster", ""
            With rsdata1
                .AddNew
                NullValueChange rsdata1
                !Party = mParty
                !Code = mItem
                !Wono = txtWonumber.text
                !MainSpec = txtSpec.text
                !Batch = txtbatch.text
                !Docdate = txtDate.Value
                !Chlnno = txtchlnno.text
                !JobCard = txtjobcard.text
                !NetQty = Val(txtnetqty.text)
                !GrossQty = Val(txtgrossqty.text)
                !Spec1 = txtspec1.text
                !Spec2 = txtspec2.text
                !Spec3 = txtspec3.text
                !Spec4 = txtspec4.text
                !Spec5 = txtspec5.text
                !Spec6 = txtspec6.text
                !Spec7 = txtspec7.text
                !Spec8 = txtspec8.text
                !Spec9 = txtspec9.text
                !Spec10 = txtspec10.text
                !Spec11 = txtspec11.text
                !Spec12 = txtSpec12.text
                !Spec13 = txtspec13.text
                !Spec14 = txtspec14.text
                !Spec15 = txtspec15.text
                !Spec16 = txtspec16.text
                !Obsrv1 = txtob1.text
                !Obsrv2 = txtob2.text
                !Obsrv3 = txtob3.text
                !Obsrv4 = txtob4.text
                !Obsrv5 = txtob5.text
                !Obsrv6 = txtob6.text
                !Obsrv7 = txtob7.text
                !Obsrv8 = txtob8.text
                !Obsrv9 = txtob9.text
                !Obsrv10 = txtob10.text
                !Obsrv11 = txtob11.text
                !Obsrv12 = txtob12.text
                !Obsrv13 = txtob13.text
                !Obsrv14 = txtob14.text
                !Obsrv15 = txtob15.text
                !Obsrv16 = txtob16.text
                !Mes3 = cbou3.text
                !Mes4 = cbou4.text
                !Mes5 = cbou5.text
                !Mes6 = cbou6.text
                !Mes7 = cbou7.text
                !Mes12 = cbou12.text
                !Para2 = cbopara2.text
                !YearCode = "00101042011"
                
                
                
                    If Len(lastsrl) = "1" Then
                       !srl = "00000" + lastsrl
                    End If
                    If Len(lastsrl) = "2" Then
                       !srl = "0000" + lastsrl
                    End If
                    If Len(lastsrl) = "3" Then
                       !srl = "000" + lastsrl
                    End If
                    If Len(lastsrl) = "4" Then
                       !srl = "00" + lastsrl
                    End If
                    If Len(lastsrl) = "5" Then
                       !srl = "0" + lastsrl
                    End If
                    If Len(lastsrl) = "6" Then
                       !srl = lastsrl
                    End If
               
                '!srl = Val(lastsrl)
               
                msqlstr = "Update AddonRs Set F022 = 'YES' Where Srl = '" + txtchlnno.text + "' And Yearcode = '00101042011' "
                mRs.Open msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
            .Update
            End With
            mTc.Close
            'mTc1.Close
            TextBoxBlank Me
            MsgBox "Record Saved Successfully", vbOKOnly + vbInformation
        
        
        cmdPrint.Enabled = False
        cmdCancel.Enabled = True
        cmdEditItem.Enabled = False
        cmdSave1.Enabled = False
        cmdsaveas.Enabled = False
    
    Else
        Call textdisable
        cmdEditItem.Enabled = True
        cmdsaveas.Enabled = False
        cmdPrint.Enabled = True
        cmdCancel.Enabled = False
        cmdSave1.Enabled = False
    End If
    
End Sub
Private Sub Form_Load()
    txtWonumber = ""
    formcenter FrmTc
    txtDate.Value = Format(Now, "DD-MMM-YYYY")
    cmdEditItem.Enabled = False
    cmdPrint.Enabled = False
    cmdsaveas.Enabled = False
    cmdSave1.Enabled = False
End Sub

Private Sub PrintDoc_()
    printdoc.Visible = False
End Sub


Private Sub txtbatch_Lostfocus()
    'Dim mBatch As String, mSno As String
    'Dim mBatchQty As Currency
    'Dim mBatchQty2 As Currency
    'mBatch = Mid(Trim(txtbatch.text), 2, Len(Trim(txtbatch.text)))
    'Dim rsBatch As New ADODB.Recordset
    'mBatchQty = Val(FindValue("select sum(qty) from stock where  Batch='" + mBatch + "' and  NotInStock=0 and WoNumber = '" + mWONumber + "'"))
    'mBatchQty2 = Val(FindValue("select sum(qty2) from stock where Batch='" + mBatch + "' and NotInStock=0 and WoNumber = '" + mWONumber + "'"))
   '
    'If mBatchQty > 0 Then
    '    OpenRsView rsBatch, "", "", "select Batch,ExpDate,MfgDate from stock where code='" + mItemCode + "' and Batch='" + mBatch + "' and Qty>0 and Store='" + mStore + "'"
    '    If rsBatch.EOF = False Then
    '
    '    End If
    '    rsBatch.Close
    'End If
    'txtbatch.text = ""
End Sub
' *** Load the 1st Specification Calculation form ***
Private Sub txtspec1_Click()
    FrmTc.Show
End Sub
'*** Enter Tc srl and Press Tab then all record load in all field ***
Private Sub txtSrl_LostFocus()
    Dim msrl As String, mPName As String, mItem As String, srl As String
    Dim mTCEdit As New ADODB.Recordset
    msrl = txtsrl.text
    cmdSave1.Enabled = False
    msqlstr = "Select * from TCMaster Where Srl = '" + msrl + "'"
    
    mTCEdit.Open msqlstr, CnnDatabase, adOpenDynamic, adLockReadOnly
    
    srl = FindValue("Select Isnull(Srl,'') as srl from TcMaster Where Srl = '" + msrl + "'")
    
    If srl <> "" Then
        mPName = FindValue("Select Isnull(Name,'') as Party from Master Where Code = '" + mTCEdit!Party + "'")
        mItem = FindValue("Select Isnull(Name,'') as Iname from ItemMaster Where Code = '" + mTCEdit!Code + "'")
    Else
        MsgBox "Enter Six Digit Serial No.", vbOKOnly + vbInformation
        txtsrl.SetFocus
    End If
    If mTCEdit.EOF <> True Then
            txtparty.text = mPName
            txtiName.text = mItem
            txtWonumber.text = mTCEdit!Wono
            txtSpec.text = mTCEdit!MainSpec
            txtbatch.text = mTCEdit!Batch
            txtjobcard.text = mTCEdit!JobCard
            txtDate.Value = mTCEdit!Docdate
            txtchlnno.text = mTCEdit!Chlnno
            txtnetqty.text = mTCEdit!NetQty
            txtgrossqty.text = mTCEdit!GrossQty
            txtspec1.text = mTCEdit!Spec1
            txtspec2.text = mTCEdit!Spec2
            txtspec3.text = mTCEdit!Spec3
            txtspec4.text = mTCEdit!Spec4
            txtspec5.text = mTCEdit!Spec5
            txtspec6.text = mTCEdit!Spec6
            txtspec7.text = mTCEdit!Spec7
            txtspec8.text = mTCEdit!Spec8
            txtspec9.text = mTCEdit!Spec9
            txtspec10.text = mTCEdit!Spec10
            txtspec11.text = mTCEdit!Spec11
            txtSpec12.text = mTCEdit!Spec12
            txtspec13.text = mTCEdit!Spec13
            txtspec14.text = mTCEdit!Spec14
            txtspec15.text = mTCEdit!Spec15
            txtspec16.text = mTCEdit!Spec16
            txtob1.text = mTCEdit!Obsrv1
            txtob2.text = mTCEdit!Obsrv2
            txtob3.text = mTCEdit!Obsrv3
            txtob4.text = mTCEdit!Obsrv4
            txtob5.text = mTCEdit!Obsrv5
            txtob6.text = mTCEdit!Obsrv6
            txtob7.text = mTCEdit!Obsrv7
            txtob8.text = mTCEdit!Obsrv8
            txtob9.text = mTCEdit!Obsrv9
            txtob10.text = mTCEdit!Obsrv10
            txtob11.text = mTCEdit!Obsrv11
            txtob12.text = mTCEdit!Obsrv12
            txtob13.text = mTCEdit!Obsrv13
            txtob14.text = mTCEdit!Obsrv14
            txtob15.text = mTCEdit!Obsrv15
            txtob16.text = mTCEdit!Obsrv16
            cbou3.text = mTCEdit!Mes3
            cbou4.text = mTCEdit!Mes4
            cbou5.text = mTCEdit!Mes5
            cbou6.text = mTCEdit!Mes6
            cbou7.text = mTCEdit!Mes7
            cbou12.text = mTCEdit!Mes12
            cbopara2.text = mTCEdit!Para2
            
            
    End If
        Call textdisable
        cmdEditItem.Enabled = True
        cmdsaveas.Enabled = False
        cmdPrint.Enabled = True
        cmdCancel.Enabled = False
    
    '***** when edit tc and record in user checkbox textbox then it visible *****
    
        If txtbatch.text <> "" Then
            txtbatch.Visible = True
        Else
            txtbatch.Visible = False
        End If
        
        If txtspec14.text <> "" Then
            txtspec14.Visible = True
        Else
           txtspec14.Visible = False
        End If
        
        If txtspec15.text <> "" Then
            txtspec15.Visible = True
        Else
           txtspec15.Visible = False
        End If
        
        If txtspec16.text <> "" Then
            txtspec16.Visible = True
        Else
           txtspec16.Visible = False
        End If
    
        If txtob14.text <> "" Then
            txtob14.Visible = True
        Else
           txtob14.Visible = False
        End If
        
        If txtob15.text <> "" Then
            txtob15.Visible = True
        Else
           txtob15.Visible = False
        End If
        If txtob16.text <> "" Then
            txtob16.Visible = True
        Else
           txtob16.Visible = False
        End If
     
End Sub
'*** for Workorder Selection ***
Private Sub txtWonumber_DblClick()
    With frmpickdata
        If gCompany <> "SURAJ" Then
            .mMultiSelect = False
            .mRepStr = " from workorder as a" & _
                " inner join itemmaster on itemmaster.code=a.code" & _
                " Where a.CloseFlag=0" & _
                " order by a.docdate,a.type,a.srl"
            .mRepCode = "PICKDATA - WORKORDER"
            .lblheading.Caption = "Pick from Work Order"
            .Tag = "WorkOrder"
            .Show vbModal
            txtWonumber.text = .Tag
        End If
    End With
    txtiName.text = FindValue("select name from itemmaster where code = (Select Code From Workorder Where Yearcode+Type+Prefix+Srl = '" + txtWonumber.text + "')")
    txtnetqty.text = FindValue("Select Qty From Workorder Where Yearcode+Type+Prefix+Srl = '" + txtWonumber.text + "'")
    Dim OrdNumber As String
    OrdNumber = FindValue("Select Woparent From Workorder Where Yearcode+Type+Prefix+Srl = '" + txtWonumber.text + "'")
    txtparty.text = FindValue("Select Name From Master Where Code = (Select Code From Orders Where YEarcode+Type+PRefix+Srl = (Select Left(Woparent,22)+Right(WOparent,6) From Workorder Where Yearcode+Type+Prefix+Srl = '" + txtWonumber.text + "'))")
    Unload frmpickdata
    
    If txtsrl.text <> "" Then
        cmdsaveas.Enabled = True
    Else
        cmdSave1.Enabled = True
        cmdEditItem.Enabled = False
        cmdPrint.Enabled = False
        cmdsaveas.Enabled = False
        cmdCancel.Enabled = True
    End If
End Sub
Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
    txtcopy.Visible = False
End Sub
Private Sub printdoc_printdoc()
    pointerglass
    Call PrintVoucher(txtsrl.text, printdoc.mdesignname)
    printdoc.Visible = False
    txtcopy.Visible = True
    pointerdefault
End Sub

'*** The Number of Printout of TC ***

Private Function PrintVoucher(xsrl As String, xdesignname As String)
    Dim msqlstr As String, mpage As String, i As Integer
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    mpage = txtcopy.text
    For i = 0 To mpage - 1
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatformats where code='" + xdesignname + "'", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            mBodyTop = Val(Mid(rsDocDesign.Fields("Dividers"), 7, 5))
            mBodyBottom = Val(Mid(rsDocDesign.Fields("Dividers"), 13, 5))
            mBase1 = "TCmaster"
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
            msqlstr = " from TCMaster " _
                & " Where Srl = '" + txtsrl.text + "'"
                
            Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
        End If
        rsDocDesign.Close
        
        'Col.Header Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            msqlstr = " from AddonSG" _
                & " Where Srl = '" + txtsrl.text + "' " _
                
            Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
        End If
        rsDocDesign.Close
        
        lastpage = True
        'Footer Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            msqlstr = " from AddonSG" _
                & " Left Outer Join Stock on Stock.YearCode=Left(AddonSG.F001,11) And Stock.Branch=AddonSG.Branch " _
                & "   And Stock.Type=SubString(AddonSG.F012,12,3) And Stock.Prefix=SubString(AddonSG.F012,15,8)" _
                & "   And Stock.Sno=SubString(AddonSG.F012,23,5) And Stock.Srl=SubString(AddonSG.F012,28,7)"
            Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
        End If
        rsDocDesign.Close
        Printer.EndDoc
        firstpage = False
        multiplepage = False
        lastpage = False
        pageno = 0
    Next
    txtcopy.Visible = False
End Function
'All textbox disable After entry Srl and Press tabkey
Private Sub textdisable()
            txtparty.Enabled = False
            txtiName.Enabled = False
            txtWonumber.Enabled = False
            txtSpec.Enabled = False
            txtbatch.Enabled = False
            txtjobcard.Enabled = False
            txtDate.Enabled = False
            txtchlnno.Enabled = False
            txtnetqty.Enabled = False
            txtgrossqty.Enabled = False
            txtspec1.Enabled = False
            txtspec2.Enabled = False
            txtspec3.Enabled = False
            txtspec4.Enabled = False
            txtspec5.Enabled = False
            txtspec6.Enabled = False
            txtspec7.Enabled = False
            txtspec8.Enabled = False
            txtspec9.Enabled = False
            txtspec10.Enabled = False
            txtspec11.Enabled = False
            txtSpec12.Enabled = False
            txtspec13.Enabled = False
            txtspec14.Enabled = False
            txtspec15.Enabled = False
            txtspec16.Enabled = False
            txtob1.Enabled = False
            txtob2.Enabled = False
            txtob3.Enabled = False
            txtob4.Enabled = False
            txtob5.Enabled = False
            txtob6.Enabled = False
            txtob7.Enabled = False
            txtob8.Enabled = False
            txtob9.Enabled = False
            txtob10.Enabled = False
            txtob11.Enabled = False
            txtob12.Enabled = False
            txtob13.Enabled = False
            txtob14.Enabled = False
            txtob15.Enabled = False
            txtob16.Enabled = False
            cbou3.Enabled = False
            cbou4.Enabled = False
            cbou5.Enabled = False
            cbou6.Enabled = False
            cbou7.Enabled = False
            cbou12.Enabled = False
            cbopara2.Enabled = False
            
    
End Sub

'All Textbox enable After Presss Edit Button
Private Sub textenable()
            'txtparty.Enabled = True
            'txtiName.Enabled = True
            txtWonumber.Enabled = True
            txtSpec.Enabled = True
            txtbatch.Enabled = True
            txtjobcard.Enabled = True
            txtDate.Enabled = True
            txtchlnno.Enabled = True
            txtnetqty.Enabled = True
            txtgrossqty.Enabled = True
            txtspec1.Enabled = True
            txtspec2.Enabled = True
            txtspec3.Enabled = True
            txtspec4.Enabled = True
            txtspec5.Enabled = True
            txtspec6.Enabled = True
            txtspec7.Enabled = True
            txtspec8.Enabled = True
            txtspec9.Enabled = True
            txtspec10.Enabled = True
            txtspec11.Enabled = True
            txtSpec12.Enabled = True
            txtspec13.Enabled = True
            txtspec14.Enabled = True
            txtspec15.Enabled = True
            txtspec16.Enabled = True
            txtob1.Enabled = True
            txtob2.Enabled = True
            txtob3.Enabled = True
            txtob4.Enabled = True
            txtob5.Enabled = True
            txtob6.Enabled = True
            txtob7.Enabled = True
            txtob8.Enabled = True
            txtob9.Enabled = True
            txtob10.Enabled = True
            txtob11.Enabled = True
            txtob12.Enabled = True
            txtob13.Enabled = True
            txtob14.Enabled = True
            txtob15.Enabled = True
            txtob16.Enabled = True
            cbou3.Enabled = True
            cbou4.Enabled = True
            cbou5.Enabled = True
            cbou6.Enabled = True
            cbou7.Enabled = True
            cbou12.Enabled = True
            cbopara2.Enabled = True
End Sub
