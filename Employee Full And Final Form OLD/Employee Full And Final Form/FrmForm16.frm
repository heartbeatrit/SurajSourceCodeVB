VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmForm16 
   Appearance      =   0  'Flat
   BackColor       =   &H80000003&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   10425
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11385
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Calibri"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   10425
   ScaleWidth      =   11385
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   -120
      ScaleHeight     =   465
      ScaleWidth      =   11625
      TabIndex        =   120
      Top             =   9980
      Width           =   11655
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000B&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   0
      ScaleHeight     =   465
      ScaleWidth      =   11385
      TabIndex        =   11
      Top             =   0
      Width           =   11415
      Begin XButtons.XButton XButton1 
         Height          =   450
         Left            =   10920
         TabIndex        =   13
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   450
         _ExtentX        =   794
         _ExtentY        =   794
         ImageLeft       =   2.533
         Picture         =   "FrmForm16.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1182740
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "FORM - 16 "
         BeginProperty Font 
            Name            =   "Segoe UI Symbol"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   4800
         TabIndex        =   12
         Top             =   0
         Width           =   1815
      End
   End
   Begin VB.CheckBox chkTfat 
      Appearance      =   0  'Flat
      BackColor       =   &H80000003&
      Caption         =   "Check1"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   8520
      TabIndex        =   10
      Top             =   -360
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.ComboBox CmbPerd 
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
      Height          =   330
      Left            =   1680
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1680
      Width           =   4095
   End
   Begin VB.ComboBox CmbParty 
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
      Height          =   330
      Left            =   1680
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1200
      Width           =   7455
   End
   Begin VB.ComboBox CmbComp 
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
      Height          =   330
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   720
      Width           =   4215
   End
   Begin VB.ComboBox CmbBranch 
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
      Height          =   330
      Left            =   6840
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   720
      Width           =   2295
   End
   Begin XButtons.XButton CmdGenerate 
      Height          =   345
      Left            =   6000
      TabIndex        =   4
      Top             =   1680
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   609
      ForeColor       =   0
      Caption         =   "&Refresh"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1314074
   End
   Begin XButtons.XButton CmdGen 
      Height          =   465
      Left            =   120
      TabIndex        =   114
      Top             =   2160
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   820
      ForeColor       =   12582912
      Caption         =   "&General Info"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1314074
   End
   Begin XButtons.XButton CmdChallan 
      Height          =   465
      Left            =   1320
      TabIndex        =   115
      Top             =   2160
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   820
      ForeColor       =   12582912
      Caption         =   "&Challan Entry"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1314074
   End
   Begin XButtons.XButton cmd1 
      Height          =   465
      Left            =   2640
      TabIndex        =   116
      Top             =   2160
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   820
      ForeColor       =   12582912
      Caption         =   "Form&16 (1)"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1314074
   End
   Begin XButtons.XButton Cmd2 
      Height          =   465
      Left            =   3960
      TabIndex        =   117
      Top             =   2160
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   820
      ForeColor       =   12582912
      Caption         =   "Form16 (&2)"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1314074
   End
   Begin XButtons.XButton Cmd3 
      Height          =   465
      Left            =   5280
      TabIndex        =   118
      Top             =   2160
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   820
      ForeColor       =   12582912
      Caption         =   "Form16 (&3)"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1314074
   End
   Begin XButtons.XButton Cmd4 
      Height          =   465
      Left            =   6600
      TabIndex        =   119
      Top             =   2160
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   820
      ForeColor       =   12582912
      Caption         =   "Form16 (&4)"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1314074
   End
   Begin XButtons.XButton Cmd5 
      Height          =   465
      Left            =   7920
      TabIndex        =   88
      Top             =   2160
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   820
      ForeColor       =   16711680
      Caption         =   "&Verification"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1314074
   End
   Begin VB.PictureBox PICA1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   7335
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   11355
      TabIndex        =   143
      Top             =   2640
      Visible         =   0   'False
      Width           =   11385
      Begin VB.TextBox TxtTotal1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9480
         Locked          =   -1  'True
         TabIndex        =   192
         Top             =   6240
         Width           =   1695
      End
      Begin VB.TextBox txtHP 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7080
         TabIndex        =   189
         Top             =   5760
         Width           =   1815
      End
      Begin VB.TextBox txtCOnvLess 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7080
         TabIndex        =   188
         Top             =   5400
         Width           =   1815
      End
      Begin VB.TextBox txtMedical 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5280
         TabIndex        =   176
         Top             =   3480
         Width           =   1575
      End
      Begin VB.TextBox txtSpAllow 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5280
         TabIndex        =   175
         Top             =   2040
         Width           =   1575
      End
      Begin VB.TextBox txtPFComp 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5280
         TabIndex        =   172
         Top             =   2400
         Width           =   1575
      End
      Begin VB.TextBox txtBonus 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5280
         TabIndex        =   171
         Top             =   2760
         Width           =   1575
      End
      Begin VB.TextBox txtIncentive 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5280
         TabIndex        =   167
         Top             =   3120
         Width           =   1575
      End
      Begin VB.TextBox TxtBasic50 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9360
         Locked          =   -1  'True
         TabIndex        =   164
         Top             =   1320
         Width           =   1815
      End
      Begin VB.TextBox txtHrent 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7080
         Locked          =   -1  'True
         TabIndex        =   163
         Top             =   1320
         Width           =   1815
      End
      Begin VB.TextBox txtConv 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5280
         TabIndex        =   157
         Top             =   1680
         Width           =   1575
      End
      Begin VB.TextBox txtGSalary 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5280
         TabIndex        =   148
         Top             =   960
         Width           =   1575
      End
      Begin VB.TextBox txt1bAmt 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5040
         TabIndex        =   147
         Top             =   3960
         Width           =   1815
      End
      Begin VB.TextBox txt1cAmt 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5040
         TabIndex        =   146
         Top             =   4440
         Width           =   1815
      End
      Begin VB.TextBox TxtTotalAllow 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9480
         Locked          =   -1  'True
         TabIndex        =   145
         Top             =   4920
         Width           =   1695
      End
      Begin VB.TextBox txtHRA 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5280
         TabIndex        =   144
         Top             =   1320
         Width           =   1575
      End
      Begin XButtons.XButton cmdRent 
         Height          =   345
         Left            =   7080
         TabIndex        =   162
         Top             =   960
         Width           =   1830
         _ExtentX        =   3228
         _ExtentY        =   609
         ForeColor       =   12582912
         Caption         =   "Rent Entry"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1117892
      End
      Begin XButtons.XButton XButton2 
         Height          =   330
         Left            =   4400
         TabIndex        =   168
         Top             =   960
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   582
         ForeColor       =   12582912
         Caption         =   "Details"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1117892
      End
      Begin XButtons.XButton XButton6 
         Height          =   465
         Left            =   9960
         TabIndex        =   200
         Top             =   6720
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmForm16.frx":07BE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1117892
      End
      Begin XButtons.XButton XButton9 
         Height          =   330
         Left            =   4400
         TabIndex        =   203
         Top             =   1320
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   582
         ForeColor       =   12582912
         Caption         =   "Details"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1117892
      End
      Begin XButtons.XButton XButton10 
         Height          =   330
         Left            =   4400
         TabIndex        =   204
         Top             =   1680
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   582
         ForeColor       =   12582912
         Caption         =   "Details"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1117892
      End
      Begin XButtons.XButton XButton11 
         Height          =   330
         Left            =   4400
         TabIndex        =   205
         Top             =   2040
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   582
         ForeColor       =   12582912
         Caption         =   "Details"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1117892
      End
      Begin XButtons.XButton XButton12 
         Height          =   330
         Left            =   4400
         TabIndex        =   206
         Top             =   2400
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   582
         ForeColor       =   12582912
         Caption         =   "Details"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1117892
      End
      Begin XButtons.XButton XButton13 
         Height          =   330
         Left            =   4400
         TabIndex        =   207
         Top             =   2760
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   582
         ForeColor       =   12582912
         Caption         =   "Details"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1117892
      End
      Begin XButtons.XButton XButton14 
         Height          =   330
         Left            =   4400
         TabIndex        =   208
         Top             =   3480
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   582
         ForeColor       =   12582912
         Caption         =   "Details"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1117892
      End
      Begin VB.Label Label42 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Less : HRA/Rent Paid - 10% Basic/40% or 50% of Basic "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   360
         TabIndex        =   191
         Top             =   5760
         Width           =   3735
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label41 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Less : Conveyance"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   190
         Top             =   5400
         Width           =   3735
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label36 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Medical"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   177
         Top             =   3480
         Width           =   525
      End
      Begin VB.Label Label35 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Special Allow"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   174
         Top             =   2040
         Width           =   915
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PF (Company)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   173
         Top             =   2400
         Width           =   1020
      End
      Begin VB.Label Label30 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Bonus"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   170
         Top             =   2760
         Width           =   435
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Incentive "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   166
         Top             =   3120
         Width           =   720
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "40 % or 50 % Of Basic"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   9480
         TabIndex        =   165
         Top             =   960
         Width           =   1755
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblConv 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Conveyance"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   156
         Top             =   1680
         Width           =   900
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DETAILS OF SALARY PAID AND ANY OTHER INCOME AND TAX DEDUCTED"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   155
         Top             =   120
         Width           =   5865
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "1. Gross Salary"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   154
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(a) Salary as per provisions contained in section 17(1)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   153
         Top             =   960
         Width           =   3870
      End
      Begin VB.Line Line9 
         X1              =   4320
         X2              =   4320
         Y1              =   480
         Y2              =   7320
      End
      Begin VB.Line Line10 
         X1              =   6960
         X2              =   6960
         Y1              =   480
         Y2              =   7320
      End
      Begin VB.Line Line11 
         X1              =   9120
         X2              =   9120
         Y1              =   480
         Y2              =   7320
      End
      Begin VB.Line Line12 
         X1              =   0
         X2              =   11400
         Y1              =   480
         Y2              =   480
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(b) Value of perquisites u/s 17(2) (as per Form No. 12 BB, wherever applicable)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   360
         TabIndex        =   152
         Top             =   3960
         Width           =   3795
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(c) Profit in lieu of salary under section 17(3) (as per Form No. 12 BB, wherever applicable)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   360
         TabIndex        =   151
         Top             =   4440
         Width           =   4050
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(d) Total"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   150
         Top             =   4920
         Width           =   3735
         WordWrap        =   -1  'True
      End
      Begin VB.Line Line13 
         X1              =   4320
         X2              =   6960
         Y1              =   4800
         Y2              =   4800
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "HRA"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   149
         Top             =   1320
         Width           =   2715
         WordWrap        =   -1  'True
      End
   End
   Begin VB.PictureBox PicChallan 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   7335
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   11385
      TabIndex        =   31
      Top             =   2640
      Visible         =   0   'False
      Width           =   11415
      Begin VB.TextBox Txtvalue1 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   350
         Left            =   2400
         TabIndex        =   32
         Top             =   960
         Visible         =   0   'False
         Width           =   1695
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridChallan 
         Height          =   5415
         Left            =   360
         TabIndex        =   33
         Top             =   720
         Width           =   10455
         _ExtentX        =   18441
         _ExtentY        =   9551
         _Version        =   393216
         BackColor       =   16777215
         Rows            =   13
         FixedCols       =   0
         RowHeightMin    =   350
         BackColorFixed  =   -2147483637
         BackColorBkg    =   -2147483637
         WordWrap        =   -1  'True
         AllowUserResizing=   3
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin XButtons.XButton XButton7 
         Height          =   465
         Left            =   9720
         TabIndex        =   201
         Top             =   6720
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmForm16.frx":0D18
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1969530
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Details of Tax Deducted and Deposited in the Central Government Account Through Challan"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1800
         TabIndex        =   34
         Top             =   240
         Width           =   7710
      End
   End
   Begin VB.PictureBox PicGen 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   7335
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   11385
      TabIndex        =   14
      Top             =   2640
      Width           =   11415
      Begin VB.OptionButton OptSenior 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Senior Citizon"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   9600
         Style           =   1  'Graphical
         TabIndex        =   140
         Top             =   120
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.TextBox txtDOB 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         Height          =   315
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   139
         Top             =   120
         Width           =   1815
      End
      Begin VB.TextBox txtCertificateNo 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         Height          =   315
         Left            =   3000
         TabIndex        =   5
         Top             =   120
         Width           =   2175
      End
      Begin VB.TextBox txtAddressEmployer 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   22
         Top             =   1200
         Width           =   5175
      End
      Begin VB.TextBox txtAddressEmployee 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   5520
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   21
         Top             =   1200
         Width           =   5415
      End
      Begin VB.TextBox txtPanDeducter 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   20
         Top             =   3000
         Width           =   2655
      End
      Begin VB.TextBox txtTANNO 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2880
         Locked          =   -1  'True
         TabIndex        =   19
         Top             =   3000
         Width           =   2295
      End
      Begin VB.TextBox txtPanEmployee 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5520
         TabIndex        =   18
         Top             =   3000
         Width           =   2535
      End
      Begin VB.TextBox txtEmpid 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8400
         Locked          =   -1  'True
         TabIndex        =   17
         Top             =   3000
         Width           =   2535
      End
      Begin VB.TextBox txtValue 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   350
         Left            =   2520
         TabIndex        =   15
         Top             =   4200
         Visible         =   0   'False
         Width           =   1695
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridQuatter 
         Height          =   2535
         Left            =   120
         TabIndex        =   16
         Top             =   3840
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   4471
         _Version        =   393216
         BackColor       =   16777215
         Rows            =   6
         RowHeightMin    =   350
         BackColorFixed  =   -2147483637
         BackColorBkg    =   -2147483637
         WordWrap        =   -1  'True
         MergeCells      =   1
         AllowUserResizing=   3
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
      End
      Begin XButtons.XButton XButton8 
         Height          =   465
         Left            =   9960
         TabIndex        =   202
         Top             =   6600
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmForm16.frx":1272
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2163036
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date of Birth :-"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5760
         TabIndex        =   138
         Top             =   120
         Width           =   1230
      End
      Begin VB.Line Line2 
         X1              =   0
         X2              =   11400
         Y1              =   2520
         Y2              =   2520
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Certificate No."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   30
         Top             =   135
         Width           =   1185
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name and address of the Employer"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1320
         TabIndex        =   29
         Top             =   720
         Width           =   2520
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name and address of the Employee"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6960
         TabIndex        =   28
         Top             =   720
         Width           =   2550
      End
      Begin VB.Line Line1 
         X1              =   5400
         X2              =   5400
         Y1              =   0
         Y2              =   3360
      End
      Begin VB.Line Line3 
         X1              =   0
         X2              =   11400
         Y1              =   600
         Y2              =   600
      End
      Begin VB.Line Line4 
         X1              =   0
         X2              =   11400
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Line Line5 
         X1              =   0
         X2              =   11400
         Y1              =   2880
         Y2              =   2880
      End
      Begin VB.Line Line6 
         X1              =   0
         X2              =   11400
         Y1              =   3360
         Y2              =   3360
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PAN of the Deducter"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   27
         Top             =   2595
         Width           =   1485
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TAN of the Deducter"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3240
         TabIndex        =   26
         Top             =   2595
         Width           =   1485
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PAN of the Employee"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5640
         TabIndex        =   25
         Top             =   2595
         Width           =   1515
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Employee Ref No. Provided By Employer"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   8160
         TabIndex        =   24
         Top             =   2595
         Width           =   3060
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Summary of amount paid/credited and tax deducted at source thereon in respect of the Employee"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2160
         TabIndex        =   23
         Top             =   3480
         Width           =   7050
      End
   End
   Begin VB.PictureBox PicA5 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   7335
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   11385
      TabIndex        =   95
      Top             =   2640
      Visible         =   0   'False
      Width           =   11415
      Begin VB.TextBox txtAmtPay 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9480
         TabIndex        =   196
         Top             =   3120
         Width           =   1695
      End
      Begin VB.TextBox txtNos 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9480
         TabIndex        =   193
         Top             =   2760
         Width           =   1695
      End
      Begin VB.TextBox txt16 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7080
         TabIndex        =   142
         Top             =   240
         Width           =   1935
      End
      Begin VB.TextBox txthead20 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   720
         TabIndex        =   141
         Top             =   2280
         Width           =   3615
      End
      Begin VB.TextBox txt20 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9480
         TabIndex        =   137
         Top             =   2280
         Width           =   1695
      End
      Begin VB.TextBox txtAmt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000003&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   360
         TabIndex        =   102
         Top             =   5880
         Width           =   1695
      End
      Begin VB.TextBox txtDesRes 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2640
         TabIndex        =   101
         Top             =   5400
         Width           =   3375
      End
      Begin VB.TextBox txtFatherName 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7200
         TabIndex        =   100
         Top             =   4920
         Width           =   3975
      End
      Begin VB.TextBox Taxpayable17 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9480
         Locked          =   -1  'True
         TabIndex        =   99
         Top             =   480
         Width           =   1695
      End
      Begin VB.TextBox txt18 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9480
         Locked          =   -1  'True
         TabIndex        =   98
         Top             =   960
         Width           =   1695
      End
      Begin VB.TextBox TxtTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9480
         Locked          =   -1  'True
         TabIndex        =   97
         Top             =   1920
         Width           =   1695
      End
      Begin VB.TextBox txtNameRes 
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   720
         TabIndex        =   96
         Top             =   4920
         Width           =   4455
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   10005
         TabIndex        =   103
         Top             =   6240
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmForm16.frx":17CC
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   986140
      End
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   8880
         TabIndex        =   104
         Top             =   6240
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "FrmForm16.frx":1D26
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   986140
      End
      Begin VB.Label Label45 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Monthly Tax Payable"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   195
         Top             =   3120
         Width           =   3375
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label43 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nos. of Installment"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   194
         Top             =   2760
         Width           =   3375
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "20."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   136
         Top             =   2280
         Width           =   3375
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "16. Relief under section 89 (attached details)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   113
         Top             =   240
         Width           =   3375
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "17. Tax Payable (15-16)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   112
         Top             =   600
         Width           =   3375
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label58 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   $"FrmForm16.frx":2280
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   780
         Left            =   360
         TabIndex        =   111
         Top             =   960
         Width           =   4020
         WordWrap        =   -1  'True
      End
      Begin VB.Line Line24 
         X1              =   4560
         X2              =   4560
         Y1              =   0
         Y2              =   4200
      End
      Begin VB.Line Line25 
         X1              =   6840
         X2              =   6840
         Y1              =   0
         Y2              =   4200
      End
      Begin VB.Line Line26 
         X1              =   9120
         X2              =   9120
         Y1              =   0
         Y2              =   4200
      End
      Begin VB.Label lblAmt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "In Word .---------------------------------------------------------------------"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2280
         TabIndex        =   109
         Top             =   5880
         Width           =   6060
      End
      Begin VB.Label Label61 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(Designation) do here by certify that a sum of Rs. "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6240
         TabIndex        =   108
         Top             =   5400
         Width           =   4215
      End
      Begin VB.Label Label62 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "working in the capacity of "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   107
         Top             =   5400
         Width           =   2220
      End
      Begin VB.Label Label63 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Son/Daughter of "
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   5400
         TabIndex        =   106
         Top             =   4920
         Width           =   1455
      End
      Begin VB.Label Label55 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "I,"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   105
         Top             =   4920
         Width           =   120
      End
      Begin VB.Label Label64 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "19. Tax Payable (17-18)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   110
         Top             =   1920
         Width           =   3375
         WordWrap        =   -1  'True
      End
   End
   Begin VB.PictureBox PicA4 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   7335
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   11385
      TabIndex        =   72
      Top             =   2640
      Visible         =   0   'False
      Width           =   11415
      Begin VB.TextBox TxtvalueB 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Height          =   350
         Left            =   9480
         TabIndex        =   160
         Top             =   120
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.TextBox TxtDedTot2 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   80
         Top             =   2880
         Width           =   1935
      End
      Begin VB.TextBox TxtDeductionTotal 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   81
         Top             =   3360
         Width           =   1935
      End
      Begin VB.TextBox txtTotalINcome 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   82
         Top             =   3840
         Width           =   1935
      End
      Begin VB.TextBox taxonIncome 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   83
         Top             =   4200
         Width           =   1935
      End
      Begin VB.TextBox txtSurcharge 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   85
         Top             =   5040
         Width           =   1935
      End
      Begin VB.TextBox txtEduCess 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   86
         Top             =   5400
         Width           =   1935
      End
      Begin VB.TextBox TaxPayable15 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   87
         Top             =   6000
         Width           =   1935
      End
      Begin VB.TextBox taxonIncomeActual 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9240
         Locked          =   -1  'True
         TabIndex        =   84
         Top             =   4600
         Width           =   1935
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridB 
         Height          =   2175
         Left            =   4080
         TabIndex        =   159
         Top             =   480
         Width           =   7095
         _ExtentX        =   12515
         _ExtentY        =   3836
         _Version        =   393216
         BackColor       =   16777215
         Rows            =   6
         Cols            =   5
         RowHeightMin    =   350
         BackColorFixed  =   -2147483637
         BackColorBkg    =   -2147483637
         WordWrap        =   -1  'True
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   ".|Gross Amount             |Qualifying Amount   |Deductable Amount|"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   5
      End
      Begin XButtons.XButton XButton3 
         Height          =   465
         Left            =   10080
         TabIndex        =   197
         Top             =   6600
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmForm16.frx":232F
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2427458
      End
      Begin VB.Label Label29 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Deduction 2"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   169
         Top             =   2880
         Width           =   2670
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label94 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(B). Other Sections (e.g. 80E, 80G,80TTA etc.) under Chapter VI-A"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   360
         TabIndex        =   94
         Top             =   240
         Width           =   3495
         WordWrap        =   -1  'True
      End
      Begin VB.Line Line21 
         BorderStyle     =   6  'Inside Solid
         X1              =   3960
         X2              =   3960
         Y1              =   0
         Y2              =   6960
      End
      Begin VB.Line Line22 
         X1              =   6480
         X2              =   6480
         Y1              =   2880
         Y2              =   9840
      End
      Begin VB.Line Line23 
         X1              =   8880
         X2              =   8880
         Y1              =   2880
         Y2              =   9840
      End
      Begin VB.Label Label95 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(i) Section 80 D Mediclaim premium"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   600
         TabIndex        =   93
         Top             =   840
         Width           =   2670
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label96 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(ii) Section 80TTA"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   600
         TabIndex        =   92
         Top             =   1200
         Width           =   2670
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label97 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(iii) Section 80E"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   600
         TabIndex        =   91
         Top             =   1560
         Width           =   2670
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label98 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(iv) Section CCG"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   600
         TabIndex        =   90
         Top             =   1920
         Width           =   2670
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label99 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(v) Section"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   600
         TabIndex        =   89
         Top             =   2280
         Width           =   2670
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label120 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "10. Aggregate of Deductable amount Under Chapter"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   360
         TabIndex        =   79
         Top             =   3360
         Width           =   3495
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label122 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "11. Total Income (8-10)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   78
         Top             =   3840
         Width           =   3495
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "12. Tax on Total Income As per Calculation"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   77
         Top             =   4200
         Width           =   3375
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "13. Surcharge (on computed at s no. 12)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   76
         Top             =   5040
         Width           =   3255
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "15. Tax Payable (12+13+14)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   75
         Top             =   6000
         Width           =   3375
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label56 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "14. Edu Cess & She Cess(on computed at s no. 12 & 13)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   360
         TabIndex        =   74
         Top             =   5400
         Width           =   3255
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "12. Tax on Total Income Actual"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   600
         TabIndex        =   73
         Top             =   4605
         Width           =   2895
         WordWrap        =   -1  'True
      End
   End
   Begin VB.PictureBox PicA3 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   7335
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   11385
      TabIndex        =   63
      Top             =   2640
      Visible         =   0   'False
      Width           =   11415
      Begin VB.TextBox TxtValueVI 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8160
         TabIndex        =   161
         Top             =   480
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.TextBox txt9c 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4200
         TabIndex        =   65
         Top             =   5880
         Width           =   1935
      End
      Begin VB.TextBox txt9b 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4200
         TabIndex        =   64
         Top             =   5520
         Width           =   1935
      End
      Begin VB.TextBox txtDedTot1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   6480
         Locked          =   -1  'True
         TabIndex        =   66
         Top             =   6120
         Width           =   1815
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridVI 
         Height          =   3855
         Left            =   4080
         TabIndex        =   158
         Top             =   960
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   6800
         _Version        =   393216
         BackColor       =   16777215
         Rows            =   11
         Cols            =   4
         RowHeightMin    =   350
         BackColorFixed  =   -2147483637
         BackColorBkg    =   -2147483637
         WordWrap        =   -1  'True
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   "|Heading                            | Gross Amount                  |   Qualifying Amount "
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   4
      End
      Begin XButtons.XButton XButton4 
         Height          =   465
         Left            =   9840
         TabIndex        =   198
         Top             =   6600
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmForm16.frx":2889
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2229276
      End
      Begin VB.Line Line7 
         X1              =   3840
         X2              =   3840
         Y1              =   0
         Y2              =   6960
      End
      Begin VB.Label Label78 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(c) Section 80CCC"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   480
         TabIndex        =   71
         Top             =   5880
         Width           =   1530
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label77 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(b) Section 80CCC"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   480
         TabIndex        =   70
         Top             =   5520
         Width           =   1530
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label67 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(a) Section 80C"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   480
         TabIndex        =   69
         Top             =   960
         Width           =   2415
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label66 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(A). Sections 80C, 80CCC and 80CCD"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   480
         TabIndex        =   68
         Top             =   600
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label65 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "9. Deductions under Chapter VI-A"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   67
         Top             =   240
         Width           =   2535
         WordWrap        =   -1  'True
      End
   End
   Begin VB.PictureBox PICA2 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFC0C0&
      ForeColor       =   &H80000008&
      Height          =   7335
      Left            =   0
      ScaleHeight     =   7305
      ScaleWidth      =   11385
      TabIndex        =   35
      Top             =   2640
      Visible         =   0   'False
      Width           =   11415
      Begin VB.TextBox txtSec10Amt 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9480
         Locked          =   -1  'True
         TabIndex        =   185
         Top             =   1680
         Width           =   1695
      End
      Begin VB.TextBox txtSec10Tot 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2640
         Locked          =   -1  'True
         TabIndex        =   184
         Top             =   1680
         Width           =   1695
      End
      Begin VB.TextBox txtH3Sec10 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   600
         TabIndex        =   183
         Top             =   1320
         Width           =   1695
      End
      Begin VB.TextBox txtH2Sec10 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   600
         TabIndex        =   182
         Top             =   960
         Width           =   1695
      End
      Begin VB.TextBox txtH1Sec10 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   600
         TabIndex        =   181
         Top             =   600
         Width           =   1695
      End
      Begin VB.TextBox txtAmt3Sec10 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2640
         TabIndex        =   180
         Top             =   1320
         Width           =   1695
      End
      Begin VB.TextBox txtAmt2Sec10 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2640
         TabIndex        =   179
         Top             =   960
         Width           =   1695
      End
      Begin VB.TextBox txtAmt1Sec10 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2640
         TabIndex        =   178
         Top             =   600
         Width           =   1695
      End
      Begin VB.PictureBox Picture8 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2400
         ScaleHeight     =   255
         ScaleWidth      =   735
         TabIndex        =   133
         Top             =   6240
         Width           =   735
         Begin VB.OptionButton OptMinus75 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "-"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   360
            Style           =   1  'Graphical
            TabIndex        =   135
            Top             =   0
            Width           =   375
         End
         Begin VB.OptionButton OptPlus75 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "+"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   0
            Style           =   1  'Graphical
            TabIndex        =   134
            Top             =   0
            Width           =   375
         End
      End
      Begin VB.PictureBox Picture7 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2400
         ScaleHeight     =   255
         ScaleWidth      =   735
         TabIndex        =   130
         Top             =   5880
         Width           =   735
         Begin VB.OptionButton OptMinus74 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "-"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   360
            Style           =   1  'Graphical
            TabIndex        =   132
            Top             =   0
            Width           =   375
         End
         Begin VB.OptionButton OptPlus74 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "+"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   0
            Style           =   1  'Graphical
            TabIndex        =   131
            Top             =   0
            Width           =   375
         End
      End
      Begin VB.PictureBox Picture6 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2400
         ScaleHeight     =   255
         ScaleWidth      =   735
         TabIndex        =   127
         Top             =   5520
         Width           =   735
         Begin VB.OptionButton OptMinus73 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "-"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   360
            Style           =   1  'Graphical
            TabIndex        =   129
            Top             =   0
            Width           =   375
         End
         Begin VB.OptionButton OptPlus73 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "+"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   0
            Style           =   1  'Graphical
            TabIndex        =   128
            Top             =   0
            Width           =   375
         End
      End
      Begin VB.PictureBox Picture5 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2400
         ScaleHeight     =   255
         ScaleWidth      =   735
         TabIndex        =   124
         Top             =   5160
         Width           =   735
         Begin VB.OptionButton OptMinus72 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "-"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   360
            Style           =   1  'Graphical
            TabIndex        =   126
            Top             =   0
            Width           =   375
         End
         Begin VB.OptionButton OptPlus72 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "+"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   0
            Style           =   1  'Graphical
            TabIndex        =   125
            Top             =   0
            Width           =   375
         End
      End
      Begin VB.PictureBox Picture4 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2400
         ScaleHeight     =   255
         ScaleWidth      =   735
         TabIndex        =   121
         Top             =   4800
         Width           =   735
         Begin VB.OptionButton OptPlus71 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "+"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   0
            Style           =   1  'Graphical
            TabIndex        =   123
            Top             =   0
            Width           =   375
         End
         Begin VB.OptionButton OptMinus71 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            Caption         =   "-"
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   360
            Style           =   1  'Graphical
            TabIndex        =   122
            Top             =   0
            Width           =   375
         End
      End
      Begin VB.TextBox txt7Amt5 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3240
         TabIndex        =   50
         Top             =   6240
         Width           =   1455
      End
      Begin VB.TextBox TxtHead75 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   600
         TabIndex        =   49
         Top             =   6240
         Width           =   1575
      End
      Begin VB.TextBox txt7Amt3 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3240
         TabIndex        =   46
         Top             =   5520
         Width           =   1455
      End
      Begin VB.TextBox txt7Amt4 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3240
         TabIndex        =   48
         Top             =   5880
         Width           =   1455
      End
      Begin VB.TextBox TxtHead73 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   600
         TabIndex        =   45
         Top             =   5520
         Width           =   1575
      End
      Begin VB.TextBox TxtHead74 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   600
         TabIndex        =   47
         Top             =   5880
         Width           =   1575
      End
      Begin VB.TextBox Txt8 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9600
         Locked          =   -1  'True
         TabIndex        =   53
         Top             =   6960
         Width           =   1575
      End
      Begin VB.TextBox txt7 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9600
         Locked          =   -1  'True
         TabIndex        =   52
         Top             =   6600
         Width           =   1575
      End
      Begin VB.TextBox Txt7Total 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3240
         Locked          =   -1  'True
         TabIndex        =   51
         Top             =   6600
         Width           =   1455
      End
      Begin VB.TextBox TxtHead72 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   600
         TabIndex        =   43
         Top             =   5160
         Width           =   1575
      End
      Begin VB.TextBox TxtHead71 
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   600
         TabIndex        =   41
         Top             =   4800
         Width           =   1575
      End
      Begin VB.TextBox txt7Amt2 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3240
         TabIndex        =   44
         Top             =   5160
         Width           =   1455
      End
      Begin VB.TextBox txt7Amt1 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3240
         TabIndex        =   42
         Top             =   4800
         Width           =   1455
      End
      Begin VB.TextBox Txt6 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   9600
         Locked          =   -1  'True
         TabIndex        =   40
         Top             =   3960
         Width           =   1575
      End
      Begin VB.TextBox txtTotal4ab 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   39
         Top             =   3600
         Width           =   1695
      End
      Begin VB.TextBox txtTaxonEmployment 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5040
         TabIndex        =   38
         Top             =   3240
         Width           =   1695
      End
      Begin VB.TextBox TxtEntAllow 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H00F7FABA&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5040
         TabIndex        =   37
         Top             =   2880
         Width           =   1695
      End
      Begin VB.TextBox txtBalanceAmt 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000003&
         CausesValidation=   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   7320
         Locked          =   -1  'True
         TabIndex        =   36
         Top             =   2160
         Width           =   1695
      End
      Begin XButtons.XButton XButton5 
         Height          =   465
         Left            =   10080
         TabIndex        =   199
         Top             =   120
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmForm16.frx":2DE3
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1968762
      End
      Begin VB.Label Label34 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3360
         TabIndex        =   187
         Top             =   360
         Width           =   855
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "2. Less : Allowance to the extent exempt under section 10"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   240
         TabIndex        =   186
         Top             =   120
         Width           =   4215
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label51 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3840
         TabIndex        =   62
         Top             =   4560
         Width           =   495
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label49 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "8. Gross total income (6+7)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   61
         Top             =   6960
         Width           =   3855
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label48 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "7. Add : Any other income reported by the Employee"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   60
         Top             =   4320
         Width           =   3855
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label46 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "6. Income chargeable under the head 'Salaries' (3-5)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   360
         TabIndex        =   59
         Top             =   3960
         Width           =   3855
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label44 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "5. Aggregate of 4 (a) and (b)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   360
         TabIndex        =   58
         Top             =   3600
         Width           =   2415
         WordWrap        =   -1  'True
      End
      Begin VB.Line Line17 
         X1              =   9120
         X2              =   9120
         Y1              =   0
         Y2              =   7320
      End
      Begin VB.Line Line16 
         X1              =   6840
         X2              =   6840
         Y1              =   0
         Y2              =   7320
      End
      Begin VB.Line Line15 
         X1              =   4800
         X2              =   4800
         Y1              =   0
         Y2              =   7320
      End
      Begin VB.Label Label40 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(b) Tax on Employment"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   480
         TabIndex        =   57
         Top             =   3240
         Width           =   2175
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label39 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(a) Entertainment Allowance"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   480
         TabIndex        =   56
         Top             =   2880
         Width           =   2175
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label38 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "4. Deductions :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   55
         Top             =   2520
         Width           =   1215
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label37 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "3. Balance (1-2)"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   360
         TabIndex        =   54
         Top             =   2160
         Width           =   1215
         WordWrap        =   -1  'True
      End
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Period "
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   1680
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Employee Name"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   1200
      Width           =   1455
   End
   Begin VB.Label LblBranch 
      BackStyle       =   0  'Transparent
      Caption         =   "Branch"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6000
      TabIndex        =   7
      Top             =   720
      Width           =   855
   End
   Begin VB.Label lblcomp 
      BackStyle       =   0  'Transparent
      Caption         =   "Company"
      BeginProperty Font 
         Name            =   "Segoe UI Symbol"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   720
      Width           =   855
   End
End
Attribute VB_Name = "FrmForm16"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim textval As String, textval1 As String, textval2 As String, textval3 As String, textval4 As String, textval5 As String, textval6 As String, textval7 As String, textval8 As String, textval9 As String, textval10 As String, textval11 As String, textval12 As String, textval13 As String, textval14 As String, textval15 As String, textval16 As String, textval17 As String, textval18 As String
Dim NUMval As String, NUMval1 As String, NUMval2 As String, NUMval3 As String, NUMval4 As String, NUMval5 As String, NUMval6 As String, NUMval7 As String, NUMval8 As String, NUMval9 As String, NUMval10 As String, NUMval11 As String, NUMval12 As String, NUMval13 As String, NUMval14 As String, NUMval15 As String, NUMval16 As String, NUMval17 As String, NUMval18 As String
Dim textval19 As String, textval20 As String, textval21 As String, textval22 As String, textval23 As String, textval24 As String, textval25 As String, textval26 As String, textval27 As String, textval28 As String, textval29 As String, textval30 As String, textval31 As String, textval32 As String, textval33 As String, textval34 As String, textval35 As String, textval36 As String, textval37 As String
Dim NUMval19 As String, NUMval20 As String, NUMval21 As String, NUMval22 As String, NUMval23 As String, NUMval24 As String, NUMval25 As String, NUMval26 As String, NUMval27 As String, NUMval28 As String, NUMval29 As String, NUMval30 As String, NUMval31 As String, NUMval32 As String, NUMval33 As String, NUMval34 As String, NUMval35 As String, NUMval36 As String, NUMval37 As String
Dim textval38 As String, textval39 As String, textval40 As String
Dim NUMval38 As String, NUMval39 As String, NUMval40 As String
Dim gCompany As String
Dim mFromdate As String, mToDate As String
Public mTempHouseRentEmp As String
Private Sub CmbBranch_LostFocus()
    Dim mRs As New ADODB.Recordset
    If chkTfat.Value = 0 Then
        mRs.Open "Select Empid as Code,EName+' '+EFName+' '+ESName as Name From Employee Where Branch ='" + CmbBranch.text + "' And Status='W' Order By Name", cnndatabase, adOpenDynamic, adLockReadOnly
    Else
        mRs.Open "Select Empid as Code,Name as Name From Employee Where Branch ='" + CmbBranch.text + "' And Status='W' Order By Name", cnndatabase, adOpenDynamic, adLockReadOnly
    End If
    CmbParty.Clear
    Do While mRs.EOF <> True
        CmbParty.AddItem mRs!Name + "-" + mRs!Code
        mRs.MoveNext
    Loop
    mRs.Close
    
            'Dim mRs As New ADODB.Recordset
    mRs.Open "Select StartDate,lastDate From " + mnTfatSet + ".dbo.TfatPerd Where Code='" & Left(CmbComp.text, InStr(1, CmbComp.text, "-") - 1) & "' Order by 1", cnndatabase, adOpenDynamic, adLockReadOnly
    CmbPerd.Clear
    Do While mRs.EOF <> True
        CmbPerd.AddItem Format(mRs.Fields(0), "DD-MMM-YYYY") + " TO " + Format(mRs.Fields(1), "DD-MMM-YYYY")
        mRs.MoveNext
    Loop
    mRs.Close
End Sub

Private Sub CmbComp_Click()
            Dim mRs As New ADODB.Recordset
mRs.Open "Select Code As Branch From " + mnTfatSet + ".dbo.TfatBranch Where compCode='" & Left(CmbComp.text, InStr(1, CmbComp.text, "-") - 1) & "' Order by Name+'-'+Code", cnndatabase, adOpenDynamic, adLockReadOnly
CmbBranch.Clear
Do While mRs.EOF <> True
    CmbBranch.AddItem mRs.Fields(0)
    mRs.MoveNext
Loop
mRs.Close

End Sub

Private Sub cmd1_Click()
    PicGen.Visible = False
    PicChallan.Visible = False
    PICA1.Visible = True
    PICA2.Visible = False
    PicA3.Visible = False
    PicA4.Visible = False
    PicA5.Visible = False
    CmdGen.BackColor = vbWhite
    CmdChallan.BackColor = vbWhite
    cmd1.BackColor = vb3DShadow
    Cmd2.BackColor = vbWhite
    Cmd3.BackColor = vbWhite
    Cmd4.BackColor = vbWhite
    Cmd5.BackColor = vbWhite
    

End Sub

Private Sub Cmd2_Click()
    PicGen.Visible = False
    PicChallan.Visible = False
    PICA1.Visible = False
    PICA2.Visible = True
    PicA3.Visible = False
    PicA4.Visible = False
    PicA5.Visible = False
    CmdGen.BackColor = vbWhite
    CmdChallan.BackColor = vbWhite
    cmd1.BackColor = vbWhite
    Cmd2.BackColor = vb3DShadow
    Cmd3.BackColor = vbWhite
    Cmd4.BackColor = vbWhite
    Cmd5.BackColor = vbWhite
    

End Sub

Private Sub Cmd3_Click()
    PicGen.Visible = False
    PicChallan.Visible = False
    PICA1.Visible = False
    PICA2.Visible = False
    PicA3.Visible = True
    PicA4.Visible = False
    PicA5.Visible = False
    CmdGen.BackColor = vbWhite
    CmdChallan.BackColor = vbWhite
    cmd1.BackColor = vbWhite
    Cmd2.BackColor = vbWhite
    Cmd3.BackColor = vb3DShadow
    Cmd4.BackColor = vbWhite
    Cmd5.BackColor = vbWhite

End Sub

Private Sub Cmd4_Click()
    PicGen.Visible = False
    PicChallan.Visible = False
    PICA1.Visible = False
    PICA2.Visible = False
    PicA3.Visible = False
    PicA4.Visible = True
    PicA5.Visible = False
    CmdGen.BackColor = vbWhite
    CmdChallan.BackColor = vbWhite
    cmd1.BackColor = vbWhite
    Cmd2.BackColor = vbWhite
    Cmd3.BackColor = vbWhite
    Cmd4.BackColor = vb3DShadow
    Cmd5.BackColor = vbWhite
    
End Sub

Private Sub Cmd5_Click()
    PicGen.Visible = False
    PicChallan.Visible = False
    PICA1.Visible = False
    PICA2.Visible = False
    PicA3.Visible = False
    PicA4.Visible = False
    PicA5.Visible = True
    CmdGen.BackColor = vbWhite
    CmdChallan.BackColor = vbWhite
    cmd1.BackColor = vbWhite
    Cmd2.BackColor = vbWhite
    Cmd3.BackColor = vbWhite
    Cmd4.BackColor = vbWhite
    Cmd5.BackColor = vb3DShadow
    Gettot

End Sub

Private Sub CmdChallan_Click()
    PicGen.Visible = False
    PicChallan.Visible = True
    PICA1.Visible = False
    PICA2.Visible = False
    PicA3.Visible = False
    PicA4.Visible = False
    PicA5.Visible = False
    CmdGen.BackColor = vbWhite
    CmdChallan.BackColor = vb3DShadow
    cmd1.BackColor = vbWhite
    Cmd2.BackColor = vbWhite
    Cmd3.BackColor = vbWhite
    Cmd4.BackColor = vbWhite
    Cmd5.BackColor = vbWhite
End Sub

Private Sub CmdGen_Click()
    PicGen.Visible = True
    CmdGen.BackColor = vb3DShadow
    CmdChallan.BackColor = vbWhite
    cmd1.BackColor = vbWhite
    Cmd2.BackColor = vbWhite
    Cmd3.BackColor = vbWhite
    Cmd4.BackColor = vbWhite
    Cmd5.BackColor = vbWhite
    PicChallan.Visible = False
    PICA1.Visible = False
    PICA2.Visible = False
    PicA3.Visible = False
    PicA4.Visible = False
    PicA5.Visible = False
    
End Sub

Private Sub CmdGenerate_Click()
        
        If CmbBranch.text = "" Then
            CmbBranch.SetFocus
            Exit Sub
        End If
        If CmbPerd.text = "" Then
            CmbPerd.SetFocus
            Exit Sub
        End If
        If CmbComp.text = "" Then
            CmbComp.SetFocus
            Exit Sub
        End If
        If CmbParty.text = "" Then
            CmbParty.SetFocus
            Exit Sub
        End If
    
        CmdGen.Enabled = True
        CmdChallan.Enabled = True
        cmd1.Enabled = True
        Cmd2.Enabled = True
        Cmd3.Enabled = True
        Cmd4.Enabled = True
        Cmd5.Enabled = True
'        CmdGen_Click
        mFromdate = Left(CmbPerd.text, 11)
        mToDate = Right(CmbPerd.text, 11)
        
        Dim ABC As New ADODB.Recordset
        Dim mAc As String
        mAc = CmbPerd.text
        GridQuatter.Cols = 5
        GridQuatter.Clear
        GridChallan.Clear
                GridQuatter.TextMatrix(0, 0) = "Quatter(s)"
                GridQuatter.TextMatrix(0, 1) = "Reciept No. of Original quarterly statements of TDS under sun-section(3) of section 200"
                GridQuatter.TextMatrix(0, 2) = "Amount paid/credited"
                GridQuatter.TextMatrix(0, 3) = "Amount of tax deducted"
                GridQuatter.TextMatrix(0, 4) = "Amount of tax deposited/remitted"
                GridQuatter.RowHeight(0) = 500
                GridQuatter.ColWidth(1) = 3500
                
                GridQuatter.TextMatrix(1, 0) = "Quatter I"
                GridQuatter.TextMatrix(2, 0) = "Quatter II"
                GridQuatter.TextMatrix(3, 0) = "Quatter III"
                GridQuatter.TextMatrix(4, 0) = "Quatter IV"
                GridQuatter.TextMatrix(5, 0) = "Total (Rs.)"
                
                GridChallan.Cols = 6
                GridChallan.TextMatrix(0, 0) = "Sr No."
                GridChallan.TextMatrix(0, 1) = "Tax deposited in respect of the deductee"
                GridChallan.TextMatrix(0, 2) = "BSR Code of the Bank branch"
                GridChallan.TextMatrix(0, 3) = "Date on which tax deposited (dd/mm/yyyy)"
                GridChallan.TextMatrix(0, 4) = "Challan serial no."
                GridChallan.TextMatrix(0, 5) = "Status of matching with OLTAS"
                GridChallan.RowHeight(0) = 700
                
        If FindValue("Select Empid from Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'") <> "" Then
            ABC.Open "Select * from Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'", cnndatabase, adLockReadOnly, adLockReadOnly
            If ABC.EOF <> True Then
                 txtCertificateNo.text = ABC!CertNo
                 txtAddressEmployee.text = ABC!EmpAddress
                 txtAddressEmployer.text = ABC!compAddress
                 txtPanDeducter.text = ABC!CompPanno
                 txtTANNO.text = ABC!CompTanNo
                 txtPanEmployee.text = ABC!EmpPanno
                 txtEmpid.text = ABC!EmpRefNo
                 txtGSalary.text = ABC!GrossSalary
                ' txtHRA.Text = ABC!HRA
                 txtDOB.text = IIf(IsNull(ABC!DOB) = True, "", ABC!DOB)
                 OptSenior.Value = IIf(ABC!SC = "Yes", True, False)
                 txt1bAmt.text = ABC!BAmt1
                 txt1cAmt.text = ABC!CAmt1
                 TxtTotal1.text = ABC!Total1
                 txtH1Sec10.text = ABC!Heading21
                 txtAmt1Sec10.text = ABC!Amt21
                 txtH2Sec10.text = ABC!Heading22
                 txtAmt2Sec10.text = ABC!Amt22
                 txtH3Sec10.text = ABC!Heading23
                 txtAmt3Sec10.text = ABC!Amt23
                 txtSec10Tot.text = ABC!Sec10Total
                 txtSec10Amt.text = ABC!Sec10Amt
                 txtBalanceAmt.text = ABC!BalanceAmt
                 TxtEntAllow.text = ABC!EntAllow
                 txtTaxonEmployment.text = ABC!TaxonEmployment
                 txtTotal4ab.text = ABC!Total4ab
                 Txt6.text = ABC!Txt6
                 TxtHead71.text = ABC!Heading71
                 txt7Amt1.text = ABC!Amt71
                 TxtHead72.text = ABC!Heading72
                 txtIncentive.text = ABC!Inc
                 txt7Amt2.text = ABC!Amt72
                 TxtHead73.text = IIf(IsNull(ABC!Heading73) = True, "", ABC!Heading73)
                 txt7Amt3.text = ABC!Amt73
                 TxtHead74.text = IIf(IsNull(ABC!Heading74) = True, "", ABC!Heading74)
                 txt7Amt4.text = ABC!Amt74
                 TxtHead75.text = IIf(IsNull(ABC!Heading75) = True, "", ABC!Heading75)
                 txt7Amt5.text = ABC!Amt75
                 txtHrent.text = Val(ABC!Rent)
                 TxtBasic50.text = Val(ABC!BASIC50)
                 txtHRA.text = Val(ABC!HRA)
                 txtConv.text = Val(ABC!COnv)
                 
                 txtMedical.text = Val(ABC!Medical)
                 txtSpAllow.text = Val(ABC!SpAllow)
                 txtBonus.text = Val(ABC!Bonus)
                 txtPFComp.text = Val(ABC!PFCOMP)
                 txtCOnvLess.text = Val(ABC!LessConv)
                 txtHP.text = Val(ABC!LESSHRA)
                 
                 TxtTotal.text = Val(ABC!TaxPayable19)
                 txtNos.text = Val(ABC!Nos)
                    
                 txtAmtPay.text = Val(ABC!PAYAMT)
                    
                    
                 If ABC!Plus71 = "+" Then
                    OptPlus71.Value = True
                 Else
                    OptMinus71.Value = True
                 End If
                 If ABC!Plus72 = "+" Then
                    OptPlus72.Value = True
                 Else
                    OptMinus72.Value = True
                 End If
                 If ABC!Plus73 = "+" Then
                    OptPlus73.Value = True
                 Else
                    OptMinus73.Value = True
                 End If
                 If ABC!Plus74 = "+" Then
                    OptPlus74.Value = True
                 Else
                    OptMinus74.Value = True
                 End If
                 If ABC!Plus75 = "+" Then
                    OptPlus75.Value = True
                 Else
                    OptMinus75.Value = True
                 End If
                 
                 
                 
                 Txt7Total.text = ABC!Total7
                 
                 txt7.text = ABC!txt7
                 Txt8.text = ABC!txt8GrossIncome
                 
                 
                    If ABC!Ded1 <> "" Then GridVI.TextMatrix(1, 1) = ABC!Ded1
                    If ABC!Ded2 <> "" Then GridVI.TextMatrix(2, 1) = ABC!Ded2
                    If ABC!Ded3 <> "" Then GridVI.TextMatrix(3, 1) = ABC!Ded3
                    If ABC!Ded4 <> "" Then GridVI.TextMatrix(4, 1) = ABC!Ded4
                    If ABC!Ded5 <> "" Then GridVI.TextMatrix(5, 1) = ABC!Ded5
                    If ABC!Ded6 <> "" Then GridVI.TextMatrix(6, 1) = ABC!Ded6
                    If ABC!Ded7 <> "" Then GridVI.TextMatrix(7, 1) = ABC!Ded7
                    If ABC!Ded8 <> "" Then GridVI.TextMatrix(8, 1) = ABC!Ded8
                    If ABC!Ded9 <> "" Then GridVI.TextMatrix(9, 1) = ABC!Ded9
                    If ABC!Ded10 <> "" Then GridVI.TextMatrix(10, 1) = ABC!Ded10
                    
                    If Val(ABC!DedGAmt1) <> 0 Then GridVI.TextMatrix(1, 2) = Val(ABC!DedGAmt1)
                    If Val(ABC!DedGAmt2) <> 0 Then GridVI.TextMatrix(2, 2) = Val(ABC!DedGAmt2)
                    If Val(ABC!DedGAmt3) <> 0 Then GridVI.TextMatrix(3, 2) = Val(ABC!DedGAmt3)
                    If Val(ABC!DedGAmt4) <> 0 Then GridVI.TextMatrix(4, 2) = Val(ABC!DedGAmt4)
                    If Val(ABC!DedGAmt5) <> 0 Then GridVI.TextMatrix(5, 2) = Val(ABC!DedGAmt5)
                    If Val(ABC!DedGAmt6) <> 0 Then GridVI.TextMatrix(6, 2) = Val(ABC!DedGAmt6)
                    If Val(ABC!DedGAmt7) <> 0 Then GridVI.TextMatrix(7, 2) = Val(ABC!DedGAmt7)
                    If Val(ABC!DedGAmt8) <> 0 Then GridVI.TextMatrix(8, 2) = Val(ABC!DedGAmt8)
                    If Val(ABC!DedGAmt9) <> 0 Then GridVI.TextMatrix(9, 2) = Val(ABC!DedGAmt9)
                    If Val(ABC!DedGAmt10) <> 0 Then GridVI.TextMatrix(10, 2) = Val(ABC!DedGAmt10)
                    
                    If Val(ABC!DedAmt1) <> 0 Then GridVI.TextMatrix(1, 3) = ABC!DedAmt1
                    If Val(ABC!DedAmt2) <> 0 Then GridVI.TextMatrix(2, 3) = ABC!DedAmt2
                    If Val(ABC!DedAmt3) <> 0 Then GridVI.TextMatrix(3, 3) = ABC!DedAmt3
                    If Val(ABC!DedAmt4) <> 0 Then GridVI.TextMatrix(4, 3) = ABC!DedAmt4
                    If Val(ABC!DedAmt5) <> 0 Then GridVI.TextMatrix(5, 3) = ABC!DedAmt5
                    If Val(ABC!DedAmt6) <> 0 Then GridVI.TextMatrix(6, 3) = ABC!DedAmt6
                    If Val(ABC!DedAmt7) <> 0 Then GridVI.TextMatrix(7, 3) = ABC!DedAmt7
                    If Val(ABC!DedAmt8) <> 0 Then GridVI.TextMatrix(8, 3) = ABC!DedAmt8
                    If Val(ABC!DedAmt9) <> 0 Then GridVI.TextMatrix(9, 3) = ABC!DedAmt9
                    If Val(ABC!DedAmt10) <> 0 Then GridVI.TextMatrix(10, 3) = ABC!DedAmt10
                    
                    If Val(ABC!GAmtB1) <> 0 Then GridB.TextMatrix(1, 1) = ABC!GAmtB1
                    If Val(ABC!GAmtB2) <> 0 Then GridB.TextMatrix(2, 1) = ABC!GAmtB2
                    If Val(ABC!GAmtB3) <> 0 Then GridB.TextMatrix(3, 1) = ABC!GAmtB3
                    If Val(ABC!GAmtB4) <> 0 Then GridB.TextMatrix(4, 1) = ABC!GAmtB4
                    If Val(ABC!GAmtB5) <> 0 Then GridB.TextMatrix(5, 1) = ABC!GAmtB5
                    
                    If Val(ABC!QAmtB1) <> 0 Then GridB.TextMatrix(1, 2) = ABC!QAmtB1
                    If Val(ABC!QAmtB2) <> 0 Then GridB.TextMatrix(2, 2) = ABC!QAmtB2
                    If Val(ABC!QAmtB3) <> 0 Then GridB.TextMatrix(3, 2) = ABC!QAmtB3
                    If Val(ABC!QAmtB4) <> 0 Then GridB.TextMatrix(4, 2) = ABC!QAmtB4
                    If Val(ABC!QAmtB5) <> 0 Then GridB.TextMatrix(5, 2) = ABC!QAmtB5
                    
                    If Val(ABC!DAmtB1) <> 0 Then GridB.TextMatrix(1, 3) = ABC!DAmtB1
                    If Val(ABC!DAmtB2) <> 0 Then GridB.TextMatrix(2, 3) = ABC!DAmtB2
                    If Val(ABC!DAmtB3) <> 0 Then GridB.TextMatrix(3, 3) = ABC!DAmtB3
                    If Val(ABC!DAmtB4) <> 0 Then GridB.TextMatrix(4, 3) = ABC!DAmtB4
                    If Val(ABC!DAmtB5) <> 0 Then GridB.TextMatrix(5, 3) = ABC!DAmtB5
                    
                    txt9b.text = ABC!txt9b
                    txt9c.text = ABC!txt9c
                    txtDedTot1.text = ABC!totalDed1
                    TxtDedTot2.text = ABC!TotalDed2
                    TxtDeductionTotal.text = ABC!TotalDeduction
                    txtTotalINcome.text = ABC!TOtalIncome
                    taxonIncomeActual.text = ABC!taxonIncome
                    'taxonIncome.Text = ABC!taxonIncomeCAL
                    txtSurcharge.text = ABC!Surcharge
                    txtEduCess = ABC!EduCess
                    TaxPayable15.text = ABC!TaxPayable15
                    txt16.text = ABC!txt16
                    Taxpayable17.text = ABC!Taxpayable17
                    txt18.text = ABC!txt18
                    TxtTotal.text = ABC!TaxPayable19
                    txtNameRes.text = ABC!NameofRes
                    txtFatherName.text = ABC!FatherName
                    txtDesRes.text = ABC!DesignationRes
                    txtAmt.text = ABC!Amt
                    Gettot
            End If
            ABC.Close
            
            ABC.Open "Select * From Form16QUatter Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'", cnndatabase, adOpenDynamic, adLockReadOnly
            If ABC.EOF <> True Then
                i = 1
                Do While ABC.EOF <> True
                    
                    If ABC!Sno = "1" Then
                        GridQuatter.TextMatrix(i, 1) = ABC!RECNO
                        GridQuatter.TextMatrix(i, 2) = ABC!AmtPaid
                        GridQuatter.TextMatrix(i, 3) = ABC!AmtDeducted
                        GridQuatter.TextMatrix(i, 4) = ABC!AmtDeposited
                    ElseIf ABC!Sno = "2" Then
                        GridQuatter.TextMatrix(i, 1) = ABC!RECNO
                        GridQuatter.TextMatrix(i, 2) = ABC!AmtPaid
                        GridQuatter.TextMatrix(i, 3) = ABC!AmtDeducted
                        GridQuatter.TextMatrix(i, 4) = ABC!AmtDeposited
                    ElseIf ABC!Sno = "3" Then
                        GridQuatter.TextMatrix(i, 1) = ABC!RECNO
                        GridQuatter.TextMatrix(i, 2) = ABC!AmtPaid
                        GridQuatter.TextMatrix(i, 3) = ABC!AmtDeducted
                        GridQuatter.TextMatrix(i, 4) = ABC!AmtDeposited
                    Else
                        GridQuatter.TextMatrix(i, 1) = ABC!RECNO
                        GridQuatter.TextMatrix(i, 2) = ABC!AmtPaid
                        GridQuatter.TextMatrix(i, 3) = ABC!AmtDeducted
                        GridQuatter.TextMatrix(i, 4) = ABC!AmtDeposited
                    End If
                    i = i + 1
                    ABC.MoveNext
                Loop
            End If
            ABC.Close
            GetGridtotal
            
            ABC.Open "Select * From Form16Challan Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'", cnndatabase, adOpenDynamic, adLockReadOnly
            If ABC.EOF <> True Then
                i = 1
                Do While ABC.EOF <> True
                    GridChallan.TextMatrix(i, 0) = ABC!Sno
                    GridChallan.TextMatrix(i, 1) = ABC!taxDeposited
                    GridChallan.TextMatrix(i, 2) = ABC!BSRCode
                    GridChallan.TextMatrix(i, 3) = ABC!DateoftaxDeposited
                    GridChallan.TextMatrix(i, 4) = ABC!Chlnno
                    GridChallan.TextMatrix(i, 5) = ABC!Status
                    i = i + 1
                    ABC.MoveNext
                Loop
            End If
            ABC.Close
            GetGridtotal
        Else
                txtAddressEmployer.text = FindValue("Select Adrl1+' '+Adrl2+' '+Adrl3+' City :- '+ City +' - '+ Pin+' State :- '+ State  From " + mnTfatSet + ".dbo.TfatComp where Code = '" & Left(CmbComp.text, InStr(1, CmbComp.text, "-") - 1) & "'")
                txtPanDeducter.text = FindValue("Select Pan  From " + mnTfatSet + ".dbo.TfatComp where Code = '" & Left(CmbComp.text, InStr(1, CmbComp.text, "-") - 1) & "'")
                txtTANNO.text = FindValue("Select TDSReg  From " + mnTfatSet + ".dbo.TfatComp where Code = '" & Left(CmbComp.text, InStr(1, CmbComp.text, "-") - 1) & "'")
                If gCompany = "GOLF" Then
                    txtNameRes.text = "CA. B.L. Sankhla"
                    txtFatherName.text = "Mr. Mangi Lal Sankhla"
                    txtDesRes = "General Manager - Finance"
                End If
                
                Dim mRs As New ADODB.Recordset
                If chkTfat.Value = 0 Then
                    mRs.Open "Select  * From Employee " _
                        & " Where Employee.Branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "'", cnndatabase, adOpenDynamic, adLockReadOnly
                    If mRs.EOF <> True Then
                        txtAddressEmployee.text = mRs!Add1 + " " + mRs!Add2 + " " + mRs!Add3 + " City :- " + mRs!City + "-" + mRs!Pin + " State :- " + mRs!State
                        txtPanEmployee.text = mRs!Pan
                        txtEmpid.text = mRs!Pfno
                        txtDOB.text = Format(mRs!DOB, "DD-MMM-YYYY")
                    Else
                        txtAddressEmployee.text = ""
                        txtPanEmployee.text = ""
                        txtEmpid.text = ""
                        txtDOB.text = ""
                    End If
                    mRs.Close
                Else
                    mRs.Open "Select  Employee.Empid as id,* From Employee Inner JOin EMpAddress On Employee.Branch = Empaddress.Branch And Employee.Empid = EmpAddress.Empid " _
                        & " Where Employee.Branch = '" + CmbBranch.text + "' And Employee.Empid = '" + Right(CmbParty.text, 6) + "'", cnndatabase, adOpenDynamic, adLockReadOnly
                    If mRs.EOF <> True Then
                        txtAddressEmployee.text = mRs!Add1 + " " + mRs!Add2 + " " + mRs!Add3 + " City :- " + mRs!City + "-" + mRs!Pin + " State :- " + mRs!State
                        txtPanEmployee.text = mRs!Pan
                        txtEmpid.text = mRs!Pfno
                        txtDOB.text = Format(mRs!DOB, "DD-MMM-YYYY")
                    Else
                        txtAddressEmployee.text = ""
                        txtPanEmployee.text = ""
                        txtEmpid.text = ""
                        txtDOB.text = ""
                    End If
                    mRs.Close
                End If
                
                
                Dim mDiff As String
                If txtDOB.text <> "" Then
                    mDiff = DateDiff("YYYY", txtDOB.text, mToDate)
                Else
                    mDiff = 0
                End If
                If mDiff >= 58 Then
                    OptSenior.Value = True
                Else
                    OptSenior.Value = False
                End If
                
                'OptHRAYes_Click
                
                txtGSalary.text = FindValue("Select isnull(Sum(ALL1),0) From Monthly Where BRanch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'")
                
                Dim mMetro As String
                mMetro = "NO"
                If Val(txtGSalary.text) <> 0 Then
                    If mMetro = "YES" Then
                        TxtBasic50.text = Val(txtGSalary.text) * 50 / 100
                    Else
                        TxtBasic50.text = Val(txtGSalary.text) * 40 / 100
                    End If
                End If
                
                txtHRA.text = FindValue("Select isnull(Sum(AllAmt3),0) From Monthly Where BRanch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'")
                txtConv.text = FindValue("Select isnull(Sum(AllAmt5),0) From Monthly Where BRanch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'")
                
                txtSpAllow.text = FindValue("Select isnull(Sum(AllAmt4),0) From Monthly Where BRanch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'")
                txtBonus.text = FindValue("Select isnull(Sum(AllAmt15),0) From Monthly Where BRanch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'")
                txtMedical.text = FindValue("Select isnull(Sum(AllAmt13),0) From Monthly Where BRanch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'")
                txtPFComp.text = FindValue("Select isnull(Sum(PFAMTCOMp),0) From Monthly Where BRanch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'")
                
                
                lblConv.Caption = "Conveyance (Actual Conv.) : " + CStr(Val(txtConv.text))
                
                'If Val(txtConv.text) > 9600 Then txtConv.text = 9600
                
                GridVI.TextMatrix(1, 1) = "PF"
                GridVI.TextMatrix(1, 2) = FindValue("Select Sum(PFAMTEMp) From Monthly Where BRanch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'")
                GridVI.TextMatrix(1, 3) = GridVI.TextMatrix(1, 2)
                
                txtTaxonEmployment.text = FindValue("Select Sum(ProfTax) From Monthly Where BRanch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'")
                
                'If Val(TxtGDed2.text) <> 0 Then txtDed2.text = "Prof Tax"
                'TxtGDed3.text = 0: TxtGDed4.text = 0: TxtGDed5.text = 0: TxtGDed6.text = 0: TxtGDed7.text = 0: TxtGDed8.text = 0: TxtGDed9.text = 0: TxtGDed10.text = 0
                'TxtDDed3.text = 0: TxtDDed4.text = 0: TxtDDed5.text = 0: TxtDDed6.text = 0: TxtDDed7.text = 0: TxtDDed8.text = 0: TxtDDed9.text = 0: TxtDDed10.text = 0
                
                TxtHead71.text = "": TxtHead72.text = "": TxtHead73.text = "": TxtHead74.text = "": TxtHead75.text = ""
                txt7Amt1.text = "": txt7Amt2.text = "": txt7Amt3.text = "": txt7Amt4.text = "": txt7Amt5.text = ""
                OptPlus71.Value = True
                OptPlus72.Value = True
                OptPlus73.Value = True
                OptPlus74.Value = True
                OptPlus75.Value = True
                txt20.text = ""
                txtHrent.text = 0
                TxtBasic50.text = 0
                If FindValue("Select name from sysobjects where name = 'Ot'") <> "" Then
                    txtIncentive.text = FindValue("Select isnull(Sum(INc),0) From OT Where BRanch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'")
                End If
                Gettot
    End If
    
    mStr = "Delete from " + mTempHouseRentEmp + ""
    cnndatabase.Execute mStr
    mStr = " insert into " + mTempHouseRentEmp + " " _
        & " Select * from HouserentEmp Where Branch ='" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'"
    cnndatabase.Execute mStr
End Sub

Private Sub cmdPrint_Click()
         Dim mRs As New ADODB.Recordset
         mStr = "Select Isnull(LessConv+LessHRA,0) as L,isnull(gROSSSALARY+hra+CONV+iNC+spallow+Bonus+Medical+PFComp,0) as T,* FROM FORM16MAIN WHERE BRANCH = '" + CmbBranch.text + "' And EMPID = '" + Right(CmbParty.text, 6) + "' And ACCPERD = '" + CmbPerd.text + "'"
                     
         mRs.Open mStr, cnndatabase, adOpenDynamic, adLockReadOnly
         If mRs.EOF <> True Then
            Set Form16B.DataSource = Nothing
                Set Form16B.DataSource = mRs
                Form16B.RightMargin = 0.25
                Form16B.LeftMargin = 0.25
                Form16B.TopMargin = 1
                Form16B.Sections("Section1").Controls("lblCompName").Caption = CmbComp.text
                Form16B.Sections("Section1").Controls("lblempname").Caption = Left(CmbParty.text, InStr(1, CmbParty.text, "-") - 1)
                
                Form16B.Sections("Section1").Controls("lblRecNo1").Caption = GridQuatter.TextMatrix(1, 1)
                Form16B.Sections("Section1").Controls("lblRecNo2").Caption = GridQuatter.TextMatrix(2, 1)
                Form16B.Sections("Section1").Controls("lblRecNo3").Caption = GridQuatter.TextMatrix(3, 1)
                Form16B.Sections("Section1").Controls("lblRecNo4").Caption = GridQuatter.TextMatrix(4, 1)
                
                Form16B.Sections("Section1").Controls("lblAmtPaid1").Caption = GridQuatter.TextMatrix(1, 2)
                Form16B.Sections("Section1").Controls("lblAmtPaid2").Caption = GridQuatter.TextMatrix(2, 2)
                Form16B.Sections("Section1").Controls("lblAmtPaid3").Caption = GridQuatter.TextMatrix(3, 2)
                Form16B.Sections("Section1").Controls("lblAmtPaid4").Caption = GridQuatter.TextMatrix(4, 2)
                
                Form16B.Sections("Section1").Controls("lblAmtDED1").Caption = GridQuatter.TextMatrix(1, 3)
                Form16B.Sections("Section1").Controls("lblAmtDED2").Caption = GridQuatter.TextMatrix(2, 3)
                Form16B.Sections("Section1").Controls("lblAmtDED3").Caption = GridQuatter.TextMatrix(3, 3)
                Form16B.Sections("Section1").Controls("lblAmtDED4").Caption = GridQuatter.TextMatrix(4, 3)
                
                Form16B.Sections("Section1").Controls("lblAmtDEP1").Caption = GridQuatter.TextMatrix(1, 4)
                Form16B.Sections("Section1").Controls("lblAmtDEP2").Caption = GridQuatter.TextMatrix(2, 4)
                Form16B.Sections("Section1").Controls("lblAmtDEP3").Caption = GridQuatter.TextMatrix(3, 4)
                Form16B.Sections("Section1").Controls("lblAmtDEP4").Caption = GridQuatter.TextMatrix(4, 4)
                
                Form16B.Sections("Section1").Controls("lblTotal1").Caption = GridQuatter.TextMatrix(5, 2)
                Form16B.Sections("Section1").Controls("lbltotal2").Caption = GridQuatter.TextMatrix(5, 3)
                Form16B.Sections("Section1").Controls("lbltotal3").Caption = GridQuatter.TextMatrix(5, 4)
                
                
                
                Form16B.Sections("Section1").Controls("lblsrno1").Caption = GridChallan.TextMatrix(1, 0)
                Form16B.Sections("Section1").Controls("lblsrno2").Caption = GridChallan.TextMatrix(2, 0)
                Form16B.Sections("Section1").Controls("lblsrno3").Caption = GridChallan.TextMatrix(3, 0)
                Form16B.Sections("Section1").Controls("lblsrno4").Caption = GridChallan.TextMatrix(4, 0)
                Form16B.Sections("Section1").Controls("lblsrno5").Caption = GridChallan.TextMatrix(5, 0)
                Form16B.Sections("Section1").Controls("lblsrno6").Caption = GridChallan.TextMatrix(6, 0)
                Form16B.Sections("Section1").Controls("lblsrno7").Caption = GridChallan.TextMatrix(7, 0)
                Form16B.Sections("Section1").Controls("lblsrno8").Caption = GridChallan.TextMatrix(8, 0)
                Form16B.Sections("Section1").Controls("lblsrno9").Caption = GridChallan.TextMatrix(9, 0)
                Form16B.Sections("Section1").Controls("lblsrno10").Caption = GridChallan.TextMatrix(10, 0)
                Form16B.Sections("Section1").Controls("lblsrno11").Caption = GridChallan.TextMatrix(11, 0)
                Form16B.Sections("Section1").Controls("lblsrno12").Caption = GridChallan.TextMatrix(12, 0)
                
                Form16B.Sections("Section1").Controls("lblAmtc1").Caption = GridChallan.TextMatrix(1, 1)
                Form16B.Sections("Section1").Controls("lblAmtc2").Caption = GridChallan.TextMatrix(2, 1)
                Form16B.Sections("Section1").Controls("lblAmtc3").Caption = GridChallan.TextMatrix(3, 1)
                Form16B.Sections("Section1").Controls("lblAmtc4").Caption = GridChallan.TextMatrix(4, 1)
                Form16B.Sections("Section1").Controls("lblAmtc5").Caption = GridChallan.TextMatrix(5, 1)
                Form16B.Sections("Section1").Controls("lblAmtc6").Caption = GridChallan.TextMatrix(6, 1)
                Form16B.Sections("Section1").Controls("lblAmtc7").Caption = GridChallan.TextMatrix(7, 1)
                Form16B.Sections("Section1").Controls("lblAmtc8").Caption = GridChallan.TextMatrix(8, 1)
                Form16B.Sections("Section1").Controls("lblAmtc9").Caption = GridChallan.TextMatrix(9, 1)
                Form16B.Sections("Section1").Controls("lblAmtc10").Caption = GridChallan.TextMatrix(10, 1)
                Form16B.Sections("Section1").Controls("lblAmtc11").Caption = GridChallan.TextMatrix(11, 1)
                Form16B.Sections("Section1").Controls("lblAmtc12").Caption = GridChallan.TextMatrix(12, 1)
                
                Form16B.Sections("Section1").Controls("lblBSRCode1").Caption = GridChallan.TextMatrix(1, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode2").Caption = GridChallan.TextMatrix(2, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode3").Caption = GridChallan.TextMatrix(3, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode4").Caption = GridChallan.TextMatrix(4, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode5").Caption = GridChallan.TextMatrix(5, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode6").Caption = GridChallan.TextMatrix(6, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode7").Caption = GridChallan.TextMatrix(7, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode8").Caption = GridChallan.TextMatrix(8, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode9").Caption = GridChallan.TextMatrix(9, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode10").Caption = GridChallan.TextMatrix(10, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode11").Caption = GridChallan.TextMatrix(11, 2)
                Form16B.Sections("Section1").Controls("lblBSRCode12").Caption = GridChallan.TextMatrix(12, 2)
                
                Form16B.Sections("Section1").Controls("lblCDate1").Caption = GridChallan.TextMatrix(1, 3)
                Form16B.Sections("Section1").Controls("lblCDATE2").Caption = GridChallan.TextMatrix(2, 3)
                Form16B.Sections("Section1").Controls("lblCDATE3").Caption = GridChallan.TextMatrix(3, 3)
                Form16B.Sections("Section1").Controls("lblCDATE4").Caption = GridChallan.TextMatrix(4, 3)
                Form16B.Sections("Section1").Controls("lblCDATE5").Caption = GridChallan.TextMatrix(5, 3)
                Form16B.Sections("Section1").Controls("lblCDATE6").Caption = GridChallan.TextMatrix(6, 3)
                Form16B.Sections("Section1").Controls("lblCDATE7").Caption = GridChallan.TextMatrix(7, 3)
                Form16B.Sections("Section1").Controls("lblCDATE8").Caption = GridChallan.TextMatrix(8, 3)
                Form16B.Sections("Section1").Controls("lblCDATE9").Caption = GridChallan.TextMatrix(9, 3)
                Form16B.Sections("Section1").Controls("lblCDATE10").Caption = GridChallan.TextMatrix(10, 3)
                Form16B.Sections("Section1").Controls("lblCDATE11").Caption = GridChallan.TextMatrix(11, 3)
                Form16B.Sections("Section1").Controls("lblCDATE12").Caption = GridChallan.TextMatrix(12, 3)
                
                Form16B.Sections("Section1").Controls("lblCNO1").Caption = GridChallan.TextMatrix(1, 4)
                Form16B.Sections("Section1").Controls("lblCNO2").Caption = GridChallan.TextMatrix(2, 4)
                Form16B.Sections("Section1").Controls("lblCNO3").Caption = GridChallan.TextMatrix(3, 4)
                Form16B.Sections("Section1").Controls("lblCNO4").Caption = GridChallan.TextMatrix(4, 4)
                Form16B.Sections("Section1").Controls("lblCNO5").Caption = GridChallan.TextMatrix(5, 4)
                Form16B.Sections("Section1").Controls("lblCNO6").Caption = GridChallan.TextMatrix(6, 4)
                Form16B.Sections("Section1").Controls("lblCNO7").Caption = GridChallan.TextMatrix(7, 4)
                Form16B.Sections("Section1").Controls("lblCNO8").Caption = GridChallan.TextMatrix(8, 4)
                Form16B.Sections("Section1").Controls("lblCNO9").Caption = GridChallan.TextMatrix(9, 4)
                Form16B.Sections("Section1").Controls("lblCNO10").Caption = GridChallan.TextMatrix(10, 4)
                Form16B.Sections("Section1").Controls("lblCNO11").Caption = GridChallan.TextMatrix(11, 4)
                Form16B.Sections("Section1").Controls("lblCNO12").Caption = GridChallan.TextMatrix(12, 4)
                
                Form16B.Sections("Section1").Controls("lblStatus1").Caption = GridChallan.TextMatrix(1, 5)
                Form16B.Sections("Section1").Controls("lblStatus2").Caption = GridChallan.TextMatrix(2, 5)
                Form16B.Sections("Section1").Controls("lblStatus3").Caption = GridChallan.TextMatrix(3, 5)
                Form16B.Sections("Section1").Controls("lblStatus4").Caption = GridChallan.TextMatrix(4, 5)
                Form16B.Sections("Section1").Controls("lblStatus5").Caption = GridChallan.TextMatrix(5, 5)
                Form16B.Sections("Section1").Controls("lblStatus6").Caption = GridChallan.TextMatrix(6, 5)
                Form16B.Sections("Section1").Controls("lblStatus7").Caption = GridChallan.TextMatrix(7, 5)
                Form16B.Sections("Section1").Controls("lblStatus8").Caption = GridChallan.TextMatrix(8, 5)
                Form16B.Sections("Section1").Controls("lblStatus9").Caption = GridChallan.TextMatrix(9, 5)
                Form16B.Sections("Section1").Controls("lblStatus10").Caption = GridChallan.TextMatrix(10, 5)
                Form16B.Sections("Section1").Controls("lblStatus11").Caption = GridChallan.TextMatrix(11, 5)
                Form16B.Sections("Section1").Controls("lblStatus12").Caption = GridChallan.TextMatrix(12, 5)
                
                
                Dim i As Integer
                For i = 1 To 10000
                Next
                Form16B.Show
                
                FORM16BA.Sections("Section1").Controls("lblAmtInWord").Caption = amountinwords(CStr(mRs!Amt), Val(mRs!Amt))
                
                Set FORM16BA.DataSource = Nothing
                
                Set FORM16BA.DataSource = mRs
                FORM16BA.RightMargin = 0.25
                FORM16BA.LeftMargin = 0.25
                FORM16BA.TopMargin = 1
                
                For i = 1 To 10000
                Next
                FORM16BA.Show
               
         End If
         'mRs.Close
         
End Sub

Private Sub cmdRent_Click()
    With frmRent
        Dim mRec As New ADODB.Recordset
        mRec.Open "Select * from " + mTempHouseRentEmp + " where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "'", cnndatabase, adOpenDynamic, adLockReadOnly
        If mRec.EOF <> True Then
            .txtApr.text = Val(mRec!April)
            .TxtMay.text = Val(mRec!May)
            .TxtJun.text = Val(mRec!June)
            .txtJul.text = Val(mRec!July)
            .txtAug.text = Val(mRec!August)
            .TxtSep.text = Val(mRec!September)
            .txtOct.text = Val(mRec!October)
            .txtNov.text = Val(mRec!November)
            .txtDec.text = Val(mRec!December)
            .txtJan.text = Val(mRec!January)
            .txtFeb.text = Val(mRec!February)
            .txtmar.text = Val(mRec!March)
            .txtApr_Change
        End If
        mRec.Close
        '.Tag = "Entry"
        .Show vbModal
       
        If .Tag <> "" Then
            txtHrent.text = Val(.LBLTOTAL.Caption)
            If Val(txtHrent.text) <> 0 Then
                txtHrent.text = Val(txtHrent.text) - Val(Val(txtGSalary.text) * 10 / 100)
                If txtHrent.text < 0 Then txtHrent.text = 0
            End If
            Gettot
        End If
    End With
    Unload frmRent
End Sub

Private Sub cmdSave_Click()
     If CmbBranch.text = "" Then
        MsgBox "Branch not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbParty.text = "" Then
        MsgBox "Employee not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbPerd.text = "" Then
        MsgBox "Period not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     
     Dim mAc As String
     mAc = CmbPerd.text
    
    If FindValue("Select Empid from Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Quatter Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Challan Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From HouseRentEmp Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
    End If
        Dim mRs As New ADODB.Recordset
        OpenRsAdd mRs, "Form16main", ""
        With mRs
            .AddNew
            NullValueChange mRs
                    !AssYEAR = CStr(Val(Year(mFromdate) + 1)) + "-" + CStr(Val(Year(mToDate) + 1))
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !AccPerd = mAc
                    !CertNo = txtCertificateNo.text
                    !LastUpdatedon = Format(Now, "DD-MM-YYYY HH:MM:SS")
                    !EmpAddress = txtAddressEmployee.text
                    !compAddress = txtAddressEmployer.text
                    !CompPanno = txtPanDeducter.text
                    !CompTanNo = txtTANNO.text
                    !EmpPanno = txtPanEmployee.text
                    !EmpRefNo = txtEmpid.text
                    !GrossSalary = Val(txtGSalary.text)
                    !Rent = Val(txtHrent.text)
                    !BASIC50 = Val(TxtBasic50.text)
                    !HRA = Val(txtHRA.text)
                    !COnv = Val(txtConv.text)
                    !BAmt1 = Val(txt1bAmt.text)
                    !CAmt1 = Val(txt1cAmt.text)
                    !Total1 = Val(TxtTotal1.text)
                    !Heading21 = txtH1Sec10.text
                    !Amt21 = Val(txtAmt1Sec10.text)
                    !Heading22 = txtH2Sec10.text
                    !Amt22 = Val(txtAmt2Sec10.text)
                    !Heading23 = txtH3Sec10.text
                    !Amt23 = Val(txtAmt3Sec10.text)
                    !Sec10Total = Val(txtSec10Tot.text)
                    !Sec10Amt = Val(txtSec10Amt.text)
                    !BalanceAmt = Val(txtBalanceAmt.text)
                    !EntAllow = Val(TxtEntAllow.text)
                    !TaxonEmployment = Val(txtTaxonEmployment.text)
                    !Total4ab = Val(txtTotal4ab.text)
                    !Txt6 = Val(Txt6.text)
                    !Inc = Val(txtIncentive.text)
                    !Heading71 = TxtHead71.text
                    !Amt71 = Val(txt7Amt1.text)
                    !Heading72 = TxtHead72.text
                    !Amt72 = Val(txt7Amt2.text)
                    !Heading73 = TxtHead73.text
                    !Amt73 = Val(txt7Amt3.text)
                    !Heading74 = TxtHead74.text
                    !Amt74 = Val(txt7Amt5.text)
                    !Heading75 = TxtHead75.text
                    !Amt75 = Val(txt7Amt5.text)
                    !Plus71 = IIf(OptMinus71.Value = True, "-", "+")
                    !Plus72 = IIf(OptMinus72.Value = True, "-", "+")
                    !Plus73 = IIf(OptMinus73.Value = True, "-", "+")
                    !Plus74 = IIf(OptMinus74.Value = True, "-", "+")
                    !Plus75 = IIf(OptMinus75.Value = True, "-", "+")
                    !DOB = txtDOB.text
                    !SC = IIf(OptSenior.Value = True, "Yes", "No")
                    !Total7 = Val(Txt7Total.text)
                    !txt7 = Val(txt7.text)
                    !txt8GrossIncome = Val(Txt8.text)
                    'Heading of deduction
                    
                    If GridVI.TextMatrix(1, 1) <> "" Then !Ded1 = GridVI.TextMatrix(1, 1)
                    If GridVI.TextMatrix(2, 1) <> "" Then !Ded2 = GridVI.TextMatrix(2, 1)
                    If GridVI.TextMatrix(3, 1) <> "" Then !Ded3 = GridVI.TextMatrix(3, 1)
                    If GridVI.TextMatrix(4, 1) <> "" Then !Ded4 = GridVI.TextMatrix(4, 1)
                    If GridVI.TextMatrix(5, 1) <> "" Then !Ded5 = GridVI.TextMatrix(5, 1)
                    If GridVI.TextMatrix(6, 1) <> "" Then !Ded6 = GridVI.TextMatrix(6, 1)
                    If GridVI.TextMatrix(7, 1) <> "" Then !Ded7 = GridVI.TextMatrix(7, 1)
                    If GridVI.TextMatrix(8, 1) <> "" Then !Ded8 = GridVI.TextMatrix(8, 1)
                    If GridVI.TextMatrix(9, 1) <> "" Then !Ded9 = GridVI.TextMatrix(9, 1)
                    If GridVI.TextMatrix(10, 1) <> "" Then !Ded10 = GridVI.TextMatrix(10, 1)
                    
                    If Val(GridVI.TextMatrix(1, 2)) <> 0 Then !DedGAmt1 = Val(GridVI.TextMatrix(1, 2))
                    If Val(GridVI.TextMatrix(2, 2)) <> 0 Then !DedGAmt2 = Val(GridVI.TextMatrix(2, 2))
                    If Val(GridVI.TextMatrix(3, 2)) <> 0 Then !DedGAmt3 = Val(GridVI.TextMatrix(3, 2))
                    If Val(GridVI.TextMatrix(4, 2)) <> 0 Then !DedGAmt4 = Val(GridVI.TextMatrix(4, 2))
                    If Val(GridVI.TextMatrix(5, 2)) <> 0 Then !DedGAmt5 = Val(GridVI.TextMatrix(5, 2))
                    If Val(GridVI.TextMatrix(6, 2)) <> 0 Then !DedGAmt6 = Val(GridVI.TextMatrix(6, 2))
                    If Val(GridVI.TextMatrix(7, 2)) <> 0 Then !DedGAmt7 = Val(GridVI.TextMatrix(7, 2))
                    If Val(GridVI.TextMatrix(8, 2)) <> 0 Then !DedGAmt8 = Val(GridVI.TextMatrix(8, 2))
                    If Val(GridVI.TextMatrix(9, 2)) <> 0 Then !DedGAmt9 = Val(GridVI.TextMatrix(9, 2))
                    If Val(GridVI.TextMatrix(10, 2)) <> 0 Then !DedGAmt10 = Val(GridVI.TextMatrix(10, 2))
                    
                    If Val(GridVI.TextMatrix(1, 3)) <> 0 Then !DedAmt1 = Val(GridVI.TextMatrix(1, 3))
                    If Val(GridVI.TextMatrix(2, 3)) <> 0 Then !DedAmt2 = Val(GridVI.TextMatrix(2, 3))
                    If Val(GridVI.TextMatrix(3, 3)) <> 0 Then !DedAmt3 = Val(GridVI.TextMatrix(3, 3))
                    If Val(GridVI.TextMatrix(4, 3)) <> 0 Then !DedAmt4 = Val(GridVI.TextMatrix(4, 3))
                    If Val(GridVI.TextMatrix(5, 3)) <> 0 Then !DedAmt5 = Val(GridVI.TextMatrix(5, 3))
                    If Val(GridVI.TextMatrix(6, 3)) <> 0 Then !DedAmt6 = Val(GridVI.TextMatrix(6, 3))
                    If Val(GridVI.TextMatrix(7, 3)) <> 0 Then !DedAmt7 = Val(GridVI.TextMatrix(7, 3))
                    If Val(GridVI.TextMatrix(8, 3)) <> 0 Then !DedAmt8 = Val(GridVI.TextMatrix(8, 3))
                    If Val(GridVI.TextMatrix(9, 3)) <> 0 Then !DedAmt9 = Val(GridVI.TextMatrix(9, 3))
                    If Val(GridVI.TextMatrix(10, 3)) <> 0 Then !DedAmt10 = Val(GridVI.TextMatrix(10, 3))
                    
                    !txt9b = Val(txt9b.text)
                    !txt9c = Val(txt9c.text)
                    !totalDed1 = Val(txtDedTot1.text)
                    
                    If Val(GridB.TextMatrix(1, 1)) <> 0 Then !GAmtB1 = Val(GridB.TextMatrix(1, 1))
                    If Val(GridB.TextMatrix(2, 1)) <> 0 Then !GAmtB2 = Val(GridB.TextMatrix(2, 1))
                    If Val(GridB.TextMatrix(3, 1)) <> 0 Then !GAmtB3 = Val(GridB.TextMatrix(3, 1))
                    If Val(GridB.TextMatrix(4, 1)) <> 0 Then !GAmtB4 = Val(GridB.TextMatrix(4, 1))
                    If Val(GridB.TextMatrix(5, 1)) <> 0 Then !GAmtB5 = Val(GridB.TextMatrix(5, 1))
                    
                    If Val(GridB.TextMatrix(1, 2)) <> 0 Then !QAmtB1 = Val(GridB.TextMatrix(1, 2))
                    If Val(GridB.TextMatrix(2, 2)) <> 0 Then !QAmtB2 = Val(GridB.TextMatrix(2, 2))
                    If Val(GridB.TextMatrix(3, 2)) <> 0 Then !QAmtB3 = Val(GridB.TextMatrix(3, 2))
                    If Val(GridB.TextMatrix(4, 2)) <> 0 Then !QAmtB4 = Val(GridB.TextMatrix(4, 2))
                    If Val(GridB.TextMatrix(5, 2)) <> 0 Then !QAmtB5 = Val(GridB.TextMatrix(5, 2))
                    
                    If Val(GridB.TextMatrix(1, 3)) <> 0 Then !DAmtB1 = Val(GridB.TextMatrix(1, 3))
                    If Val(GridB.TextMatrix(2, 3)) <> 0 Then !DAmtB2 = Val(GridB.TextMatrix(2, 3))
                    If Val(GridB.TextMatrix(3, 3)) <> 0 Then !DAmtB3 = Val(GridB.TextMatrix(3, 3))
                    If Val(GridB.TextMatrix(4, 3)) <> 0 Then !DAmtB4 = Val(GridB.TextMatrix(4, 3))
                    If Val(GridB.TextMatrix(5, 3)) <> 0 Then !DAmtB5 = Val(GridB.TextMatrix(5, 3))
                   
                    !TotalDed2 = Val(TxtDedTot2.text)
                    !TotalDeduction = Val(TxtDeductionTotal.text)
                    !TOtalIncome = Val(txtTotalINcome.text)
                    !taxonIncome = Val(taxonIncomeActual.text)
                    '!taxonIncomeCAL = Val(taxonIncome.Text)
                    
                    !Surcharge = Val(txtSurcharge.text)
                    !EduCess = Val(txtEduCess)
                    !TaxPayable15 = Val(TaxPayable15.text)
                    !txt16 = Val(txt16.text)
                    !Taxpayable17 = Val(Taxpayable17.text)
                    !txt18 = Val(txt18.text)
                    !TaxPayable19 = Val(TxtTotal.text)
                    !NameofRes = txtNameRes.text
                    !FatherName = txtFatherName.text
                    !DesignationRes = txtDesRes.text
                    !Amt = Val(txtAmt.text)
                    !txt20 = Val(txt20.text)
                    !txthead20 = txthead20.text
                    !Medical = Val(txtMedical.text)
                    !SpAllow = Val(txtSpAllow.text)
                    !Bonus = Val(txtBonus.text)
                    !PFCOMP = Val(txtPFComp.text)
                    !LessConv = Val(txtCOnvLess.text)
                    !LESSHRA = Val(txtHP.text)
                    !Nos = Val(txtNos.text)
                    !PAYAMT = Val(txtAmtPay.text)
                    
            .Update
            .Close
        End With
        
        Dim i As Integer
        
        For i = 1 To 4
        OpenRsAdd mRs, "Form16Quatter", ""
            With mRs
                .AddNew
                NullValueChange mRs
                    '!Name = CmbParty.Text
                    !Sno = i
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !CertNo = txtCertificateNo.text
                    !EmpName = CmbParty.text
                    !AccPerd = mAc
                    !RECNO = GridQuatter.TextMatrix(i, 1)
                    !AmtPaid = Val(GridQuatter.TextMatrix(i, 2))
                    !AmtDeducted = Val(GridQuatter.TextMatrix(i, 3))
                    !AmtDeposited = Val(GridQuatter.TextMatrix(i, 4))
                .Update
                .Close
            End With
        Next
        
        For i = 1 To GridChallan.Rows - 1
            If GridChallan.TextMatrix(i, 2) <> "" Then
                OpenRsAdd mRs, "Form16Challan", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                        !Sno = GridChallan.TextMatrix(i, 0)
                        !Branch = CmbBranch.text
                        !EmpID = Right(CmbParty.text, 6)
                        !CertNo = txtCertificateNo.text
                        !EmpName = CmbParty.text
                        !AccPerd = mAc
                        !Srno = GridChallan.TextMatrix(i, 0)
                        !taxDeposited = GridChallan.TextMatrix(i, 1)
                        !BSRCode = GridChallan.TextMatrix(i, 2)
                        !DateoftaxDeposited = GridChallan.TextMatrix(i, 3)
                        !Chlnno = GridChallan.TextMatrix(i, 4)
                        !Status = GridChallan.TextMatrix(i, 5)
                    .Update
                    .Close
                End With
            End If
        Next
    
    
    If FindValue("Select isnull(Empid,'') from " + mTempHouseRentEmp + " Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From HouseRentEmp      Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'"
        cnndatabase.Execute " Insert Into HouseRentEmp Select * from " + mTempHouseRentEmp + ""
    End If
    
    cnndatabase.Execute "Delete from " + mTempHouseRentEmp + ""
    
    MsgBox "Record saved", vbOKOnly + vbInformation
    CmdGen.Enabled = False
    CmdChallan.Enabled = False
    cmd1.Enabled = False
    Cmd2.Enabled = False
    Cmd3.Enabled = False
    Cmd4.Enabled = False
    Cmd5.Enabled = False
End Sub

Private Sub Command1_Click()
    PicGen.Visible = False
    PicChallan.Visible = True
End Sub

Private Sub Command2_Click()
    PicChallan.Visible = False
    PICA1.Visible = True
End Sub

Private Sub Command3_Click()
    PicA5.Visible = True
End Sub

Private Sub Command4_Click()
    PICA1.Visible = False
    PICA2.Visible = True
End Sub

Private Sub Command5_Click()
    PICA2.Visible = False
    PicA3.Visible = True
End Sub

Private Sub Command6_Click()
    PicA3.Visible = False
    PicA4.Visible = True
End Sub

Private Sub Command7_Click()
    PicA5.Visible = False
    PicA4.Visible = True
End Sub

Private Sub Form_Load()
    'FOR ERP
    Me.Left = 100
    gCompany = "GOLF"
    'chkTfat.Value = 0
    'FOR TFAT
    'gCompany = "Vertical Infonet Pvt. Ltd."
    'chkTfat.Value = 1
    
    
    
    CmdGen.Enabled = False
    CmdChallan.Enabled = False
    cmd1.Enabled = False
    Cmd2.Enabled = False
    Cmd3.Enabled = False
    Cmd4.Enabled = False
    Cmd5.Enabled = False
    
    
    Me.Top = 100
    'SSTab1.Enabled = False
    Me.Width = 11415
    Me.Height = 10425 'Me.Height = Screen.Height - 500
    Dim mRs As New ADODB.Recordset
  '  FromDate = Format(Now, "DD/MM/YYYY")
  '  ToDate = Format(Now, "DD/MM/YYYY")
    
    
    
    mRs.Open "Select Code,Name From " + mnTfatSet + ".dbo.TfatComp", cnndatabase, adOpenDynamic, adLockReadOnly
    CmbComp.Clear
    Do While mRs.EOF <> True
        CmbComp.AddItem mRs!Code + "-" + mRs!Name
        mRs.MoveNext
    Loop
    mRs.Close
    CmbComp.text = CmbComp.List(0)
    If FindValue("Select Isnull(Name,'') From Sysobjects where name ='Form16Main'") = "" Then
        Dim mStr As String
        
        mStr = " Create Table Form16Main (AssYEAR varchar(100),Branch varchar(10),Empid varchar(10),AccPerd Varchar(100),CertNo varchar(100),LastUpdatedon Datetime,EmpAddress Text,compAddress Text,CompPanno varchar(50),CompTanNo varchar(50),EmpPanno varchar(50),EmpRefNo varchar(50)," _
               & "  GrossSalary MOney ,BAmt1 money,CAmt1 Money,Total1 Money,Heading21 varchar(100),Amt21 Money,Heading22 varchar(100),Amt22 Money,Heading23 varchar(100),Amt23 Money," _
               & "  Sec10Total Money,Sec10Amt Money,BalanceAmt Money,EntAllow Money,TaxonEmployment Money,Total4ab Money,txt6 Money," _
               & "  Heading71 varchar(100),Amt71 Money,Heading72 varchar(100),Amt72 Money,Total7 Money,txt7 MOney,txt8GrossIncome Money," _
               & "  Ded1 Varchar(100),Ded2 Varchar(100),Ded3 Varchar(100),Ded4 Varchar(100),Ded5 Varchar(100),Ded6 Varchar(100)," _
               & "  DedGAmt1 Money,DedGAmt2 Money,DedGAmt3 Money,DedGAmt4 Money,DedGAmt5 Money,DedGAmt6 Money," _
               & "  DedAmt1 Money,DedAmt2 Money,DedAmt3 Money,DedAmt4 Money,DedAmt5 Money,DedAmt6 Money," _
               & "  txt9B MOney,txt9c Money,totalDed1 Money,GAmtB1 MOney,GAmtB2 MOney,GAmtB3 MOney,GAmtB4 MOney,GAmtB5 MOney," _
               & "  QAmtB1 MOney,QAmtB2 MOney,QAmtB3 MOney,QAmtB4 MOney,QAmtB5 MOney,DAmtB1 MOney,DAmtB2 MOney,DAmtB3 MOney,DAmtB4 MOney,DAmtB5 MOney," _
               & "  TotalDed2 Money,TotalDeduction Money,TOtalIncome Money,TaxonIncome Money," _
               & "  Surcharge Money,EduCess Money,TaxPayable15 Money,txt16 Money,TaxPayable17 moNEY,txt18 Money,taxPayable19 Money,NameofRes Varchar(254),FatherName varchar(254),DesignationRes varchar(100),Amt Money)"
            
        cnndatabase.Execute mStr
    End If
    
    If FindValue("Select Isnull(Name,'') From Sysobjects where name ='HouseRentEmp'") = "" Then
        mStr = "Create Table HouseRentEmp (AccPerd varchar(100),Branch Varchar(10),EMpid varchar(10),April Money,May Money,June Money," _
            & " July Money ,August Money ,September Money,October Money,November Money,December Money,January Money, " _
            & " February Money,March Money) "
            
        cnndatabase.Execute mStr
    End If
    
    If FindValue("Select Isnull(Name,'') From Sysobjects where name ='Form16Quatter'") = "" Then
       ' Dim mStr As String
        mStr = " Create Table Form16Quatter (AssYEAR varchar(100),Sno varchar(10),Branch varchar(10),Empid varchar(10),CertNo varchar(100),EmpName varchar(100),AccPerd varchar(100),RecNo Varchar(100),AmtPaid MOney,AmtDeducted Money,AmtDeposited Money)"
        cnndatabase.Execute mStr
    End If
    If FindValue("Select Isnull(Name,'') From Sysobjects where name ='Form16Challan'") = "" Then
       ' Dim mStr As String
        mStr = " Create Table Form16Challan (Sno varchar(10),Branch varchar(10),Empid varchar(10),CertNo varchar(100),EmpName varchar(100),AccPerd varchar(100),Srno Varchar(100),taxDeposited MOney,BSRCode varchar(100),DateoftaxDeposited Datetime,Chlnno varchar(100),Status Varchar(100))"
        cnndatabase.Execute mStr
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Ded7'") = "" Then
          cnndatabase.Execute "Alter Table Form16Main Add Ded7 varchar(100) "
          mStr = "Update Form16Main Set Ded7 = ''"
          cnndatabase.Execute mStr
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Ded8'") = "" Then
          cnndatabase.Execute "Alter Table Form16Main Add Ded8 varchar(100) "
          cnndatabase.Execute "Update Form16Main Set ded8 = ''"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Ded9'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Ded9 varchar(100) "
            cnndatabase.Execute "Update Form16Main Set ded9 = ''"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Ded10'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Ded10 varchar(100) "
            cnndatabase.Execute "Update Form16Main Set ded10 = ''"
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='DedAmt7'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add DedAmt7 Money "
            cnndatabase.Execute "Update Form16Main Set DedAmt7 = 0"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='DedAmt8'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add DedAmt8 Money "
            cnndatabase.Execute "Update Form16Main Set DedAmt8 = 0"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='DedAmt9'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add DedAmt9 Money "
            cnndatabase.Execute "Update Form16Main Set DedAmt9 = 0"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='DedAmt10'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add DedAmt10 Money "
            cnndatabase.Execute "Update Form16Main Set DedAmt10 = 0"
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='DedGAmt7'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add DedGAmt7 Money "
            cnndatabase.Execute "Update Form16Main Set DedGAmt7 = 0"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='DedGAmt8'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add DedGAmt8 Money "
            cnndatabase.Execute "Update Form16Main Set DedGAmt8= 0"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='DedGAmt9'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add DedGAmt9 Money "
            cnndatabase.Execute "Update Form16Main Set DedGAmt9 = 0"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='DedGAmt10'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add DedGAmt10 Money "
            cnndatabase.Execute "Update Form16Main Set DedGAmt10 = 0"
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Heading73'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Heading73 varchar(100) "
            cnndatabase.Execute "Update Form16Main Set Heading73 = ''"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Heading74'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Heading74 varchar(100) "
            cnndatabase.Execute "Update Form16Main Set Heading74 = ''"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Heading75'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Heading75 varchar(100) "
            cnndatabase.Execute "Update Form16Main Set Heading75 = ''"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Amt73'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Amt73 Money "
            cnndatabase.Execute "Update Form16Main Set  Amt73 = 0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Amt74'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Amt74 Money "
            cnndatabase.Execute "Update Form16Main Set Amt74 =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Amt75'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Amt75 Money "
            cnndatabase.Execute "Update Form16Main Set Amt75 =0 "
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Plus71'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Plus71 varchar(10) "
            cnndatabase.Execute "Update Form16Main set Plus71 =''"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Plus72'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Plus72 varchar(10) "
            cnndatabase.Execute "Update Form16Main Set Plus72 ='' "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Plus73'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Plus73 varchar(10) "
            cnndatabase.Execute "Update Form16Main Set Plus73 ='' "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Plus74'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Plus74 varchar(10) "
            cnndatabase.Execute "Update Form16Main Set Plus74 ='' "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Plus75'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Plus75 varchar(10) "
            cnndatabase.Execute "Update Form16Main Set Plus75 =''"
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='DOB'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add DOB varchar(100) "
            cnndatabase.Execute "Update Form16Main Set DOB ='' "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='SC'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add SC varchar(100) "
            cnndatabase.Execute "Update Form16Main Set SC = '' "
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='txt20'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add txt20 Money "
            cnndatabase.Execute "Update Form16Main Set txt20 = 0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='txtHead20'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add txtHead20 varchar(100) "
            cnndatabase.Execute "Update Form16Main Set txtHead20 ='' "
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='HRA'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add HRA MONEY "
            cnndatabase.Execute "Update Form16Main Set HRA =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Conv'") = "" Then
            cnndatabase.Execute "Alter Table Form16Main Add Conv Money "
            cnndatabase.Execute "Update Form16Main Set Conv = 0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Basic50'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add Basic50 Money "
           cnndatabase.Execute "Update Form16Main Set Basic50 =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Rent'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add Rent Money "
           cnndatabase.Execute "Update Form16Main Set Rent =0 "
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Inc'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add INC Money "
           cnndatabase.Execute "Update Form16Main Set Inc =0 "
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='SpAllow'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add SpAllow Money "
           cnndatabase.Execute "Update Form16Main Set SpAllow =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Medical'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add Medical Money "
           cnndatabase.Execute "Update Form16Main Set Medical =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Bonus'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add Bonus Money "
           cnndatabase.Execute "Update Form16Main Set Bonus =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='LessConv'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add LessConv Money "
           cnndatabase.Execute "Update Form16Main Set LessConv =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='LessHRA'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add LessHRA Money "
           cnndatabase.Execute "Update Form16Main Set LessHRA =0 "
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='PFCOMP'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add PFCOMP Money "
           cnndatabase.Execute "Update Form16Main Set PFCOMP =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='taxPaid'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add taxPaid Money "
           cnndatabase.Execute "Update Form16Main Set taxpaid =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='Nos'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add Nos Money "
           cnndatabase.Execute "Update Form16Main Set Nos =0 "
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Form16Main' And Column_Name='PayAmt'") = "" Then
           cnndatabase.Execute "Alter Table Form16Main Add PayAmt Money "
           cnndatabase.Execute "Update Form16Main Set PayAmt =0 "
    End If
    
    mTempHouseRentEmp = TempFileCreate("HouseRentEmp", "")
    
    
    
End Sub
Public Function OpenRsAdd(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, ByVal xSqlstr As String)
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xdatabase + " where 1=2"), cnndatabase, adOpenDynamic, adLockOptimistic, adCmdText
End Function
Public Function NullValueChange(xdatabase As ADODB.Recordset)
    Dim i As Integer, mTouchValue As Double
    mTouchValue = Format(Now, "YYYYMMDDHHMM")
    For i = 1 To xdatabase.Fields.Count - 1
        If xdatabase.Fields(i).Type = 200 Then 'varchar
            xdatabase.Fields(i) = ""
        ElseIf xdatabase.Fields(i).Type = 6 Then 'money
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 5 Then 'float
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 3 Then 'int
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 135 Then 'datetime
            xdatabase.Fields(i) = "01/01/1900"
        ElseIf xdatabase.Fields(i).Type = 131 Then 'numeric
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 201 Then 'text
            xdatabase.Fields(i) = ""
        ElseIf xdatabase.Fields(i).Type = 11 Then 'bit
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 2 Then 'smallint
            xdatabase.Fields(i) = 0
        ElseIf xdatabase.Fields(i).Type = 17 Then 'tinyint
            xdatabase.Fields(i) = 0
        End If
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSerial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = mTouchValue
    Next
End Function

Public Function FindValue(ByVal xSqlstr As String)
    FindValue = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValue = Rs.Fields(0)
    If IsNull(FindValue) = True Then FindValue = ""
    Rs.Close
End Function


Public Function FindValuenTfatSet(ByVal xSqlstr As String)
    FindValuenTfatSet = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open xSqlstr, cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.RecordCount > 0 Then FindValuenTfatSet = Rs.Fields(0)
    Rs.Close
    If IsNull(FindValuenTfatSet) = True Then FindValuenTfatSet = ""
End Function

 

Private Sub GridB_DblClick()
   Dim mRow As Integer, mCol As Integer
    mCol = GridB.ColSel
    mRow = GridB.RowSel
    'GridB.TextMatrix(mRow, 0) = mRow
    If mCol = 0 Then Exit Sub
    If mRow = 0 Then Exit Sub
    If mCol = 1 Or mCol = 2 Or mCol = 3 Then
        TxtvalueB.text = ""
        GridB.Row = mRow: GridB.Col = mCol
        TxtvalueB.Move GridB.Left + GridB.CellLeft, GridB.Top + GridB.CellTop, GridB.CellWidth, GridB.CellHeight
        TxtvalueB.text = GridB.TextMatrix(mRow, mCol)
        TxtvalueB.Visible = True
        TxtvalueB.SetFocus
    End If
End Sub

Private Sub GridChallan_Click()
    Dim mRow As Integer, mCol As Integer
    mCol = GridChallan.ColSel
    mRow = GridChallan.RowSel
    GridChallan.TextMatrix(mRow, 0) = mRow
    If mCol = 0 Then Exit Sub
    If mRow = 0 Then Exit Sub
    Txtvalue1.text = ""
    GridChallan.Row = mRow: GridChallan.Col = mCol
    Txtvalue1.Move GridChallan.Left + GridChallan.CellLeft, GridChallan.Top + GridChallan.CellTop, GridChallan.CellWidth, GridChallan.CellHeight
    'If mCol <> 3 Then
        Txtvalue1.text = GridChallan.TextMatrix(mRow, mCol)
    'Else
    '    Txtvalue1.Text = Format(Now, "DD/MM/YYYY")
    'End If
    Txtvalue1.Visible = True
    Txtvalue1.SetFocus
   
End Sub
Private Sub GridQuatter_Click()
    Dim mRow As Integer, mCol As Integer
    mCol = GridQuatter.ColSel
    mRow = GridQuatter.RowSel
    If mRow = 0 Then
        txtValue.Visible = False
        Exit Sub
    End If
    If mRow = 5 Then
        txtValue.Visible = False
        Exit Sub
    End If
    GridQuatter.Row = mRow: GridQuatter.Col = mCol
    txtValue.Move GridQuatter.Left + GridQuatter.CellLeft, GridQuatter.Top + GridQuatter.CellTop, GridQuatter.CellWidth, GridQuatter.CellHeight
    txtValue.text = GridQuatter.TextMatrix(mRow, mCol)
    txtValue.Visible = True
    txtValue.SetFocus
End Sub

Private Sub OptHRANo_Click()
    If OptHRANo.Value = True Then
        txtHRA.Visible = False
    Else
        txtHRA.Visible = True
    End If
    Gettot
End Sub

 

Private Sub GridVI_DblClick()
   Dim mRow As Integer, mCol As Integer
    mCol = GridVI.ColSel
    mRow = GridVI.RowSel
    'GridVI.TextMatrix(mRow, 0) = mRow
    If mCol = 0 Then Exit Sub
    If mRow = 0 Then Exit Sub
    If mCol = 1 Or mCol = 2 Then
        TxtValueVI.text = ""
        GridVI.Row = mRow: GridVI.Col = mCol
        TxtValueVI.Move GridVI.Left + GridVI.CellLeft, GridVI.Top + GridVI.CellTop, GridVI.CellWidth, GridVI.CellHeight
        TxtValueVI.text = GridVI.TextMatrix(mRow, mCol)
        TxtValueVI.Visible = True
        TxtValueVI.SetFocus
    End If
End Sub

Private Sub OptMinus71_Click()
Gettot
End Sub

Private Sub OptMinus72_Click()
    Gettot
End Sub

Private Sub OptMinus73_Click()
Gettot
End Sub

Private Sub OptMinus74_Click()
    Gettot
End Sub

Private Sub OptMinus75_Click()
    Gettot
End Sub

Private Sub OptPlus71_Click()
    Gettot
End Sub

Private Sub OptPlus72_Click()
    Gettot
End Sub

Private Sub OptPlus73_Click()
Gettot
End Sub

Private Sub OptPlus74_Click()
    Gettot
End Sub

Private Sub OptPlus75_Click()
Gettot
End Sub

Private Sub Taxpayable17_Change()
    Gettot
End Sub

Private Sub txt16_Change()
'    textval39 = txt16.Text
'    If IsNumeric(textval39) Then
'      NUMval39 = textval39
'    Else
'      txt16.Text = CStr(NUMval39)
'    End If
'    txt16.SelStart = Len(txt16.Text)

    If Val(txt16.text) > Val(TaxPayable15.text) Then
        MsgBox "Not allow more than sr no 15 amount", vbOKOnly + vbInformation
        Exit Sub
        txt16.SetFocus
    Else
        Gettot
    End If
End Sub

Private Sub txt16_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
    Case Asc(".")
    
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select

End Sub

Private Sub txt18_Change()
'    textval40 = txt18.Text
'    If IsNumeric(textval40) Then
'      NUMval40 = textval40
'    Else
'      txt18.Text = CStr(NUMval40)
'    End If
'    txt18.SelStart = Len(txt18.Text)
    Gettot
End Sub

Private Sub txt18_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
    Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txt1bAmt_Change()
'    textval1 = txt1bAmt.Text
'    If IsNumeric(textval1) Then
'      NUMval1 = textval1
'    Else
'      txt1bAmt.Text = CStr(NUMval1)
'    End If
'    txt1bAmt.SelStart = Len(txt1bAmt.Text)
    Gettot
End Sub

Private Sub txt1bAmt_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txt1cAmt_Change()
'    textval2 = txt1cAmt.Text
'    If IsNumeric(textval2) Then
'      NUMval2 = textval2
'    Else
'      txt1cAmt.Text = CStr(NUMval2)
'    End If
'    txt1cAmt.SelStart = Len(txt1cAmt.Text)
    Gettot
End Sub

Private Sub txt1cAmt_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txt20_Change()
    Gettot
End Sub

Private Sub txt20_KeyPress(KeyAscii As Integer)
      Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
    Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txt7Amt1_Change()
'    textval8 = txt7Amt1.Text
'    If IsNumeric(textval8) Then
'      NUMval8 = textval8
'    Else
'      txt7Amt1.Text = CStr(NUMval8)
'    End If
'    txt7Amt1.SelStart = Len(txt7Amt1.Text)
    Gettot
End Sub

Private Sub txt7Amt1_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
    Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txt7Amt2_Change()
'    textval9 = txt7Amt2.Text
'    If IsNumeric(textval9) Then
'      NUMval9 = textval9
'    Else
'      txt7Amt2.Text = CStr(NUMval9)
'    End If
'    txt7Amt2.SelStart = Len(txt7Amt2.Text)
    Gettot
End Sub

Private Sub txt7Amt2_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txt7Amt3_Change()
    Gettot
End Sub

Private Sub txt7Amt3_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select

End Sub

Private Sub txt7Amt4_Change()
    Gettot
End Sub

Private Sub txt7Amt4_KeyPress(KeyAscii As Integer)
        Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select

End Sub

Private Sub txt7Amt5_Change()
    Gettot
End Sub

Private Sub txt7Amt5_KeyPress(KeyAscii As Integer)
        Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select

End Sub

Private Sub txt9b_Change()
'    textval22 = txt9b.Text
'    If IsNumeric(textval22) Then
'      NUMval22 = textval22
'    Else
'      txt9b.Text = CStr(NUMval22)
'    End If
'    txt9b.SelStart = Len(txt9b.Text)
    Gettot
End Sub

Private Sub txt9b_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txt9c_Change()
'    textval23 = txt9c.Text
'    If IsNumeric(textval23) Then
'      NUMval23 = textval23
'    Else
'      txt9c.Text = CStr(NUMval23)
'    End If
'    txt9c.SelStart = Len(txt9c.Text)
    Gettot
End Sub

Private Sub txt9c_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtAmt_Change()
    Gettot
End Sub

Private Sub txtAmt1Sec10_Change()
'    textval3 = txt1cAmt.Text
'    If IsNumeric(textval3) Then
'      NUMval3 = textval3
'    Else
'      txtAmt1Sec10.Text = CStr(NUMval3)
'    End If
'    txtAmt1Sec10.SelStart = Len(txtAmt1Sec10.Text)
        
    Gettot
End Sub

Private Sub txtAmt1Sec10_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case Is < 32
          ' Ignore
        Case Asc("0") To Asc("9")
          ' Ignore
         Case Asc(".")
         Case Else
          KeyAscii = 0
          'Beep            ' Sound error signal.
    End Select
End Sub

Private Sub txtAmt2Sec10_Change()
'    textval4 = txt1cAmt.Text
'    If IsNumeric(textval4) Then
'      NUMval4 = textval4
'    Else
'      txtAmt2Sec10.Text = CStr(NUMval4)
'    End If
'    txtAmt2Sec10.SelStart = Len(txtAmt2Sec10.Text)
    Gettot
End Sub

Private Sub txtAmt2Sec10_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtAmt3Sec10_Change()
'    textval5 = txtAmt3Sec10.Text
'    If IsNumeric(textval5) Then
'      NUMval5 = textval5
'    Else
'      txtAmt3Sec10.Text = CStr(NUMval5)
'    End If
'    txtAmt3Sec10.SelStart = Len(txtAmt3Sec10.Text)
    Gettot
End Sub

Private Sub txtAmt3Sec10_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtAmtPay_Change()
    If Val(TxtTotal) <= 0 Then Exit Sub
End Sub

Private Sub txtCertificateNo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        GridQuatter.SetFocus
    End If
End Sub

Private Sub txtDAmtB1_Change()
'    textval34 = txtDAmtB1.Text
'    If IsNumeric(textval34) Then
'      NUMval34 = textval34
'    Else
'      txtDAmtB1.Text = CStr(NUMval34)
'    End If
'    txtDAmtB1.SelStart = Len(txtDAmtB1.Text)
    Gettot
End Sub

Private Sub txtDAmtB1_KeyPress(KeyAscii As Integer)
        Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtDAmtB2_Change()
'    textval35 = txtDAmtB2.Text
'    If IsNumeric(textval35) Then
'      NUMval35 = textval35
'    Else
'      txtDAmtB2.Text = CStr(NUMval35)
'    End If
'    txtDAmtB2.SelStart = Len(txtDAmtB2.Text)
    Gettot
End Sub

Private Sub txtDAmtB2_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtDAmtB3_Change()
'    textval36 = txtDAmtB3.Text
'    If IsNumeric(textval36) Then
'      NUMval36 = textval36
'    Else
'      txtDAmtB3.Text = CStr(NUMval36)
'    End If
'    txtDAmtB3.SelStart = Len(txtDAmtB3.Text)
    Gettot
End Sub

Private Sub txtDAmtB3_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtDAmtB4_Change()
'    textval37 = txtDAmtB4.Text
'    If IsNumeric(textval37) Then
'      NUMval37 = textval37
'    Else
'      txtDAmtB4.Text = CStr(NUMval37)
'    End If
'    txtDAmtB4.SelStart = Len(txtDAmtB4.Text)
    Gettot
End Sub

Private Sub txtDAmtB4_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtDAmtB5_Change()
'    textval38 = txtDAmtB5.Text
'    If IsNumeric(textval38) Then
'      NUMval38 = textval38
'    Else
'      txtDAmtB5.Text = CStr(NUMval38)
'    End If
'    txtDAmtB5.SelStart = Len(txtDAmtB5.Text)
    Gettot
End Sub

Private Sub txtDAmtB5_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtDDed1_Change()
'    textval16 = TxtDDed1.Text
'    If IsNumeric(textval16) Then
'      NUMval16 = textval16
'    Else
'      TxtDDed1.Text = CStr(NUMval16)
'    End If
'    TxtDDed1.SelStart = Len(TxtDDed1.Text)
    Gettot
End Sub

Private Sub TxtDDed1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtDDed2_Change()
'    textval17 = TxtDDed2.Text
'    If IsNumeric(textval17) Then
'       NUMval117 = textval17
'    Else
'       TxtDDed2.Text = CStr(NUMval17)
'    End If
'    TxtDDed1.SelStart = Len(TxtDDed2.Text)
    Gettot
End Sub

Private Sub TxtDDed2_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtDDed3_Change()
'    textval18 = TxtDDed3.Text
'    If IsNumeric(textval18) Then
'      NUMval18 = textval18
'    Else
'      TxtDDed3.Text = CStr(NUMval18)
'    End If
'    TxtDDed3.SelStart = Len(TxtDDed3.Text)
    Gettot
End Sub

Private Sub TxtDDed3_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtDDed4_Change()
'    textval19 = TxtDDed4.Text
'    If IsNumeric(textval19) Then
'      NUMval19 = textval19
'    Else
'      TxtDDed4.Text = CStr(NUMval19)
'    End If
'    TxtDDed4.SelStart = Len(TxtDDed4.Text)
    Gettot
End Sub

Private Sub TxtDDed4_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtDDed5_Change()
'    textval20 = TxtDDed5.Text
'    If IsNumeric(textval20) Then
'      NUMval20 = textval20
'    Else
'      TxtDDed5.Text = CStr(NUMval20)
'    End If
'    TxtDDed5.SelStart = Len(TxtDDed5.Text)
    Gettot
End Sub

Private Sub TxtDDed5_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
     Case Asc(".")
      ' Ignore
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtDDed6_Change()
'    textval21 = TxtDDed6.Text
'    If IsNumeric(textval21) Then
'      NUMval21 = textval21
'    Else
'      TxtDDed6.Text = CStr(NUMval21)
'    End If
'    TxtDDed6.SelStart = Len(TxtDDed6.Text)
    Gettot
End Sub

Private Sub TxtDDed6_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtCOnvLess_Change()
    Gettot
End Sub

Private Sub TxtEntAllow_Change()
'    textval6 = TxtEntAllow.Text
'    If IsNumeric(textval6) Then
'      NUMval6 = textval6
'    Else
'      TxtEntAllow.Text = CStr(NUMval6)
'    End If
'    TxtEntAllow.SelStart = Len(TxtEntAllow.Text)
    Gettot
End Sub

Private Sub TxtEntAllow_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtGAmtB1_Change()
'    textval24 = txtGAmtB1.Text
'    If IsNumeric(textval24) Then
'      NUMval24 = textval24
'    Else
'      txtGAmtB1.Text = CStr(NUMval24)
'    End If
'    txtGAmtB1.SelStart = Len(txtGAmtB1.Text)
    Gettot
End Sub

Private Sub txtGAmtB1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtGAmtB2_Change()
'    textval25 = txtGAmtB2.Text
'    If IsNumeric(textval25) Then
'      NUMval25 = textval25
'    Else
'      txtGAmtB2.Text = CStr(NUMval25)
'    End If
'    txtGAmtB2.SelStart = Len(txtGAmtB2.Text)
    Gettot
End Sub

Private Sub txtGAmtB2_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
    Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtGAmtB3_Change()
'    textval26 = txtGAmtB3.Text
'    If IsNumeric(textval26) Then
'      NUMval26 = textval26
'    Else
'      txtGAmtB3.Text = CStr(NUMval26)
'    End If
'    txtGAmtB3.SelStart = Len(txtGAmtB3.Text)
    Gettot
End Sub

Private Sub txtGAmtB3_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
    Case Asc(".")
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtGAmtB4_Change()
'    textval27 = txtGAmtB4.Text
'    If IsNumeric(textval27) Then
'      NUMval27 = textval27
'    Else
'      txtGAmtB4.Text = CStr(NUMval27)
'    End If
'    txtGAmtB4.SelStart = Len(txtGAmtB4.Text)
    
    Gettot
End Sub

Private Sub txtGAmtB4_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtGAmtB5_Change()
'    textval28 = txtGAmtB5.Text
'    If IsNumeric(textval28) Then
'      NUMval28 = textval28
'    Else
'      txtGAmtB5.Text = CStr(NUMval28)
'    End If
'    txtGAmtB5.SelStart = Len(txtGAmtB5.Text)
    Gettot
End Sub

Private Sub txtGAmtB5_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtGDed1_Change()
'    textval10 = TxtGDed1.Text
'    If IsNumeric(textval10) Then
'      NUMval10 = textval10
'    Else
'      TxtGDed1.Text = CStr(NUMval10)
'    End If
'    TxtGDed1.SelStart = Len(TxtGDed1.Text)
    Gettot
End Sub

Private Sub TxtGDed1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtGDed10_Change()
    Gettot
End Sub

Private Sub TxtGDed10_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select

End Sub

Private Sub TxtGDed2_Change()
'    textval11 = TxtGDed2.Text
'    If IsNumeric(textval11) Then
'      NUMval11 = textval11
'    Else
'      TxtGDed2.Text = CStr(NUMval11)
'    End If
'    TxtGDed2.SelStart = Len(TxtGDed2.Text)
    Gettot
End Sub

Private Sub TxtGDed2_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtGDed3_Change()
'    textval12 = TxtGDed3.Text
'    If IsNumeric(textval12) Then
'      NUMval12 = textval12
'    Else
'      TxtGDed3.Text = CStr(NUMval12)
'    End If
'    TxtGDed3.SelStart = Len(TxtGDed3.Text)
    Gettot
End Sub

Private Sub TxtGDed3_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtGDed4_Change()
'    textval13 = TxtGDed4.Text
'    If IsNumeric(textval13) Then
'      NUMval13 = textval13
'    Else
'      TxtGDed4.Text = CStr(NUMval13)
'    End If
'    TxtGDed4.SelStart = Len(TxtGDed4.Text)
    Gettot
End Sub

Private Sub TxtGDed4_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtGDed5_Change()
'    textval14 = TxtGDed5.Text
'    If IsNumeric(textval14) Then
'      NUMval14 = textval14
'    Else
'      TxtGDed5.Text = CStr(NUMval14)
'    End If
'    TxtGDed5.SelStart = Len(TxtGDed5.Text)
    Gettot
End Sub

Private Sub TxtGDed5_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtGDed6_Change()
'    textval15 = TxtGDed6.Text
'    If IsNumeric(textval15) Then
'      NUMval15 = textval15
'    Else
'      TxtGDed6.Text = CStr(NUMval15)
'    End If
'    TxtGDed6.SelStart = Len(TxtGDed6.Text)
    Gettot
End Sub

Private Sub TxtGDed6_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub TxtGDed7_Change()
    Gettot
End Sub

Private Sub TxtGDed7_KeyPress(KeyAscii As Integer)
        Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select

End Sub

Private Sub TxtGDed8_Change()
Gettot
End Sub

Private Sub TxtGDed8_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select

End Sub

Private Sub TxtGDed9_Change()
    Gettot
End Sub

Private Sub TxtGDed9_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select

End Sub

Private Sub txtGSalary_Change()
'    textval = txtGSalary.Text
'    If IsNumeric(textval) Then
'      NUMval = textval
'    Else
'      txtGSalary.Text = CStr(NUMval)
'    End If
'    txtGSalary.SelStart = Len(txtGSalary.Text)
    Gettot
End Sub

Private Sub Gettot()
    'IIf(OptHRAYes.Value = True, Val(txtHRA.Text), 0) +
    Dim mHRA As Double
    
    Dim mMetro As String
    If mMetro = "YES" Then
        TxtBasic50.text = Val(txtGSalary.text) * 50 / 100
    Else
        TxtBasic50.text = Val(txtGSalary.text) * 40 / 100
    End If
    If Val(txtHRA.text) > Val(txtHrent.text) And Val(txtHrent.text) <> 0 Then
        mHRA = Val(txtHrent.text)
    End If
    If Val(txtHrent.text) > Val(TxtBasic50.text) And Val(TxtBasic50.text) <> 0 Then
        mHRA = Val(TxtBasic50.text)
    End If
        
    If mHRA = 0 Then
        mHRA = Val(txtHRA.text)
    End If
    
    If Val(txtConv.text) <> 0 Then
        If Val(txtConv.text) > 9600 Then
            txtCOnvLess.text = 9600
        Else
            txtCOnvLess.text = Val(txtConv.text)
        End If
    Else
        txtCOnvLess.text = 0
    End If
    
    txtHP.text = Val(mHRA)
    
    TxtTotalAllow.text = Val(txtGSalary.text) + Val(txt1bAmt.text) + Val(txt1cAmt.text) + Val(txtHRA.text) + Val(txtConv.text) + Val(txtIncentive.text) + Val(txtSpAllow.text) + Val(txtBonus.text) + Val(txtMedical.text) + Val(txtPFComp.text)
    TxtTotal1.text = Val(TxtTotalAllow.text) - Val(Val(txtCOnvLess.text) + Val(txtHP.text))
    
    txtSec10Tot.text = Val(txtAmt1Sec10.text) + Val(txtAmt2Sec10) + Val(txtAmt3Sec10.text)
    txtSec10Amt.text = Val(txtSec10Tot.text)
    txtBalanceAmt.text = Val(TxtTotal1.text) - Val(txtSec10Amt.text)
    txtTotal4ab.text = Val(TxtEntAllow.text) + Val(txtTaxonEmployment.text)
    Txt6.text = Val(txtBalanceAmt.text) - Val(txtTotal4ab.text)
    
    
    If OptMinus71.Value = True Then
        Txt7Total.text = Val(Val(txt7Amt1.text) * -1)
    Else
        Txt7Total.text = Val(txt7Amt1.text)
    End If
    If OptMinus72.Value = True Then
        Txt7Total.text = Val(Txt7Total.text) + Val(Val(txt7Amt2.text) * -1)
    Else
        Txt7Total.text = Val(Txt7Total.text) + Val(txt7Amt2.text)
    End If
    
    If OptMinus73.Value = True Then
        Txt7Total.text = Val(Txt7Total.text) + Val(Val(txt7Amt3.text) * -1)
    Else
        Txt7Total.text = Val(Txt7Total.text) + Val(txt7Amt3.text)
    End If
    If OptMinus74.Value = True Then
        Txt7Total.text = Val(Txt7Total.text) + Val(Val(txt7Amt4.text) * -1)
    Else
        Txt7Total.text = Val(Txt7Total.text) + Val(txt7Amt4.text)
    End If
    If OptMinus75.Value = True Then
        Txt7Total.text = Val(Txt7Total.text) + Val(Val(txt7Amt5.text) * -1)
    Else
        Txt7Total.text = Val(Txt7Total.text) + Val(txt7Amt5.text)
    End If
    
    txt7.text = Val(Txt7Total.text)
    
    Txt8.text = Val(Txt6.text) + Val(txt7.text)
    
    TxtDedTot2.text = Val(GridB.TextMatrix(1, 3)) + Val(GridB.TextMatrix(2, 3)) + Val(GridB.TextMatrix(3, 3)) + Val(GridB.TextMatrix(4, 3)) + Val(GridB.TextMatrix(5, 3))
    
    txtDedTot1.text = Val(GridVI.TextMatrix(1, 3)) + Val(GridVI.TextMatrix(2, 3)) + Val(GridVI.TextMatrix(3, 3)) + Val(GridVI.TextMatrix(4, 3)) + Val(GridVI.TextMatrix(5, 3))
    txtDedTot1.text = Val(txtDedTot1.text) + Val(GridVI.TextMatrix(6, 3)) + Val(GridVI.TextMatrix(7, 3)) + Val(GridVI.TextMatrix(8, 3)) + Val(GridVI.TextMatrix(9, 3)) + Val(GridVI.TextMatrix(10, 3))
    txtDedTot1.text = Val(txtDedTot1.text) + Val(txt9b.text) + Val(txt9c.text)
    
    If Val(txtDedTot1.text) > 150000 Then txtDedTot1.text = 150000
    
    TxtDeductionTotal.text = Val(txtDedTot1.text) + Val(TxtDedTot2.text)
    txtTotalINcome.text = Val(Txt8.text) - Val(TxtDeductionTotal.text)
    
    taxonIncome.text = 0
    
    Dim mt As String, mtax As String
    If Val(txtTotalINcome.text) >= 250000 And Val(txtTotalINcome.text) < 500000 Then
        taxonIncome.text = Round(Val(Val(txtTotalINcome.text) - 250000) * 10 / 100, 0)
        taxonIncomeActual.text = Val(taxonIncome.text) - 2000
        If taxonIncomeActual.text < 0 Then taxonIncomeActual.text = 0
    ElseIf Val(txtTotalINcome.text) >= 500000 And Val(txtTotalINcome.text) < 1000000 Then
        taxonIncome.text = Round(Val(Val(txtTotalINcome.text) - 250000) * 20 / 100, 0)
        taxonIncomeActual.text = Val(taxonIncome.text)
    ElseIf Val(txtTotalINcome.text) >= 1000000 Then
        mt = 250000
        mtax = Round(Val(Val(mt * 10 / 100)), 0)
        taxonIncome.text = mtax
        mt = 500000
        mtax = Round(Val(Val(mt * 20 / 100)), 0)
        taxonIncome.text = Val(taxonIncome.text) + Val(mtax)
        If Val(txtTotalINcome.text) > 1000000 Then
            mt = txtTotalINcome.text - ((250000 + 250000) + (500000))
            mtax = Round(Val(Val(mt * 30 / 100)), 0)
            taxonIncome.text = Val(taxonIncome.text) + Val(mtax)
        End If
        taxonIncomeActual.text = Val(taxonIncome.text)
    Else
        taxonIncome.text = 0
        taxonIncomeActual.text = Val(taxonIncome.text)
    End If
    txtEduCess.text = Round(Val(taxonIncomeActual.text) * 3 / 100, 0)
    TaxPayable15.text = Round(Val(taxonIncomeActual.text) + Val(txtSurcharge.text) + Val(txtEduCess.text), 0)
    
    txt18.text = Val(GridChallan.TextMatrix(1, 1)) + Val(GridChallan.TextMatrix(2, 1)) + Val(GridChallan.TextMatrix(3, 1)) + Val(GridChallan.TextMatrix(4, 1)) + Val(GridChallan.TextMatrix(5, 1)) + Val(GridChallan.TextMatrix(6, 1)) + Val(GridChallan.TextMatrix(7, 1)) + Val(GridChallan.TextMatrix(8, 1)) + Val(GridChallan.TextMatrix(9, 1)) + Val(GridChallan.TextMatrix(10, 1)) + Val(GridChallan.TextMatrix(11, 1)) + Val(GridChallan.TextMatrix(12, 1))
    
    
    Taxpayable17.text = Val(TaxPayable15.text) - Val(txt16.text)
    TxtTotal.text = Val(Taxpayable17.text) - Val(txt18.text)
    If Val(txtNos.text) <> 0 Then txtAmtPay.text = Round(Val(TxtTotal.text) / Val(txtNos.text), 0)
    
    lblAmt.Caption = amountinwords(CStr(txt18.text), Val(txt18.text))
    
    txtAmt.text = Val(txt18.text)
End Sub

Private Sub txtGSalary_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
    Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtHP_Change()
    Gettot
End Sub

Private Sub txtHRA_Change()
    Gettot
End Sub

Private Sub txtQAmtB1_Change()
'    textval29 = txtQAmtB1.Text
'    If IsNumeric(textval29) Then
'      NUMval24 = textval29
'    Else
'      txtQAmtB1.Text = CStr(NUMval29)
'    End If
'    txtQAmtB1.SelStart = Len(txtQAmtB1.Text)
    Gettot
End Sub

Private Sub txtQAmtB1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtQAmtB2_Change()
'    textval30 = txtQAmtB2.Text
'    If IsNumeric(textval30) Then
'      NUMval30 = textval30
'    Else
'      txtQAmtB2.Text = CStr(NUMval30)
'    End If
'    txtQAmtB2.SelStart = Len(txtQAmtB2.Text)
    Gettot
End Sub

Private Sub txtQAmtB2_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
    Case Asc(".")
     Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtQAmtB3_Change()
'    textval31 = txtQAmtB3.Text
'    If IsNumeric(textval31) Then
'      NUMval31 = textval31
'    Else
'      txtQAmtB3.Text = CStr(NUMval31)
'    End If
'    txtQAmtB3.SelStart = Len(txtQAmtB3.Text)
    Gettot
End Sub

Private Sub txtQAmtB3_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtQAmtB4_Change()
'    textval32 = txtQAmtB4.Text
'    If IsNumeric(textval32) Then
'      NUMval32 = textval32
'    Else
'      txtQAmtB4.Text = CStr(NUMval32)
'    End If
'    txtQAmtB4.SelStart = Len(txtQAmtB4.Text)
    Gettot
End Sub

Private Sub txtQAmtB4_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtQAmtB5_Change()
'    textval33 = txtQAmtB5.Text
'    If IsNumeric(textval33) Then
'      NUMval33 = textval33
'    Else
'      txtQAmtB5.Text = CStr(NUMval33)
'    End If
'    txtQAmtB5.SelStart = Len(txtQAmtB5.Text)
    Gettot
End Sub

Private Sub txtQAmtB5_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtIncentive_Change()
    Gettot
End Sub

Private Sub txtNos_Change()
    If Val(TxtTotal) <= 0 Then Exit Sub
    Gettot
End Sub

Private Sub txtTaxonEmployment_Change()
'    textval7 = txtTaxonEmployment.Text
'    If IsNumeric(textval7) Then
'      NUMval7 = textval7
'    Else
'      txtTaxonEmployment.Text = CStr(NUMval7)
'    End If
'    txtTaxonEmployment.SelStart = Len(txtTaxonEmployment.Text)
    Gettot
End Sub

Private Sub txtTaxonEmployment_KeyPress(KeyAscii As Integer)
  Select Case KeyAscii
    Case Is < 32
      ' Ignore
    Case Asc("0") To Asc("9")
      ' Ignore
     Case Asc(".")
    Case Else
      KeyAscii = 0
      'Beep            ' Sound error signal.
  End Select
End Sub

Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim mRow As Integer, mCol As Integer
    If KeyCode >= 37 And KeyCode <= 40 Then
        mRow = GridQuatter.RowSel
        mCol = GridQuatter.ColSel
        If txtValue.text <> "" Then
            If mCol = 1 Then
                GridQuatter.TextMatrix(mRow, mCol) = txtValue.text
            Else
                GridQuatter.TextMatrix(mRow, mCol) = Val(txtValue.text)
            End If
            'txtValue.Visible = False
            GetGridtotal
        Else
            txtValue.Visible = False
            mCol = 1
            GridQuatter.RowSel = mRow
            GridQuatter.ColSel = 1
            GridQuatter.Col = 1
            GridQuatter.Row = mRow
        End If
        If KeyCode = 37 Then  'Left Arrow
            If mCol > 1 Then mCol = mCol - 1
        ElseIf KeyCode = 38 Then 'Up Arrow
            If mRow > 1 Then mRow = mRow - 1
        ElseIf KeyCode = 39 Then 'Right Arrow
            If mCol < 5 Then mCol = mCol + 1
            If mCol = 5 Then
                mCol = 1
                If mRow < 5 Then mRow = mRow + 1
            End If
        ElseIf KeyCode = 40 Then 'Down Arrow
            If mRow < GridQuatter.Rows - 1 Then mRow = mRow + 1
        End If
        GridQuatter.RowSel = mRow
        GridQuatter.ColSel = mCol
        GridQuatter_Click
    ElseIf KeyCode = 13 Then
        mRow = GridQuatter.RowSel
        mCol = GridQuatter.ColSel
        If mCol = 1 Then
            GridQuatter.TextMatrix(mRow, mCol) = txtValue.text
        Else
            GridQuatter.TextMatrix(mRow, mCol) = Val(txtValue.text)
        End If
        txtValue.Visible = False
        GetGridtotal
    End If
End Sub

Private Sub txtValue_LostFocus()
    txtValue.Visible = False
End Sub
Private Sub GetGridtotal()
    Dim i As Integer
     GridQuatter.TextMatrix(5, 2) = 0
     GridQuatter.TextMatrix(5, 3) = 0
     GridQuatter.TextMatrix(5, 4) = 0
    For i = 1 To 4
        GridQuatter.TextMatrix(5, 2) = Val(GridQuatter.TextMatrix(5, 2)) + Val(GridQuatter.TextMatrix(i, 2))
        GridQuatter.TextMatrix(5, 3) = Val(GridQuatter.TextMatrix(5, 3)) + Val(GridQuatter.TextMatrix(i, 3))
        GridQuatter.TextMatrix(5, 4) = Val(GridQuatter.TextMatrix(5, 4)) + Val(GridQuatter.TextMatrix(i, 4))
    Next
End Sub

Private Sub Txtvalue1_KeyDown(KeyCode As Integer, Shift As Integer)
        Dim mRow As Integer, mCol As Integer
    ' Dim mRow As Integer, mCol As Integer
    If KeyCode >= 37 And KeyCode <= 40 Then
        mRow = GridChallan.RowSel
        mCol = GridChallan.ColSel
        If Txtvalue1.text <> "" Or Txtvalue1.text = " " Then
            
            If mCol = 3 Then
                If IsDate(Txtvalue1.text) = False Then
                    MsgBox "Date format not found", vbOKOnly + vbInformation
                    Exit Sub
                End If
                GridChallan.TextMatrix(mRow, mCol) = Format(Txtvalue1.text, "DD/MM/YYYY")
            ElseIf mCol = 1 Then
                GridChallan.TextMatrix(mRow, mCol) = Val(Txtvalue1.text)
                ' Gettot
            ElseIf mCol = 2 Or mCol = 4 Or mCol = 5 Or mCol = 6 Then
                GridChallan.TextMatrix(mRow, mCol) = Txtvalue1.text
               ' Gettot
            End If
        Else
            If mCol <> 5 And Txtvalue1.text = "" Then
                Txtvalue1.Visible = False
                mCol = 1
                GridChallan.RowSel = mRow
                GridChallan.ColSel = 1
                GridChallan.Col = 1
                GridChallan.Row = mRow
            End If
        End If
        If KeyCode = 37 Then  'Left Arrow
            If mCol > 1 Then mCol = mCol - 1
        ElseIf KeyCode = 38 Then 'Up Arrow
            If mRow > 1 Then mRow = mRow - 1
        ElseIf KeyCode = 39 Then 'Right Arrow
            If mCol < 6 Then mCol = mCol + 1
            If mCol = 6 Then
                mCol = 1
                If mRow < 13 Then mRow = mRow + 1
            End If
        ElseIf KeyCode = 40 Then 'Down Arrow
            If mRow < GridChallan.Rows - 1 Then mRow = mRow + 1
        End If
        If mRow = 0 Then mRow = 1
        GridChallan.RowSel = mRow
        GridChallan.ColSel = mCol
        GridChallan_Click
    ElseIf KeyCode = 13 Then
        mRow = GridChallan.RowSel
        mCol = GridChallan.ColSel
        If mCol = 3 Then
            If IsDate(Txtvalue1.text) = False Then
                MsgBox "Date format not found", vbOKOnly + vbInformation
                Exit Sub
            End If
            GridChallan.TextMatrix(mRow, mCol) = Format(Txtvalue1.text, "DD/MM/YYYY")
        ElseIf mCol = 1 Then
            GridChallan.TextMatrix(mRow, mCol) = Val(Txtvalue1.text)
        ElseIf mCol = 2 Or mCol = 4 Or mCol = 5 Or mCol = 6 Then
            GridChallan.TextMatrix(mRow, mCol) = Txtvalue1.text
        End If
        Txtvalue1.Visible = False
         'Gettot
    End If
   
End Sub

Private Sub Txtvalue1_LostFocus()
    Txtvalue1.Visible = False
End Sub

Private Sub TxtvalueB_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim mRow As Integer, mCol As Integer
    If KeyCode >= 37 And KeyCode <= 40 Then
        mRow = GridB.RowSel
        mCol = GridB.ColSel
        If TxtvalueB.text <> "" Or TxtvalueB.text = " " Then
            GridB.TextMatrix(mRow, mCol) = Val(TxtvalueB.text)
            If mCol = 1 And mRow = 1 Then
                If OptSenior.Value = True Then
                    If Val(GridB.TextMatrix(1, 3)) > 20000 Then
                        GridB.TextMatrix(1, 3) = 20000
                    Else
                        GridB.TextMatrix(1, 3) = Val(GridB.TextMatrix(1, 1))
                    End If
                Else
                    If Val(GridB.TextMatrix(1, 3)) > 15000 Then
                        GridB.TextMatrix(1, 3) = 15000
                    Else
                        GridB.TextMatrix(1, 3) = Val(GridB.TextMatrix(1, 1))
                    End If
                End If
                GridB.TextMatrix(1, 2) = GridB.TextMatrix(1, 1)
            End If
            Gettot
        Else
            If TxtvalueB.text = "" Then
                TxtvalueB.Visible = False
                mCol = 1
                GridB.RowSel = mRow
                GridB.ColSel = 1
                GridB.Col = 1
                GridB.Row = mRow
            End If
        End If
        If KeyCode = 37 Then  'Left Arrow
            If mCol > 1 Then mCol = mCol - 1
        ElseIf KeyCode = 38 Then 'Up Arrow
            If mRow > 1 Then mRow = mRow - 1
        ElseIf KeyCode = 39 Then 'Right Arrow
            If mCol < 6 Then mCol = mCol + 1
            If mCol = 6 Then
                mCol = 1
                If mRow < 13 Then mRow = mRow + 1
            End If
        ElseIf KeyCode = 40 Then 'Down Arrow
            If mRow < GridB.Rows - 1 Then mRow = mRow + 1
        End If
        If mRow = 0 Then mRow = 1
        GridB.RowSel = mRow
        GridB.ColSel = mCol
        GridB_DblClick
        
    ElseIf KeyCode = 13 Then
        mRow = GridB.RowSel
        mCol = GridB.ColSel
       'If mCol = 1 Then
        GridB.TextMatrix(mRow, mCol) = Val(TxtvalueB.text)
           If mCol = 1 And mRow = 1 Then
                If OptSenior.Value = True Then
                    If Val(GridB.TextMatrix(1, 3)) > 20000 Then
                        GridB.TextMatrix(1, 3) = 20000
                    Else
                        GridB.TextMatrix(1, 3) = Val(GridB.TextMatrix(1, 3))
                    End If
                Else
                    If Val(GridB.TextMatrix(1, 3)) > 15000 Then
                        GridB.TextMatrix(1, 3) = 15000
                    Else
                        GridB.TextMatrix(1, 3) = Val(GridB.TextMatrix(1, 3))
                    End If
                End If
                GridB.TextMatrix(1, 2) = GridB.TextMatrix(1, 1)
           End If
       'End If
       TxtvalueB.Visible = False
       Gettot
    End If

End Sub

Private Sub TxtValueVI_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim mRow As Integer, mCol As Integer
    If KeyCode >= 37 And KeyCode <= 40 Then
        mRow = GridVI.RowSel
        mCol = GridVI.ColSel
        If TxtValueVI.text <> "" Or TxtValueVI.text = " " Then
            If mCol = 2 Then
                GridVI.TextMatrix(mRow, mCol) = Val(TxtValueVI.text)
                GridVI.TextMatrix(mRow, mCol + 1) = Val(TxtValueVI.text)
                Gettot
            Else
                GridVI.TextMatrix(mRow, mCol) = CStr(TxtValueVI.text)
                Gettot
            End If
        Else
            If TxtValueVI.text = "" Then
                TxtValueVI.Visible = False
                mCol = 1
                GridVI.RowSel = mRow
                GridVI.ColSel = 1
                GridVI.Col = 1
                GridVI.Row = mRow
            End If
        End If
        If KeyCode = 37 Then  'Left Arrow
            If mCol > 1 Then mCol = mCol - 1
        ElseIf KeyCode = 38 Then 'Up Arrow
            If mRow > 1 Then mRow = mRow - 1
        ElseIf KeyCode = 39 Then 'Right Arrow
            If mCol < 6 Then mCol = mCol + 1
            If mCol = 6 Then
                mCol = 1
                If mRow < 13 Then mRow = mRow + 1
            End If
        ElseIf KeyCode = 40 Then 'Down Arrow
            If mRow < GridVI.Rows - 1 Then mRow = mRow + 1
        End If
        If mRow = 0 Then mRow = 1
        GridVI.RowSel = mRow
        GridVI.ColSel = mCol
        GridVI_DblClick
    ElseIf KeyCode = 13 Then
        mRow = GridVI.RowSel
        mCol = GridVI.ColSel
       If mCol = 2 Then
            GridVI.TextMatrix(mRow, mCol) = Val(TxtValueVI.text)
            GridVI.TextMatrix(mRow, mCol + 1) = Val(TxtValueVI.text)
       Else
            GridVI.TextMatrix(mRow, mCol) = CStr(TxtValueVI.text)
       End If
       Gettot
       TxtValueVI.Visible = False
    End If

End Sub

Private Sub XButton1_Click()
    Unload Me
    Unload MDIForm1
End Sub
Public Function amountinwords(ByVal mxyz As String, ByVal mAmt As Currency)
    Dim mword As String
    mword = ""
    Dim mHead As String, mHead1 As String, mHead2 As String, mHead3 As String
    
    If mAmt > 999999.99 And mAmt < 10000000 Then
        '10,50,250
        mamt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mHead + " Lac"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 3, 2)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 5, 1)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 6, 2)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    
    
    ' Amount Calculate For Lacs.
    If mAmt > 99999.99 And mAmt < 1000000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mHead + " Lac"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 2, 2)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 4, 1)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 5, 2)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 99,999 Thousand.
    If mAmt > 9999.99 And mAmt < 100000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 3, 1)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 4, 2)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 9,999 Thousand.
    If mAmt > 999.99 And mAmt < 10000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 2, 1)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 3, 2)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 999 Hundred
    If mAmt > 99.99 And mAmt < 1000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 2, 2)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 99
    If mAmt > 9.99 And mAmt < 100 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mamt1) <> 0 Then
            mHead = mword1(Val(mamt1))
            mword = mword + " " + mHead
            mamt1 = ""
        End If
    End If
    amountinwords = mword + " Only."
End Function
Public Function mword1(mx As Integer)
    'Dim mWord1 As String
    mword1 = ""
    If mx = 1 Then mword1 = "One"
    If mx = 2 Then mword1 = "Two"
    If mx = 3 Then mword1 = "Three"
    If mx = 4 Then mword1 = "Four"
    If mx = 5 Then mword1 = "Five"
    If mx = 6 Then mword1 = "Six"
    If mx = 7 Then mword1 = "Seven"
    If mx = 8 Then mword1 = "Eight"
    If mx = 9 Then mword1 = "Nine"
    If mx = 10 Then mword1 = "Ten"
    If mx = 11 Then mword1 = "Eleven"
    If mx = 12 Then mword1 = "Twelve"
    If mx = 13 Then mword1 = "Thirteen"
    If mx = 14 Then mword1 = "Fourteen"
    If mx = 15 Then mword1 = "Fifteen"
    If mx = 16 Then mword1 = "Sixteen"
    If mx = 17 Then mword1 = "Seventeen"
    If mx = 18 Then mword1 = "Eighteen"
    If mx = 19 Then mword1 = "Ninteen"
    If mx = 20 Then mword1 = "Twenty"
    If mx = 21 Then mword1 = "Twentyone"
    If mx = 22 Then mword1 = "Twentytwo"
    If mx = 23 Then mword1 = "Twentythree"
    If mx = 24 Then mword1 = "Twentyfour"
    If mx = 25 Then mword1 = "Twentyfive"
    If mx = 26 Then mword1 = "Twentysix"
    If mx = 27 Then mword1 = "Twentyseven"
    If mx = 28 Then mword1 = "Twentyeight"
    If mx = 29 Then mword1 = "Twentynine"
    If mx = 30 Then mword1 = "Thirty"
    If mx = 31 Then mword1 = "Thirtyone"
    If mx = 32 Then mword1 = "Thirtytwo"
    If mx = 33 Then mword1 = "Thirtythree"
    If mx = 34 Then mword1 = "Thirtyfour"
    If mx = 35 Then mword1 = "Thirtyfive"
    If mx = 36 Then mword1 = "Thirtysix"
    If mx = 37 Then mword1 = "Thirtyseven"
    If mx = 38 Then mword1 = "Thirtyeight"
    If mx = 39 Then mword1 = "Thirtynine"
    If mx = 40 Then mword1 = "Forty"
    If mx = 41 Then mword1 = "Fortyone"
    If mx = 42 Then mword1 = "Fortytwo"
    If mx = 43 Then mword1 = "Fortythree"
    If mx = 44 Then mword1 = "Fortyfour"
    If mx = 45 Then mword1 = "Fortyfive"
    If mx = 46 Then mword1 = "Fortysix"
    If mx = 47 Then mword1 = "Fortyseven"
    If mx = 48 Then mword1 = "Fortyeight"
    If mx = 49 Then mword1 = "Fortynine"
    If mx = 50 Then mword1 = "Fifty"
    If mx = 51 Then mword1 = "Fiftyone"
    If mx = 52 Then mword1 = "Fiftytwo"
    If mx = 53 Then mword1 = "Fiftythree"
    If mx = 54 Then mword1 = "Fiftyfour"
    If mx = 55 Then mword1 = "Fiftyfive"
    If mx = 56 Then mword1 = "Fiftysix"
    If mx = 57 Then mword1 = "Fiftyseven"
    If mx = 58 Then mword1 = "Fiftyeight"
    If mx = 59 Then mword1 = "Fiftynine"
    If mx = 60 Then mword1 = "Sixty"
    If mx = 61 Then mword1 = "Sixtyone"
    If mx = 62 Then mword1 = "Sixtytwo"
    If mx = 63 Then mword1 = "Sixtythree"
    If mx = 64 Then mword1 = "Sixtyfour"
    If mx = 65 Then mword1 = "Sixtyfive"
    If mx = 66 Then mword1 = "Sixtysix"
    If mx = 67 Then mword1 = "Sixtyseven"
    If mx = 68 Then mword1 = "Sixtyeight"
    If mx = 69 Then mword1 = "Sixtynine"
    If mx = 70 Then mword1 = "Seventy"
    If mx = 71 Then mword1 = "Seventyone"
    If mx = 72 Then mword1 = "Seventytwo"
    If mx = 73 Then mword1 = "Seventythree"
    If mx = 74 Then mword1 = "Seventyfour"
    If mx = 75 Then mword1 = "Seventyfive"
    If mx = 76 Then mword1 = "Seventysix"
    If mx = 77 Then mword1 = "Seventyseven"
    If mx = 78 Then mword1 = "Seventyeight"
    If mx = 79 Then mword1 = "Seventynine"
    If mx = 80 Then mword1 = "Eighty"
    If mx = 81 Then mword1 = "Eightyone"
    If mx = 82 Then mword1 = "Eightytwo"
    If mx = 83 Then mword1 = "Eightythree"
    If mx = 84 Then mword1 = "Eightyfour"
    If mx = 85 Then mword1 = "Eightyfive"
    If mx = 86 Then mword1 = "Eightysix"
    If mx = 87 Then mword1 = "Eightyseven"
    If mx = 88 Then mword1 = "Eightyeight"
    If mx = 89 Then mword1 = "Eightynine"
    If mx = 90 Then mword1 = "Ninety"
    If mx = 91 Then mword1 = "Ninetyone"
    If mx = 92 Then mword1 = "Ninetytwo"
    If mx = 93 Then mword1 = "Ninetythree"
    If mx = 94 Then mword1 = "Ninetyfour"
    If mx = 95 Then mword1 = "Ninetyfive"
    If mx = 96 Then mword1 = "Ninetysix"
    If mx = 97 Then mword1 = "Ninetyseven"
    If mx = 98 Then mword1 = "Ninetyeight"
    If mx = 99 Then mword1 = "Ninetynine"
    If mx = 100 Then mword1 = "Hundred"
End Function

Public Function CenterMe(mForm As Form)
    Dim mHeight As Integer, mWidth As Integer
    mHeight = MDIForm1.StatusBar1.Top
    mWidth = MDIForm1.Width
    mForm.Top = ((mHeight - mForm.Height) / 2)
    mForm.Left = ((mWidth - mForm.Width) / 2)
End Function
Public Function TempFileCreate(ByVal xbasetable As String, xSqlstr As String)
    TempFileCreate = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
       TempFileCreate = Mid(Rs.Fields("name"), 8, Len(Rs.Fields("name")) - 1)
    End If
    Rs.Close
    If TempFileCreate <> "" Then
        TempFileCreate = "TempOth" + Trim(Str(Val(TempFileCreate) + 1))
    Else
        TempFileCreate = "TempOth10001"
    End If
    Rs.CursorLocation = adUseClient
    If TempFileCreate <> "" Then
        If xSqlstr = "" Then
            Rs.Open "select * into " + TempFileCreate + " from " + xbasetable + " where 1=2", cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            Rs.Open "select * into " + TempFileCreate + " from " + xbasetable + " where " + xSqlstr, cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    End If
End Function

Public Function TempFileGetName() As String
    TempFileGetName = FindValue("select max(name) as name from sysobjects where name like '%TempOth%'")
    If TempFileGetName <> "" Then TempFileGetName = Mid(TempFileGetName, 8, Len(TempFileGetName) - 1)
    If TempFileGetName <> "" Then
        TempFileGetName = "TempOth" + Trim(Str(Val(TempFileGetName) + 1))
    Else
        TempFileGetName = "TempOth10001"
    End If
End Function

Public Function tempfiledelete(ByVal xtable As String)
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "select name from sysobjects where name='" + xtable + "'", cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
        Rs.Close
        Rs.CursorLocation = adUseClient
        Rs.Open "drop table " + xtable, cnndatabase, adOpenKeyset, adLockPessimistic, adCmdText
    Else
        Rs.Close
    End If
End Function

Private Sub XButton10_Click()
    With frmRent
       '.Tag = "Report"
        Dim mFromdate As String
        Dim mToDate As String
        mFromdate = Left(CmbPerd.text, 11)
        mToDate = Right(CmbPerd.text, 11)
        
        Dim mRec As New ADODB.Recordset
        mRec.Open "Select Isnull(Sum(Case when month(Mondate) = 4 then AllAmt5 Else 0 end),0) as April," _
                  & "  Isnull(SUM(Case when month(Mondate) = 5 then AllAmt5 Else 0 end),0) as May," _
                  & "  Isnull(SUM(  Case when month(Mondate) = 6 then AllAmt5 Else 0 end),0) as June," _
                  & "   Isnull(SUM( Case when month(Mondate) = 7 then AllAmt5 Else 0 end),0) as July," _
                  & "    Isnull(SUM(Case when month(Mondate) = 8 then AllAmt5 Else 0 end),0) as August," _
                  & "    Isnull(SUM(Case when month(Mondate) = 9 then AllAmt5 Else 0 end),0) as September," _
                  & "    Isnull(SUM(Case when month(Mondate) = 10 then AllAmt5 Else 0 end),0) as October," _
                  & "    Isnull(SUM(Case when month(Mondate) = 11 then AllAmt5 Else 0 end),0) as November, " _
                  & "    Isnull(SUM(Case when month(Mondate) = 12 then AllAmt5 Else 0 end),0) as December," _
                  & "    Isnull(SUM(Case when month(Mondate) = 1 then AllAmt5 Else 0 end),0) as January," _
                  & "    Isnull(SUM(Case when month(Mondate) = 2 then AllAmt5 Else 0 end),0) as February," _
                  & "    Isnull(SUM(Case when month(Mondate) = 3 then AllAmt5 Else 0 end),0) as March " _
                  & " from Monthly where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'", cnndatabase, adOpenDynamic, adLockReadOnly
        If mRec.EOF <> True Then
            .txtApr.text = Val(mRec!April)
            .TxtMay.text = Val(mRec!May)
            .TxtJun.text = Val(mRec!June)
            .txtJul.text = Val(mRec!July)
            .txtAug.text = Val(mRec!August)
            .TxtSep.text = Val(mRec!September)
            .txtOct.text = Val(mRec!October)
            .txtNov.text = Val(mRec!November)
            .txtDec.text = Val(mRec!December)
            .txtJan.text = Val(mRec!January)
            .txtFeb.text = Val(mRec!February)
            .txtmar.text = Val(mRec!March)
            .txtApr_Change
        End If
        mRec.Close
        
       .Caption = "Conveyance in Datails"
       .cmdSave.Enabled = False
       .txtApr.Locked = True: .TxtMay.Locked = True
       .TxtJun.Locked = True: .txtJul.Locked = True
       .txtAug.Locked = True: .TxtSep.Locked = True
       .txtOct.Locked = True: .txtNov.Locked = True
       .txtDec.Locked = True: .txtJan.Locked = True
       .txtFeb.Locked = True: .txtmar.Locked = True
       .Show vbModal
       
       If .Tag <> "" Then
            Gettot
       End If
    End With
    Unload frmRent

End Sub

Private Sub XButton11_Click()
    With frmRent
       '.Tag = "Report"
        Dim mFromdate As String
        Dim mToDate As String
        mFromdate = Left(CmbPerd.text, 11)
        mToDate = Right(CmbPerd.text, 11)
        
        Dim mRec As New ADODB.Recordset
        mRec.Open "Select Sum(Case when month(Mondate) = 4 then AllAmt4 Else 0 end) as April," _
                  & "  SUM(Case when month(Mondate) = 5 then AllAmt4 Else 0 end) as May," _
                  & "  SUM(  Case when month(Mondate) = 6 then AllAmt4 Else 0 end) as June," _
                  & "   SUM( Case when month(Mondate) = 7 then AllAmt4 Else 0 end) as July," _
                  & "    SUM(Case when month(Mondate) = 8 then AllAmt4 Else 0 end) as August," _
                  & "    SUM(Case when month(Mondate) = 9 then AllAmt4 Else 0 end) as September," _
                  & "    SUM(Case when month(Mondate) = 10 then AllAmt4 Else 0 end) as October," _
                  & "    SUM(Case when month(Mondate) = 11 then AllAmt4 Else 0 end) as November, " _
                  & "    SUM(Case when month(Mondate) = 12 then AllAmt4 Else 0 end) as December," _
                  & "    SUM(Case when month(Mondate) = 1 then AllAmt4 Else 0 end) as January," _
                  & "    SUM(Case when month(Mondate) = 2 then AllAmt4 Else 0 end) as February," _
                  & "    SUM(Case when month(Mondate) = 3 then AllAmt4 Else 0 end) as March " _
                  & " from Monthly where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'", cnndatabase, adOpenDynamic, adLockReadOnly
        If mRec.EOF <> True Then
            .txtApr.text = Val(mRec!April)
            .TxtMay.text = Val(mRec!May)
            .TxtJun.text = Val(mRec!June)
            .txtJul.text = Val(mRec!July)
            .txtAug.text = Val(mRec!August)
            .TxtSep.text = Val(mRec!September)
            .txtOct.text = Val(mRec!October)
            .txtNov.text = Val(mRec!November)
            .txtDec.text = Val(mRec!December)
            .txtJan.text = Val(mRec!January)
            .txtFeb.text = Val(mRec!February)
            .txtmar.text = Val(mRec!March)
            .txtApr_Change
        End If
        mRec.Close
        
       .Caption = "Special Allowance in Datails"
       .cmdSave.Enabled = False
       .txtApr.Locked = True: .TxtMay.Locked = True
       .TxtJun.Locked = True: .txtJul.Locked = True
       .txtAug.Locked = True: .TxtSep.Locked = True
       .txtOct.Locked = True: .txtNov.Locked = True
       .txtDec.Locked = True: .txtJan.Locked = True
       .txtFeb.Locked = True: .txtmar.Locked = True
       .Show vbModal
       
       If .Tag <> "" Then
            Gettot
       End If
    End With
    Unload frmRent

End Sub

Private Sub XButton12_Click()
    With frmRent
       '.Tag = "Report"
        Dim mFromdate As String
        Dim mToDate As String
        mFromdate = Left(CmbPerd.text, 11)
        mToDate = Right(CmbPerd.text, 11)
        
        Dim mRec As New ADODB.Recordset
        mRec.Open "Select Sum(Case when month(Mondate) = 4 then PFAmtcomp Else 0 end) as April," _
                  & "  SUM(Case when month(Mondate) = 5 then PFAmtcomp Else 0 end) as May," _
                  & "  SUM(  Case when month(Mondate) = 6 then PFAmtcomp Else 0 end) as June," _
                  & "   SUM( Case when month(Mondate) = 7 then PFAmtcomp Else 0 end) as July," _
                  & "    SUM(Case when month(Mondate) = 8 then PFAmtcomp Else 0 end) as August," _
                  & "    SUM(Case when month(Mondate) = 9 then PFAmtcomp Else 0 end) as September," _
                  & "    SUM(Case when month(Mondate) = 10 then PFAmtcomp Else 0 end) as October," _
                  & "    SUM(Case when month(Mondate) = 11 then PFAmtcomp Else 0 end) as November, " _
                  & "    SUM(Case when month(Mondate) = 12 then PFAmtcomp Else 0 end) as December," _
                  & "    SUM(Case when month(Mondate) = 1 then PFAmtcomp Else 0 end) as January," _
                  & "    SUM(Case when month(Mondate) = 2 then PFAmtcomp Else 0 end) as February," _
                  & "    SUM(Case when month(Mondate) = 3 then PFAmtcomp Else 0 end) as March " _
                  & " from Monthly where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'", cnndatabase, adOpenDynamic, adLockReadOnly
        If mRec.EOF <> True Then
            .txtApr.text = Val(mRec!April)
            .TxtMay.text = Val(mRec!May)
            .TxtJun.text = Val(mRec!June)
            .txtJul.text = Val(mRec!July)
            .txtAug.text = Val(mRec!August)
            .TxtSep.text = Val(mRec!September)
            .txtOct.text = Val(mRec!October)
            .txtNov.text = Val(mRec!November)
            .txtDec.text = Val(mRec!December)
            .txtJan.text = Val(mRec!January)
            .txtFeb.text = Val(mRec!February)
            .txtmar.text = Val(mRec!March)
            .txtApr_Change
        End If
        mRec.Close
        
       .Caption = "PF Amt Company in Datails"
       .cmdSave.Enabled = False
       .txtApr.Locked = True: .TxtMay.Locked = True
       .TxtJun.Locked = True: .txtJul.Locked = True
       .txtAug.Locked = True: .TxtSep.Locked = True
       .txtOct.Locked = True: .txtNov.Locked = True
       .txtDec.Locked = True: .txtJan.Locked = True
       .txtFeb.Locked = True: .txtmar.Locked = True
       .Show vbModal
       
       If .Tag <> "" Then
            Gettot
       End If
    End With
    Unload frmRent
End Sub

Private Sub XButton13_Click()
    With frmRent
       '.Tag = "Report"
        Dim mFromdate As String
        Dim mToDate As String
        mFromdate = Left(CmbPerd.text, 11)
        mToDate = Right(CmbPerd.text, 11)
        
        Dim mRec As New ADODB.Recordset
        mRec.Open "Select Sum(Case when month(Mondate) = 4 then Allamt15 Else 0 end) as April," _
                  & "  SUM(Case when month(Mondate) = 5 then Allamt15 Else 0 end) as May," _
                  & "  SUM(  Case when month(Mondate) = 6 then Allamt15 Else 0 end) as June," _
                  & "   SUM( Case when month(Mondate) = 7 then Allamt15 Else 0 end) as July," _
                  & "    SUM(Case when month(Mondate) = 8 then Allamt15 Else 0 end) as August," _
                  & "    SUM(Case when month(Mondate) = 9 then Allamt15 Else 0 end) as September," _
                  & "    SUM(Case when month(Mondate) = 10 then Allamt15 Else 0 end) as October," _
                  & "    SUM(Case when month(Mondate) = 11 then Allamt15 Else 0 end) as November, " _
                  & "    SUM(Case when month(Mondate) = 12 then Allamt15 Else 0 end) as December," _
                  & "    SUM(Case when month(Mondate) = 1 then Allamt15 Else 0 end) as January," _
                  & "    SUM(Case when month(Mondate) = 2 then Allamt15 Else 0 end) as February," _
                  & "    SUM(Case when month(Mondate) = 3 then Allamt15 Else 0 end) as March " _
                  & " from Monthly where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'", cnndatabase, adOpenDynamic, adLockReadOnly
        If mRec.EOF <> True Then
            .txtApr.text = Val(mRec!April)
            .TxtMay.text = Val(mRec!May)
            .TxtJun.text = Val(mRec!June)
            .txtJul.text = Val(mRec!July)
            .txtAug.text = Val(mRec!August)
            .TxtSep.text = Val(mRec!September)
            .txtOct.text = Val(mRec!October)
            .txtNov.text = Val(mRec!November)
            .txtDec.text = Val(mRec!December)
            .txtJan.text = Val(mRec!January)
            .txtFeb.text = Val(mRec!February)
            .txtmar.text = Val(mRec!March)
            .txtApr_Change
        End If
        mRec.Close
        
       .Caption = "Basic Salary in Datails"
       .cmdSave.Enabled = False
       .txtApr.Locked = True: .TxtMay.Locked = True
       .TxtJun.Locked = True: .txtJul.Locked = True
       .txtAug.Locked = True: .TxtSep.Locked = True
       .txtOct.Locked = True: .txtNov.Locked = True
       .txtDec.Locked = True: .txtJan.Locked = True
       .txtFeb.Locked = True: .txtmar.Locked = True
       .Show vbModal
       
       If .Tag <> "" Then
            Gettot
       End If
    End With
    Unload frmRent
End Sub

Private Sub XButton14_Click()
    With frmRent
       '.Tag = "Report"
        Dim mFromdate As String
        Dim mToDate As String
        mFromdate = Left(CmbPerd.text, 11)
        mToDate = Right(CmbPerd.text, 11)
        
        Dim mRec As New ADODB.Recordset
        mRec.Open "Select Sum(Case when month(Mondate) = 4 then Allamt13 Else 0 end) as April," _
                  & "  SUM(Case when month(Mondate) = 5 then Allamt13 Else 0 end) as May," _
                  & "  SUM(  Case when month(Mondate) = 6 then Allamt13 Else 0 end) as June," _
                  & "   SUM( Case when month(Mondate) = 7 then Allamt13 Else 0 end) as July," _
                  & "    SUM(Case when month(Mondate) = 8 then Allamt13 Else 0 end) as August," _
                  & "    SUM(Case when month(Mondate) = 9 then Allamt13 Else 0 end) as September," _
                  & "    SUM(Case when month(Mondate) = 10 then Allamt13 Else 0 end) as October," _
                  & "    SUM(Case when month(Mondate) = 11 then Allamt13 Else 0 end) as November, " _
                  & "    SUM(Case when month(Mondate) = 12 then Allamt13 Else 0 end) as December," _
                  & "    SUM(Case when month(Mondate) = 1 then Allamt13 Else 0 end) as January," _
                  & "    SUM(Case when month(Mondate) = 2 then Allamt13 Else 0 end) as February," _
                  & "    SUM(Case when month(Mondate) = 3 then Allamt13 Else 0 end) as March " _
                  & " from Monthly where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'", cnndatabase, adOpenDynamic, adLockReadOnly
        If mRec.EOF <> True Then
            .txtApr.text = Val(mRec!April)
            .TxtMay.text = Val(mRec!May)
            .TxtJun.text = Val(mRec!June)
            .txtJul.text = Val(mRec!July)
            .txtAug.text = Val(mRec!August)
            .TxtSep.text = Val(mRec!September)
            .txtOct.text = Val(mRec!October)
            .txtNov.text = Val(mRec!November)
            .txtDec.text = Val(mRec!December)
            .txtJan.text = Val(mRec!January)
            .txtFeb.text = Val(mRec!February)
            .txtmar.text = Val(mRec!March)
            .txtApr_Change
        End If
        mRec.Close
        
       .Caption = "Basic Salary in Datails"
       .cmdSave.Enabled = False
       .txtApr.Locked = True: .TxtMay.Locked = True
       .TxtJun.Locked = True: .txtJul.Locked = True
       .txtAug.Locked = True: .TxtSep.Locked = True
       .txtOct.Locked = True: .txtNov.Locked = True
       .txtDec.Locked = True: .txtJan.Locked = True
       .txtFeb.Locked = True: .txtmar.Locked = True
       .Show vbModal
       
       If .Tag <> "" Then
            Gettot
       End If
    End With
    Unload frmRent
End Sub

Private Sub XButton2_Click()
    With frmRent
       '.Tag = "Report"
        Dim mFromdate As String
        Dim mToDate As String
        mFromdate = Left(CmbPerd.text, 11)
        mToDate = Right(CmbPerd.text, 11)
        
        Dim mRec As New ADODB.Recordset
        mRec.Open "Select isnull(Sum(Case when month(Mondate) = 4 then AllAmt1 Else 0 end),0) as April," _
                  & "  isnull(SUM(Case when month(Mondate) = 5 then AllAmt1 Else 0 end),0) as May," _
                  & "  Isnull(SUM(  Case when month(Mondate) = 6 then AllAmt1 Else 0 end),0) as June," _
                  & "    Isnull(SUM( Case when month(Mondate) = 7 then AllAmt1 Else 0 end),0) as July," _
                  & "     Isnull(SUM(Case when month(Mondate) = 8 then AllAmt1 Else 0 end),0) as August," _
                  & "     Isnull(SUM(Case when month(Mondate) = 9 then AllAmt1 Else 0 end),0) as September," _
                  & "     Isnull(SUM(Case when month(Mondate) = 10 then AllAmt1 Else 0 end),0) as October," _
                  & "     Isnull(SUM(Case when month(Mondate) = 11 then AllAmt1 Else 0 end),0) as November, " _
                  & "     Isnull(SUM(Case when month(Mondate) = 12 then AllAmt1 Else 0 end),0) as December," _
                  & "     Isnull(SUM(Case when month(Mondate) = 1 then AllAmt1 Else 0 end),0) as January," _
                  & "     Isnull(SUM(Case when month(Mondate) = 2 then AllAmt1 Else 0 end),0) as February," _
                  & "     Isnull(SUM(Case when month(Mondate) = 3 then AllAmt1 Else 0 end),0) as March " _
                  & " from Monthly where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'", cnndatabase, adOpenDynamic, adLockReadOnly
        If mRec.EOF <> True Then
            .txtApr.text = IIf(IsNull(mRec!April) = True, 0, Val(mRec!April))
            .TxtMay.text = Val(mRec!May)
            .TxtJun.text = Val(mRec!June)
            .txtJul.text = Val(mRec!July)
            .txtAug.text = Val(mRec!August)
            .TxtSep.text = Val(mRec!September)
            .txtOct.text = Val(mRec!October)
            .txtNov.text = Val(mRec!November)
            .txtDec.text = Val(mRec!December)
            .txtJan.text = Val(mRec!January)
            .txtFeb.text = Val(mRec!February)
            .txtmar.text = Val(mRec!March)
            .txtApr_Change
        End If
        mRec.Close
        
       .Caption = "Basic Salary in Datails"
       .cmdSave.Enabled = False
       .txtApr.Locked = True: .TxtMay.Locked = True
       .TxtJun.Locked = True: .txtJul.Locked = True
       .txtAug.Locked = True: .TxtSep.Locked = True
       .txtOct.Locked = True: .txtNov.Locked = True
       .txtDec.Locked = True: .txtJan.Locked = True
       .txtFeb.Locked = True: .txtmar.Locked = True
       .Show vbModal
       
       If .Tag <> "" Then
            Gettot
       End If
    End With
    Unload frmRent
End Sub

Private Sub XButton3_Click()
     If CmbBranch.text = "" Then
        MsgBox "Branch not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbParty.text = "" Then
        MsgBox "Employee not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbPerd.text = "" Then
        MsgBox "Period not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     
     Dim mAc As String
     mAc = CmbPerd.text
    
    If FindValue("Select Empid from Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Quatter Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Challan Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From HouseRentEmp Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
    End If
        Dim mRs As New ADODB.Recordset
        OpenRsAdd mRs, "Form16main", ""
        With mRs
            .AddNew
            NullValueChange mRs
                    !AssYEAR = CStr(Val(Year(mFromdate) + 1)) + "-" + CStr(Val(Year(mToDate) + 1))
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !AccPerd = mAc
                    !CertNo = txtCertificateNo.text
                    !LastUpdatedon = Format(Now, "DD-MM-YYYY HH:MM:SS")
                    !EmpAddress = txtAddressEmployee.text
                    !compAddress = txtAddressEmployer.text
                    !CompPanno = txtPanDeducter.text
                    !CompTanNo = txtTANNO.text
                    !EmpPanno = txtPanEmployee.text
                    !EmpRefNo = txtEmpid.text
                    !GrossSalary = Val(txtGSalary.text)
                    !Rent = Val(txtHrent.text)
                    !BASIC50 = Val(TxtBasic50.text)
                    !HRA = Val(txtHRA.text)
                    !COnv = Val(txtConv.text)
                    !BAmt1 = Val(txt1bAmt.text)
                    !CAmt1 = Val(txt1cAmt.text)
                    !Total1 = Val(TxtTotal1.text)
                    !Heading21 = txtH1Sec10.text
                    !Amt21 = Val(txtAmt1Sec10.text)
                    !Heading22 = txtH2Sec10.text
                    !Amt22 = Val(txtAmt2Sec10.text)
                    !Heading23 = txtH3Sec10.text
                    !Amt23 = Val(txtAmt3Sec10.text)
                    !Sec10Total = Val(txtSec10Tot.text)
                    !Sec10Amt = Val(txtSec10Amt.text)
                    !BalanceAmt = Val(txtBalanceAmt.text)
                    !EntAllow = Val(TxtEntAllow.text)
                    !TaxonEmployment = Val(txtTaxonEmployment.text)
                    !Total4ab = Val(txtTotal4ab.text)
                    !Txt6 = Val(Txt6.text)
                    !Inc = Val(txtIncentive.text)
                    !Heading71 = TxtHead71.text
                    !Amt71 = Val(txt7Amt1.text)
                    !Heading72 = TxtHead72.text
                    !Amt72 = Val(txt7Amt2.text)
                    !Heading73 = TxtHead73.text
                    !Amt73 = Val(txt7Amt3.text)
                    !Heading74 = TxtHead74.text
                    !Amt74 = Val(txt7Amt5.text)
                    !Heading75 = TxtHead75.text
                    !Amt75 = Val(txt7Amt5.text)
                    !Plus71 = IIf(OptMinus71.Value = True, "-", "+")
                    !Plus72 = IIf(OptMinus72.Value = True, "-", "+")
                    !Plus73 = IIf(OptMinus73.Value = True, "-", "+")
                    !Plus74 = IIf(OptMinus74.Value = True, "-", "+")
                    !Plus75 = IIf(OptMinus75.Value = True, "-", "+")
                    !DOB = txtDOB.text
                    !SC = IIf(OptSenior.Value = True, "Yes", "No")
                    !Total7 = Val(Txt7Total.text)
                    !txt7 = Val(txt7.text)
                    !txt8GrossIncome = Val(Txt8.text)
                    'Heading of deduction
                    
                    If GridVI.TextMatrix(1, 1) <> "" Then !Ded1 = GridVI.TextMatrix(1, 1)
                    If GridVI.TextMatrix(2, 1) <> "" Then !Ded2 = GridVI.TextMatrix(2, 1)
                    If GridVI.TextMatrix(3, 1) <> "" Then !Ded3 = GridVI.TextMatrix(3, 1)
                    If GridVI.TextMatrix(4, 1) <> "" Then !Ded4 = GridVI.TextMatrix(4, 1)
                    If GridVI.TextMatrix(5, 1) <> "" Then !Ded5 = GridVI.TextMatrix(5, 1)
                    If GridVI.TextMatrix(6, 1) <> "" Then !Ded6 = GridVI.TextMatrix(6, 1)
                    If GridVI.TextMatrix(7, 1) <> "" Then !Ded7 = GridVI.TextMatrix(7, 1)
                    If GridVI.TextMatrix(8, 1) <> "" Then !Ded8 = GridVI.TextMatrix(8, 1)
                    If GridVI.TextMatrix(9, 1) <> "" Then !Ded9 = GridVI.TextMatrix(9, 1)
                    If GridVI.TextMatrix(10, 1) <> "" Then !Ded10 = GridVI.TextMatrix(10, 1)
                    
                    If Val(GridVI.TextMatrix(1, 2)) <> 0 Then !DedGAmt1 = Val(GridVI.TextMatrix(1, 2))
                    If Val(GridVI.TextMatrix(2, 2)) <> 0 Then !DedGAmt2 = Val(GridVI.TextMatrix(2, 2))
                    If Val(GridVI.TextMatrix(3, 2)) <> 0 Then !DedGAmt3 = Val(GridVI.TextMatrix(3, 2))
                    If Val(GridVI.TextMatrix(4, 2)) <> 0 Then !DedGAmt4 = Val(GridVI.TextMatrix(4, 2))
                    If Val(GridVI.TextMatrix(5, 2)) <> 0 Then !DedGAmt5 = Val(GridVI.TextMatrix(5, 2))
                    If Val(GridVI.TextMatrix(6, 2)) <> 0 Then !DedGAmt6 = Val(GridVI.TextMatrix(6, 2))
                    If Val(GridVI.TextMatrix(7, 2)) <> 0 Then !DedGAmt7 = Val(GridVI.TextMatrix(7, 2))
                    If Val(GridVI.TextMatrix(8, 2)) <> 0 Then !DedGAmt8 = Val(GridVI.TextMatrix(8, 2))
                    If Val(GridVI.TextMatrix(9, 2)) <> 0 Then !DedGAmt9 = Val(GridVI.TextMatrix(9, 2))
                    If Val(GridVI.TextMatrix(10, 2)) <> 0 Then !DedGAmt10 = Val(GridVI.TextMatrix(10, 2))
                    
                    If Val(GridVI.TextMatrix(1, 3)) <> 0 Then !DedAmt1 = Val(GridVI.TextMatrix(1, 3))
                    If Val(GridVI.TextMatrix(2, 3)) <> 0 Then !DedAmt2 = Val(GridVI.TextMatrix(2, 3))
                    If Val(GridVI.TextMatrix(3, 3)) <> 0 Then !DedAmt3 = Val(GridVI.TextMatrix(3, 3))
                    If Val(GridVI.TextMatrix(4, 3)) <> 0 Then !DedAmt4 = Val(GridVI.TextMatrix(4, 3))
                    If Val(GridVI.TextMatrix(5, 3)) <> 0 Then !DedAmt5 = Val(GridVI.TextMatrix(5, 3))
                    If Val(GridVI.TextMatrix(6, 3)) <> 0 Then !DedAmt6 = Val(GridVI.TextMatrix(6, 3))
                    If Val(GridVI.TextMatrix(7, 3)) <> 0 Then !DedAmt7 = Val(GridVI.TextMatrix(7, 3))
                    If Val(GridVI.TextMatrix(8, 3)) <> 0 Then !DedAmt8 = Val(GridVI.TextMatrix(8, 3))
                    If Val(GridVI.TextMatrix(9, 3)) <> 0 Then !DedAmt9 = Val(GridVI.TextMatrix(9, 3))
                    If Val(GridVI.TextMatrix(10, 3)) <> 0 Then !DedAmt10 = Val(GridVI.TextMatrix(10, 3))
                    
                    !txt9b = Val(txt9b.text)
                    !txt9c = Val(txt9c.text)
                    !totalDed1 = Val(txtDedTot1.text)
                    
                    If Val(GridB.TextMatrix(1, 1)) <> 0 Then !GAmtB1 = Val(GridB.TextMatrix(1, 1))
                    If Val(GridB.TextMatrix(2, 1)) <> 0 Then !GAmtB2 = Val(GridB.TextMatrix(2, 1))
                    If Val(GridB.TextMatrix(3, 1)) <> 0 Then !GAmtB3 = Val(GridB.TextMatrix(3, 1))
                    If Val(GridB.TextMatrix(4, 1)) <> 0 Then !GAmtB4 = Val(GridB.TextMatrix(4, 1))
                    If Val(GridB.TextMatrix(5, 1)) <> 0 Then !GAmtB5 = Val(GridB.TextMatrix(5, 1))
                    
                    If Val(GridB.TextMatrix(1, 2)) <> 0 Then !QAmtB1 = Val(GridB.TextMatrix(1, 2))
                    If Val(GridB.TextMatrix(2, 2)) <> 0 Then !QAmtB2 = Val(GridB.TextMatrix(2, 2))
                    If Val(GridB.TextMatrix(3, 2)) <> 0 Then !QAmtB3 = Val(GridB.TextMatrix(3, 2))
                    If Val(GridB.TextMatrix(4, 2)) <> 0 Then !QAmtB4 = Val(GridB.TextMatrix(4, 2))
                    If Val(GridB.TextMatrix(5, 2)) <> 0 Then !QAmtB5 = Val(GridB.TextMatrix(5, 2))
                    
                    If Val(GridB.TextMatrix(1, 3)) <> 0 Then !DAmtB1 = Val(GridB.TextMatrix(1, 3))
                    If Val(GridB.TextMatrix(2, 3)) <> 0 Then !DAmtB2 = Val(GridB.TextMatrix(2, 3))
                    If Val(GridB.TextMatrix(3, 3)) <> 0 Then !DAmtB3 = Val(GridB.TextMatrix(3, 3))
                    If Val(GridB.TextMatrix(4, 3)) <> 0 Then !DAmtB4 = Val(GridB.TextMatrix(4, 3))
                    If Val(GridB.TextMatrix(5, 3)) <> 0 Then !DAmtB5 = Val(GridB.TextMatrix(5, 3))
                   
                    !TotalDed2 = Val(TxtDedTot2.text)
                    !TotalDeduction = Val(TxtDeductionTotal.text)
                    !TOtalIncome = Val(txtTotalINcome.text)
                    !taxonIncome = Val(taxonIncomeActual.text)
                    '!taxonIncomeCAL = Val(taxonIncome.Text)
                    
                    !Surcharge = Val(txtSurcharge.text)
                    !EduCess = Val(txtEduCess)
                    !TaxPayable15 = Val(TaxPayable15.text)
                    !txt16 = Val(txt16.text)
                    !Taxpayable17 = Val(Taxpayable17.text)
                    !txt18 = Val(txt18.text)
                    !TaxPayable19 = Val(TxtTotal.text)
                    !NameofRes = txtNameRes.text
                    !FatherName = txtFatherName.text
                    !DesignationRes = txtDesRes.text
                    !Amt = Val(txtAmt.text)
                    !txt20 = Val(txt20.text)
                    !txthead20 = txthead20.text
                    !Medical = Val(txtMedical.text)
                    !SpAllow = Val(txtSpAllow.text)
                    !Bonus = Val(txtBonus.text)
                    !PFCOMP = Val(txtPFComp.text)
                    !LessConv = Val(txtCOnvLess.text)
                    !LESSHRA = Val(txtHP.text)
                    !Nos = Val(txtNos.text)
                    !PAYAMT = Val(txtAmtPay.text)
                    
            .Update
            .Close
        End With
        
        Dim i As Integer
        
        For i = 1 To 4
        OpenRsAdd mRs, "Form16Quatter", ""
            With mRs
                .AddNew
                NullValueChange mRs
                    '!Name = CmbParty.Text
                    !Sno = i
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !CertNo = txtCertificateNo.text
                    !EmpName = CmbParty.text
                    !AccPerd = mAc
                    !RECNO = GridQuatter.TextMatrix(i, 1)
                    !AmtPaid = Val(GridQuatter.TextMatrix(i, 2))
                    !AmtDeducted = Val(GridQuatter.TextMatrix(i, 3))
                    !AmtDeposited = Val(GridQuatter.TextMatrix(i, 4))
                .Update
                .Close
            End With
        Next
        
        For i = 1 To GridChallan.Rows - 1
            If GridChallan.TextMatrix(i, 2) <> "" Then
                OpenRsAdd mRs, "Form16Challan", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                        !Sno = GridChallan.TextMatrix(i, 0)
                        !Branch = CmbBranch.text
                        !EmpID = Right(CmbParty.text, 6)
                        !CertNo = txtCertificateNo.text
                        !EmpName = CmbParty.text
                        !AccPerd = mAc
                        !Srno = GridChallan.TextMatrix(i, 0)
                        !taxDeposited = GridChallan.TextMatrix(i, 1)
                        !BSRCode = GridChallan.TextMatrix(i, 2)
                        !DateoftaxDeposited = GridChallan.TextMatrix(i, 3)
                        !Chlnno = GridChallan.TextMatrix(i, 4)
                        !Status = GridChallan.TextMatrix(i, 5)
                    .Update
                    .Close
                End With
            End If
        Next
    
    
    If FindValue("Select isnull(Empid,'') from " + mTempHouseRentEmp + " Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From HouseRentEmp      Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'"
        cnndatabase.Execute " Insert Into HouseRentEmp Select * from " + mTempHouseRentEmp + ""
    End If
    
    cnndatabase.Execute "Delete from " + mTempHouseRentEmp + ""
CmdGenerate_Click
End Sub

Private Sub XButton4_Click()
     If CmbBranch.text = "" Then
        MsgBox "Branch not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbParty.text = "" Then
        MsgBox "Employee not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbPerd.text = "" Then
        MsgBox "Period not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     
     Dim mAc As String
     mAc = CmbPerd.text
    
    If FindValue("Select Empid from Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Quatter Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Challan Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From HouseRentEmp Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
    End If
        Dim mRs As New ADODB.Recordset
        OpenRsAdd mRs, "Form16main", ""
        With mRs
            .AddNew
            NullValueChange mRs
                    !AssYEAR = CStr(Val(Year(mFromdate) + 1)) + "-" + CStr(Val(Year(mToDate) + 1))
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !AccPerd = mAc
                    !CertNo = txtCertificateNo.text
                    !LastUpdatedon = Format(Now, "DD-MM-YYYY HH:MM:SS")
                    !EmpAddress = txtAddressEmployee.text
                    !compAddress = txtAddressEmployer.text
                    !CompPanno = txtPanDeducter.text
                    !CompTanNo = txtTANNO.text
                    !EmpPanno = txtPanEmployee.text
                    !EmpRefNo = txtEmpid.text
                    !GrossSalary = Val(txtGSalary.text)
                    !Rent = Val(txtHrent.text)
                    !BASIC50 = Val(TxtBasic50.text)
                    !HRA = Val(txtHRA.text)
                    !COnv = Val(txtConv.text)
                    !BAmt1 = Val(txt1bAmt.text)
                    !CAmt1 = Val(txt1cAmt.text)
                    !Total1 = Val(TxtTotal1.text)
                    !Heading21 = txtH1Sec10.text
                    !Amt21 = Val(txtAmt1Sec10.text)
                    !Heading22 = txtH2Sec10.text
                    !Amt22 = Val(txtAmt2Sec10.text)
                    !Heading23 = txtH3Sec10.text
                    !Amt23 = Val(txtAmt3Sec10.text)
                    !Sec10Total = Val(txtSec10Tot.text)
                    !Sec10Amt = Val(txtSec10Amt.text)
                    !BalanceAmt = Val(txtBalanceAmt.text)
                    !EntAllow = Val(TxtEntAllow.text)
                    !TaxonEmployment = Val(txtTaxonEmployment.text)
                    !Total4ab = Val(txtTotal4ab.text)
                    !Txt6 = Val(Txt6.text)
                    !Inc = Val(txtIncentive.text)
                    !Heading71 = TxtHead71.text
                    !Amt71 = Val(txt7Amt1.text)
                    !Heading72 = TxtHead72.text
                    !Amt72 = Val(txt7Amt2.text)
                    !Heading73 = TxtHead73.text
                    !Amt73 = Val(txt7Amt3.text)
                    !Heading74 = TxtHead74.text
                    !Amt74 = Val(txt7Amt5.text)
                    !Heading75 = TxtHead75.text
                    !Amt75 = Val(txt7Amt5.text)
                    !Plus71 = IIf(OptMinus71.Value = True, "-", "+")
                    !Plus72 = IIf(OptMinus72.Value = True, "-", "+")
                    !Plus73 = IIf(OptMinus73.Value = True, "-", "+")
                    !Plus74 = IIf(OptMinus74.Value = True, "-", "+")
                    !Plus75 = IIf(OptMinus75.Value = True, "-", "+")
                    !DOB = txtDOB.text
                    !SC = IIf(OptSenior.Value = True, "Yes", "No")
                    !Total7 = Val(Txt7Total.text)
                    !txt7 = Val(txt7.text)
                    !txt8GrossIncome = Val(Txt8.text)
                    'Heading of deduction
                    
                    If GridVI.TextMatrix(1, 1) <> "" Then !Ded1 = GridVI.TextMatrix(1, 1)
                    If GridVI.TextMatrix(2, 1) <> "" Then !Ded2 = GridVI.TextMatrix(2, 1)
                    If GridVI.TextMatrix(3, 1) <> "" Then !Ded3 = GridVI.TextMatrix(3, 1)
                    If GridVI.TextMatrix(4, 1) <> "" Then !Ded4 = GridVI.TextMatrix(4, 1)
                    If GridVI.TextMatrix(5, 1) <> "" Then !Ded5 = GridVI.TextMatrix(5, 1)
                    If GridVI.TextMatrix(6, 1) <> "" Then !Ded6 = GridVI.TextMatrix(6, 1)
                    If GridVI.TextMatrix(7, 1) <> "" Then !Ded7 = GridVI.TextMatrix(7, 1)
                    If GridVI.TextMatrix(8, 1) <> "" Then !Ded8 = GridVI.TextMatrix(8, 1)
                    If GridVI.TextMatrix(9, 1) <> "" Then !Ded9 = GridVI.TextMatrix(9, 1)
                    If GridVI.TextMatrix(10, 1) <> "" Then !Ded10 = GridVI.TextMatrix(10, 1)
                    
                    If Val(GridVI.TextMatrix(1, 2)) <> 0 Then !DedGAmt1 = Val(GridVI.TextMatrix(1, 2))
                    If Val(GridVI.TextMatrix(2, 2)) <> 0 Then !DedGAmt2 = Val(GridVI.TextMatrix(2, 2))
                    If Val(GridVI.TextMatrix(3, 2)) <> 0 Then !DedGAmt3 = Val(GridVI.TextMatrix(3, 2))
                    If Val(GridVI.TextMatrix(4, 2)) <> 0 Then !DedGAmt4 = Val(GridVI.TextMatrix(4, 2))
                    If Val(GridVI.TextMatrix(5, 2)) <> 0 Then !DedGAmt5 = Val(GridVI.TextMatrix(5, 2))
                    If Val(GridVI.TextMatrix(6, 2)) <> 0 Then !DedGAmt6 = Val(GridVI.TextMatrix(6, 2))
                    If Val(GridVI.TextMatrix(7, 2)) <> 0 Then !DedGAmt7 = Val(GridVI.TextMatrix(7, 2))
                    If Val(GridVI.TextMatrix(8, 2)) <> 0 Then !DedGAmt8 = Val(GridVI.TextMatrix(8, 2))
                    If Val(GridVI.TextMatrix(9, 2)) <> 0 Then !DedGAmt9 = Val(GridVI.TextMatrix(9, 2))
                    If Val(GridVI.TextMatrix(10, 2)) <> 0 Then !DedGAmt10 = Val(GridVI.TextMatrix(10, 2))
                    
                    If Val(GridVI.TextMatrix(1, 3)) <> 0 Then !DedAmt1 = Val(GridVI.TextMatrix(1, 3))
                    If Val(GridVI.TextMatrix(2, 3)) <> 0 Then !DedAmt2 = Val(GridVI.TextMatrix(2, 3))
                    If Val(GridVI.TextMatrix(3, 3)) <> 0 Then !DedAmt3 = Val(GridVI.TextMatrix(3, 3))
                    If Val(GridVI.TextMatrix(4, 3)) <> 0 Then !DedAmt4 = Val(GridVI.TextMatrix(4, 3))
                    If Val(GridVI.TextMatrix(5, 3)) <> 0 Then !DedAmt5 = Val(GridVI.TextMatrix(5, 3))
                    If Val(GridVI.TextMatrix(6, 3)) <> 0 Then !DedAmt6 = Val(GridVI.TextMatrix(6, 3))
                    If Val(GridVI.TextMatrix(7, 3)) <> 0 Then !DedAmt7 = Val(GridVI.TextMatrix(7, 3))
                    If Val(GridVI.TextMatrix(8, 3)) <> 0 Then !DedAmt8 = Val(GridVI.TextMatrix(8, 3))
                    If Val(GridVI.TextMatrix(9, 3)) <> 0 Then !DedAmt9 = Val(GridVI.TextMatrix(9, 3))
                    If Val(GridVI.TextMatrix(10, 3)) <> 0 Then !DedAmt10 = Val(GridVI.TextMatrix(10, 3))
                    
                    !txt9b = Val(txt9b.text)
                    !txt9c = Val(txt9c.text)
                    !totalDed1 = Val(txtDedTot1.text)
                    
                    If Val(GridB.TextMatrix(1, 1)) <> 0 Then !GAmtB1 = Val(GridB.TextMatrix(1, 1))
                    If Val(GridB.TextMatrix(2, 1)) <> 0 Then !GAmtB2 = Val(GridB.TextMatrix(2, 1))
                    If Val(GridB.TextMatrix(3, 1)) <> 0 Then !GAmtB3 = Val(GridB.TextMatrix(3, 1))
                    If Val(GridB.TextMatrix(4, 1)) <> 0 Then !GAmtB4 = Val(GridB.TextMatrix(4, 1))
                    If Val(GridB.TextMatrix(5, 1)) <> 0 Then !GAmtB5 = Val(GridB.TextMatrix(5, 1))
                    
                    If Val(GridB.TextMatrix(1, 2)) <> 0 Then !QAmtB1 = Val(GridB.TextMatrix(1, 2))
                    If Val(GridB.TextMatrix(2, 2)) <> 0 Then !QAmtB2 = Val(GridB.TextMatrix(2, 2))
                    If Val(GridB.TextMatrix(3, 2)) <> 0 Then !QAmtB3 = Val(GridB.TextMatrix(3, 2))
                    If Val(GridB.TextMatrix(4, 2)) <> 0 Then !QAmtB4 = Val(GridB.TextMatrix(4, 2))
                    If Val(GridB.TextMatrix(5, 2)) <> 0 Then !QAmtB5 = Val(GridB.TextMatrix(5, 2))
                    
                    If Val(GridB.TextMatrix(1, 3)) <> 0 Then !DAmtB1 = Val(GridB.TextMatrix(1, 3))
                    If Val(GridB.TextMatrix(2, 3)) <> 0 Then !DAmtB2 = Val(GridB.TextMatrix(2, 3))
                    If Val(GridB.TextMatrix(3, 3)) <> 0 Then !DAmtB3 = Val(GridB.TextMatrix(3, 3))
                    If Val(GridB.TextMatrix(4, 3)) <> 0 Then !DAmtB4 = Val(GridB.TextMatrix(4, 3))
                    If Val(GridB.TextMatrix(5, 3)) <> 0 Then !DAmtB5 = Val(GridB.TextMatrix(5, 3))
                   
                    !TotalDed2 = Val(TxtDedTot2.text)
                    !TotalDeduction = Val(TxtDeductionTotal.text)
                    !TOtalIncome = Val(txtTotalINcome.text)
                    !taxonIncome = Val(taxonIncomeActual.text)
                    '!taxonIncomeCAL = Val(taxonIncome.Text)
                    
                    !Surcharge = Val(txtSurcharge.text)
                    !EduCess = Val(txtEduCess)
                    !TaxPayable15 = Val(TaxPayable15.text)
                    !txt16 = Val(txt16.text)
                    !Taxpayable17 = Val(Taxpayable17.text)
                    !txt18 = Val(txt18.text)
                    !TaxPayable19 = Val(TxtTotal.text)
                    !NameofRes = txtNameRes.text
                    !FatherName = txtFatherName.text
                    !DesignationRes = txtDesRes.text
                    !Amt = Val(txtAmt.text)
                    !txt20 = Val(txt20.text)
                    !txthead20 = txthead20.text
                    !Medical = Val(txtMedical.text)
                    !SpAllow = Val(txtSpAllow.text)
                    !Bonus = Val(txtBonus.text)
                    !PFCOMP = Val(txtPFComp.text)
                    !LessConv = Val(txtCOnvLess.text)
                    !LESSHRA = Val(txtHP.text)
                    !Nos = Val(txtNos.text)
                    !PAYAMT = Val(txtAmtPay.text)
                    
            .Update
            .Close
        End With
        
        Dim i As Integer
        
        For i = 1 To 4
        OpenRsAdd mRs, "Form16Quatter", ""
            With mRs
                .AddNew
                NullValueChange mRs
                    '!Name = CmbParty.Text
                    !Sno = i
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !CertNo = txtCertificateNo.text
                    !EmpName = CmbParty.text
                    !AccPerd = mAc
                    !RECNO = GridQuatter.TextMatrix(i, 1)
                    !AmtPaid = Val(GridQuatter.TextMatrix(i, 2))
                    !AmtDeducted = Val(GridQuatter.TextMatrix(i, 3))
                    !AmtDeposited = Val(GridQuatter.TextMatrix(i, 4))
                .Update
                .Close
            End With
        Next
        
        For i = 1 To GridChallan.Rows - 1
            If GridChallan.TextMatrix(i, 2) <> "" Then
                OpenRsAdd mRs, "Form16Challan", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                        !Sno = GridChallan.TextMatrix(i, 0)
                        !Branch = CmbBranch.text
                        !EmpID = Right(CmbParty.text, 6)
                        !CertNo = txtCertificateNo.text
                        !EmpName = CmbParty.text
                        !AccPerd = mAc
                        !Srno = GridChallan.TextMatrix(i, 0)
                        !taxDeposited = GridChallan.TextMatrix(i, 1)
                        !BSRCode = GridChallan.TextMatrix(i, 2)
                        !DateoftaxDeposited = GridChallan.TextMatrix(i, 3)
                        !Chlnno = GridChallan.TextMatrix(i, 4)
                        !Status = GridChallan.TextMatrix(i, 5)
                    .Update
                    .Close
                End With
            End If
        Next
    
    
    If FindValue("Select isnull(Empid,'') from " + mTempHouseRentEmp + " Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From HouseRentEmp      Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'"
        cnndatabase.Execute " Insert Into HouseRentEmp Select * from " + mTempHouseRentEmp + ""
    End If
    
    cnndatabase.Execute "Delete from " + mTempHouseRentEmp + ""
    CmdGenerate_Click
End Sub

Private Sub XButton5_Click()
    If CmbBranch.text = "" Then
        MsgBox "Branch not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbParty.text = "" Then
        MsgBox "Employee not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbPerd.text = "" Then
        MsgBox "Period not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     
     Dim mAc As String
     mAc = CmbPerd.text
    
    If FindValue("Select Empid from Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Quatter Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Challan Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From HouseRentEmp Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
    End If
        Dim mRs As New ADODB.Recordset
        OpenRsAdd mRs, "Form16main", ""
        With mRs
            .AddNew
            NullValueChange mRs
                    !AssYEAR = CStr(Val(Year(mFromdate) + 1)) + "-" + CStr(Val(Year(mToDate) + 1))
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !AccPerd = mAc
                    !CertNo = txtCertificateNo.text
                    !LastUpdatedon = Format(Now, "DD-MM-YYYY HH:MM:SS")
                    !EmpAddress = txtAddressEmployee.text
                    !compAddress = txtAddressEmployer.text
                    !CompPanno = txtPanDeducter.text
                    !CompTanNo = txtTANNO.text
                    !EmpPanno = txtPanEmployee.text
                    !EmpRefNo = txtEmpid.text
                    !GrossSalary = Val(txtGSalary.text)
                    !Rent = Val(txtHrent.text)
                    !BASIC50 = Val(TxtBasic50.text)
                    !HRA = Val(txtHRA.text)
                    !COnv = Val(txtConv.text)
                    !BAmt1 = Val(txt1bAmt.text)
                    !CAmt1 = Val(txt1cAmt.text)
                    !Total1 = Val(TxtTotal1.text)
                    !Heading21 = txtH1Sec10.text
                    !Amt21 = Val(txtAmt1Sec10.text)
                    !Heading22 = txtH2Sec10.text
                    !Amt22 = Val(txtAmt2Sec10.text)
                    !Heading23 = txtH3Sec10.text
                    !Amt23 = Val(txtAmt3Sec10.text)
                    !Sec10Total = Val(txtSec10Tot.text)
                    !Sec10Amt = Val(txtSec10Amt.text)
                    !BalanceAmt = Val(txtBalanceAmt.text)
                    !EntAllow = Val(TxtEntAllow.text)
                    !TaxonEmployment = Val(txtTaxonEmployment.text)
                    !Total4ab = Val(txtTotal4ab.text)
                    !Txt6 = Val(Txt6.text)
                    !Inc = Val(txtIncentive.text)
                    !Heading71 = TxtHead71.text
                    !Amt71 = Val(txt7Amt1.text)
                    !Heading72 = TxtHead72.text
                    !Amt72 = Val(txt7Amt2.text)
                    !Heading73 = TxtHead73.text
                    !Amt73 = Val(txt7Amt3.text)
                    !Heading74 = TxtHead74.text
                    !Amt74 = Val(txt7Amt5.text)
                    !Heading75 = TxtHead75.text
                    !Amt75 = Val(txt7Amt5.text)
                    !Plus71 = IIf(OptMinus71.Value = True, "-", "+")
                    !Plus72 = IIf(OptMinus72.Value = True, "-", "+")
                    !Plus73 = IIf(OptMinus73.Value = True, "-", "+")
                    !Plus74 = IIf(OptMinus74.Value = True, "-", "+")
                    !Plus75 = IIf(OptMinus75.Value = True, "-", "+")
                    !DOB = txtDOB.text
                    !SC = IIf(OptSenior.Value = True, "Yes", "No")
                    !Total7 = Val(Txt7Total.text)
                    !txt7 = Val(txt7.text)
                    !txt8GrossIncome = Val(Txt8.text)
                    'Heading of deduction
                    
                    If GridVI.TextMatrix(1, 1) <> "" Then !Ded1 = GridVI.TextMatrix(1, 1)
                    If GridVI.TextMatrix(2, 1) <> "" Then !Ded2 = GridVI.TextMatrix(2, 1)
                    If GridVI.TextMatrix(3, 1) <> "" Then !Ded3 = GridVI.TextMatrix(3, 1)
                    If GridVI.TextMatrix(4, 1) <> "" Then !Ded4 = GridVI.TextMatrix(4, 1)
                    If GridVI.TextMatrix(5, 1) <> "" Then !Ded5 = GridVI.TextMatrix(5, 1)
                    If GridVI.TextMatrix(6, 1) <> "" Then !Ded6 = GridVI.TextMatrix(6, 1)
                    If GridVI.TextMatrix(7, 1) <> "" Then !Ded7 = GridVI.TextMatrix(7, 1)
                    If GridVI.TextMatrix(8, 1) <> "" Then !Ded8 = GridVI.TextMatrix(8, 1)
                    If GridVI.TextMatrix(9, 1) <> "" Then !Ded9 = GridVI.TextMatrix(9, 1)
                    If GridVI.TextMatrix(10, 1) <> "" Then !Ded10 = GridVI.TextMatrix(10, 1)
                    
                    If Val(GridVI.TextMatrix(1, 2)) <> 0 Then !DedGAmt1 = Val(GridVI.TextMatrix(1, 2))
                    If Val(GridVI.TextMatrix(2, 2)) <> 0 Then !DedGAmt2 = Val(GridVI.TextMatrix(2, 2))
                    If Val(GridVI.TextMatrix(3, 2)) <> 0 Then !DedGAmt3 = Val(GridVI.TextMatrix(3, 2))
                    If Val(GridVI.TextMatrix(4, 2)) <> 0 Then !DedGAmt4 = Val(GridVI.TextMatrix(4, 2))
                    If Val(GridVI.TextMatrix(5, 2)) <> 0 Then !DedGAmt5 = Val(GridVI.TextMatrix(5, 2))
                    If Val(GridVI.TextMatrix(6, 2)) <> 0 Then !DedGAmt6 = Val(GridVI.TextMatrix(6, 2))
                    If Val(GridVI.TextMatrix(7, 2)) <> 0 Then !DedGAmt7 = Val(GridVI.TextMatrix(7, 2))
                    If Val(GridVI.TextMatrix(8, 2)) <> 0 Then !DedGAmt8 = Val(GridVI.TextMatrix(8, 2))
                    If Val(GridVI.TextMatrix(9, 2)) <> 0 Then !DedGAmt9 = Val(GridVI.TextMatrix(9, 2))
                    If Val(GridVI.TextMatrix(10, 2)) <> 0 Then !DedGAmt10 = Val(GridVI.TextMatrix(10, 2))
                    
                    If Val(GridVI.TextMatrix(1, 3)) <> 0 Then !DedAmt1 = Val(GridVI.TextMatrix(1, 3))
                    If Val(GridVI.TextMatrix(2, 3)) <> 0 Then !DedAmt2 = Val(GridVI.TextMatrix(2, 3))
                    If Val(GridVI.TextMatrix(3, 3)) <> 0 Then !DedAmt3 = Val(GridVI.TextMatrix(3, 3))
                    If Val(GridVI.TextMatrix(4, 3)) <> 0 Then !DedAmt4 = Val(GridVI.TextMatrix(4, 3))
                    If Val(GridVI.TextMatrix(5, 3)) <> 0 Then !DedAmt5 = Val(GridVI.TextMatrix(5, 3))
                    If Val(GridVI.TextMatrix(6, 3)) <> 0 Then !DedAmt6 = Val(GridVI.TextMatrix(6, 3))
                    If Val(GridVI.TextMatrix(7, 3)) <> 0 Then !DedAmt7 = Val(GridVI.TextMatrix(7, 3))
                    If Val(GridVI.TextMatrix(8, 3)) <> 0 Then !DedAmt8 = Val(GridVI.TextMatrix(8, 3))
                    If Val(GridVI.TextMatrix(9, 3)) <> 0 Then !DedAmt9 = Val(GridVI.TextMatrix(9, 3))
                    If Val(GridVI.TextMatrix(10, 3)) <> 0 Then !DedAmt10 = Val(GridVI.TextMatrix(10, 3))
                    
                    !txt9b = Val(txt9b.text)
                    !txt9c = Val(txt9c.text)
                    !totalDed1 = Val(txtDedTot1.text)
                    
                    If Val(GridB.TextMatrix(1, 1)) <> 0 Then !GAmtB1 = Val(GridB.TextMatrix(1, 1))
                    If Val(GridB.TextMatrix(2, 1)) <> 0 Then !GAmtB2 = Val(GridB.TextMatrix(2, 1))
                    If Val(GridB.TextMatrix(3, 1)) <> 0 Then !GAmtB3 = Val(GridB.TextMatrix(3, 1))
                    If Val(GridB.TextMatrix(4, 1)) <> 0 Then !GAmtB4 = Val(GridB.TextMatrix(4, 1))
                    If Val(GridB.TextMatrix(5, 1)) <> 0 Then !GAmtB5 = Val(GridB.TextMatrix(5, 1))
                    
                    If Val(GridB.TextMatrix(1, 2)) <> 0 Then !QAmtB1 = Val(GridB.TextMatrix(1, 2))
                    If Val(GridB.TextMatrix(2, 2)) <> 0 Then !QAmtB2 = Val(GridB.TextMatrix(2, 2))
                    If Val(GridB.TextMatrix(3, 2)) <> 0 Then !QAmtB3 = Val(GridB.TextMatrix(3, 2))
                    If Val(GridB.TextMatrix(4, 2)) <> 0 Then !QAmtB4 = Val(GridB.TextMatrix(4, 2))
                    If Val(GridB.TextMatrix(5, 2)) <> 0 Then !QAmtB5 = Val(GridB.TextMatrix(5, 2))
                    
                    If Val(GridB.TextMatrix(1, 3)) <> 0 Then !DAmtB1 = Val(GridB.TextMatrix(1, 3))
                    If Val(GridB.TextMatrix(2, 3)) <> 0 Then !DAmtB2 = Val(GridB.TextMatrix(2, 3))
                    If Val(GridB.TextMatrix(3, 3)) <> 0 Then !DAmtB3 = Val(GridB.TextMatrix(3, 3))
                    If Val(GridB.TextMatrix(4, 3)) <> 0 Then !DAmtB4 = Val(GridB.TextMatrix(4, 3))
                    If Val(GridB.TextMatrix(5, 3)) <> 0 Then !DAmtB5 = Val(GridB.TextMatrix(5, 3))
                   
                    !TotalDed2 = Val(TxtDedTot2.text)
                    !TotalDeduction = Val(TxtDeductionTotal.text)
                    !TOtalIncome = Val(txtTotalINcome.text)
                    !taxonIncome = Val(taxonIncomeActual.text)
                    '!taxonIncomeCAL = Val(taxonIncome.Text)
                    
                    !Surcharge = Val(txtSurcharge.text)
                    !EduCess = Val(txtEduCess)
                    !TaxPayable15 = Val(TaxPayable15.text)
                    !txt16 = Val(txt16.text)
                    !Taxpayable17 = Val(Taxpayable17.text)
                    !txt18 = Val(txt18.text)
                    !TaxPayable19 = Val(TxtTotal.text)
                    !NameofRes = txtNameRes.text
                    !FatherName = txtFatherName.text
                    !DesignationRes = txtDesRes.text
                    !Amt = Val(txtAmt.text)
                    !txt20 = Val(txt20.text)
                    !txthead20 = txthead20.text
                    !Medical = Val(txtMedical.text)
                    !SpAllow = Val(txtSpAllow.text)
                    !Bonus = Val(txtBonus.text)
                    !PFCOMP = Val(txtPFComp.text)
                    !LessConv = Val(txtCOnvLess.text)
                    !LESSHRA = Val(txtHP.text)
                    !Nos = Val(txtNos.text)
                    !PAYAMT = Val(txtAmtPay.text)
                    
            .Update
            .Close
        End With
        
        Dim i As Integer
        
        For i = 1 To 4
        OpenRsAdd mRs, "Form16Quatter", ""
            With mRs
                .AddNew
                NullValueChange mRs
                    '!Name = CmbParty.Text
                    !Sno = i
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !CertNo = txtCertificateNo.text
                    !EmpName = CmbParty.text
                    !AccPerd = mAc
                    !RECNO = GridQuatter.TextMatrix(i, 1)
                    !AmtPaid = Val(GridQuatter.TextMatrix(i, 2))
                    !AmtDeducted = Val(GridQuatter.TextMatrix(i, 3))
                    !AmtDeposited = Val(GridQuatter.TextMatrix(i, 4))
                .Update
                .Close
            End With
        Next
        
        For i = 1 To GridChallan.Rows - 1
            If GridChallan.TextMatrix(i, 2) <> "" Then
                OpenRsAdd mRs, "Form16Challan", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                        !Sno = GridChallan.TextMatrix(i, 0)
                        !Branch = CmbBranch.text
                        !EmpID = Right(CmbParty.text, 6)
                        !CertNo = txtCertificateNo.text
                        !EmpName = CmbParty.text
                        !AccPerd = mAc
                        !Srno = GridChallan.TextMatrix(i, 0)
                        !taxDeposited = GridChallan.TextMatrix(i, 1)
                        !BSRCode = GridChallan.TextMatrix(i, 2)
                        !DateoftaxDeposited = GridChallan.TextMatrix(i, 3)
                        !Chlnno = GridChallan.TextMatrix(i, 4)
                        !Status = GridChallan.TextMatrix(i, 5)
                    .Update
                    .Close
                End With
            End If
        Next
    
    
    If FindValue("Select isnull(Empid,'') from " + mTempHouseRentEmp + " Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From HouseRentEmp      Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'"
        cnndatabase.Execute " Insert Into HouseRentEmp Select * from " + mTempHouseRentEmp + ""
    End If
    
    cnndatabase.Execute "Delete from " + mTempHouseRentEmp + ""
    CmdGenerate_Click
End Sub

Private Sub XButton6_Click()
    If CmbBranch.text = "" Then
        MsgBox "Branch not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbParty.text = "" Then
        MsgBox "Employee not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbPerd.text = "" Then
        MsgBox "Period not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     
     Dim mAc As String
     mAc = CmbPerd.text
    
    If FindValue("Select Empid from Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Quatter Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Challan Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From HouseRentEmp Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
    End If
        Dim mRs As New ADODB.Recordset
        OpenRsAdd mRs, "Form16main", ""
        With mRs
            .AddNew
            NullValueChange mRs
                    !AssYEAR = CStr(Val(Year(mFromdate) + 1)) + "-" + CStr(Val(Year(mToDate) + 1))
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !AccPerd = mAc
                    !CertNo = txtCertificateNo.text
                    !LastUpdatedon = Format(Now, "DD-MM-YYYY HH:MM:SS")
                    !EmpAddress = txtAddressEmployee.text
                    !compAddress = txtAddressEmployer.text
                    !CompPanno = txtPanDeducter.text
                    !CompTanNo = txtTANNO.text
                    !EmpPanno = txtPanEmployee.text
                    !EmpRefNo = txtEmpid.text
                    !GrossSalary = Val(txtGSalary.text)
                    !Rent = Val(txtHrent.text)
                    !BASIC50 = Val(TxtBasic50.text)
                    !HRA = Val(txtHRA.text)
                    !COnv = Val(txtConv.text)
                    !BAmt1 = Val(txt1bAmt.text)
                    !CAmt1 = Val(txt1cAmt.text)
                    !Total1 = Val(TxtTotal1.text)
                    !Heading21 = txtH1Sec10.text
                    !Amt21 = Val(txtAmt1Sec10.text)
                    !Heading22 = txtH2Sec10.text
                    !Amt22 = Val(txtAmt2Sec10.text)
                    !Heading23 = txtH3Sec10.text
                    !Amt23 = Val(txtAmt3Sec10.text)
                    !Sec10Total = Val(txtSec10Tot.text)
                    !Sec10Amt = Val(txtSec10Amt.text)
                    !BalanceAmt = Val(txtBalanceAmt.text)
                    !EntAllow = Val(TxtEntAllow.text)
                    !TaxonEmployment = Val(txtTaxonEmployment.text)
                    !Total4ab = Val(txtTotal4ab.text)
                    !Txt6 = Val(Txt6.text)
                    !Inc = Val(txtIncentive.text)
                    !Heading71 = TxtHead71.text
                    !Amt71 = Val(txt7Amt1.text)
                    !Heading72 = TxtHead72.text
                    !Amt72 = Val(txt7Amt2.text)
                    !Heading73 = TxtHead73.text
                    !Amt73 = Val(txt7Amt3.text)
                    !Heading74 = TxtHead74.text
                    !Amt74 = Val(txt7Amt5.text)
                    !Heading75 = TxtHead75.text
                    !Amt75 = Val(txt7Amt5.text)
                    !Plus71 = IIf(OptMinus71.Value = True, "-", "+")
                    !Plus72 = IIf(OptMinus72.Value = True, "-", "+")
                    !Plus73 = IIf(OptMinus73.Value = True, "-", "+")
                    !Plus74 = IIf(OptMinus74.Value = True, "-", "+")
                    !Plus75 = IIf(OptMinus75.Value = True, "-", "+")
                    !DOB = txtDOB.text
                    !SC = IIf(OptSenior.Value = True, "Yes", "No")
                    !Total7 = Val(Txt7Total.text)
                    !txt7 = Val(txt7.text)
                    !txt8GrossIncome = Val(Txt8.text)
                    'Heading of deduction
                    
                    If GridVI.TextMatrix(1, 1) <> "" Then !Ded1 = GridVI.TextMatrix(1, 1)
                    If GridVI.TextMatrix(2, 1) <> "" Then !Ded2 = GridVI.TextMatrix(2, 1)
                    If GridVI.TextMatrix(3, 1) <> "" Then !Ded3 = GridVI.TextMatrix(3, 1)
                    If GridVI.TextMatrix(4, 1) <> "" Then !Ded4 = GridVI.TextMatrix(4, 1)
                    If GridVI.TextMatrix(5, 1) <> "" Then !Ded5 = GridVI.TextMatrix(5, 1)
                    If GridVI.TextMatrix(6, 1) <> "" Then !Ded6 = GridVI.TextMatrix(6, 1)
                    If GridVI.TextMatrix(7, 1) <> "" Then !Ded7 = GridVI.TextMatrix(7, 1)
                    If GridVI.TextMatrix(8, 1) <> "" Then !Ded8 = GridVI.TextMatrix(8, 1)
                    If GridVI.TextMatrix(9, 1) <> "" Then !Ded9 = GridVI.TextMatrix(9, 1)
                    If GridVI.TextMatrix(10, 1) <> "" Then !Ded10 = GridVI.TextMatrix(10, 1)
                    
                    If Val(GridVI.TextMatrix(1, 2)) <> 0 Then !DedGAmt1 = Val(GridVI.TextMatrix(1, 2))
                    If Val(GridVI.TextMatrix(2, 2)) <> 0 Then !DedGAmt2 = Val(GridVI.TextMatrix(2, 2))
                    If Val(GridVI.TextMatrix(3, 2)) <> 0 Then !DedGAmt3 = Val(GridVI.TextMatrix(3, 2))
                    If Val(GridVI.TextMatrix(4, 2)) <> 0 Then !DedGAmt4 = Val(GridVI.TextMatrix(4, 2))
                    If Val(GridVI.TextMatrix(5, 2)) <> 0 Then !DedGAmt5 = Val(GridVI.TextMatrix(5, 2))
                    If Val(GridVI.TextMatrix(6, 2)) <> 0 Then !DedGAmt6 = Val(GridVI.TextMatrix(6, 2))
                    If Val(GridVI.TextMatrix(7, 2)) <> 0 Then !DedGAmt7 = Val(GridVI.TextMatrix(7, 2))
                    If Val(GridVI.TextMatrix(8, 2)) <> 0 Then !DedGAmt8 = Val(GridVI.TextMatrix(8, 2))
                    If Val(GridVI.TextMatrix(9, 2)) <> 0 Then !DedGAmt9 = Val(GridVI.TextMatrix(9, 2))
                    If Val(GridVI.TextMatrix(10, 2)) <> 0 Then !DedGAmt10 = Val(GridVI.TextMatrix(10, 2))
                    
                    If Val(GridVI.TextMatrix(1, 3)) <> 0 Then !DedAmt1 = Val(GridVI.TextMatrix(1, 3))
                    If Val(GridVI.TextMatrix(2, 3)) <> 0 Then !DedAmt2 = Val(GridVI.TextMatrix(2, 3))
                    If Val(GridVI.TextMatrix(3, 3)) <> 0 Then !DedAmt3 = Val(GridVI.TextMatrix(3, 3))
                    If Val(GridVI.TextMatrix(4, 3)) <> 0 Then !DedAmt4 = Val(GridVI.TextMatrix(4, 3))
                    If Val(GridVI.TextMatrix(5, 3)) <> 0 Then !DedAmt5 = Val(GridVI.TextMatrix(5, 3))
                    If Val(GridVI.TextMatrix(6, 3)) <> 0 Then !DedAmt6 = Val(GridVI.TextMatrix(6, 3))
                    If Val(GridVI.TextMatrix(7, 3)) <> 0 Then !DedAmt7 = Val(GridVI.TextMatrix(7, 3))
                    If Val(GridVI.TextMatrix(8, 3)) <> 0 Then !DedAmt8 = Val(GridVI.TextMatrix(8, 3))
                    If Val(GridVI.TextMatrix(9, 3)) <> 0 Then !DedAmt9 = Val(GridVI.TextMatrix(9, 3))
                    If Val(GridVI.TextMatrix(10, 3)) <> 0 Then !DedAmt10 = Val(GridVI.TextMatrix(10, 3))
                    
                    !txt9b = Val(txt9b.text)
                    !txt9c = Val(txt9c.text)
                    !totalDed1 = Val(txtDedTot1.text)
                    
                    If Val(GridB.TextMatrix(1, 1)) <> 0 Then !GAmtB1 = Val(GridB.TextMatrix(1, 1))
                    If Val(GridB.TextMatrix(2, 1)) <> 0 Then !GAmtB2 = Val(GridB.TextMatrix(2, 1))
                    If Val(GridB.TextMatrix(3, 1)) <> 0 Then !GAmtB3 = Val(GridB.TextMatrix(3, 1))
                    If Val(GridB.TextMatrix(4, 1)) <> 0 Then !GAmtB4 = Val(GridB.TextMatrix(4, 1))
                    If Val(GridB.TextMatrix(5, 1)) <> 0 Then !GAmtB5 = Val(GridB.TextMatrix(5, 1))
                    
                    If Val(GridB.TextMatrix(1, 2)) <> 0 Then !QAmtB1 = Val(GridB.TextMatrix(1, 2))
                    If Val(GridB.TextMatrix(2, 2)) <> 0 Then !QAmtB2 = Val(GridB.TextMatrix(2, 2))
                    If Val(GridB.TextMatrix(3, 2)) <> 0 Then !QAmtB3 = Val(GridB.TextMatrix(3, 2))
                    If Val(GridB.TextMatrix(4, 2)) <> 0 Then !QAmtB4 = Val(GridB.TextMatrix(4, 2))
                    If Val(GridB.TextMatrix(5, 2)) <> 0 Then !QAmtB5 = Val(GridB.TextMatrix(5, 2))
                    
                    If Val(GridB.TextMatrix(1, 3)) <> 0 Then !DAmtB1 = Val(GridB.TextMatrix(1, 3))
                    If Val(GridB.TextMatrix(2, 3)) <> 0 Then !DAmtB2 = Val(GridB.TextMatrix(2, 3))
                    If Val(GridB.TextMatrix(3, 3)) <> 0 Then !DAmtB3 = Val(GridB.TextMatrix(3, 3))
                    If Val(GridB.TextMatrix(4, 3)) <> 0 Then !DAmtB4 = Val(GridB.TextMatrix(4, 3))
                    If Val(GridB.TextMatrix(5, 3)) <> 0 Then !DAmtB5 = Val(GridB.TextMatrix(5, 3))
                   
                    !TotalDed2 = Val(TxtDedTot2.text)
                    !TotalDeduction = Val(TxtDeductionTotal.text)
                    !TOtalIncome = Val(txtTotalINcome.text)
                    !taxonIncome = Val(taxonIncomeActual.text)
                    '!taxonIncomeCAL = Val(taxonIncome.Text)
                    
                    !Surcharge = Val(txtSurcharge.text)
                    !EduCess = Val(txtEduCess)
                    !TaxPayable15 = Val(TaxPayable15.text)
                    !txt16 = Val(txt16.text)
                    !Taxpayable17 = Val(Taxpayable17.text)
                    !txt18 = Val(txt18.text)
                    !TaxPayable19 = Val(TxtTotal.text)
                    !NameofRes = txtNameRes.text
                    !FatherName = txtFatherName.text
                    !DesignationRes = txtDesRes.text
                    !Amt = Val(txtAmt.text)
                    !txt20 = Val(txt20.text)
                    !txthead20 = txthead20.text
                    !Medical = Val(txtMedical.text)
                    !SpAllow = Val(txtSpAllow.text)
                    !Bonus = Val(txtBonus.text)
                    !PFCOMP = Val(txtPFComp.text)
                    !LessConv = Val(txtCOnvLess.text)
                    !LESSHRA = Val(txtHP.text)
                    !Nos = Val(txtNos.text)
                    !PAYAMT = Val(txtAmtPay.text)
                    
            .Update
            .Close
        End With
        
        Dim i As Integer
        
        For i = 1 To 4
        OpenRsAdd mRs, "Form16Quatter", ""
            With mRs
                .AddNew
                NullValueChange mRs
                    '!Name = CmbParty.Text
                    !Sno = i
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !CertNo = txtCertificateNo.text
                    !EmpName = CmbParty.text
                    !AccPerd = mAc
                    !RECNO = GridQuatter.TextMatrix(i, 1)
                    !AmtPaid = Val(GridQuatter.TextMatrix(i, 2))
                    !AmtDeducted = Val(GridQuatter.TextMatrix(i, 3))
                    !AmtDeposited = Val(GridQuatter.TextMatrix(i, 4))
                .Update
                .Close
            End With
        Next
        
        For i = 1 To GridChallan.Rows - 1
            If GridChallan.TextMatrix(i, 2) <> "" Then
                OpenRsAdd mRs, "Form16Challan", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                        !Sno = GridChallan.TextMatrix(i, 0)
                        !Branch = CmbBranch.text
                        !EmpID = Right(CmbParty.text, 6)
                        !CertNo = txtCertificateNo.text
                        !EmpName = CmbParty.text
                        !AccPerd = mAc
                        !Srno = GridChallan.TextMatrix(i, 0)
                        !taxDeposited = GridChallan.TextMatrix(i, 1)
                        !BSRCode = GridChallan.TextMatrix(i, 2)
                        !DateoftaxDeposited = GridChallan.TextMatrix(i, 3)
                        !Chlnno = GridChallan.TextMatrix(i, 4)
                        !Status = GridChallan.TextMatrix(i, 5)
                    .Update
                    .Close
                End With
            End If
        Next
    
    
    If FindValue("Select isnull(Empid,'') from " + mTempHouseRentEmp + " Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From HouseRentEmp      Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'"
        cnndatabase.Execute " Insert Into HouseRentEmp Select * from " + mTempHouseRentEmp + ""
    End If
    
    cnndatabase.Execute "Delete from " + mTempHouseRentEmp + ""
    CmdGenerate_Click
End Sub

Private Sub XButton7_Click()
    If CmbBranch.text = "" Then
        MsgBox "Branch not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbParty.text = "" Then
        MsgBox "Employee not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbPerd.text = "" Then
        MsgBox "Period not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     
     Dim mAc As String
     mAc = CmbPerd.text
    
    If FindValue("Select Empid from Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Quatter Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Challan Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From HouseRentEmp Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
    End If
        Dim mRs As New ADODB.Recordset
        OpenRsAdd mRs, "Form16main", ""
        With mRs
            .AddNew
            NullValueChange mRs
                    !AssYEAR = CStr(Val(Year(mFromdate) + 1)) + "-" + CStr(Val(Year(mToDate) + 1))
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !AccPerd = mAc
                    !CertNo = txtCertificateNo.text
                    !LastUpdatedon = Format(Now, "DD-MM-YYYY HH:MM:SS")
                    !EmpAddress = txtAddressEmployee.text
                    !compAddress = txtAddressEmployer.text
                    !CompPanno = txtPanDeducter.text
                    !CompTanNo = txtTANNO.text
                    !EmpPanno = txtPanEmployee.text
                    !EmpRefNo = txtEmpid.text
                    !GrossSalary = Val(txtGSalary.text)
                    !Rent = Val(txtHrent.text)
                    !BASIC50 = Val(TxtBasic50.text)
                    !HRA = Val(txtHRA.text)
                    !COnv = Val(txtConv.text)
                    !BAmt1 = Val(txt1bAmt.text)
                    !CAmt1 = Val(txt1cAmt.text)
                    !Total1 = Val(TxtTotal1.text)
                    !Heading21 = txtH1Sec10.text
                    !Amt21 = Val(txtAmt1Sec10.text)
                    !Heading22 = txtH2Sec10.text
                    !Amt22 = Val(txtAmt2Sec10.text)
                    !Heading23 = txtH3Sec10.text
                    !Amt23 = Val(txtAmt3Sec10.text)
                    !Sec10Total = Val(txtSec10Tot.text)
                    !Sec10Amt = Val(txtSec10Amt.text)
                    !BalanceAmt = Val(txtBalanceAmt.text)
                    !EntAllow = Val(TxtEntAllow.text)
                    !TaxonEmployment = Val(txtTaxonEmployment.text)
                    !Total4ab = Val(txtTotal4ab.text)
                    !Txt6 = Val(Txt6.text)
                    !Inc = Val(txtIncentive.text)
                    !Heading71 = TxtHead71.text
                    !Amt71 = Val(txt7Amt1.text)
                    !Heading72 = TxtHead72.text
                    !Amt72 = Val(txt7Amt2.text)
                    !Heading73 = TxtHead73.text
                    !Amt73 = Val(txt7Amt3.text)
                    !Heading74 = TxtHead74.text
                    !Amt74 = Val(txt7Amt5.text)
                    !Heading75 = TxtHead75.text
                    !Amt75 = Val(txt7Amt5.text)
                    !Plus71 = IIf(OptMinus71.Value = True, "-", "+")
                    !Plus72 = IIf(OptMinus72.Value = True, "-", "+")
                    !Plus73 = IIf(OptMinus73.Value = True, "-", "+")
                    !Plus74 = IIf(OptMinus74.Value = True, "-", "+")
                    !Plus75 = IIf(OptMinus75.Value = True, "-", "+")
                    !DOB = txtDOB.text
                    !SC = IIf(OptSenior.Value = True, "Yes", "No")
                    !Total7 = Val(Txt7Total.text)
                    !txt7 = Val(txt7.text)
                    !txt8GrossIncome = Val(Txt8.text)
                    'Heading of deduction
                    
                    If GridVI.TextMatrix(1, 1) <> "" Then !Ded1 = GridVI.TextMatrix(1, 1)
                    If GridVI.TextMatrix(2, 1) <> "" Then !Ded2 = GridVI.TextMatrix(2, 1)
                    If GridVI.TextMatrix(3, 1) <> "" Then !Ded3 = GridVI.TextMatrix(3, 1)
                    If GridVI.TextMatrix(4, 1) <> "" Then !Ded4 = GridVI.TextMatrix(4, 1)
                    If GridVI.TextMatrix(5, 1) <> "" Then !Ded5 = GridVI.TextMatrix(5, 1)
                    If GridVI.TextMatrix(6, 1) <> "" Then !Ded6 = GridVI.TextMatrix(6, 1)
                    If GridVI.TextMatrix(7, 1) <> "" Then !Ded7 = GridVI.TextMatrix(7, 1)
                    If GridVI.TextMatrix(8, 1) <> "" Then !Ded8 = GridVI.TextMatrix(8, 1)
                    If GridVI.TextMatrix(9, 1) <> "" Then !Ded9 = GridVI.TextMatrix(9, 1)
                    If GridVI.TextMatrix(10, 1) <> "" Then !Ded10 = GridVI.TextMatrix(10, 1)
                    
                    If Val(GridVI.TextMatrix(1, 2)) <> 0 Then !DedGAmt1 = Val(GridVI.TextMatrix(1, 2))
                    If Val(GridVI.TextMatrix(2, 2)) <> 0 Then !DedGAmt2 = Val(GridVI.TextMatrix(2, 2))
                    If Val(GridVI.TextMatrix(3, 2)) <> 0 Then !DedGAmt3 = Val(GridVI.TextMatrix(3, 2))
                    If Val(GridVI.TextMatrix(4, 2)) <> 0 Then !DedGAmt4 = Val(GridVI.TextMatrix(4, 2))
                    If Val(GridVI.TextMatrix(5, 2)) <> 0 Then !DedGAmt5 = Val(GridVI.TextMatrix(5, 2))
                    If Val(GridVI.TextMatrix(6, 2)) <> 0 Then !DedGAmt6 = Val(GridVI.TextMatrix(6, 2))
                    If Val(GridVI.TextMatrix(7, 2)) <> 0 Then !DedGAmt7 = Val(GridVI.TextMatrix(7, 2))
                    If Val(GridVI.TextMatrix(8, 2)) <> 0 Then !DedGAmt8 = Val(GridVI.TextMatrix(8, 2))
                    If Val(GridVI.TextMatrix(9, 2)) <> 0 Then !DedGAmt9 = Val(GridVI.TextMatrix(9, 2))
                    If Val(GridVI.TextMatrix(10, 2)) <> 0 Then !DedGAmt10 = Val(GridVI.TextMatrix(10, 2))
                    
                    If Val(GridVI.TextMatrix(1, 3)) <> 0 Then !DedAmt1 = Val(GridVI.TextMatrix(1, 3))
                    If Val(GridVI.TextMatrix(2, 3)) <> 0 Then !DedAmt2 = Val(GridVI.TextMatrix(2, 3))
                    If Val(GridVI.TextMatrix(3, 3)) <> 0 Then !DedAmt3 = Val(GridVI.TextMatrix(3, 3))
                    If Val(GridVI.TextMatrix(4, 3)) <> 0 Then !DedAmt4 = Val(GridVI.TextMatrix(4, 3))
                    If Val(GridVI.TextMatrix(5, 3)) <> 0 Then !DedAmt5 = Val(GridVI.TextMatrix(5, 3))
                    If Val(GridVI.TextMatrix(6, 3)) <> 0 Then !DedAmt6 = Val(GridVI.TextMatrix(6, 3))
                    If Val(GridVI.TextMatrix(7, 3)) <> 0 Then !DedAmt7 = Val(GridVI.TextMatrix(7, 3))
                    If Val(GridVI.TextMatrix(8, 3)) <> 0 Then !DedAmt8 = Val(GridVI.TextMatrix(8, 3))
                    If Val(GridVI.TextMatrix(9, 3)) <> 0 Then !DedAmt9 = Val(GridVI.TextMatrix(9, 3))
                    If Val(GridVI.TextMatrix(10, 3)) <> 0 Then !DedAmt10 = Val(GridVI.TextMatrix(10, 3))
                    
                    !txt9b = Val(txt9b.text)
                    !txt9c = Val(txt9c.text)
                    !totalDed1 = Val(txtDedTot1.text)
                    
                    If Val(GridB.TextMatrix(1, 1)) <> 0 Then !GAmtB1 = Val(GridB.TextMatrix(1, 1))
                    If Val(GridB.TextMatrix(2, 1)) <> 0 Then !GAmtB2 = Val(GridB.TextMatrix(2, 1))
                    If Val(GridB.TextMatrix(3, 1)) <> 0 Then !GAmtB3 = Val(GridB.TextMatrix(3, 1))
                    If Val(GridB.TextMatrix(4, 1)) <> 0 Then !GAmtB4 = Val(GridB.TextMatrix(4, 1))
                    If Val(GridB.TextMatrix(5, 1)) <> 0 Then !GAmtB5 = Val(GridB.TextMatrix(5, 1))
                    
                    If Val(GridB.TextMatrix(1, 2)) <> 0 Then !QAmtB1 = Val(GridB.TextMatrix(1, 2))
                    If Val(GridB.TextMatrix(2, 2)) <> 0 Then !QAmtB2 = Val(GridB.TextMatrix(2, 2))
                    If Val(GridB.TextMatrix(3, 2)) <> 0 Then !QAmtB3 = Val(GridB.TextMatrix(3, 2))
                    If Val(GridB.TextMatrix(4, 2)) <> 0 Then !QAmtB4 = Val(GridB.TextMatrix(4, 2))
                    If Val(GridB.TextMatrix(5, 2)) <> 0 Then !QAmtB5 = Val(GridB.TextMatrix(5, 2))
                    
                    If Val(GridB.TextMatrix(1, 3)) <> 0 Then !DAmtB1 = Val(GridB.TextMatrix(1, 3))
                    If Val(GridB.TextMatrix(2, 3)) <> 0 Then !DAmtB2 = Val(GridB.TextMatrix(2, 3))
                    If Val(GridB.TextMatrix(3, 3)) <> 0 Then !DAmtB3 = Val(GridB.TextMatrix(3, 3))
                    If Val(GridB.TextMatrix(4, 3)) <> 0 Then !DAmtB4 = Val(GridB.TextMatrix(4, 3))
                    If Val(GridB.TextMatrix(5, 3)) <> 0 Then !DAmtB5 = Val(GridB.TextMatrix(5, 3))
                   
                    !TotalDed2 = Val(TxtDedTot2.text)
                    !TotalDeduction = Val(TxtDeductionTotal.text)
                    !TOtalIncome = Val(txtTotalINcome.text)
                    !taxonIncome = Val(taxonIncomeActual.text)
                    '!taxonIncomeCAL = Val(taxonIncome.Text)
                    
                    !Surcharge = Val(txtSurcharge.text)
                    !EduCess = Val(txtEduCess)
                    !TaxPayable15 = Val(TaxPayable15.text)
                    !txt16 = Val(txt16.text)
                    !Taxpayable17 = Val(Taxpayable17.text)
                    !txt18 = Val(txt18.text)
                    !TaxPayable19 = Val(TxtTotal.text)
                    !NameofRes = txtNameRes.text
                    !FatherName = txtFatherName.text
                    !DesignationRes = txtDesRes.text
                    !Amt = Val(txtAmt.text)
                    !txt20 = Val(txt20.text)
                    !txthead20 = txthead20.text
                    !Medical = Val(txtMedical.text)
                    !SpAllow = Val(txtSpAllow.text)
                    !Bonus = Val(txtBonus.text)
                    !PFCOMP = Val(txtPFComp.text)
                    !LessConv = Val(txtCOnvLess.text)
                    !LESSHRA = Val(txtHP.text)
                    !Nos = Val(txtNos.text)
                    !PAYAMT = Val(txtAmtPay.text)
                    
            .Update
            .Close
        End With
        
        Dim i As Integer
        
        For i = 1 To 4
        OpenRsAdd mRs, "Form16Quatter", ""
            With mRs
                .AddNew
                NullValueChange mRs
                    '!Name = CmbParty.Text
                    !Sno = i
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !CertNo = txtCertificateNo.text
                    !EmpName = CmbParty.text
                    !AccPerd = mAc
                    !RECNO = GridQuatter.TextMatrix(i, 1)
                    !AmtPaid = Val(GridQuatter.TextMatrix(i, 2))
                    !AmtDeducted = Val(GridQuatter.TextMatrix(i, 3))
                    !AmtDeposited = Val(GridQuatter.TextMatrix(i, 4))
                .Update
                .Close
            End With
        Next
        
        For i = 1 To GridChallan.Rows - 1
            If GridChallan.TextMatrix(i, 1) <> "" And GridChallan.TextMatrix(i, 3) <> "" Then
                OpenRsAdd mRs, "Form16Challan", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                        !Sno = GridChallan.TextMatrix(i, 0)
                        !Branch = CmbBranch.text
                        !EmpID = Right(CmbParty.text, 6)
                        !CertNo = txtCertificateNo.text
                        !EmpName = CmbParty.text
                        !AccPerd = mAc
                        !Srno = GridChallan.TextMatrix(i, 0)
                        !taxDeposited = GridChallan.TextMatrix(i, 1)
                        !BSRCode = GridChallan.TextMatrix(i, 2)
                        !DateoftaxDeposited = Format(GridChallan.TextMatrix(i, 3), "dd-mmm-yyyy")
                        !Chlnno = GridChallan.TextMatrix(i, 4)
                        !Status = GridChallan.TextMatrix(i, 5)
                    .Update
                    .Close
                End With
            End If
        Next
    
    
    If FindValue("Select isnull(Empid,'') from " + mTempHouseRentEmp + " Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From HouseRentEmp      Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'"
        cnndatabase.Execute " Insert Into HouseRentEmp Select * from " + mTempHouseRentEmp + ""
    End If
    
    cnndatabase.Execute "Delete from " + mTempHouseRentEmp + ""
    CmdGenerate_Click
End Sub

Private Sub XButton8_Click()
    If CmbBranch.text = "" Then
        MsgBox "Branch not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbParty.text = "" Then
        MsgBox "Employee not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     If CmbPerd.text = "" Then
        MsgBox "Period not selected", vbOKOnly + vbInformation
        Exit Sub
     End If
     
     Dim mAc As String
     mAc = CmbPerd.text
    
    If FindValue("Select Empid from Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "' And AccPerd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From Form16main Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Quatter Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From Form16Challan Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
        cnndatabase.Execute "Delete From HouseRentEmp Where Branch = '" + CmbBranch.text + "' And EMpid ='" + Right(CmbParty.text, 6) + "'  And Accperd = '" + mAc + "'"
    End If
        Dim mRs As New ADODB.Recordset
        OpenRsAdd mRs, "Form16main", ""
        With mRs
            .AddNew
            NullValueChange mRs
                    !AssYEAR = CStr(Val(Year(mFromdate) + 1)) + "-" + CStr(Val(Year(mToDate) + 1))
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !AccPerd = mAc
                    !CertNo = txtCertificateNo.text
                    !LastUpdatedon = Format(Now, "DD-MM-YYYY HH:MM:SS")
                    !EmpAddress = txtAddressEmployee.text
                    !compAddress = txtAddressEmployer.text
                    !CompPanno = txtPanDeducter.text
                    !CompTanNo = txtTANNO.text
                    !EmpPanno = txtPanEmployee.text
                    !EmpRefNo = txtEmpid.text
                    !GrossSalary = Val(txtGSalary.text)
                    !Rent = Val(txtHrent.text)
                    !BASIC50 = Val(TxtBasic50.text)
                    !HRA = Val(txtHRA.text)
                    !COnv = Val(txtConv.text)
                    !BAmt1 = Val(txt1bAmt.text)
                    !CAmt1 = Val(txt1cAmt.text)
                    !Total1 = Val(TxtTotal1.text)
                    !Heading21 = txtH1Sec10.text
                    !Amt21 = Val(txtAmt1Sec10.text)
                    !Heading22 = txtH2Sec10.text
                    !Amt22 = Val(txtAmt2Sec10.text)
                    !Heading23 = txtH3Sec10.text
                    !Amt23 = Val(txtAmt3Sec10.text)
                    !Sec10Total = Val(txtSec10Tot.text)
                    !Sec10Amt = Val(txtSec10Amt.text)
                    !BalanceAmt = Val(txtBalanceAmt.text)
                    !EntAllow = Val(TxtEntAllow.text)
                    !TaxonEmployment = Val(txtTaxonEmployment.text)
                    !Total4ab = Val(txtTotal4ab.text)
                    !Txt6 = Val(Txt6.text)
                    !Inc = Val(txtIncentive.text)
                    !Heading71 = TxtHead71.text
                    !Amt71 = Val(txt7Amt1.text)
                    !Heading72 = TxtHead72.text
                    !Amt72 = Val(txt7Amt2.text)
                    !Heading73 = TxtHead73.text
                    !Amt73 = Val(txt7Amt3.text)
                    !Heading74 = TxtHead74.text
                    !Amt74 = Val(txt7Amt5.text)
                    !Heading75 = TxtHead75.text
                    !Amt75 = Val(txt7Amt5.text)
                    !Plus71 = IIf(OptMinus71.Value = True, "-", "+")
                    !Plus72 = IIf(OptMinus72.Value = True, "-", "+")
                    !Plus73 = IIf(OptMinus73.Value = True, "-", "+")
                    !Plus74 = IIf(OptMinus74.Value = True, "-", "+")
                    !Plus75 = IIf(OptMinus75.Value = True, "-", "+")
                    !DOB = txtDOB.text
                    !SC = IIf(OptSenior.Value = True, "Yes", "No")
                    !Total7 = Val(Txt7Total.text)
                    !txt7 = Val(txt7.text)
                    !txt8GrossIncome = Val(Txt8.text)
                    'Heading of deduction
                    
                    If GridVI.TextMatrix(1, 1) <> "" Then !Ded1 = GridVI.TextMatrix(1, 1)
                    If GridVI.TextMatrix(2, 1) <> "" Then !Ded2 = GridVI.TextMatrix(2, 1)
                    If GridVI.TextMatrix(3, 1) <> "" Then !Ded3 = GridVI.TextMatrix(3, 1)
                    If GridVI.TextMatrix(4, 1) <> "" Then !Ded4 = GridVI.TextMatrix(4, 1)
                    If GridVI.TextMatrix(5, 1) <> "" Then !Ded5 = GridVI.TextMatrix(5, 1)
                    If GridVI.TextMatrix(6, 1) <> "" Then !Ded6 = GridVI.TextMatrix(6, 1)
                    If GridVI.TextMatrix(7, 1) <> "" Then !Ded7 = GridVI.TextMatrix(7, 1)
                    If GridVI.TextMatrix(8, 1) <> "" Then !Ded8 = GridVI.TextMatrix(8, 1)
                    If GridVI.TextMatrix(9, 1) <> "" Then !Ded9 = GridVI.TextMatrix(9, 1)
                    If GridVI.TextMatrix(10, 1) <> "" Then !Ded10 = GridVI.TextMatrix(10, 1)
                    
                    If Val(GridVI.TextMatrix(1, 2)) <> 0 Then !DedGAmt1 = Val(GridVI.TextMatrix(1, 2))
                    If Val(GridVI.TextMatrix(2, 2)) <> 0 Then !DedGAmt2 = Val(GridVI.TextMatrix(2, 2))
                    If Val(GridVI.TextMatrix(3, 2)) <> 0 Then !DedGAmt3 = Val(GridVI.TextMatrix(3, 2))
                    If Val(GridVI.TextMatrix(4, 2)) <> 0 Then !DedGAmt4 = Val(GridVI.TextMatrix(4, 2))
                    If Val(GridVI.TextMatrix(5, 2)) <> 0 Then !DedGAmt5 = Val(GridVI.TextMatrix(5, 2))
                    If Val(GridVI.TextMatrix(6, 2)) <> 0 Then !DedGAmt6 = Val(GridVI.TextMatrix(6, 2))
                    If Val(GridVI.TextMatrix(7, 2)) <> 0 Then !DedGAmt7 = Val(GridVI.TextMatrix(7, 2))
                    If Val(GridVI.TextMatrix(8, 2)) <> 0 Then !DedGAmt8 = Val(GridVI.TextMatrix(8, 2))
                    If Val(GridVI.TextMatrix(9, 2)) <> 0 Then !DedGAmt9 = Val(GridVI.TextMatrix(9, 2))
                    If Val(GridVI.TextMatrix(10, 2)) <> 0 Then !DedGAmt10 = Val(GridVI.TextMatrix(10, 2))
                    
                    If Val(GridVI.TextMatrix(1, 3)) <> 0 Then !DedAmt1 = Val(GridVI.TextMatrix(1, 3))
                    If Val(GridVI.TextMatrix(2, 3)) <> 0 Then !DedAmt2 = Val(GridVI.TextMatrix(2, 3))
                    If Val(GridVI.TextMatrix(3, 3)) <> 0 Then !DedAmt3 = Val(GridVI.TextMatrix(3, 3))
                    If Val(GridVI.TextMatrix(4, 3)) <> 0 Then !DedAmt4 = Val(GridVI.TextMatrix(4, 3))
                    If Val(GridVI.TextMatrix(5, 3)) <> 0 Then !DedAmt5 = Val(GridVI.TextMatrix(5, 3))
                    If Val(GridVI.TextMatrix(6, 3)) <> 0 Then !DedAmt6 = Val(GridVI.TextMatrix(6, 3))
                    If Val(GridVI.TextMatrix(7, 3)) <> 0 Then !DedAmt7 = Val(GridVI.TextMatrix(7, 3))
                    If Val(GridVI.TextMatrix(8, 3)) <> 0 Then !DedAmt8 = Val(GridVI.TextMatrix(8, 3))
                    If Val(GridVI.TextMatrix(9, 3)) <> 0 Then !DedAmt9 = Val(GridVI.TextMatrix(9, 3))
                    If Val(GridVI.TextMatrix(10, 3)) <> 0 Then !DedAmt10 = Val(GridVI.TextMatrix(10, 3))
                    
                    !txt9b = Val(txt9b.text)
                    !txt9c = Val(txt9c.text)
                    !totalDed1 = Val(txtDedTot1.text)
                    
                    If Val(GridB.TextMatrix(1, 1)) <> 0 Then !GAmtB1 = Val(GridB.TextMatrix(1, 1))
                    If Val(GridB.TextMatrix(2, 1)) <> 0 Then !GAmtB2 = Val(GridB.TextMatrix(2, 1))
                    If Val(GridB.TextMatrix(3, 1)) <> 0 Then !GAmtB3 = Val(GridB.TextMatrix(3, 1))
                    If Val(GridB.TextMatrix(4, 1)) <> 0 Then !GAmtB4 = Val(GridB.TextMatrix(4, 1))
                    If Val(GridB.TextMatrix(5, 1)) <> 0 Then !GAmtB5 = Val(GridB.TextMatrix(5, 1))
                    
                    If Val(GridB.TextMatrix(1, 2)) <> 0 Then !QAmtB1 = Val(GridB.TextMatrix(1, 2))
                    If Val(GridB.TextMatrix(2, 2)) <> 0 Then !QAmtB2 = Val(GridB.TextMatrix(2, 2))
                    If Val(GridB.TextMatrix(3, 2)) <> 0 Then !QAmtB3 = Val(GridB.TextMatrix(3, 2))
                    If Val(GridB.TextMatrix(4, 2)) <> 0 Then !QAmtB4 = Val(GridB.TextMatrix(4, 2))
                    If Val(GridB.TextMatrix(5, 2)) <> 0 Then !QAmtB5 = Val(GridB.TextMatrix(5, 2))
                    
                    If Val(GridB.TextMatrix(1, 3)) <> 0 Then !DAmtB1 = Val(GridB.TextMatrix(1, 3))
                    If Val(GridB.TextMatrix(2, 3)) <> 0 Then !DAmtB2 = Val(GridB.TextMatrix(2, 3))
                    If Val(GridB.TextMatrix(3, 3)) <> 0 Then !DAmtB3 = Val(GridB.TextMatrix(3, 3))
                    If Val(GridB.TextMatrix(4, 3)) <> 0 Then !DAmtB4 = Val(GridB.TextMatrix(4, 3))
                    If Val(GridB.TextMatrix(5, 3)) <> 0 Then !DAmtB5 = Val(GridB.TextMatrix(5, 3))
                   
                    !TotalDed2 = Val(TxtDedTot2.text)
                    !TotalDeduction = Val(TxtDeductionTotal.text)
                    !TOtalIncome = Val(txtTotalINcome.text)
                    !taxonIncome = Val(taxonIncomeActual.text)
                    '!taxonIncomeCAL = Val(taxonIncome.Text)
                    
                    !Surcharge = Val(txtSurcharge.text)
                    !EduCess = Val(txtEduCess)
                    !TaxPayable15 = Val(TaxPayable15.text)
                    !txt16 = Val(txt16.text)
                    !Taxpayable17 = Val(Taxpayable17.text)
                    !txt18 = Val(txt18.text)
                    !TaxPayable19 = Val(TxtTotal.text)
                    !NameofRes = txtNameRes.text
                    !FatherName = txtFatherName.text
                    !DesignationRes = txtDesRes.text
                    !Amt = Val(txtAmt.text)
                    !txt20 = Val(txt20.text)
                    !txthead20 = txthead20.text
                    !Medical = Val(txtMedical.text)
                    !SpAllow = Val(txtSpAllow.text)
                    !Bonus = Val(txtBonus.text)
                    !PFCOMP = Val(txtPFComp.text)
                    !LessConv = Val(txtCOnvLess.text)
                    !LESSHRA = Val(txtHP.text)
                    !Nos = Val(txtNos.text)
                    !PAYAMT = Val(txtAmtPay.text)
                    
            .Update
            .Close
        End With
        
        Dim i As Integer
        
        For i = 1 To 4
        OpenRsAdd mRs, "Form16Quatter", ""
            With mRs
                .AddNew
                NullValueChange mRs
                    '!Name = CmbParty.Text
                    !Sno = i
                    !Branch = CmbBranch.text
                    !EmpID = Right(CmbParty.text, 6)
                    !CertNo = txtCertificateNo.text
                    !EmpName = CmbParty.text
                    !AccPerd = mAc
                    !RECNO = GridQuatter.TextMatrix(i, 1)
                    !AmtPaid = Val(GridQuatter.TextMatrix(i, 2))
                    !AmtDeducted = Val(GridQuatter.TextMatrix(i, 3))
                    !AmtDeposited = Val(GridQuatter.TextMatrix(i, 4))
                .Update
                .Close
            End With
        Next
        
        For i = 1 To GridChallan.Rows - 1
            If GridChallan.TextMatrix(i, 2) <> "" Then
                OpenRsAdd mRs, "Form16Challan", ""
                With mRs
                    .AddNew
                    NullValueChange mRs
                        !Sno = GridChallan.TextMatrix(i, 0)
                        !Branch = CmbBranch.text
                        !EmpID = Right(CmbParty.text, 6)
                        !CertNo = txtCertificateNo.text
                        !EmpName = CmbParty.text
                        !AccPerd = mAc
                        !Srno = GridChallan.TextMatrix(i, 0)
                        !taxDeposited = GridChallan.TextMatrix(i, 1)
                        !BSRCode = GridChallan.TextMatrix(i, 2)
                        !DateoftaxDeposited = GridChallan.TextMatrix(i, 3)
                        !Chlnno = GridChallan.TextMatrix(i, 4)
                        !Status = GridChallan.TextMatrix(i, 5)
                    .Update
                    .Close
                End With
            End If
        Next
    
    
    If FindValue("Select isnull(Empid,'') from " + mTempHouseRentEmp + " Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'") <> "" Then
        cnndatabase.Execute "Delete From HouseRentEmp      Where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Accperd = '" + mAc + "'"
        cnndatabase.Execute " Insert Into HouseRentEmp Select * from " + mTempHouseRentEmp + ""
    End If
    
    cnndatabase.Execute "Delete from " + mTempHouseRentEmp + ""
    CmdGenerate_Click
End Sub

Private Sub XButton9_Click()
   With frmRent
       '.Tag = "Report"
        Dim mFromdate As String
        Dim mToDate As String
        mFromdate = Left(CmbPerd.text, 11)
        mToDate = Right(CmbPerd.text, 11)
        
        Dim mRec As New ADODB.Recordset
        mRec.Open "Select Isnull(Sum(Case when month(Mondate) = 4 then AllAmt3 Else 0 end),0) as April," _
                  & "  Isnull(SUM(Case when month(Mondate) = 5 then AllAmt3 Else 0 end),0) as May," _
                  & "  Isnull(SUM(  Case when month(Mondate) = 6 then AllAmt3 Else 0 end) ,0) as June," _
                  & "   Isnull(SUM( Case when month(Mondate) = 7 then AllAmt3 Else 0 end),0) as July," _
                  & "   Isnull( SUM(Case when month(Mondate) = 8 then AllAmt3 Else 0 end),0) as August," _
                  & "    Isnull(SUM(Case when month(Mondate) = 9 then AllAmt3 Else 0 end),0) as September," _
                  & "   Isnull( SUM(Case when month(Mondate) = 10 then AllAmt3 Else 0 end),0) as October," _
                  & "   Isnull( SUM(Case when month(Mondate) = 11 then AllAmt3 Else 0 end),0) as November, " _
                  & "   Isnull( SUM(Case when month(Mondate) = 12 then AllAmt3 Else 0 end),0) as December," _
                  & "   Isnull( SUM(Case when month(Mondate) = 1 then AllAmt3 Else 0 end),0) as January," _
                  & "   Isnull( SUM(Case when month(Mondate) = 2 then AllAmt3 Else 0 end),0) as February," _
                  & "   Isnull( SUM(Case when month(Mondate) = 3 then AllAmt3 Else 0 end),0) as March " _
                  & " from Monthly where branch = '" + CmbBranch.text + "' And Empid = '" + Right(CmbParty.text, 6) + "' And Mondate between '" + Format(mFromdate, "DD-MMM-YYYY") + "' And '" + Format(mToDate, "DD-MMM-YYYY") + "'", cnndatabase, adOpenDynamic, adLockReadOnly
        If mRec.EOF <> True Then
            .txtApr.text = Val(mRec!April)
            .TxtMay.text = Val(mRec!May)
            .TxtJun.text = Val(mRec!June)
            .txtJul.text = Val(mRec!July)
            .txtAug.text = Val(mRec!August)
            .TxtSep.text = Val(mRec!September)
            .txtOct.text = Val(mRec!October)
            .txtNov.text = Val(mRec!November)
            .txtDec.text = Val(mRec!December)
            .txtJan.text = Val(mRec!January)
            .txtFeb.text = Val(mRec!February)
            .txtmar.text = Val(mRec!March)
            .txtApr_Change
        End If
        mRec.Close
        
       .Caption = "HRA in Datails"
       .cmdSave.Enabled = False
       .txtApr.Locked = True: .TxtMay.Locked = True
       .TxtJun.Locked = True: .txtJul.Locked = True
       .txtAug.Locked = True: .TxtSep.Locked = True
       .txtOct.Locked = True: .txtNov.Locked = True
       .txtDec.Locked = True: .txtJan.Locked = True
       .txtFeb.Locked = True: .txtmar.Locked = True
       .Show vbModal
       
       If .Tag <> "" Then
            Gettot
       End If
    End With
    Unload frmRent
End Sub
