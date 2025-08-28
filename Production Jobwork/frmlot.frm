VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmLot 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   9825
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   14490
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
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
   ScaleHeight     =   9856.592
   ScaleMode       =   0  'User
   ScaleWidth      =   14522.64
   ShowInTaskbar   =   0   'False
   Begin VB.Frame FrameAddon 
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   0  'None
      Height          =   6855
      Left            =   6960
      TabIndex        =   112
      Top             =   9600
      Visible         =   0   'False
      Width           =   10815
      Begin VB.TextBox txtF210 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8880
         TabIndex        =   158
         ToolTipText     =   "Add"
         Top             =   5400
         Width           =   1455
      End
      Begin VB.TextBox txtF209 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8880
         TabIndex        =   156
         ToolTipText     =   "Add"
         Top             =   4920
         Width           =   1455
      End
      Begin VB.TextBox txtF208 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8880
         TabIndex        =   154
         ToolTipText     =   "Add"
         Top             =   4440
         Width           =   1455
      End
      Begin VB.TextBox txtF207 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8880
         TabIndex        =   152
         ToolTipText     =   "Add"
         Top             =   3960
         Width           =   1455
      End
      Begin VB.TextBox txtF206 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8880
         TabIndex        =   150
         ToolTipText     =   "Add"
         Top             =   3480
         Width           =   1455
      End
      Begin VB.TextBox txtF205 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8880
         TabIndex        =   148
         ToolTipText     =   "Add"
         Top             =   3000
         Width           =   1455
      End
      Begin VB.TextBox txtF204 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8880
         TabIndex        =   146
         ToolTipText     =   "Add"
         Top             =   2520
         Width           =   1455
      End
      Begin VB.TextBox txtF203 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8880
         TabIndex        =   144
         ToolTipText     =   "Add"
         Top             =   2040
         Width           =   1455
      End
      Begin VB.TextBox txtF202 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8880
         TabIndex        =   142
         ToolTipText     =   "Add"
         Top             =   1320
         Width           =   1455
      End
      Begin VB.TextBox txtF201 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   8880
         TabIndex        =   140
         ToolTipText     =   "Add"
         Top             =   840
         Width           =   1455
      End
      Begin VB.TextBox txtaF195 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   137
         Tag             =   "WSL"
         ToolTipText     =   "Add"
         Top             =   2040
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox txtaF193 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   135
         Tag             =   "WSL"
         ToolTipText     =   "Add"
         Top             =   1440
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox txtaF192 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   133
         Tag             =   "WSL"
         ToolTipText     =   "Add"
         Top             =   840
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox txtaF191 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   131
         Tag             =   "WSL"
         ToolTipText     =   "Add"
         Top             =   240
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox txtaF009 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   120
         Tag             =   "WPL"
         ToolTipText     =   "Add"
         Top             =   240
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox txtaF002 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   119
         Tag             =   "WPL"
         ToolTipText     =   "Add"
         Top             =   840
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox txtaF003 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   118
         Tag             =   "WPL"
         ToolTipText     =   "Add"
         Top             =   1440
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox txtaF004 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   117
         Tag             =   "WPL"
         ToolTipText     =   "Add"
         Top             =   2040
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.TextBox txtaF010 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   116
         ToolTipText     =   "Add"
         Top             =   2640
         Width           =   3615
      End
      Begin VB.TextBox txtaF011 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   115
         ToolTipText     =   "Add"
         Top             =   3480
         Width           =   3615
      End
      Begin VB.TextBox txtaF016 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   114
         ToolTipText     =   "Add"
         Top             =   4080
         Width           =   3615
      End
      Begin VB.TextBox txtaF017 
         Appearance      =   0  'Flat
         Height          =   400
         Left            =   2640
         TabIndex        =   113
         ToolTipText     =   "Add"
         Top             =   4680
         Width           =   3615
      End
      Begin XButtons.XButton cmdaccept 
         Height          =   465
         Left            =   9120
         TabIndex        =   121
         Top             =   6240
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Accept"
         Picture         =   "frmlot.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   1771734
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "SPEC"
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
         Index           =   23
         Left            =   7200
         TabIndex        =   159
         Top             =   5400
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "THK"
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
         Index           =   22
         Left            =   7200
         TabIndex        =   157
         Top             =   4920
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Length"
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
         Index           =   21
         Left            =   7200
         TabIndex        =   155
         Top             =   4440
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "OD"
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
         Index           =   20
         Left            =   7200
         TabIndex        =   153
         Top             =   3960
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Radius"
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
         Index           =   19
         Left            =   7200
         TabIndex        =   151
         Top             =   3480
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "NOI"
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
         Index           =   18
         Left            =   7200
         TabIndex        =   149
         Top             =   3000
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "GRADE"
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
         Index           =   17
         Left            =   7200
         TabIndex        =   147
         Top             =   2520
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "WFI"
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
         Index           =   16
         Left            =   7200
         TabIndex        =   145
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Qty (Pcs)"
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
         Index           =   15
         Left            =   7200
         TabIndex        =   143
         Top             =   1320
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Qty (Kgs)"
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
         Index           =   14
         Left            =   7200
         TabIndex        =   141
         Top             =   840
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Standard Process + Final Size"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   13
         Left            =   7200
         TabIndex        =   139
         Top             =   240
         Width           =   3975
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Inter Cutting Inst."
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
         Index           =   12
         Left            =   360
         TabIndex        =   138
         Tag             =   "WSL"
         Top             =   2040
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "No. of Expansion"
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
         Index           =   11
         Left            =   360
         TabIndex        =   136
         Tag             =   "WSL"
         Top             =   1440
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "No. of Sink"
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
         Index           =   10
         Left            =   360
         TabIndex        =   134
         Tag             =   "WSL"
         Top             =   840
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "No. of Draw"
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
         Index           =   9
         Left            =   360
         TabIndex        =   132
         Tag             =   "WSL"
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Shape Shape4 
         Height          =   6855
         Left            =   0
         Top             =   0
         Width           =   10815
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Total Coil"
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
         Index           =   0
         Left            =   360
         TabIndex        =   130
         Tag             =   "WPL"
         Top             =   840
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "From Coil "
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
         Index           =   1
         Left            =   360
         TabIndex        =   129
         Tag             =   "WPL"
         Top             =   1440
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "To Make Lot"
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
         Index           =   2
         Left            =   360
         TabIndex        =   128
         Tag             =   "WPL"
         Top             =   2040
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Tube Mill No"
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
         Index           =   3
         Left            =   360
         TabIndex        =   127
         Tag             =   "WPL"
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "No. of Annealing"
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
         Index           =   4
         Left            =   360
         TabIndex        =   126
         Top             =   2640
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "To Make Lot"
         Height          =   15
         Index           =   5
         Left            =   0
         TabIndex        =   125
         Top             =   0
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Inspection By"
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
         Index           =   6
         Left            =   360
         TabIndex        =   124
         Top             =   3480
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Packing"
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
         Index           =   7
         Left            =   360
         TabIndex        =   123
         Top             =   4080
         Width           =   1695
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Del. Date"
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
         Index           =   8
         Left            =   360
         TabIndex        =   122
         Top             =   4680
         Width           =   1695
      End
      Begin VB.Line Line13 
         X1              =   0
         X2              =   11640
         Y1              =   6120
         Y2              =   6120
      End
   End
   Begin VB.CommandButton cmdBatch 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Pick Heat No."
      Height          =   375
      Left            =   9960
      Style           =   1  'Graphical
      TabIndex        =   111
      Top             =   4984
      Width           =   1335
   End
   Begin VB.ComboBox cmbStore 
      Height          =   360
      Left            =   12120
      Style           =   2  'Dropdown List
      TabIndex        =   110
      Top             =   2640
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.CommandButton cmdFetch 
      Caption         =   "Fetch Detail From Indent"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7800
      TabIndex        =   109
      Top             =   600
      Width           =   2295
   End
   Begin VB.TextBox txtBatchQty 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   12480
      TabIndex        =   108
      Top             =   4800
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Frame FrameMPD 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame2"
      Height          =   3495
      Left            =   12480
      TabIndex        =   56
      Top             =   5760
      Visible         =   0   'False
      Width           =   12855
      Begin VB.ComboBox cmbPeelingStore 
         Height          =   360
         Left            =   2640
         Style           =   2  'Dropdown List
         TabIndex        =   104
         Top             =   720
         Width           =   3135
      End
      Begin VB.ComboBox cmbFinalSize 
         Height          =   360
         Left            =   2520
         Style           =   2  'Dropdown List
         TabIndex        =   102
         Top             =   3000
         Width           =   2295
      End
      Begin VB.ComboBox cmbHotFinish 
         Height          =   360
         Left            =   2520
         Style           =   2  'Dropdown List
         TabIndex        =   101
         Top             =   2400
         Width           =   2295
      End
      Begin VB.ComboBox cmbRBarCutting 
         Height          =   360
         Left            =   2520
         Style           =   2  'Dropdown List
         TabIndex        =   100
         Top             =   1800
         Width           =   2295
      End
      Begin VB.TextBox txtF188 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   11880
         TabIndex        =   98
         Top             =   3000
         Width           =   855
      End
      Begin VB.TextBox txtF182 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   6120
         TabIndex        =   97
         Top             =   3000
         Width           =   735
      End
      Begin VB.TextBox txtF183 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   7080
         TabIndex        =   96
         Top             =   3000
         Width           =   735
      End
      Begin VB.TextBox txtF184 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   8040
         TabIndex        =   95
         Top             =   3000
         Width           =   735
      End
      Begin VB.TextBox txtF185 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   9000
         TabIndex        =   94
         Top             =   3000
         Width           =   735
      End
      Begin VB.TextBox txtF186 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   9960
         TabIndex        =   93
         Top             =   3000
         Width           =   855
      End
      Begin VB.TextBox txtF187 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   11040
         TabIndex        =   92
         Top             =   3000
         Width           =   615
      End
      Begin VB.TextBox txtF181 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   5040
         TabIndex        =   91
         Top             =   3000
         Width           =   855
      End
      Begin VB.TextBox txtF178 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   11880
         TabIndex        =   90
         Top             =   2400
         Width           =   855
      End
      Begin VB.TextBox txtF173 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   7080
         TabIndex        =   89
         Top             =   2400
         Width           =   735
      End
      Begin VB.TextBox txtF174 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   8040
         TabIndex        =   88
         Top             =   2400
         Width           =   735
      End
      Begin VB.TextBox txtF175 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   9000
         TabIndex        =   87
         Top             =   2400
         Width           =   735
      End
      Begin VB.TextBox txtF176 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   9960
         TabIndex        =   86
         Top             =   2400
         Width           =   855
      End
      Begin VB.TextBox txtF177 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   11040
         TabIndex        =   85
         Top             =   2400
         Width           =   615
      End
      Begin VB.TextBox txtF171 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   5040
         TabIndex        =   84
         Top             =   2400
         Width           =   855
      End
      Begin VB.TextBox txtF168 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   11880
         TabIndex        =   83
         Top             =   1800
         Width           =   855
      End
      Begin VB.TextBox txtF162 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   6120
         TabIndex        =   82
         Top             =   1800
         Width           =   735
      End
      Begin VB.TextBox txtF163 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   7080
         TabIndex        =   81
         Top             =   1800
         Width           =   735
      End
      Begin VB.TextBox txtF164 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   8040
         TabIndex        =   80
         Top             =   1800
         Width           =   735
      End
      Begin VB.TextBox txtF166 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   9960
         TabIndex        =   79
         Top             =   1800
         Width           =   855
      End
      Begin VB.TextBox txtF167 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   11040
         TabIndex        =   78
         Top             =   1800
         Width           =   615
      End
      Begin VB.TextBox txtF154 
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   10560
         TabIndex        =   77
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtF153 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   9240
         TabIndex        =   76
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox txtF152 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   7800
         TabIndex        =   75
         Top             =   720
         Width           =   1335
      End
      Begin VB.TextBox txtF151 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   6120
         TabIndex        =   74
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Store"
         Height          =   255
         Index           =   5
         Left            =   3480
         TabIndex        =   103
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label28 
         BackStyle       =   0  'Transparent
         Caption         =   "Store"
         Height          =   255
         Left            =   2760
         TabIndex        =   99
         Top             =   1320
         Width           =   1695
      End
      Begin VB.Line Line10 
         Index           =   5
         X1              =   4920
         X2              =   4920
         Y1              =   1200
         Y2              =   3480
      End
      Begin VB.Line Line12 
         X1              =   0
         X2              =   12840
         Y1              =   2880
         Y2              =   2880
      End
      Begin VB.Line Line11 
         X1              =   0
         X2              =   12840
         Y1              =   2280
         Y2              =   2280
      End
      Begin VB.Line Line10 
         Index           =   7
         X1              =   2400
         X2              =   2400
         Y1              =   1200
         Y2              =   3480
      End
      Begin VB.Line Line10 
         Index           =   6
         X1              =   6000
         X2              =   6000
         Y1              =   1200
         Y2              =   3480
      End
      Begin VB.Line Line10 
         Index           =   4
         X1              =   7920
         X2              =   7920
         Y1              =   1200
         Y2              =   3480
      End
      Begin VB.Line Line10 
         Index           =   3
         X1              =   8880
         X2              =   8880
         Y1              =   1200
         Y2              =   3480
      End
      Begin VB.Line Line10 
         Index           =   2
         X1              =   9840
         X2              =   9840
         Y1              =   1200
         Y2              =   3480
      End
      Begin VB.Line Line10 
         Index           =   1
         X1              =   10920
         X2              =   10920
         Y1              =   1200
         Y2              =   3480
      End
      Begin VB.Line Line10 
         Index           =   0
         X1              =   11760
         X2              =   11760
         Y1              =   1200
         Y2              =   3480
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "PLUS"
         Height          =   255
         Index           =   4
         Left            =   10920
         TabIndex        =   73
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Final Peeling Size"
         Height          =   255
         Index           =   3
         Left            =   7800
         TabIndex        =   72
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Tolerance mm"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   9840
         TabIndex        =   71
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "MINUS"
         Height          =   255
         Index           =   1
         Left            =   9480
         TabIndex        =   70
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Round Bar Size"
         Height          =   255
         Index           =   0
         Left            =   6120
         TabIndex        =   69
         Top             =   360
         Width           =   1335
      End
      Begin VB.Line Line9 
         X1              =   0
         X2              =   12840
         Y1              =   1200
         Y2              =   1200
      End
      Begin VB.Label Label35 
         BackStyle       =   0  'Transparent
         Caption         =   "Kgs."
         Height          =   255
         Index           =   8
         Left            =   12000
         TabIndex        =   68
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label35 
         BackStyle       =   0  'Transparent
         Caption         =   "Spec."
         Height          =   255
         Index           =   6
         Left            =   6240
         TabIndex        =   67
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label35 
         BackStyle       =   0  'Transparent
         Caption         =   "Grade"
         Height          =   255
         Index           =   5
         Left            =   7080
         TabIndex        =   66
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label35 
         BackStyle       =   0  'Transparent
         Caption         =   "OD"
         Height          =   255
         Index           =   4
         Left            =   8160
         TabIndex        =   65
         Top             =   1320
         Width           =   375
      End
      Begin VB.Label Label35 
         BackStyle       =   0  'Transparent
         Caption         =   "THK "
         Height          =   255
         Index           =   3
         Left            =   9000
         TabIndex        =   64
         Top             =   1320
         Width           =   375
      End
      Begin VB.Label Label35 
         BackStyle       =   0  'Transparent
         Caption         =   "Length "
         Height          =   375
         Index           =   2
         Left            =   9960
         TabIndex        =   63
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label35 
         BackStyle       =   0  'Transparent
         Caption         =   "Nos."
         Height          =   255
         Index           =   1
         Left            =   11160
         TabIndex        =   62
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label35 
         BackStyle       =   0  'Transparent
         Caption         =   "Type"
         Height          =   255
         Index           =   0
         Left            =   5280
         TabIndex        =   61
         Top             =   1320
         Width           =   735
      End
      Begin VB.Shape Shape3 
         Height          =   3495
         Left            =   0
         Top             =   0
         Width           =   12855
      End
      Begin VB.Line Line8 
         X1              =   0
         X2              =   13320
         Y1              =   1680
         Y2              =   1680
      End
      Begin VB.Line Line7 
         X1              =   6960
         X2              =   6960
         Y1              =   1200
         Y2              =   3480
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "Final Size"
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
         Left            =   120
         TabIndex        =   60
         Top             =   3000
         Width           =   1575
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Hot Finish Size"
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
         Left            =   120
         TabIndex        =   59
         Top             =   2400
         Width           =   1935
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Round Bar Cutting Planning"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         TabIndex        =   58
         Top             =   1800
         Width           =   2295
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Peeling Size"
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
         Left            =   240
         TabIndex        =   57
         Top             =   600
         Width           =   2175
      End
   End
   Begin VB.ComboBox cmb2ndCycleTo 
      Height          =   360
      Left            =   11160
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   54
      Top             =   5520
      Width           =   1935
   End
   Begin VB.ComboBox cmb2ndCycle 
      Height          =   360
      Left            =   8400
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   52
      Top             =   5520
      Width           =   1935
   End
   Begin VB.TextBox txtNarr 
      Appearance      =   0  'Flat
      Height          =   2295
      Left            =   9480
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   51
      Top             =   6720
      Width           =   3615
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridHeat 
      Height          =   1815
      Left            =   9960
      TabIndex        =   48
      Top             =   3120
      Width           =   4350
      _ExtentX        =   7673
      _ExtentY        =   3201
      _Version        =   393216
      Cols            =   4
      FixedCols       =   0
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   "Heat No.               |      Qty.        | Allot Qty.     "
      _NumberOfBands  =   1
      _Band(0).Cols   =   4
   End
   Begin VB.TextBox txtLot 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   240
      TabIndex        =   43
      Top             =   3600
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtCycle 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   6960
      TabIndex        =   40
      Top             =   6120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.ComboBox cmbFinalStore 
      Height          =   360
      Left            =   2280
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   38
      Top             =   5520
      Width           =   2535
   End
   Begin VB.ComboBox cmbitemcode 
      Height          =   360
      Left            =   6600
      TabIndex        =   25
      Tag             =   "PROD"
      Top             =   1080
      Width           =   2655
   End
   Begin VB.ComboBox cmbitemname 
      Height          =   360
      Left            =   6600
      TabIndex        =   24
      Tag             =   "PROD"
      Top             =   1560
      Width           =   4095
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   17
      Top             =   9120
      Width           =   14295
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12990
         TabIndex        =   18
         Top             =   120
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "frmlot.frx":03D2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9571138
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   11880
         TabIndex        =   19
         Top             =   120
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "frmlot.frx":092C
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9571138
      End
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   10755
         TabIndex        =   105
         Top             =   120
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "frmlot.frx":0E86
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9571138
      End
      Begin XButtons.XButton cmdaddon 
         Height          =   465
         Left            =   120
         TabIndex        =   107
         Top             =   120
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&AddOn"
         Picture         =   "frmlot.frx":13E0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9571138
      End
      Begin VB.Shape Shape1 
         Height          =   735
         Left            =   -120
         Top             =   0
         Width           =   14775
      End
   End
   Begin VB.TextBox txtfinishqty2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   3360
      TabIndex        =   15
      Top             =   1680
      Width           =   1095
   End
   Begin VB.TextBox txtfinishqty 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   1560
      TabIndex        =   14
      Top             =   1680
      Width           =   975
   End
   Begin VB.ComboBox cmbworkord 
      Height          =   360
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   1200
      Width           =   2415
   End
   Begin SSLProd.numtxt txtF008 
      Height          =   315
      Left            =   2640
      TabIndex        =   1
      Top             =   3240
      Width           =   615
      _ExtentX        =   1085
      _ExtentY        =   556
   End
   Begin SSLProd.numtxt txtF006 
      Height          =   315
      Left            =   3840
      TabIndex        =   2
      Top             =   2640
      Width           =   615
      _ExtentX        =   1085
      _ExtentY        =   556
   End
   Begin SSLProd.numtxt txtF005 
      Height          =   315
      Left            =   1920
      TabIndex        =   3
      Top             =   2280
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   556
   End
   Begin XButtons.XButton cmdlot 
      Height          =   315
      Left            =   3360
      TabIndex        =   4
      Top             =   3240
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   556
      ForeColor       =   0
      Caption         =   "Lot Create"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   265604
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridLot 
      Height          =   1575
      Left            =   240
      TabIndex        =   5
      Top             =   3720
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   2778
      _Version        =   393216
      RowHeightMin    =   350
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      FocusRect       =   2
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
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton cmdexit 
      Height          =   405
      Left            =   14085
      TabIndex        =   16
      Top             =   45
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "frmlot.frx":3F7A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   265604
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridProcess 
      Height          =   1935
      Left            =   4800
      TabIndex        =   20
      Top             =   3000
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   3413
      _Version        =   393216
      Cols            =   11
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   "Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark         | Process No."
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
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   11
   End
   Begin XButtons.XButton cmdaddprocess 
      Height          =   315
      Left            =   4800
      TabIndex        =   21
      Top             =   5040
      Width           =   945
      _ExtentX        =   1667
      _ExtentY        =   556
      ForeColor       =   0
      Caption         =   "Add"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   265604
   End
   Begin XButtons.XButton cmdeleteprocess 
      Height          =   315
      Left            =   6720
      TabIndex        =   22
      Top             =   5040
      Width           =   945
      _ExtentX        =   1667
      _ExtentY        =   556
      ForeColor       =   0
      Caption         =   "Delete"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   265604
   End
   Begin SSLProd.allocation Allocation 
      Height          =   1575
      Left            =   10920
      TabIndex        =   26
      Tag             =   "PROD"
      Top             =   840
      Width           =   3255
      _ExtentX        =   3836
      _ExtentY        =   2778
   End
   Begin SSLProd.numtxt txtqty 
      Height          =   315
      Left            =   6600
      TabIndex        =   27
      Tag             =   "PROD"
      Top             =   2040
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   556
   End
   Begin SSLProd.numtxt txtQty2 
      Height          =   315
      Left            =   9480
      TabIndex        =   28
      Tag             =   "PROD"
      Top             =   2040
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   556
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridCycle 
      Height          =   2295
      Left            =   240
      TabIndex        =   34
      Top             =   6600
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   4048
      _Version        =   393216
      Rows            =   8
      RowHeightMin    =   500
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      FocusRect       =   2
      HighLight       =   2
      AllowUserResizing=   3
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
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin SSLProd.numtxt txtF026 
      Height          =   375
      Left            =   1680
      TabIndex        =   35
      Top             =   6120
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   661
   End
   Begin XButtons.XButton cmdcycle 
      Height          =   405
      Left            =   2640
      TabIndex        =   36
      Top             =   6120
      Width           =   2475
      _ExtentX        =   4366
      _ExtentY        =   714
      ForeColor       =   0
      Caption         =   "&Generate Process Cycle"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   265604
   End
   Begin SSLProd.numtxt txtF013 
      Height          =   315
      Left            =   3840
      TabIndex        =   41
      Top             =   2280
      Width           =   615
      _ExtentX        =   1085
      _ExtentY        =   556
   End
   Begin SSLProd.numtxt txtF007 
      Height          =   315
      Left            =   1560
      TabIndex        =   44
      Top             =   3240
      Width           =   615
      _ExtentX        =   1085
      _ExtentY        =   556
   End
   Begin SSLProd.datecontrol txtDate 
      Height          =   315
      Left            =   1560
      TabIndex        =   45
      Top             =   720
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin XButtons.XButton cmdEditProcess 
      Height          =   315
      Left            =   5760
      TabIndex        =   160
      Top             =   5040
      Width           =   945
      _ExtentX        =   1667
      _ExtentY        =   556
      ForeColor       =   0
      Caption         =   "Change"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   265604
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Raw Material Detail"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4920
      TabIndex        =   106
      Top             =   720
      Width           =   2295
   End
   Begin VB.Label lblcycleto 
      BackStyle       =   0  'Transparent
      Caption         =   "To"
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
      Left            =   10680
      TabIndex        =   55
      Top             =   5520
      Width           =   3495
   End
   Begin VB.Label lblcyclefrom 
      BackStyle       =   0  'Transparent
      Caption         =   "Multiple Cycle Start After Store"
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
      Left            =   5160
      TabIndex        =   53
      Top             =   5520
      Width           =   3495
   End
   Begin VB.Line Line6 
      X1              =   -360.811
      X2              =   14552.71
      Y1              =   6019.292
      Y2              =   6019.292
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Remark"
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
      Left            =   9480
      TabIndex        =   50
      Top             =   6360
      Width           =   1095
   End
   Begin VB.Line Line5 
      X1              =   9381.084
      X2              =   9381.084
      Y1              =   6019.292
      Y2              =   9751.254
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "(Press Double Click To Select Heat No.)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   11400
      TabIndex        =   49
      Top             =   5160
      Width           =   3015
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Heat No. Allotment"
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
      Left            =   9960
      TabIndex        =   47
      Top             =   2640
      Width           =   2295
   End
   Begin VB.Line Line4 
      X1              =   9862.165
      X2              =   9862.165
      Y1              =   2528.103
      Y2              =   5417.363
   End
   Begin VB.Label Label7 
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
      Left            =   240
      TabIndex        =   46
      Top             =   720
      Width           =   1695
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "(Pcs.)"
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
      Left            =   2760
      TabIndex        =   42
      Top             =   2280
      Width           =   975
   End
   Begin VB.Label lblDrawbench 
      BackStyle       =   0  'Transparent
      Caption         =   "Drawbench Store"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   240
      TabIndex        =   39
      Top             =   5520
      Width           =   3015
   End
   Begin VB.Label lblnoofcycle 
      BackStyle       =   0  'Transparent
      Caption         =   "No. of Cycle"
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
      Left            =   240
      TabIndex        =   37
      Top             =   6120
      Width           =   1575
   End
   Begin VB.Line Line3 
      X1              =   4570.272
      X2              =   14552.71
      Y1              =   2528.103
      Y2              =   2528.103
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Item Code"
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
      Left            =   4920
      TabIndex        =   33
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Item Name"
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
      Left            =   4920
      TabIndex        =   32
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label15 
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
      Left            =   10920
      TabIndex        =   31
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "Qty. (Kgs.)"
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
      Left            =   4920
      TabIndex        =   30
      Top             =   2040
      Width           =   1575
   End
   Begin VB.Label Label26 
      BackStyle       =   0  'Transparent
      Caption         =   "Qty. (Pcs.)"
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
      Left            =   8160
      TabIndex        =   29
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Process And Machine Planning"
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
      Left            =   4920
      TabIndex        =   23
      Top             =   2640
      Width           =   3735
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   14552.71
      Y1              =   5417.363
      Y2              =   5417.363
   End
   Begin VB.Line Line1 
      X1              =   4570.272
      X2              =   4570.272
      Y1              =   481.543
      Y2              =   5417.363
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   " Pcs."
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
      Left            =   2760
      TabIndex        =   13
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Total Kgs."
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
      Left            =   240
      TabIndex        =   12
      Top             =   1680
      Width           =   1455
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Work Order"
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
      Left            =   240
      TabIndex        =   10
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Lot Qty. (Kgs.)"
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
      Left            =   240
      TabIndex        =   9
      Top             =   2280
      Width           =   2055
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Total Lot."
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
      Left            =   2640
      TabIndex        =   8
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Label Label22 
      BackStyle       =   0  'Transparent
      Caption         =   "Lot No. From"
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
      TabIndex        =   7
      Top             =   3240
      Width           =   1215
   End
   Begin VB.Label Label23 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "To"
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
      Left            =   2160
      TabIndex        =   6
      Top             =   3240
      Width           =   375
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Lot Entry of Work Order"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   3375
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   14535
   End
End
Attribute VB_Name = "FrmLot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mtype As String, mYearCode As String, mwotype As String
    Dim i As Integer, mWoParent As String, rsFind As New ADODB.Recordset
    Dim rsItemCode As New ADODB.Recordset
    Dim mRow As Integer, mCol As Integer, mRowSel As Integer, mColSel As Integer
    Dim mSave As Boolean, mPrint As Boolean

Private Sub allocation_nextsetfocus()
    TxtQty.SetFocus
End Sub

Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        rsItemCode.CursorLocation = adUseClient
        rsItemCode.Open "select Name,Unit from ItemMaster where code='" & cmbItemCode.text & "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsItemCode.EOF = False Then
            cmbitemname.text = rsItemCode.Fields("name")
            'lblunit.Caption = rsItemCode.Fields("unit")
            Call allocation.GetData(cmbItemCode.text)
            allocation.GetFirstRow
        End If
        rsItemCode.Close
        '''jjjCollectHeatNo
    End If
End Sub

Private Sub cmbworkord_Click()
    If cmbworkord.text = "" Then Exit Sub
    mWoParent = gYearcode + Left(cmbworkord.text, 3) + "        " + Right(cmbworkord.text, 6)
    If FindValue("Select Srl from workorder where WOParent='" + mWoParent + "'") <> "" Then
        MsgBox "Dear " + gUser + ", Lot already created for this work Order", vbOKOnly + vbInfoBackground
        Exit Sub
    End If
    
    With rsFind
        OpenRsView rsFind, "WorkOrder", "Yearcode='" + gYearcode + "' and type+' '+srl='" + cmbworkord.text + "'", ""
        If .EOF = False Then
            txtfinishqty.text = !Qty
            txtfinishqty2.text = !Qty2
            'Call allocation.UnitConvertion(cmbitemcode.text, mType, mPrefix, mSrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, False)
        End If
        rsFind.Close
    End With
    
    Set rsFind = Nothing
    With rsFind
        OpenRsView rsFind, "AddonWO", "Yearcode='" + gYearcode + "' and type+' '+srl='" + cmbworkord.text + "'", ""
        If .EOF = False Then
            txtF005.GetData Val(!F005)
            txtF006.GetData Val(!F006)
            txtF007.GetData Val(!F007)
            txtF008.GetData Val(!F008)
        End If
        .Close
    End With
End Sub

Private Sub cmdaccept_Click()
    FrameAddon.Visible = False
End Sub

Private Sub cmdAcceptStandard_Click()
    'FrameStandardProcess.Visible = False
End Sub

Private Sub cmdaddon_Click()
    If FrameAddon.Visible = True Then
        FrameAddon.Visible = False
    Else
        FrameAddon.Move (Me.Width - FrameAddon.Width) / 2, (Me.Height - FrameAddon.Height) / 2
        FrameAddon.Visible = True
    End If
End Sub

Private Sub cmdaddprocess_Click()
    'frmpickdata.mRepCode = ""
    'frmpickdata.Tag = "WOProcess"
    'frmpickdata.mRepStr = "select processcode from processmaster order by processcode"
    'frmpickdata.Show vbModal
    'With frmpickdata
    '    If .Tag <> "" Then
    '        If GridProcess.TextMatrix(1, 1) <> "" Then
    '            GridProcess.Rows = GridProcess.Rows + 1
    '            i = GridProcess.Rows - 1
    '        Else
    '            i = 1
    '        End If
    '        GridProcess.TextMatrix(i, 2) = .Tag
    '        GridProcess.TextMatrix(i, 1) = i
    '    End If
    'End With
    'Unload frmpickdata
    With FrmMachinePlan
        
        .txtDely = ""
        .cmbMachine.ListIndex = -1
        .CmbProcess.ListIndex = -1
        .CmbStore.ListIndex = -1
        .txtTargetDate.Value = Date
        .txtQtyEqsn.text = ""
        .cmbPQty.ListIndex = -1
        .Show vbModal
        If .Tag <> "" Then
            'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark
            If GridProcess.Rows = 2 Then If GridProcess.TextMatrix(1, 1) = "" Then GridProcess.Rows = 1
            GridProcess.AddItem CStr(GridProcess.Rows) + vbTab _
                & .CmbProcess.text + vbTab _
                & .CmbProcess.text + vbTab _
                & FindValue("Select IsNull(Code,'') from Stores where Name='" + .CmbStore.text + "' And Branch='" + gBranch + "'") + vbTab _
                & .CmbStore.text + vbTab _
                & FindValue("Select IsNull(Code,'') from Machines where Name='" + .cmbMachine.text + "' and Branch='" + gBranch + "'") + vbTab _
                & .cmbMachine.text + vbTab _
                & MMddYY(.txtTargetDate.Value) + vbTab _
                & CStr(Val(.txtDely.text)) + vbTab _
                & .txtQtyEqsn.text + vbTab _
                & .cmbPQty.text
            GridProcess.FixedRows = 1
            
            If Val(.cmbPQty.text) <> 0 Then
                For i = 1 To GridCycle.Rows - 1
                    If i = Val(.cmbPQty.text) Then
                        GridCycle.TextMatrix(i, 8) = .cmbMachine.text
                    End If
                Next
            End If
            
        End If
    End With
End Sub

Private Sub cmdBatch_Click()
    CollectHeatNo
End Sub

Private Sub cmdcancel_Click()
    cmbworkord.Enabled = True
    GridLot.Rows = 1
    GridLot.Rows = 2
    GridLot.FixedRows = 1
    txtF005.GetData 0
    txtF006.GetData 0
    txtF007.GetData 0
    txtF008.GetData 0
End Sub

Private Sub cmdcycle_Click()
    If txtF026.text <= 0 Then
        txtF026.SetFocus
        Exit Sub
    End If
    If txtF026.text > 10 Then
        MsgBox "Dear User, Process cycle not accept greater then 10", vbOKOnly + vbInformation
        Exit Sub
    End If
    GridCycle.Rows = txtF026.text + 1
    FrmMachinePlan.cmbPQty.Clear
    For i = 1 To GridCycle.Rows - 1
        GridCycle.TextMatrix(i, 0) = i
        FrmMachinePlan.cmbPQty.AddItem CStr(i)
    Next
End Sub

Private Sub cmdEditProcess_Click()
    mRow = GridProcess.RowSel
    If mRow = 0 Then Exit Sub
    
    With FrmMachinePlan
        ComboDataSelect .CmbProcess, GridProcess.TextMatrix(mRow, 2)
        ComboDataSelect .cmbMachine, GridProcess.TextMatrix(mRow, 6)
        ComboDataSelect .CmbStore, GridProcess.TextMatrix(mRow, 4)
        .txtTargetDate.Value = GridProcess.TextMatrix(mRow, 7)
        .txtQtyEqsn.text = GridProcess.TextMatrix(mRow, 9)
        .txtDely.text = GridProcess.TextMatrix(mRow, 8)
        ComboDataSelect .cmbPQty, GridProcess.TextMatrix(mRow, 10)
        
        If GridProcess.TextMatrix(mRow, 6) = "" Then .cmbMachine.ListIndex = -1
        If GridProcess.TextMatrix(mRow, 4) = "" Then .CmbStore.ListIndex = -1
        
        .Show vbModal
        If .Tag <> "" Then
            GridProcess.TextMatrix(mRow, 1) = .CmbProcess.text
            GridProcess.TextMatrix(mRow, 2) = .CmbProcess.text
            GridProcess.TextMatrix(mRow, 3) = FindValue("Select IsNull(Code,'') from Stores where Name='" + .CmbStore.text + "' And Branch='" + gBranch + "'")
            GridProcess.TextMatrix(mRow, 4) = .CmbStore.text
            GridProcess.TextMatrix(mRow, 5) = FindValue("Select IsNull(Code,'') from Machines where Name='" + .cmbMachine.text + "' and Branch='" + gBranch + "'")
            GridProcess.TextMatrix(mRow, 6) = .cmbMachine.text
            GridProcess.TextMatrix(mRow, 7) = MMddYY(.txtTargetDate.Value)
            GridProcess.TextMatrix(mRow, 8) = CStr(Val(.txtDely.text))
            GridProcess.TextMatrix(mRow, 9) = .txtQtyEqsn.text
            GridProcess.TextMatrix(mRow, 10) = .cmbPQty.text
        End If
    End With
End Sub

Private Sub cmdeleteprocess_Click()
    With GridProcess
        If .Row = 0 Then Exit Sub
        mRow = .RowSel
        If .Rows = 2 Then
            .Rows = 1
            .Rows = 2
            .FixedRows = 1
        Else
            .RemoveItem (mRow)
            For i = 1 To GridProcess.Rows - 1
                GridProcess.TextMatrix(i, 1) = i
            Next
        End If
    End With
End Sub

Private Sub cmdexit_Click()
    Unload FrmMachinePlan
    Unload frmmain
End Sub

Private Sub cmdFetch_Click()
    If cmbworkord.text = "" Then Exit Sub
    Dim rsIndent As New ADODB.Recordset
    OpenRsView rsIndent, "IndentStk", "WoNumber Like '%" + cmbworkord.text + "%'"
    If rsIndent.EOF = False Then
        cmbItemCode.text = rsIndent!Code
        cmbitemcode_KeyPress 13
        allocation.PickDataFromTable rsIndent
    End If
    rsIndent.Close
End Sub

Private Sub cmdlot_Click()
    If txtF005.text <= 0 Or txtF006.text <= 0 Or txtF007.text <= 0 Or txtF008.text <= 0 Then
        MsgBox "Dear " + gUser + ", Please enter Lot Qty, Total Lot, From To Lot Qty Proper", vbOKOnly + vbInformation
        Exit Sub
    End If
    If txtF007.text > txtF008.text Then
        MsgBox "Dear " + gUser + ", Starting Lot no. not accept greater then Ending Lot No."
        txtF008.SetFocus
        Exit Sub
    End If
    Dim mkgs As Currency, mPcs As Currency
    With GridLot
        .Rows = 1
        Dim mRow As Integer
        For i = txtF007.text To txtF008.text
            .Rows = .Rows + 1
            mRow = .Rows - 1
            .TextMatrix(mRow, 1) = docnofillzero(Trim(Str(i)), 3)
            .TextMatrix(mRow, 2) = txtF005.text
            .TextMatrix(mRow, 3) = txtF013.text
        Next
        If .Rows > 1 Then .FixedRows = 1
    End With
    cmbworkord.Enabled = False
End Sub

Private Sub cmdSave_Click()
    'Checking if entry already exist..
    If FindValue("select srl from workorder where yearcode='" + gYearcode + "' and type='" + mtype + "' and (srl between '" + Right(cmbworkord.text, 4) + docnofillzero(Trim(txtF007.text), 3) + "' and '" + Right(cmbworkord.text, 4) + docnofillzero(Trim(txtF008.text), 3) + "')") <> "" Then
       MsgBox "Dear " + gUser + ", Lot entry for this workorder between this lot rage is already exist.." + Chr(13) + "You can't create new entry with same Lot No.", vbOKOnly + vbInformation
       Exit Sub
    End If
    
    Dim mTouchdate As String, mTouchdate1 As String, mRemark As String
    Dim mTouchValue As String, mTime As String, mFinishCode As String
    Dim rsWork As New ADODB.Recordset, msrl As String, mprefix As String
    
    rsWork.CursorLocation = adUseClient
    rsWork.Open "select getdate() as touchdate", CnnDatabase, adOpenStatic, adLockReadOnly
    mTouchdate = Format(rsWork!touchdate, "dd/mm/yyyy")
    mTouchValue = Format(rsWork!touchdate, "hh:mm:ss")
    mTouchValue = Mid(mTouchdate, 7, 4) + Mid(mTouchdate, 4, 2) + Mid(mTouchdate, 1, 2) + Mid(mTouchValue, 1, 2) + Mid(mTouchValue, 4, 2)
    mTouchdate = rsWork!touchdate
    mTouchdate1 = Format(rsWork!touchdate, "mm/dd/yyyy") + " " + Format(rsWork!touchdate, "hh:mm:ss")
    rsWork.Close
    
    'Lot wise Child workorder create
    Dim rsLot As New ADODB.Recordset
    If GridLot.TextMatrix(1, 1) = "" Then
        MsgBox "Not Lot selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mHeatNo As String, mAllotQty As Currency
    For i = 0 To GridHeat.Rows - 1
        GridHeat.Row = i
        GridHeat.Col = 0
        If GridHeat.CellBackColor = vbGreen Then
            mHeatNo = GridHeat.TextMatrix(i, 0)
            mAllotQty = Val(GridHeat.TextMatrix(i, 2))
        End If
    Next
    
    If mAllotQty = 0 Then
        MsgBox "Dear " + gUser + ", Heat no. wise qty. not allot. Can't Save...", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mFinalStore As String, n As Integer, m2ndCycle As String, m2ndCycleTo As String
    If cmbFinalStore.text <> "" And (mtype = "WSL" Or mtype = "WDL") Then mFinalStore = FindValue("select code from stores where name='" + cmbFinalStore.text + "' and branch='" + gBranch + "'")
    m2ndCycle = FindValue("Select IsNull(Code,'') from Stores where Branch='" + gBranch + "' And Name='" + cmb2ndCycle.text + "'")
    m2ndCycleTo = FindValue("Select IsNull(Code,'') from Stores where Branch='" + gBranch + "' And Name='" + cmb2ndCycleTo.text + "'")
    
    pointerglass
    CnnDatabase.BeginTrans
    
    DeleteData "", "delete from workorder where WoParent='" + mWoParent + "'"
    DeleteData "", "delete from addonwo   where yearcode='" + gYearcode + "' and type='" + mtype + "' and substring(srl,1,4)='" + Right(cmbworkord.text, 4) + "'"
    DeleteData "", "delete from WorkOrderProcess where yearcode='" + gYearcode + "' and type='" + mtype + "' and substring(srl,1,4)='" + Right(cmbworkord.text, 4) + "'"
    
    'Workorder
    OpenRsView rsWork, "WorkOrder", "yearcode='" + gYearcode + "' and type+' '+srl='" + cmbworkord.text + "'"
    If rsWork.RecordCount > 0 Then
        Label1.Caption = Label1.Caption
        Dim rsWoStk As New ADODB.Recordset, rsAddon As New ADODB.Recordset, rsWOProcess As New ADODB.Recordset
        Dim mNo As Integer, mfld As String, x As Integer, mX As Integer
        
        'rsWork!Srl + Trim(GridLot.TextMatrix(i, 1))
        'rsWork!Prefix
        'mType
        If FindValue("Select IsNull(WoNumber,'') from Stock where WoNumber='" + gYearcode + mtype + rsWork!Prefix + rsWork!srl + "'") <> "" Then
            MsgBox "Dear " + gUser + ", This work order is already selected in some Mfg & GTN entry. Can't Accept", vbOKOnly + vbInformation
            CnnDatabase.RollbackTrans
            Exit Sub
        End If
        
        mRemark = rsWork!Yearcode + rsWork!Branch + mtype + rsWork!Prefix + "~"
        
        For i = 1 To GridLot.Rows - 1
            mRemark = mRemark + rsWork!srl + Trim(GridLot.TextMatrix(i, 1)) + "^"
            If gEntrymode <> "Add" Then
                CnnDatabase.Execute "Delete from Workorder where YearCode='" + rsWork!Yearcode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + rsWork!Prefix + "' and Srl='" + rsWork!srl + Trim(GridLot.TextMatrix(i, 1)) + "'"
                CnnDatabase.Execute "Delete from WorkorderStk where YearCode='" + rsWork!Yearcode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + rsWork!Prefix + "' and Srl='" + rsWork!srl + Trim(GridLot.TextMatrix(i, 1)) + "'"
                CnnDatabase.Execute "Delete from WorkorderProcess where YearCode='" + rsWork!Yearcode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + rsWork!Prefix + "' and Srl='" + rsWork!srl + Trim(GridLot.TextMatrix(i, 1)) + "'"
            End If
        Next
        
        OpenRsAdd rsLot, "WorkOrder", ""
        OpenRsAdd rsWoStk, "WorkorderStk", ""
        With rsLot
            For i = 1 To GridLot.Rows - 1
                .AddNew
                NullValueChange rsLot
                !Party = rsWork!Party
                !Branch = rsWork!Branch
                !SubType = "WO"
                !Prefix = rsWork!Prefix
                mprefix = !Prefix
                !Code = rsWork!Code
                mFinishCode = !Code
                !wodate = rsWork!Docdate
                !Qty = Val(GridLot.TextMatrix(i, 2))
                !Qty2 = Val(GridLot.TextMatrix(i, 3))
                '!Unit = rsWork!Unit
                !Unit2 = rsWork!Unit2
                !Priority = "Low"
                !TouchValue = mTouchValue
                !AuthIds = gUser
                !zQty = Trim(Str(Val(GridLot.TextMatrix(i, 2))))
                !Docdate = txtDate.mDocDate
                !MainType = "IV"
                !Type = mtype
                !srl = rsWork!srl + Trim(GridLot.TextMatrix(i, 1))
                msrl = rsWork!srl + Trim(GridLot.TextMatrix(i, 1))
                !Wono = rsWork!Type + "/" + rsWork!srl + "/0"
                !WODesc = ""
                !WOParent = rsWork!Yearcode + rsWork!Type + rsWork!Prefix + rsWork!srl
                !ReqDate = rsWork!Docdate
                !Authorise = "A00"
                !WOAction = "A"
                !Yearcode = rsWork!Yearcode
                !HWSerial = rsWork!HWSerial
                !RevNo = "00001"
                For mX = 0 To rsWork.Fields.Count - 1
                    If UCase(Left(rsWork.Fields(mX).Name, 1)) = "X" Then
                        rsLot.Fields(mX) = rsWork.Fields(mX)
                    End If
                Next
                !HWSerial2 = rsWork!HWSerial2
                !RevDate = rsWork!Docdate
                !Pending = Val(GridLot.TextMatrix(i, 2))
                !DeliveryDate = rsWork!Docdate
                !EnteredBy = gUser
                !sno = ""
                !Narr = txtNarr.text
                !Remark = mRemark
                .Update
                
                'WorkorderStk Table Append
                rsWoStk.AddNew
                Call NullValueChange(rsWoStk)
                rsWoStk!Yearcode = gYearcode
                rsWoStk!MainType = "IV"
                rsWoStk!SubType = "WO"
                rsWoStk!Type = mtype
                rsWoStk!Prefix = mprefix
                rsWoStk!srl = rsWork!srl + Trim(GridLot.TextMatrix(i, 1))
                rsWoStk!Branch = gBranch
                rsWoStk!sno = "00001"
                rsWoStk!Code = cmbItemCode.text
                rsWoStk!Qty = TxtQty.text
                rsWoStk!Qty2 = txtqty2.text
                rsWoStk!Unit2 = "Pcs"
                rsWoStk!Unit = FindValue("Select Unit from ItemMaster where Code='" + cmbItemCode.text + "'")
                Call allocation.SaveData(rsWoStk)
                rsWoStk.Update
                
                'WorkorderProcess
                OpenRsAdd rsWOProcess, "", "select * from WorkOrderProcess where 1=2"
                For x = 1 To GridProcess.Rows - 1
                    If GridProcess.TextMatrix(x, 2) <> "" Then
                        With rsWOProcess
                            'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark
                            '                                               5
                            .AddNew
                            NullValueChange rsWOProcess
                            rsWOProcess!AuthIds = gUser
                            rsWOProcess!Authorise = "A00"
                            rsWOProcess!Branch = gBranch
                            rsWOProcess!Code = mFinishCode
                            rsWOProcess!Completed = 0
                            rsWOProcess!CompletedDate = txtDate.mDocDate
                            rsWOProcess!DeliveryDate = txtDate.mDocDate
                            rsWOProcess!Docdate = txtDate.mDocDate
                            rsWOProcess!HWSerial = gHWSerial
                            rsWOProcess!MainType = "IV"
                            rsWOProcess!Prefix = mprefix
                            rsWOProcess!Process = GridProcess.TextMatrix(x, 1)
                            rsWOProcess!ProcessType = FindValue("select ProcessType from processmaster where processcode='" + GridProcess.TextMatrix(x, 2) + "' and branch='" + gBranch + "'")
                            rsWOProcess!RevDate = txtDate.mDocDate
                            rsWOProcess!RevNo = "00001"
                            rsWOProcess!sno = Val(GridProcess.TextMatrix(x, 0))
                            rsWOProcess!srl = msrl
                            rsWOProcess!Store = GridProcess.TextMatrix(x, 3)
                            rsWOProcess!QtyEqsn = GridProcess.TextMatrix(x, 5)
                            rsWOProcess!Dely = Val(GridProcess.TextMatrix(x, 8))
                            rsWOProcess!TargetDate = GridProcess.TextMatrix(x, 7)
                            rsWOProcess!Narr = GridProcess.TextMatrix(x, 9)
                            'rsWoProcess!PQty = GridProcess.TextMatrix(X, 10)
                            rsWOProcess!PQty = Val(GridProcess.TextMatrix(x, 10))
                            rsWOProcess!SubType = "WO"
                            rsWOProcess!TouchValue = mTouchValue
                            rsWOProcess!Type = mtype
                            rsWOProcess!Yearcode = gYearcode
                            rsWOProcess!HWSerial2 = gHWSerial
                            rsWOProcess!EnteredBy = gUser
                            .Update
                        End With
                    End If
                Next
                rsWOProcess.Close
                
                'Addon Save
                OpenRsAdd rsAddon, "AddonWo", ""
                rsAddon.AddNew
                NullValueChange rsAddon
                rsAddon!Branch = gBranch
                rsAddon!Yearcode = gYearcode
                rsAddon!Type = mtype
                rsAddon!Prefix = mprefix
                rsAddon!srl = msrl
                rsAddon!Docdate = txtDate.mDocDate
                rsAddon!AuthIds = gUser
                rsAddon!Authorise = "A00"
                rsAddon!HWSerial = gHWSerial
                rsAddon!HWSerial2 = gHWSerial2
                rsAddon!EnteredBy = gUser
                rsAddon!F001 = txtfinishqty2.text 'Pcs of Pipe
                'Lot Detail
                rsAddon!F005 = txtF005.text 'Lot Qty in Kgs.
                rsAddon!F013 = txtF013.text 'Lot Qty in Pcs.
                rsAddon!F006 = txtF006.text 'Total Lot
                rsAddon!F007 = txtF007.text 'Start Lot No.
                rsAddon!F008 = txtF008.text 'End Lot No.
                'Add For STD Plant
                rsAddon!F020 = mHeatNo      'Heat No. allotment
                rsAddon!F014 = CStr(mAllotQty)
                rsAddon!F021 = mFinalStore  'Final Stage process of multiple cycle
                rsAddon!F022 = ""           'Current Process Stage Running
                rsAddon!F024 = m2ndCycle    'Multiple cycle start from
                rsAddon!F025 = m2ndCycleTo  'Multiple cycle start To
                
                'Addon Field
                rsAddon!F002 = txtaF002.text
                rsAddon!F003 = txtaF003.text
                rsAddon!F004 = txtaF004.text
                rsAddon!F009 = txtaF009.text
                rsAddon!F010 = txtaF010.text
                rsAddon!F011 = txtaF011.text
                rsAddon!F016 = txtaF016.text
                rsAddon!F017 = txtaF017.text
                
                rsAddon!F191 = txtaF191.text
                rsAddon!F192 = txtaF192.text
                rsAddon!F193 = txtaF193.text
                rsAddon!F195 = txtaF195.text
                
                If mtype = "WSL" Or mtype = "WTL" Or mtype = "WDL" Then
                    'No. of Cycle for SPD,STD Plant
                    rsAddon!F026 = txtF026.text 'No. of Cycle
                    mNo = 27
                    For n = 1 To GridCycle.Rows - 1
                        'For X = 1 To 6  'Change
                        For x = 1 To 8  'Add
                            rsAddon.Fields("F" + IIf(mNo < 100, "0", "") + Trim(Str(mNo))) = GridCycle.TextMatrix(n, x)
                            mNo = mNo + 1
                        Next
                        'For X = 7 To 11  'Change
                        For x = 9 To 11 'Add
                            rsAddon.Fields("F" + IIf(mNo < 100, "0", "") + Trim(Str(mNo))) = ""
                            mNo = mNo + 1
                        Next
                    Next
                ElseIf mtype = "WML" Then
                    'For MPD Plant
                    Dim mStore As String
                    
                    'Peeling Size
                    mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbPeelingStore.text + "'")
                    rsAddon!F151 = txtF151.text
                    rsAddon!F152 = txtF152.text
                    rsAddon!F153 = txtF153.text
                    rsAddon!F154 = txtF154.text
                    rsAddon!F159 = mStore
                    
                    'R.Bar Cutting Planning
                    mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbRBarCutting.text + "'")
                    rsAddon!F162 = txtF162.text
                    rsAddon!F163 = txtF163.text
                    rsAddon!F164 = txtF164.text
                    rsAddon!F166 = txtF166.text
                    rsAddon!F167 = txtF167.text
                    rsAddon!F168 = txtF168.text
                    rsAddon!F169 = mStore
                
                    'Hot Finish Size
                    mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbRBarCutting.text + "'")
                    rsAddon!F171 = txtF171.text
                    rsAddon!F173 = txtF173.text
                    rsAddon!F174 = txtF174.text
                    rsAddon!F174 = txtF175.text
                    rsAddon!F176 = txtF176.text
                    rsAddon!F177 = txtF177.text
                    rsAddon!F178 = txtF178.text
                    rsAddon!F179 = mStore
                    
                    'Final Size
                    mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbFinalSize.text + "'")
                    rsAddon!F181 = txtF181.text
                    rsAddon!F182 = txtF182.text
                    rsAddon!F183 = txtF183.text
                    rsAddon!F184 = txtF184.text
                    rsAddon!F185 = txtF185.text
                    rsAddon!F186 = txtF186.text
                    rsAddon!F187 = txtF187.text
                    rsAddon!F188 = txtF188.text
                    rsAddon!F189 = mStore
                End If
                
                'Standard Process And Final Size
                rsAddon!F201 = txtF201.text
                rsAddon!F202 = txtF202.text
                rsAddon!F203 = txtF203.text
                rsAddon!F204 = txtF204.text
                rsAddon!F205 = txtF205.text
                rsAddon!F206 = txtF206.text
                rsAddon!F207 = txtF207.text
                rsAddon!F208 = txtF208.text
                rsAddon!F209 = txtF209.text
                rsAddon!F210 = txtF210.text
                
                rsAddon.Update
                rsAddon.Close
                
            Next
        End With
        rsLot.Close
        rsWoStk.Close
    End If
    rsWork.Close
    
    'AuditTrail
    OpenRsAdd rsWork, "", "select * from " + gnTfatSet + ".dbo.AuditTrail where 1=2"
    With rsWork
        .AddNew
        NullValueChange rsWork
        !TouchValue = mTouchValue
        !Ids = gUser
        !EntryDate = mTouchdate
        !Type = mtype
        !Prefix = mprefix
        !srl = msrl
        !Docdate = txtDate.mDocDate
        !Amt = 0
        !Branch = gBranch
        !CompCode = gCompcode
        !Opmode = "A"
        !Party = ""
        !OptionName = "STD LotCreate "
        !WorkStation = "LotCreate"
        !Authorise = "A00"
        !AuthIds = gUser
        !HWSerial = gHWSerial
        .Update
    End With
    rsWork.Close
    
    CnnDatabase.CommitTrans
    
    cmdexit_Click
    
    pointerdefault
End Sub

Private Sub cmdStandard_Click()
    'FrameStandardProcess.Visible = True
End Sub

Private Sub Form_Load()
    txtDate.periodcheck = "YES"
    formcenter FrmLot
    mtype = gType
    mYearCode = gYearcode
    Dim mStoreName As String
    If mtype = "WPL" Then mwotype = "WRK": mStoreName = "WPD"
    If mtype = "WSL" Then mwotype = "WST": mStoreName = "STD"
    If mtype = "WML" Then mwotype = "WMK": mStoreName = "MPD"
    If mtype = "WDL" Then mwotype = "WDK"
    comboboxaddfromdata cmbworkord, "select type+' '+srl as Name from workorder where type='" + mwotype + "' order by type+srl", "Name"
    comboboxaddfromdata cmbItemCode, "Select Code from ItemMaster where Flag='L' order by Code", "Code"
    comboboxaddfromdata cmbitemname, "Select Name from ItemMaster where Flag='L' order by Name", "Name"
    
    'If mType = "WPL" Then
        comboboxaddfromdata CmbStore, "Select Name from Stores where Branch='" + gBranch + "' and name like '%" + mStoreName + "%' and name like '%Raw Material%' order by Name", "Name"
        CmbStore.Visible = True
    'End If
    
    If CmbStore.ListCount > 0 Then CmbStore.ListIndex = 0
    If mtype = "WSL" Or mtype = "WDL" Then
        comboboxaddfromdata cmbFinalStore, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        comboboxaddfromdata cmb2ndCycle, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        comboboxaddfromdata cmb2ndCycleTo, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
    ElseIf mtype = "WML" Then
        comboboxaddfromdata cmbPeelingStore, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        comboboxaddfromdata cmbFinalSize, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        comboboxaddfromdata cmbHotFinish, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        comboboxaddfromdata cmbRBarCutting, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        FrameMPD.Visible = True
    ElseIf mtype = "WPL" Then
        cmb2ndCycle.Visible = False
        cmb2ndCycleTo.Visible = False
        lblcyclefrom.Visible = False
        lblcycleto.Visible = False
        lblDrawbench.Visible = False
        cmbFinalStore.Visible = False
        GridCycle.Visible = False
        cmdcycle.Visible = False
        lblnoofcycle.Visible = False
        txtF026.Visible = False
    End If
    
    With GridLot
        .Rows = 2
        .Cols = 4
        .FixedCols = 1
        .TextMatrix(0, 1) = "LotNo"
        .TextMatrix(0, 2) = "(Kgs)"
        .TextMatrix(0, 3) = "(Pcs)"
        .ColWidth(0) = 0
        .ColWidth(1) = 800
        .ColWidth(2) = 1000
        .ColWidth(3) = 1000
    End With
    
    With GridProcess
        'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark
        .ColWidth(1) = 0
        .ColWidth(3) = 0
        .ColWidth(5) = 0
        .ColWidth(1) = 0
        .ColWidth(9) = 0
    End With
    
    With GridCycle
         .Rows = 2
         .FixedRows = 1
         .Cols = 9
         .TextMatrix(0, 0) = "Process"
         .TextMatrix(0, 1) = "Plug/Mandril"
         .TextMatrix(0, 2) = "DIE"
         .TextMatrix(0, 3) = "OD"
         .TextMatrix(0, 4) = "THK"
         .TextMatrix(0, 5) = "Nos."
         .TextMatrix(0, 6) = "Sent To"
         .TextMatrix(0, 7) = "Length"
         .TextMatrix(0, 8) = "Machine"
         
         .ColWidth(0) = 600
         .ColWidth(1) = 1000
         .ColWidth(2) = 1000
         .ColWidth(3) = 1000
         .ColWidth(4) = 1000
         .ColWidth(5) = 1000
         .ColWidth(6) = 2000
         .ColWidth(7) = 1000
         .ColWidth(8) = 2000
    End With
    txtDate.getdate Date
    If mtype = "WDL" Then lblDrawbench.Caption = "Pilgure Store"
    
    If mtype = "WSL" Then
        For i = 0 To cmbFinalStore.ListCount - 1
            cmbFinalStore.ListIndex = i
            If UCase(cmbFinalStore.text) = "STD-DRAWBENCH" Then
                Exit For
            End If
        Next
        
        For i = 0 To cmb2ndCycle.ListCount - 1
            cmb2ndCycle.ListIndex = i
            If UCase(cmb2ndCycle.text) = "STD-PICKLING" Then
                Exit For
            End If
        Next
        
        For i = 0 To cmb2ndCycleTo.ListCount - 1
            cmb2ndCycleTo.ListIndex = i
            If UCase(cmb2ndCycleTo.text) = "STD-COATING" Then
                Exit For
            End If
        Next
    End If
    
    SetAddon
    
    Load FrmMachinePlan
    
    If gEntrymode <> "Add" Then GetDataEdit
        
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    cmdexit_Click
End Sub

Private Sub gridcycle_DblClick()
    If GridCycle.ColSel < 1 Then Exit Sub
    mRowSel = GridCycle.RowSel
    mColSel = GridCycle.ColSel
    GridCycle.Col = mColSel
    GridCycle.Row = mRowSel
    txtCycle.Height = GridCycle.CellHeight
    txtCycle.Width = GridCycle.CellWidth
    txtCycle.Top = GridCycle.Top + GridCycle.CellTop
    txtCycle.Left = GridCycle.Left + GridCycle.CellLeft
    txtCycle.text = GridCycle.TextMatrix(mRowSel, mColSel)
    txtCycle.Visible = True
    txtCycle.SetFocus
End Sub

Private Sub GridHeat_DblClick()
    Dim n As Integer
    mRow = GridHeat.RowSel
    mCol = GridHeat.ColSel
    If mCol = 0 Then
        For i = 0 To GridHeat.Rows - 1
            If i <> mRow Then
                For n = 0 To GridHeat.Cols - 1
                    GridHeat.Row = i
                    GridHeat.Col = n
                    GridHeat.CellBackColor = vbWhite
                Next
            Else
                GridHeat.Row = i
                For n = 0 To GridHeat.Cols - 1
                    GridHeat.Row = i
                    GridHeat.Col = n
                    If GridHeat.CellBackColor = vbGreen Then
                        GridHeat.CellBackColor = vbWhite
                    Else
                        GridHeat.CellBackColor = vbGreen
                    End If
                Next
            End If
        Next
    ElseIf mCol = 2 Then
        GridHeat.Row = mRow
        GridHeat.Col = 2
        txtBatchQty.Move GridHeat.Left + GridHeat.CellLeft, GridHeat.Top + GridHeat.CellTop, GridHeat.CellWidth, GridHeat.CellHeight
        txtBatchQty.text = Val(GridHeat.TextMatrix(mRow, 2))
        txtBatchQty.Visible = True
        txtBatchQty.SetFocus
    End If
End Sub

Private Sub gridlot_DblClick()
    mRow = GridLot.RowSel
    mCol = GridLot.ColSel
    If Val(GridLot.TextMatrix(mRow, mCol)) <> 0 Then
        GridLot.Row = mRow
        GridLot.Col = mCol
        txtLot.text = Val(GridLot.TextMatrix(mRow, mCol))
        txtLot.Top = GridLot.Top + GridLot.CellTop
        txtLot.Left = GridLot.Left + GridLot.CellLeft
        txtLot.Height = GridLot.CellHeight
        txtLot.Width = GridLot.CellWidth
        txtLot.Visible = True
        txtLot.SetFocus
    End If
End Sub

Private Sub txtBatchQty_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        GridHeat.TextMatrix(mRow, 2) = Val(txtBatchQty.text)
        txtBatchQty.Visible = False
    End If
    numtxt KeyAscii, txtBatchQty
End Sub

Private Sub txtCycle_Change()
    GridCycle.TextMatrix(mRowSel, mColSel) = IIf(Trim(txtCycle.text) <> 0, txtCycle.text, "")
End Sub

Private Sub txtcycle_GotFocus()
    txtCycle.SelLength = Len(Trim(txtCycle.text))
End Sub

Private Sub txtcycle_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 38 Then
        If mRowSel > 1 Then
            GridCycle.RowSel = mRowSel - 1
            GridCycle.ColSel = mColSel
            gridcycle_DblClick
        End If
    ElseIf KeyCode = 40 Then
        If mRowSel < GridCycle.Rows - 1 Then
            GridCycle.RowSel = mRowSel + 1
            GridCycle.ColSel = mColSel
            gridcycle_DblClick
        End If
    ElseIf KeyCode = 37 Then
        If mColSel > 1 Then
            GridCycle.ColSel = mColSel - 1
            GridCycle.RowSel = mRowSel
            gridcycle_DblClick
        End If
    ElseIf KeyCode = 39 Then
        If mColSel < GridCycle.Cols - 1 Then
            GridCycle.ColSel = mColSel + 1
            GridCycle.RowSel = mRowSel
            gridcycle_DblClick
        End If
    End If
End Sub

Private Sub txtLot_nextsetfocus()
    GridLot.TextMatrix(mRow, mCol) = txtLot.text
    txtLot.Visible = False
End Sub

Private Sub txtCycle_KeyPress(KeyAscii As Integer)
    If InStr("6 1", CStr(mColSel)) = 0 Then numtxt KeyAscii, txtCycle
End Sub

Private Sub txtLot_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtLot.text) <> 0 Then GridLot.TextMatrix(mRow, mCol) = Val(txtLot.text)
        txtLot.Visible = False
    End If
End Sub

Private Sub txtLot_LostFocus()
    If IsNumeric(txtLot.text) = False Then
        MsgBox "Enter valid numeric figure", vbOKOnly + vbInformation
        txtLot.SetFocus
        Exit Sub
    End If
End Sub

Private Sub CollectHeatNo()
    If cmbItemCode.text = "" Or allocation.mblankgrid = True Then
        MsgBox gUser + ", Raw Material product code or Allocation not entered. Can't accept.", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If CmbStore.ListIndex = -1 Then
        MsgBox gUser + ", Raw Material Store not selected", vbOKOnly + vbInformation
        CmbStore.SetFocus
        Exit Sub
    End If
    
    Dim rsBatch As New ADODB.Recordset, mHeatNo As String, mStore As String
    
    GridHeat.FixedRows = 0: GridHeat.FixedCols = 0: GridHeat.Rows = 1
    GridHeat.Cols = 3
    mStore = FindValue("Select IsNull(Code,'') from Stores where Branch='" + gBranch + "' and Name='" + CmbStore.text + "'")
    
    Dim mAllotQty As Currency, mBatchQty As Currency
    rsBatch.CursorLocation = adUseClient
    rsBatch.Open "Select Code,Batch From Stock Where Code='" + cmbItemCode.text + "' And SubType in ('IC','RP','MP') And NotinStock=0 And QCDone=1 And Batch<>'' " + IIf(CmbStore.Visible = True, " and Store='" + mStore + "'", "") + " " + IIf(allocation.AllocationString("xLength") <> "", " And " + allocation.AllocationString("xLength"), "") + "  order by Batch", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsBatch.EOF = False Then
        rsBatch.MoveFirst
        Do While rsBatch.EOF = False
            mBatchQty = FindValue("Select IsNull(sum(Qty),0) from Stock where Code='" + rsBatch!Code + "' and Batch='" + rsBatch!Batch + "' and Store='" + mStore + "'")
            'Changed on 17-09-2010
            'mAllotQty = FindValue("Select IsNull(Sum(Cast(F014 as Money)),0) from AddonWo where Type='" + mType + "' and F020='" + rsBatch!Batch + "'")
            mAllotQty = FindValue("Select IsNull(Sum(Cast(F014 as Money)),0) from AddonWo where F020='" + rsBatch!Batch + "'")
                If (mBatchQty - mAllotQty) > 0 Then
                GridHeat.AddItem rsBatch!Batch + vbTab + CStr(mBatchQty - mAllotQty) + vbTab + CStr(mBatchQty - mAllotQty)
            End If
            rsBatch.MoveNext
        Loop
    End If
    rsBatch.Close
    If GridHeat.Rows = 1 Then GridHeat.Rows = 2
    GridHeat.FixedRows = 1
End Sub

Private Sub SetAddon()
    Dim NewControl As Object, mPlant As String
    For Each NewControl In Me.Controls
        If (TypeOf NewControl Is TextBox) Or (TypeOf NewControl Is Label) Then
            If NewControl.Tag = mtype Then
                NewControl.Visible = True
            End If
        End If
    Next
End Sub

Private Sub GetDataEdit()
    Dim mRemark As String, rsData As New ADODB.Recordset
    
    OpenRsView rsData, "WorkOrder", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
    If rsData.EOF = False Then
        gEntrymode = "Edit"
        Dim mNo As Integer, n As Integer, x As Integer
        ComboDataSelect cmbworkord, FindValue("Select IsNull(Type+' '+Srl,'') as mVal from workorder where YearCode+Type+Prefix+Srl='" + rsData!WOParent + "'")
        txtDate.getdate rsData!Docdate
        txtNarr.text = rsData!Narr
        mRemark = rsData!Remark
        txtfinishqty.text = rsData!Qty
        txtfinishqty2.text = rsData!Qty2
        
        Dim rsAddon As New ADODB.Recordset, rsStock As New ADODB.Recordset
        OpenRsView rsStock, "WorkOrderStk", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        If rsStock.EOF = False Then
            cmbItemCode.text = rsStock!Code
            cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where code='" + rsStock!Code + "'")
            'lblunit.Caption = rsItemCode.Fields("unit")
            Call allocation.GetData(cmbItemCode.text)
            
            allocation.PickDataFromTable rsStock
            TxtQty.GetData rsStock!Qty
            txtqty2.GetData rsStock!Qty2
        End If
        rsStock.Close
        
        OpenRsView rsAddon, "AddonWO", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "'"
        If rsAddon.EOF = False Then
            Dim NewControl As Variant
            For Each NewControl In Me.Controls
                'If TypeOf NewControl Is TextBox Then
                    Debug.Print NewControl.Name
                    If InStr("TXTF0 TXTF1 TXTF2 ", UCase(Left(NewControl.Name, 5))) <> 0 Or InStr("TXTAF0 TXTAF1 TXTAF2", UCase(Left(NewControl.Name, 6))) <> 0 Then
                        If UCase(Left(NewControl.Name, 5)) = "TXTAF" Then
                            If TypeOf NewControl Is numtxt Then
                                NewControl.GetData rsAddon.Fields("F" + Mid(NewControl.Name, 6)).Value
                            Else
                                NewControl.text = rsAddon.Fields("F" + Mid(NewControl.Name, 6)).Value
                            End If
                        Else
                            If TypeOf NewControl Is numtxt Then
                                NewControl.GetData rsAddon.Fields(Mid(NewControl.Name, 4)).Value
                            Else
                                NewControl.text = rsAddon.Fields(Mid(NewControl.Name, 4)).Value
                            End If
                        End If
                    End If
                'End If
            Next
            
            txtfinishqty2.text = rsAddon!F001 'Pcs of Pipe
            
            Dim mHeatNo As String
            mHeatNo = rsAddon!F020     'Heat No. allotment
            
            For i = 0 To GridHeat.Rows - 1
                If InStr(mHeatNo, GridHeat.text) <> 0 Then
                    GridHeat.Row = i
                    GridHeat.Col = 0
                    If GridHeat.CellBackColor = vbGreen Then
                        mHeatNo = GridHeat.TextMatrix(i, 0)
                    End If
                End If
            Next
            
            ComboDataSelect cmbFinalStore, FindValue("Select IsNull(Name,'') from Stores where Code='" + rsAddon!F021 + "' and Branch='" + gBranch + "'")
            ComboDataSelect cmb2ndCycle, FindValue("Select IsNull(Name,'') from Stores where Code='" + rsAddon!F024 + "' and Branch='" + gBranch + "'")
            ComboDataSelect cmb2ndCycleTo, FindValue("Select IsNull(Name,'') from Stores where Code='" + rsAddon!F025 + "' and Branch='" + gBranch + "'")
            
            If mtype = "WSL" Or mtype = "WTL" Or mtype = "WDL" Then
                'No. of Cycle for SPD,STD Plant
                txtF026.text = rsAddon!F026 'No. of Cycle
                
                GridCycle.Rows = Val(txtF026.text) + 1
                mNo = 27
                For n = 1 To GridCycle.Rows - 1
                    'For X = 1 To 6  'Change
                    For x = 1 To 8  'Add
                        GridCycle.TextMatrix(n, x) = rsAddon.Fields("F" + IIf(mNo < 100, "0", "") + Trim(Str(mNo)))
                        mNo = mNo + 1
                    Next
                    
                    For x = 9 To 11 'Add
                        mNo = mNo + 1
                    Next
                Next
            ElseIf mtype = "WML" Then
                'For MPD Plant
                'Dim mStore As String
            End If

        End If
        rsAddon.Close
        
        Dim rsWOProcess As New ADODB.Recordset
        OpenRsView rsWOProcess, "WorkOrderProcess", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Srl='" + gSrl + "' order by Sno"
        If rsWOProcess.EOF = False Then
            GridProcess.Rows = 1
            rsWOProcess.MoveFirst
            Do While rsWOProcess.EOF = False
                'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark
                '                                               5
                GridProcess.AddItem CStr(Val(rsWOProcess!sno)) + vbTab _
                    & rsWOProcess!Process + vbTab _
                    & rsWOProcess!Process + vbTab _
                    & rsWOProcess!Store + vbTab _
                    & FindValue("Select IsNull(Name,'') from Stores where Code='" + rsWOProcess!Store + "' and Branch='" + gBranch + "'") + vbTab _
                    & rsWOProcess!QtyEqsn + vbTab _
                    & FindValue("Select IsNull(Name,'') from Machines where Code='" + rsWOProcess!QtyEqsn + "' and Branch='" + gBranch + "'") + vbTab _
                    & MMddYY(rsWOProcess!TargetDate) + vbTab _
                    & CStr(rsWOProcess!Dely) + vbTab _
                    & rsWOProcess!Narr + vbTab _
                    & CStr(rsWOProcess!PQty)
                
                rsWOProcess.MoveNext
            Loop
            GridProcess.FixedRows = 1
        End If
        rsWOProcess.Close
    End If
    rsData.Close
    
    If InStr(mRemark, "~") <> 0 Then
        mRemark = Mid(mRemark, InStr(mRemark, "~") + 1)
        GridLot.Rows = 1
        OpenRsView rsData, "WorkOrder", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and CharIndex(Srl,'" + mRemark + "')<>0 order by Srl", , "Srl,Qty,Qty2"
        If rsData.EOF = False Then
            rsData.MoveFirst
            Do While rsData.EOF = False
                GridLot.AddItem "" + vbTab _
                    & Right(rsData!srl, 3) + vbTab _
                    & CStr(rsData!Qty) + vbTab _
                    & CStr(rsData!Qty2) + vbTab
                rsData.MoveNext
            Loop
            GridLot.FixedRows = 1
        End If
        rsData.Close
    End If
End Sub
