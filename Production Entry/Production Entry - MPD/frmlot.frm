VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmLot 
   BackColor       =   &H0070FAEF&
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   9825
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   14475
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
   ScaleWidth      =   14507.61
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton CmdWO 
      Caption         =   "WorkOrder Fetch"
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
      Left            =   3240
      TabIndex        =   298
      Top             =   720
      Width           =   2175
   End
   Begin VB.ComboBox CmbRefWo 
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
      Left            =   6480
      Style           =   2  'Dropdown List
      TabIndex        =   140
      Top             =   600
      Width           =   2775
   End
   Begin VB.TextBox txtItem 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   855
      Left            =   5880
      MultiLine       =   -1  'True
      TabIndex        =   86
      Top             =   1440
      Width           =   3375
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6615
      Left            =   120
      TabIndex        =   15
      Top             =   2400
      Width           =   13935
      _ExtentX        =   24580
      _ExtentY        =   11668
      _Version        =   393216
      Tabs            =   9
      Tab             =   2
      TabsPerRow      =   9
      TabHeight       =   880
      BackColor       =   12648447
      TabCaption(0)   =   "Lot Creation Detail"
      TabPicture(0)   =   "frmlot.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Shape5"
      Tab(0).Control(1)=   "Label10"
      Tab(0).Control(2)=   "txtNarr"
      Tab(0).Control(3)=   "Frame2"
      Tab(0).Control(4)=   "Frame3"
      Tab(0).ControlCount=   5
      TabCaption(1)   =   "Process"
      TabPicture(1)   =   "frmlot.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "cmbProcessF319"
      Tab(1).Control(1)=   "cmbProcessF320"
      Tab(1).Control(2)=   "cmbProcessF321"
      Tab(1).Control(3)=   "cmbProcessF322"
      Tab(1).Control(4)=   "cmbProcessF323"
      Tab(1).Control(5)=   "cmbProcessF324"
      Tab(1).Control(6)=   "cmbProcessF325"
      Tab(1).Control(7)=   "cmbProcessF326"
      Tab(1).Control(8)=   "cmbProcessF327"
      Tab(1).Control(9)=   "cmbProcessF328"
      Tab(1).Control(10)=   "cmbProcessF329"
      Tab(1).Control(11)=   "cmbProcessF330"
      Tab(1).Control(12)=   "cmbProcessF331"
      Tab(1).Control(13)=   "cmbProcessF332"
      Tab(1).Control(14)=   "cmbProcessF333"
      Tab(1).Control(15)=   "cmbProcess(19)"
      Tab(1).Control(16)=   "cmbProcess(18)"
      Tab(1).Control(17)=   "cmbProcess(17)"
      Tab(1).Control(18)=   "cmbProcess(16)"
      Tab(1).Control(19)=   "cmbProcess(15)"
      Tab(1).Control(20)=   "cmbProcess(14)"
      Tab(1).Control(21)=   "cmbProcess(13)"
      Tab(1).Control(22)=   "cmbProcess(12)"
      Tab(1).Control(23)=   "cmbProcess(11)"
      Tab(1).Control(24)=   "cmbProcess(10)"
      Tab(1).Control(25)=   "cmbProcess(9)"
      Tab(1).Control(26)=   "cmbProcess(8)"
      Tab(1).Control(27)=   "cmbProcess(7)"
      Tab(1).Control(28)=   "cmbProcess(6)"
      Tab(1).Control(29)=   "cmbProcess(5)"
      Tab(1).Control(30)=   "cmbProcess(4)"
      Tab(1).Control(31)=   "cmbProcess(3)"
      Tab(1).Control(32)=   "cmbProcess(2)"
      Tab(1).Control(33)=   "cmbProcess(1)"
      Tab(1).Control(34)=   "cmbProcess(0)"
      Tab(1).Control(35)=   "lblProcessCycleNo(21)"
      Tab(1).Control(36)=   "lblProcessCycleNo(22)"
      Tab(1).Control(37)=   "lblProcessCycleNo(24)"
      Tab(1).Control(38)=   "lblProcessCycleNo(25)"
      Tab(1).Control(39)=   "lblProcessCycleNo(20)"
      Tab(1).Control(40)=   "lblProcessCycleNo(26)"
      Tab(1).Control(41)=   "lblProcessCycleNo(27)"
      Tab(1).Control(42)=   "lblProcessCycleNo(28)"
      Tab(1).Control(43)=   "lblProcessCycleNo(29)"
      Tab(1).Control(44)=   "lblProcessCycleNo(30)"
      Tab(1).Control(45)=   "lblProcessCycleNo(31)"
      Tab(1).Control(46)=   "lblProcessCycleNo(32)"
      Tab(1).Control(47)=   "lblProcessCycleNo(33)"
      Tab(1).Control(48)=   "lblProcessCycleNo(34)"
      Tab(1).Control(49)=   "lblProcessCycleNo(35)"
      Tab(1).Control(50)=   "lblProcessCycleNo(19)"
      Tab(1).Control(51)=   "lblProcessCycleNo(18)"
      Tab(1).Control(52)=   "lblProcessCycleNo(17)"
      Tab(1).Control(53)=   "lblProcessCycleNo(16)"
      Tab(1).Control(54)=   "lblProcessCycleNo(15)"
      Tab(1).Control(55)=   "lblProcessCycleNo(14)"
      Tab(1).Control(56)=   "lblProcessCycleNo(13)"
      Tab(1).Control(57)=   "lblProcessCycleNo(12)"
      Tab(1).Control(58)=   "lblProcessCycleNo(11)"
      Tab(1).Control(59)=   "lblProcessCycleNo(10)"
      Tab(1).Control(60)=   "lblProcessCycleNo(9)"
      Tab(1).Control(61)=   "lblProcessCycleNo(8)"
      Tab(1).Control(62)=   "lblProcessCycleNo(7)"
      Tab(1).Control(63)=   "lblProcessCycleNo(6)"
      Tab(1).Control(64)=   "lblProcessCycleNo(5)"
      Tab(1).Control(65)=   "lblProcessCycleNo(4)"
      Tab(1).Control(66)=   "lblProcessCycleNo(3)"
      Tab(1).Control(67)=   "lblProcessCycleNo(2)"
      Tab(1).Control(68)=   "lblProcessCycleNo(1)"
      Tab(1).Control(69)=   "lblProcessCycleNo(0)"
      Tab(1).Control(70)=   "Shape6"
      Tab(1).ControlCount=   71
      TabCaption(2)   =   "Process Cycle"
      TabPicture(2)   =   "frmlot.frx":0038
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "Shape7"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).Control(1)=   "lblcycleto"
      Tab(2).Control(1).Enabled=   0   'False
      Tab(2).Control(2)=   "lblcyclefrom"
      Tab(2).Control(2).Enabled=   0   'False
      Tab(2).Control(3)=   "lblDrawbench"
      Tab(2).Control(3).Enabled=   0   'False
      Tab(2).Control(4)=   "Line6"
      Tab(2).Control(4).Enabled=   0   'False
      Tab(2).Control(5)=   "lblnoofcycle"
      Tab(2).Control(5).Enabled=   0   'False
      Tab(2).Control(6)=   "cmdcycle"
      Tab(2).Control(6).Enabled=   0   'False
      Tab(2).Control(7)=   "txtF026"
      Tab(2).Control(7).Enabled=   0   'False
      Tab(2).Control(8)=   "GridCycle"
      Tab(2).Control(8).Enabled=   0   'False
      Tab(2).Control(9)=   "cmb2ndCycleTo"
      Tab(2).Control(9).Enabled=   0   'False
      Tab(2).Control(10)=   "cmb2ndCycle"
      Tab(2).Control(10).Enabled=   0   'False
      Tab(2).Control(11)=   "cmbFinalStore"
      Tab(2).Control(11).Enabled=   0   'False
      Tab(2).Control(12)=   "txtCycle"
      Tab(2).Control(12).Enabled=   0   'False
      Tab(2).ControlCount=   13
      TabCaption(3)   =   "Raw Material Detail"
      TabPicture(3)   =   "frmlot.frx":0054
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Shape8"
      Tab(3).Control(1)=   "Label26"
      Tab(3).Control(2)=   "Label17"
      Tab(3).Control(3)=   "Label15"
      Tab(3).Control(4)=   "Label13"
      Tab(3).Control(5)=   "Label12"
      Tab(3).Control(6)=   "Label8"
      Tab(3).Control(7)=   "Label9"
      Tab(3).Control(8)=   "Label31"
      Tab(3).Control(9)=   "lblqty"
      Tab(3).Control(10)=   "GridHeat"
      Tab(3).Control(11)=   "Allocation"
      Tab(3).Control(12)=   "cmbitemname"
      Tab(3).Control(13)=   "cmbitemcode"
      Tab(3).Control(14)=   "cmdFetch"
      Tab(3).Control(15)=   "txtBatchQty"
      Tab(3).Control(16)=   "cmbStore"
      Tab(3).Control(17)=   "cmdBatch"
      Tab(3).Control(18)=   "TxtHeatNo"
      Tab(3).Control(19)=   "txtQty"
      Tab(3).Control(20)=   "txtQty2"
      Tab(3).ControlCount=   21
      TabCaption(4)   =   "."
      TabPicture(4)   =   "frmlot.frx":0070
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "txtF089"
      Tab(4).Control(1)=   "txtF100"
      Tab(4).Control(2)=   "txtF111"
      Tab(4).Control(3)=   "txtF122"
      Tab(4).Control(4)=   "FrameMPD"
      Tab(4).Control(5)=   "txtaF195"
      Tab(4).Control(6)=   "txtaF004"
      Tab(4).Control(7)=   "txtF078"
      Tab(4).Control(8)=   "txtF067"
      Tab(4).Control(9)=   "txtF056"
      Tab(4).Control(10)=   "txtF045"
      Tab(4).Control(11)=   "Shape9"
      Tab(4).Control(12)=   "Label73"
      Tab(4).Control(13)=   "Label72"
      Tab(4).Control(14)=   "Label71"
      Tab(4).Control(15)=   "Label70"
      Tab(4).Control(16)=   "Label14(12)"
      Tab(4).Control(17)=   "Label14(2)"
      Tab(4).Control(18)=   "Label69"
      Tab(4).Control(19)=   "Label68"
      Tab(4).Control(20)=   "Label67"
      Tab(4).Control(21)=   "Label66"
      Tab(4).ControlCount=   22
      TabCaption(5)   =   "Addon"
      TabPicture(5)   =   "frmlot.frx":008C
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "FrameAddon"
      Tab(5).Control(1)=   "Shape10"
      Tab(5).ControlCount=   2
      TabCaption(6)   =   "Flanges"
      TabPicture(6)   =   "frmlot.frx":00A8
      Tab(6).ControlEnabled=   0   'False
      Tab(6).Control(0)=   "txtF253"
      Tab(6).Control(1)=   "Picture2"
      Tab(6).Control(2)=   "txtF252"
      Tab(6).Control(3)=   "txtF251"
      Tab(6).Control(4)=   "txtF250"
      Tab(6).Control(5)=   "txtF249"
      Tab(6).Control(6)=   "txtF248"
      Tab(6).Control(7)=   "txtF247"
      Tab(6).Control(8)=   "txtF246"
      Tab(6).Control(9)=   "txtF245"
      Tab(6).Control(10)=   "txtF244"
      Tab(6).Control(11)=   "txtF243"
      Tab(6).Control(12)=   "Picture1"
      Tab(6).Control(13)=   "Label45(1)"
      Tab(6).Control(14)=   "Label33(1)"
      Tab(6).Control(15)=   "Label34(1)"
      Tab(6).Control(16)=   "Label36(1)"
      Tab(6).Control(17)=   "Label37(1)"
      Tab(6).Control(18)=   "Label38(1)"
      Tab(6).Control(19)=   "Label39(1)"
      Tab(6).Control(20)=   "Label40(1)"
      Tab(6).Control(21)=   "Label41(1)"
      Tab(6).Control(22)=   "Label42(1)"
      Tab(6).Control(23)=   "Label65(1)"
      Tab(6).Control(24)=   "Label65(0)"
      Tab(6).Control(25)=   "Label45(0)"
      Tab(6).Control(26)=   "Label42(0)"
      Tab(6).Control(27)=   "Label41(0)"
      Tab(6).Control(28)=   "Label40(0)"
      Tab(6).Control(29)=   "Label39(0)"
      Tab(6).Control(30)=   "Label38(0)"
      Tab(6).Control(31)=   "Label37(0)"
      Tab(6).Control(32)=   "Label36(0)"
      Tab(6).Control(33)=   "Label34(0)"
      Tab(6).Control(34)=   "Label33(0)"
      Tab(6).Control(35)=   "Label32"
      Tab(6).Control(36)=   "Shape1"
      Tab(6).ControlCount=   37
      TabCaption(7)   =   "Extra Addon"
      TabPicture(7)   =   "frmlot.frx":00C4
      Tab(7).ControlEnabled=   0   'False
      Tab(7).Control(0)=   "Picture3"
      Tab(7).ControlCount=   1
      TabCaption(8)   =   "Machine Planning"
      TabPicture(8)   =   "frmlot.frx":00E0
      Tab(8).ControlEnabled=   0   'False
      Tab(8).Control(0)=   "Picture4"
      Tab(8).ControlCount=   1
      Begin VB.PictureBox Picture4 
         Appearance      =   0  'Flat
         BackColor       =   &H0080FFFF&
         ForeColor       =   &H80000008&
         Height          =   5895
         Left            =   -74880
         ScaleHeight     =   5865
         ScaleWidth      =   13665
         TabIndex        =   357
         Top             =   600
         Width           =   13695
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridProcess 
            Height          =   1815
            Left            =   120
            TabIndex        =   358
            Top             =   240
            Width           =   13335
            _ExtentX        =   23521
            _ExtentY        =   3201
            _Version        =   393216
            Cols            =   11
            FixedCols       =   0
            RowHeightMin    =   350
            BackColorFixed  =   1752550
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
            Left            =   120
            TabIndex        =   359
            Top             =   2160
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
            ContainerID     =   133738
         End
         Begin XButtons.XButton cmdeleteprocess 
            Height          =   315
            Left            =   2040
            TabIndex        =   360
            Top             =   2160
            Width           =   825
            _ExtentX        =   1455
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
            ContainerID     =   133738
         End
         Begin XButtons.XButton cmdEditProcess 
            Height          =   315
            Left            =   1080
            TabIndex        =   361
            Top             =   2160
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
            ContainerID     =   133738
         End
      End
      Begin VB.ComboBox cmbProcessF319 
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
         ItemData        =   "frmlot.frx":00FC
         Left            =   -74160
         List            =   "frmlot.frx":00FE
         Style           =   2  'Dropdown List
         TabIndex        =   341
         Top             =   3240
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF320 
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
         ItemData        =   "frmlot.frx":0100
         Left            =   -70800
         List            =   "frmlot.frx":0102
         Style           =   2  'Dropdown List
         TabIndex        =   340
         Top             =   3240
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF321 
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
         ItemData        =   "frmlot.frx":0104
         Left            =   -67560
         List            =   "frmlot.frx":0106
         Style           =   2  'Dropdown List
         TabIndex        =   339
         Top             =   3240
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF322 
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
         ItemData        =   "frmlot.frx":0108
         Left            =   -64320
         List            =   "frmlot.frx":010A
         Style           =   2  'Dropdown List
         TabIndex        =   338
         Top             =   3240
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF323 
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
         ItemData        =   "frmlot.frx":010C
         Left            =   -74160
         List            =   "frmlot.frx":011F
         Style           =   2  'Dropdown List
         TabIndex        =   337
         Top             =   3720
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF324 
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
         ItemData        =   "frmlot.frx":0141
         Left            =   -70800
         List            =   "frmlot.frx":0154
         Style           =   2  'Dropdown List
         TabIndex        =   336
         Top             =   3720
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF325 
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
         ItemData        =   "frmlot.frx":0176
         Left            =   -67560
         List            =   "frmlot.frx":0189
         Style           =   2  'Dropdown List
         TabIndex        =   335
         Top             =   3720
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF326 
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
         ItemData        =   "frmlot.frx":01AB
         Left            =   -64320
         List            =   "frmlot.frx":01AD
         Style           =   2  'Dropdown List
         TabIndex        =   334
         Top             =   3720
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF327 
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
         ItemData        =   "frmlot.frx":01AF
         Left            =   -74160
         List            =   "frmlot.frx":01C2
         Style           =   2  'Dropdown List
         TabIndex        =   333
         Top             =   4200
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF328 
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
         ItemData        =   "frmlot.frx":01E4
         Left            =   -70800
         List            =   "frmlot.frx":01F7
         Style           =   2  'Dropdown List
         TabIndex        =   332
         Top             =   4200
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF329 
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
         ItemData        =   "frmlot.frx":0219
         Left            =   -67560
         List            =   "frmlot.frx":022C
         Style           =   2  'Dropdown List
         TabIndex        =   331
         Top             =   4200
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF330 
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
         ItemData        =   "frmlot.frx":024E
         Left            =   -64320
         List            =   "frmlot.frx":0261
         Style           =   2  'Dropdown List
         TabIndex        =   330
         Top             =   4200
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF331 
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
         ItemData        =   "frmlot.frx":0283
         Left            =   -74160
         List            =   "frmlot.frx":0296
         Style           =   2  'Dropdown List
         TabIndex        =   329
         Top             =   4680
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF332 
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
         ItemData        =   "frmlot.frx":02B8
         Left            =   -70800
         List            =   "frmlot.frx":02CB
         Style           =   2  'Dropdown List
         TabIndex        =   328
         Top             =   4680
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcessF333 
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
         ItemData        =   "frmlot.frx":02ED
         Left            =   -67560
         List            =   "frmlot.frx":0300
         Style           =   2  'Dropdown List
         TabIndex        =   327
         Top             =   4680
         Width           =   2775
      End
      Begin VB.PictureBox Picture3 
         Appearance      =   0  'Flat
         BackColor       =   &H0070FAEF&
         ForeColor       =   &H80000008&
         Height          =   5895
         Left            =   -74880
         ScaleHeight     =   5865
         ScaleWidth      =   13665
         TabIndex        =   287
         Top             =   633
         Width           =   13695
         Begin VB.TextBox txtF284 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   2400
            MaxLength       =   25
            TabIndex        =   306
            ToolTipText     =   "Add"
            Top             =   1920
            Width           =   1815
         End
         Begin VB.TextBox txtF283 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   2400
            MaxLength       =   25
            TabIndex        =   303
            ToolTipText     =   "Add"
            Top             =   480
            Width           =   1815
         End
         Begin VB.TextBox txtF282 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   8400
            MaxLength       =   25
            TabIndex        =   301
            ToolTipText     =   "Add"
            Top             =   1560
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox txtF281 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   2400
            MaxLength       =   25
            TabIndex        =   308
            ToolTipText     =   "Add"
            Top             =   3600
            Width           =   1815
         End
         Begin VB.TextBox txtF280 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   8400
            MaxLength       =   25
            TabIndex        =   296
            ToolTipText     =   "Add"
            Top             =   3000
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox txtF278 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   8400
            MaxLength       =   25
            TabIndex        =   293
            ToolTipText     =   "Add"
            Top             =   2520
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox txtF279 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   2400
            MaxLength       =   25
            TabIndex        =   309
            ToolTipText     =   "Add"
            Top             =   4680
            Width           =   1815
         End
         Begin VB.TextBox txtF276 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   8400
            MaxLength       =   25
            TabIndex        =   290
            ToolTipText     =   "Add"
            Top             =   2040
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox txtF277 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   2400
            MaxLength       =   25
            TabIndex        =   307
            ToolTipText     =   "Add"
            Top             =   2640
            Width           =   1815
         End
         Begin VB.TextBox txtF275 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   2400
            MaxLength       =   25
            TabIndex        =   305
            ToolTipText     =   "Add"
            Top             =   1200
            Width           =   1815
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "RLFinal Extra Qty in Kgs. "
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
            Index           =   46
            Left            =   360
            TabIndex        =   304
            Top             =   1920
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Prime Excess Extra Qty in Kgs. "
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
            Index           =   45
            Left            =   360
            TabIndex        =   302
            Top             =   360
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Extra Qty in %"
            Height          =   375
            Index           =   44
            Left            =   6480
            TabIndex        =   300
            Top             =   1560
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Peeling Scrap Extra Qty in Kgs. "
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   43
            Left            =   360
            TabIndex        =   299
            Top             =   3600
            Width           =   1815
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "BL Extra Qty in Kgs. "
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Index           =   42
            Left            =   360
            TabIndex        =   295
            Top             =   4680
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Extra Qty in %"
            Height          =   375
            Index           =   41
            Left            =   6480
            TabIndex        =   294
            Top             =   3000
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Scrap Extra Qty in Kgs. "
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
            Index           =   40
            Left            =   360
            TabIndex        =   292
            Top             =   2640
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Extra Qty in %"
            Height          =   375
            Index           =   39
            Left            =   6480
            TabIndex        =   291
            Top             =   2520
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "RL Inter Extra Qty in Kgs. "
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
            Index           =   38
            Left            =   360
            TabIndex        =   289
            Top             =   1200
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Extra Qty in %"
            Height          =   375
            Index           =   37
            Left            =   6480
            TabIndex        =   288
            Top             =   2040
            Visible         =   0   'False
            Width           =   1695
         End
      End
      Begin VB.Frame Frame3 
         Appearance      =   0  'Flat
         BackColor       =   &H0070FAEF&
         Caption         =   "Finish Detail"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   3375
         Left            =   -66720
         TabIndex        =   284
         Top             =   753
         Width           =   4935
         Begin VB.TextBox txtLotFinish 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   360
            TabIndex        =   285
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridLotFinish 
            Height          =   2655
            Left            =   240
            TabIndex        =   286
            Top             =   480
            Width           =   4455
            _ExtentX        =   7858
            _ExtentY        =   4683
            _Version        =   393216
            RowHeightMin    =   350
            BackColorFixed  =   1752550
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
      End
      Begin VB.Frame Frame2 
         Appearance      =   0  'Flat
         BackColor       =   &H0070FAEF&
         Caption         =   "Raw Material"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   3375
         Left            =   -74760
         TabIndex        =   271
         Top             =   753
         Width           =   6495
         Begin VB.TextBox txtLot 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   240
            TabIndex        =   272
            Top             =   2160
            Visible         =   0   'False
            Width           =   615
         End
         Begin SSLProd.numtxt txtF008 
            Height          =   315
            Left            =   2880
            TabIndex        =   273
            Top             =   1080
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF006 
            Height          =   315
            Left            =   5760
            TabIndex        =   274
            Top             =   600
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF005 
            Height          =   315
            Left            =   1800
            TabIndex        =   275
            Top             =   600
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
         End
         Begin XButtons.XButton cmdlot 
            Height          =   315
            Left            =   3600
            TabIndex        =   276
            Top             =   1080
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
            ContainerID     =   133646
         End
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridLot 
            Height          =   1695
            Left            =   240
            TabIndex        =   277
            Top             =   1560
            Width           =   4575
            _ExtentX        =   8070
            _ExtentY        =   2990
            _Version        =   393216
            RowHeightMin    =   350
            BackColorFixed  =   1752550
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
         Begin SSLProd.numtxt txtF013 
            Height          =   315
            Left            =   3600
            TabIndex        =   278
            Top             =   600
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
         End
         Begin SSLProd.numtxt txtF007 
            Height          =   315
            Left            =   1800
            TabIndex        =   279
            Top             =   1080
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
         End
         Begin VB.Label Label22 
            BackStyle       =   0  'Transparent
            Caption         =   "Lot Qty. (Kgs.)"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   323
            Top             =   600
            Width           =   1335
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "(Pcs.)"
            Height          =   375
            Left            =   2520
            TabIndex        =   283
            Top             =   600
            Width           =   975
         End
         Begin VB.Label Label21 
            BackStyle       =   0  'Transparent
            Caption         =   "Total Lot."
            Height          =   375
            Left            =   4680
            TabIndex        =   282
            Top             =   600
            Width           =   1215
         End
         Begin VB.Label Label22 
            BackStyle       =   0  'Transparent
            Caption         =   "Lot No. From"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   281
            Top             =   1080
            Width           =   1215
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "To"
            Height          =   375
            Left            =   2400
            TabIndex        =   280
            Top             =   1080
            Width           =   375
         End
      End
      Begin VB.TextBox txtQty2 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -69960
         Locked          =   -1  'True
         TabIndex        =   270
         Top             =   2553
         Width           =   1215
      End
      Begin VB.TextBox txtQty 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -72840
         Locked          =   -1  'True
         TabIndex        =   269
         Top             =   2553
         Width           =   1335
      End
      Begin VB.TextBox txtF089 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -68760
         TabIndex        =   264
         Top             =   4473
         Width           =   1935
      End
      Begin VB.TextBox txtF100 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -68760
         TabIndex        =   263
         Top             =   4953
         Width           =   1935
      End
      Begin VB.TextBox txtF111 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -68760
         TabIndex        =   262
         Top             =   5433
         Width           =   1935
      End
      Begin VB.TextBox txtF122 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -68760
         TabIndex        =   261
         Top             =   5913
         Width           =   1935
      End
      Begin VB.Frame FrameMPD 
         BackColor       =   &H0070FAEF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   3495
         Left            =   -74760
         TabIndex        =   215
         Top             =   753
         Visible         =   0   'False
         Width           =   12855
         Begin VB.ComboBox cmbPeelingStore 
            Height          =   360
            Left            =   2520
            Style           =   2  'Dropdown List
            TabIndex        =   244
            Top             =   720
            Width           =   2295
         End
         Begin VB.ComboBox cmbFinalSize 
            Height          =   360
            Left            =   2520
            Style           =   2  'Dropdown List
            TabIndex        =   243
            Top             =   3000
            Width           =   2295
         End
         Begin VB.ComboBox cmbHotFinish 
            Height          =   360
            Left            =   2520
            Style           =   2  'Dropdown List
            TabIndex        =   242
            Top             =   2400
            Width           =   2295
         End
         Begin VB.ComboBox cmbRBarCutting 
            Height          =   360
            Left            =   2520
            Style           =   2  'Dropdown List
            TabIndex        =   241
            Top             =   1800
            Width           =   2295
         End
         Begin VB.TextBox txtF188 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   11880
            TabIndex        =   240
            Top             =   3000
            Width           =   855
         End
         Begin VB.TextBox txtF182 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   6120
            TabIndex        =   239
            Top             =   3000
            Width           =   735
         End
         Begin VB.TextBox txtF183 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   7080
            TabIndex        =   238
            Top             =   3000
            Width           =   735
         End
         Begin VB.TextBox txtF184 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   8040
            TabIndex        =   237
            Top             =   3000
            Width           =   735
         End
         Begin VB.TextBox txtF185 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   9000
            TabIndex        =   236
            Top             =   3000
            Width           =   735
         End
         Begin VB.TextBox txtF186 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   9960
            TabIndex        =   235
            Top             =   3000
            Width           =   855
         End
         Begin VB.TextBox txtF187 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   11040
            TabIndex        =   234
            Top             =   3000
            Width           =   615
         End
         Begin VB.TextBox txtF181 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   5040
            TabIndex        =   233
            Top             =   3000
            Width           =   855
         End
         Begin VB.TextBox txtF178 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   11880
            TabIndex        =   232
            Top             =   2400
            Width           =   855
         End
         Begin VB.TextBox txtF173 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   7080
            TabIndex        =   231
            Top             =   2400
            Width           =   735
         End
         Begin VB.TextBox txtF174 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   8040
            TabIndex        =   230
            Top             =   2400
            Width           =   735
         End
         Begin VB.TextBox txtF175 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   9000
            TabIndex        =   229
            Top             =   2400
            Width           =   735
         End
         Begin VB.TextBox txtF176 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   9960
            TabIndex        =   228
            Top             =   2400
            Width           =   855
         End
         Begin VB.TextBox txtF177 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   11040
            TabIndex        =   227
            Top             =   2400
            Width           =   615
         End
         Begin VB.TextBox txtF171 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   5040
            TabIndex        =   226
            Top             =   2400
            Width           =   855
         End
         Begin VB.TextBox txtF168 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   11880
            TabIndex        =   225
            Top             =   1800
            Width           =   855
         End
         Begin VB.TextBox txtF162 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   6120
            TabIndex        =   224
            Top             =   1800
            Width           =   735
         End
         Begin VB.TextBox txtF163 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   7080
            TabIndex        =   223
            Top             =   1800
            Width           =   735
         End
         Begin VB.TextBox txtF164 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   8040
            TabIndex        =   222
            Top             =   1800
            Width           =   735
         End
         Begin VB.TextBox txtF166 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   9960
            TabIndex        =   221
            Top             =   1800
            Width           =   855
         End
         Begin VB.TextBox txtF167 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   11040
            TabIndex        =   220
            Top             =   1800
            Width           =   615
         End
         Begin VB.TextBox txtF154 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   10560
            TabIndex        =   219
            Top             =   720
            Width           =   1215
         End
         Begin VB.TextBox txtF153 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   9240
            TabIndex        =   218
            Top             =   720
            Width           =   1215
         End
         Begin VB.TextBox txtF152 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   7800
            TabIndex        =   217
            Top             =   720
            Width           =   1335
         End
         Begin VB.TextBox txtF151 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   6120
            TabIndex        =   216
            Top             =   720
            Width           =   1455
         End
         Begin VB.Label Label25 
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
            Height          =   375
            Index           =   3
            Left            =   120
            TabIndex        =   326
            Top             =   2400
            Width           =   1575
         End
         Begin VB.Label Label25 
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
            Height          =   495
            Index           =   2
            Left            =   120
            TabIndex        =   325
            Top             =   1680
            Width           =   1575
         End
         Begin VB.Label Label25 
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
            Index           =   1
            Left            =   120
            TabIndex        =   324
            Top             =   840
            Width           =   1575
         End
         Begin VB.Label Label27 
            BackStyle       =   0  'Transparent
            Caption         =   "Store"
            Height          =   255
            Index           =   5
            Left            =   3000
            TabIndex        =   260
            Top             =   360
            Width           =   1335
         End
         Begin VB.Label Label28 
            BackStyle       =   0  'Transparent
            Caption         =   "Store"
            Height          =   255
            Left            =   2760
            TabIndex        =   259
            Top             =   1320
            Width           =   1695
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
            TabIndex        =   258
            Top             =   360
            Width           =   1335
         End
         Begin VB.Label Label27 
            BackStyle       =   0  'Transparent
            Caption         =   "Final Peeling Size"
            Height          =   255
            Index           =   3
            Left            =   7800
            TabIndex        =   257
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
            TabIndex        =   256
            Top             =   120
            Width           =   1335
         End
         Begin VB.Label Label27 
            BackStyle       =   0  'Transparent
            Caption         =   "MINUS"
            Height          =   255
            Index           =   1
            Left            =   9480
            TabIndex        =   255
            Top             =   360
            Width           =   1335
         End
         Begin VB.Label Label27 
            BackStyle       =   0  'Transparent
            Caption         =   "Round Bar Size"
            Height          =   255
            Index           =   0
            Left            =   6120
            TabIndex        =   254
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
            TabIndex        =   253
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label35 
            BackStyle       =   0  'Transparent
            Caption         =   "Spec."
            Height          =   255
            Index           =   6
            Left            =   6240
            TabIndex        =   252
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label35 
            BackStyle       =   0  'Transparent
            Caption         =   "Grade"
            Height          =   255
            Index           =   5
            Left            =   7080
            TabIndex        =   251
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label35 
            BackStyle       =   0  'Transparent
            Caption         =   "OD"
            Height          =   255
            Index           =   4
            Left            =   8160
            TabIndex        =   250
            Top             =   1320
            Width           =   375
         End
         Begin VB.Label Label35 
            BackStyle       =   0  'Transparent
            Caption         =   "THK "
            Height          =   255
            Index           =   3
            Left            =   9000
            TabIndex        =   249
            Top             =   1320
            Width           =   375
         End
         Begin VB.Label Label35 
            BackStyle       =   0  'Transparent
            Caption         =   "Length "
            Height          =   375
            Index           =   2
            Left            =   9960
            TabIndex        =   248
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label35 
            BackStyle       =   0  'Transparent
            Caption         =   "Nos."
            Height          =   255
            Index           =   1
            Left            =   11160
            TabIndex        =   247
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label35 
            BackStyle       =   0  'Transparent
            Caption         =   "Type"
            Height          =   255
            Index           =   0
            Left            =   5280
            TabIndex        =   246
            Top             =   1320
            Width           =   735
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
            Index           =   0
            Left            =   120
            TabIndex        =   245
            Top             =   3000
            Width           =   1575
         End
         Begin VB.Shape Shape3 
            BackColor       =   &H0070FAEF&
            Height          =   3495
            Left            =   0
            Top             =   0
            Width           =   12855
         End
      End
      Begin VB.TextBox txtaF195 
         Appearance      =   0  'Flat
         Height          =   1680
         Left            =   -64440
         MultiLine       =   -1  'True
         TabIndex        =   213
         Tag             =   "WSL"
         ToolTipText     =   "Add"
         Top             =   4593
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.TextBox txtaF004 
         Appearance      =   0  'Flat
         Height          =   1560
         Left            =   -64440
         MultiLine       =   -1  'True
         TabIndex        =   211
         Tag             =   "WPL"
         ToolTipText     =   "Add"
         Top             =   4593
         Visible         =   0   'False
         Width           =   2895
      End
      Begin VB.TextBox txtF078 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -72840
         TabIndex        =   210
         Top             =   5913
         Width           =   1935
      End
      Begin VB.TextBox txtF067 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -72840
         TabIndex        =   208
         Top             =   5433
         Width           =   1935
      End
      Begin VB.TextBox txtF056 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -72840
         TabIndex        =   206
         Top             =   4953
         Width           =   1935
      End
      Begin VB.TextBox txtF045 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -72840
         TabIndex        =   204
         Top             =   4473
         Width           =   1935
      End
      Begin VB.TextBox txtF253 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -63000
         TabIndex        =   178
         Top             =   1433
         Width           =   1335
      End
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BackColor       =   &H0070FAEF&
         ForeColor       =   &H80000008&
         Height          =   1215
         Left            =   -74760
         ScaleHeight     =   1185
         ScaleWidth      =   13425
         TabIndex        =   201
         Top             =   4833
         Width           =   13455
         Begin VB.TextBox txtF267 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   3240
            TabIndex        =   192
            Top             =   600
            Width           =   1335
         End
         Begin VB.TextBox txtF266 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   2280
            TabIndex        =   191
            Top             =   600
            Width           =   735
         End
         Begin VB.TextBox txtF265 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   1200
            TabIndex        =   190
            Top             =   600
            Width           =   855
         End
         Begin VB.TextBox txtF264 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   120
            TabIndex        =   189
            Top             =   600
            Width           =   855
         End
         Begin VB.TextBox txtF273 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   11880
            TabIndex        =   198
            Top             =   600
            Width           =   1215
         End
         Begin VB.TextBox txtF268 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   4920
            TabIndex        =   193
            Top             =   600
            Width           =   855
         End
         Begin VB.TextBox txtF269 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   6000
            TabIndex        =   194
            Top             =   600
            Width           =   975
         End
         Begin VB.TextBox txtF270 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   7200
            TabIndex        =   195
            Top             =   600
            Width           =   855
         End
         Begin VB.TextBox txtF271 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   8520
            TabIndex        =   196
            Top             =   600
            Width           =   1215
         End
         Begin VB.TextBox txtF272 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   10080
            TabIndex        =   197
            Top             =   600
            Width           =   1215
         End
      End
      Begin VB.TextBox txtF252 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -64800
         TabIndex        =   177
         Top             =   1433
         Width           =   1215
      End
      Begin VB.TextBox txtF251 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -66240
         TabIndex        =   176
         Top             =   1433
         Width           =   1215
      End
      Begin VB.TextBox txtF250 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -67560
         TabIndex        =   175
         Top             =   1433
         Width           =   855
      End
      Begin VB.TextBox txtF249 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -68760
         TabIndex        =   174
         Top             =   1433
         Width           =   975
      End
      Begin VB.TextBox txtF248 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -69840
         TabIndex        =   173
         Top             =   1433
         Width           =   855
      End
      Begin VB.TextBox txtF247 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -70920
         TabIndex        =   172
         Top             =   1433
         Width           =   855
      End
      Begin VB.TextBox txtF246 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -71880
         TabIndex        =   171
         Top             =   1433
         Width           =   735
      End
      Begin VB.TextBox txtF245 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -72840
         TabIndex        =   170
         Top             =   1433
         Width           =   735
      End
      Begin VB.TextBox txtF244 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -73800
         TabIndex        =   169
         Top             =   1433
         Width           =   735
      End
      Begin VB.TextBox txtF243 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -74760
         TabIndex        =   168
         Top             =   1433
         Width           =   735
      End
      Begin VB.TextBox TxtHeatNo 
         Appearance      =   0  'Flat
         Height          =   375
         Left            =   -72840
         TabIndex        =   142
         Top             =   3753
         Width           =   2535
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F232"
         Height          =   360
         Index           =   19
         Left            =   -64320
         Style           =   2  'Dropdown List
         TabIndex        =   132
         Top             =   2790
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F231"
         Height          =   360
         Index           =   18
         Left            =   -67560
         Style           =   2  'Dropdown List
         TabIndex        =   130
         Top             =   2790
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F230"
         Height          =   360
         Index           =   17
         Left            =   -70800
         Style           =   2  'Dropdown List
         TabIndex        =   128
         Top             =   2790
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F229"
         Height          =   360
         Index           =   16
         Left            =   -74160
         Style           =   2  'Dropdown List
         TabIndex        =   126
         Top             =   2790
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F228"
         Height          =   360
         Index           =   15
         Left            =   -64320
         Style           =   2  'Dropdown List
         TabIndex        =   124
         Top             =   2310
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F227"
         Height          =   360
         Index           =   14
         Left            =   -67560
         Style           =   2  'Dropdown List
         TabIndex        =   122
         Top             =   2310
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F226"
         Height          =   360
         Index           =   13
         Left            =   -70800
         Style           =   2  'Dropdown List
         TabIndex        =   120
         Top             =   2310
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F225"
         Height          =   360
         Index           =   12
         Left            =   -74160
         Style           =   2  'Dropdown List
         TabIndex        =   118
         Top             =   2310
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F224"
         Height          =   360
         Index           =   11
         Left            =   -64320
         Style           =   2  'Dropdown List
         TabIndex        =   116
         Top             =   1830
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F223"
         Height          =   360
         Index           =   10
         Left            =   -67560
         Style           =   2  'Dropdown List
         TabIndex        =   114
         Top             =   1830
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F222"
         Height          =   360
         Index           =   9
         Left            =   -70800
         Style           =   2  'Dropdown List
         TabIndex        =   112
         Top             =   1830
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F221"
         Height          =   360
         Index           =   8
         Left            =   -74160
         Style           =   2  'Dropdown List
         TabIndex        =   110
         Top             =   1830
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F220"
         Height          =   360
         Index           =   7
         Left            =   -64320
         Style           =   2  'Dropdown List
         TabIndex        =   108
         Top             =   1350
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F219"
         Height          =   360
         Index           =   6
         Left            =   -67560
         Style           =   2  'Dropdown List
         TabIndex        =   106
         Top             =   1350
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F218"
         Height          =   360
         Index           =   5
         Left            =   -70800
         Style           =   2  'Dropdown List
         TabIndex        =   104
         Top             =   1350
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F217"
         Height          =   360
         Index           =   4
         Left            =   -74160
         Style           =   2  'Dropdown List
         TabIndex        =   102
         Top             =   1350
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F216"
         Height          =   360
         Index           =   3
         Left            =   -64320
         Style           =   2  'Dropdown List
         TabIndex        =   100
         Top             =   870
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F215"
         Height          =   360
         Index           =   2
         Left            =   -67560
         Style           =   2  'Dropdown List
         TabIndex        =   98
         Top             =   870
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F214"
         Height          =   360
         Index           =   1
         Left            =   -70800
         Style           =   2  'Dropdown List
         TabIndex        =   96
         Top             =   870
         Width           =   2775
      End
      Begin VB.ComboBox cmbProcess 
         DataField       =   "F213"
         Height          =   360
         Index           =   0
         ItemData        =   "frmlot.frx":0322
         Left            =   -74160
         List            =   "frmlot.frx":0329
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   94
         Top             =   870
         Width           =   2775
      End
      Begin VB.TextBox txtNarr 
         Appearance      =   0  'Flat
         Height          =   1575
         Left            =   -73560
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   87
         Top             =   4713
         Width           =   5295
      End
      Begin VB.CommandButton cmdBatch 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Pick Heat No."
         Height          =   375
         Left            =   -74520
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   5973
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.ComboBox cmbStore 
         Height          =   360
         Left            =   -72840
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   3273
         Visible         =   0   'False
         Width           =   4095
      End
      Begin VB.TextBox txtBatchQty 
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   -73800
         TabIndex        =   36
         Top             =   4353
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.CommandButton cmdFetch 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Fetch Detail From Indent"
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
         Left            =   -71640
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   1113
         Width           =   2295
      End
      Begin VB.ComboBox cmbitemcode 
         Height          =   360
         Left            =   -72840
         TabIndex        =   28
         Tag             =   "PROD"
         Top             =   1593
         Width           =   2655
      End
      Begin VB.ComboBox cmbitemname 
         Height          =   360
         Left            =   -72840
         TabIndex        =   27
         Tag             =   "PROD"
         Top             =   2073
         Width           =   4095
      End
      Begin VB.TextBox txtCycle 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Height          =   360
         Left            =   7200
         TabIndex        =   22
         Top             =   1713
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.ComboBox cmbFinalStore 
         Height          =   360
         Left            =   2520
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   753
         Width           =   2535
      End
      Begin VB.ComboBox cmb2ndCycle 
         Height          =   360
         Left            =   8640
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   753
         Width           =   1935
      End
      Begin VB.ComboBox cmb2ndCycleTo 
         Height          =   360
         Left            =   11400
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   753
         Width           =   1935
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridCycle 
         Height          =   3495
         Left            =   480
         TabIndex        =   23
         Top             =   2313
         Width           =   13095
         _ExtentX        =   23098
         _ExtentY        =   6165
         _Version        =   393216
         Rows            =   10
         RowHeightMin    =   500
         BackColorFixed  =   1752550
         BackColorSel    =   7404271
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
         Left            =   1920
         TabIndex        =   24
         Top             =   1713
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
      End
      Begin XButtons.XButton cmdcycle 
         Height          =   405
         Left            =   2880
         TabIndex        =   25
         Top             =   1713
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
         ContainerID     =   133742
      End
      Begin SSLProd.allocation Allocation 
         Height          =   1575
         Left            =   -68520
         TabIndex        =   30
         Tag             =   "PROD"
         Top             =   1353
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   2778
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridHeat 
         Height          =   1455
         Left            =   -74520
         TabIndex        =   39
         Top             =   4353
         Width           =   9390
         _ExtentX        =   16563
         _ExtentY        =   2566
         _Version        =   393216
         Cols            =   4
         FixedCols       =   0
         RowHeightMin    =   400
         BackColorFixed  =   1752550
         BackColorBkg    =   16777215
         WordWrap        =   -1  'True
         AllowUserResizing=   3
         Appearance      =   0
         FormatString    =   "Heat No.               |      Qty.        | Allot Qty.     "
         _NumberOfBands  =   1
         _Band(0).Cols   =   4
      End
      Begin VB.Frame FrameAddon 
         BackColor       =   &H0070FAEF&
         BorderStyle     =   0  'None
         Height          =   5655
         Left            =   -74640
         TabIndex        =   42
         Top             =   753
         Width           =   12855
         Begin VB.TextBox TxtF242 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   10440
            TabIndex        =   156
            ToolTipText     =   "Add"
            Top             =   4920
            Width           =   1815
         End
         Begin VB.TextBox TxtF241 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   10440
            TabIndex        =   153
            ToolTipText     =   "Add"
            Top             =   3840
            Width           =   1815
         End
         Begin VB.TextBox TxtF240 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   10440
            TabIndex        =   152
            ToolTipText     =   "Add"
            Top             =   3360
            Width           =   1815
         End
         Begin VB.TextBox TxtF239 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   10440
            TabIndex        =   151
            ToolTipText     =   "Add"
            Top             =   2880
            Width           =   1815
         End
         Begin VB.TextBox txtF238 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   144
            ToolTipText     =   "Add"
            Top             =   1440
            Width           =   1455
         End
         Begin VB.TextBox TxtF235 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   10440
            TabIndex        =   139
            ToolTipText     =   "Add"
            Top             =   2400
            Width           =   1815
         End
         Begin VB.TextBox txtF234 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   10440
            TabIndex        =   138
            ToolTipText     =   "Add"
            Top             =   1920
            Width           =   1815
         End
         Begin VB.TextBox txtF233 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   10440
            TabIndex        =   137
            ToolTipText     =   "Add"
            Top             =   1440
            Width           =   1815
         End
         Begin VB.TextBox txtULength 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   7800
            TabIndex        =   133
            ToolTipText     =   "Add"
            Top             =   4440
            Width           =   1335
         End
         Begin VB.TextBox txtF212 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   10440
            MaxLength       =   25
            TabIndex        =   90
            ToolTipText     =   "Add"
            Top             =   960
            Width           =   1815
         End
         Begin VB.TextBox txtF211 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   10440
            MaxLength       =   25
            TabIndex        =   89
            ToolTipText     =   "Add"
            Top             =   480
            Width           =   1815
         End
         Begin VB.TextBox txtaF017 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   1920
            TabIndex        =   62
            ToolTipText     =   "Add"
            Top             =   4560
            Width           =   2535
         End
         Begin VB.TextBox txtaF016 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   1920
            TabIndex        =   61
            ToolTipText     =   "Add"
            Top             =   3960
            Width           =   2535
         End
         Begin VB.TextBox txtaF011 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   1920
            TabIndex        =   60
            ToolTipText     =   "Add"
            Top             =   3480
            Width           =   2535
         End
         Begin VB.TextBox txtaF010 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   1920
            TabIndex        =   59
            ToolTipText     =   "Add"
            Top             =   2520
            Width           =   2535
         End
         Begin VB.TextBox txtaF003 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   1920
            TabIndex        =   58
            Tag             =   "WPL"
            ToolTipText     =   "Add"
            Top             =   1440
            Visible         =   0   'False
            Width           =   2535
         End
         Begin VB.TextBox txtaF002 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   1920
            TabIndex        =   57
            Tag             =   "WPL"
            ToolTipText     =   "Add"
            Top             =   5040
            Visible         =   0   'False
            Width           =   2535
         End
         Begin VB.TextBox txtaF009 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   1920
            TabIndex        =   56
            Tag             =   "WPL"
            ToolTipText     =   "Add"
            Top             =   3000
            Visible         =   0   'False
            Width           =   2535
         End
         Begin VB.TextBox txtaF191 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   1920
            TabIndex        =   55
            Tag             =   "WSL"
            ToolTipText     =   "Add"
            Top             =   240
            Width           =   2535
         End
         Begin VB.TextBox txtaF192 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   1920
            TabIndex        =   54
            ToolTipText     =   "Add"
            Top             =   840
            Visible         =   0   'False
            Width           =   2535
         End
         Begin VB.TextBox txtaF193 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   1920
            TabIndex        =   53
            Tag             =   "WSL"
            ToolTipText     =   "Add"
            Top             =   1440
            Visible         =   0   'False
            Width           =   2535
         End
         Begin VB.TextBox txtF201 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   52
            ToolTipText     =   "Add"
            Top             =   480
            Width           =   1455
         End
         Begin VB.TextBox txtF202 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   51
            ToolTipText     =   "Add"
            Top             =   960
            Width           =   1455
         End
         Begin VB.TextBox txtF203 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   50
            ToolTipText     =   "Add"
            Top             =   1920
            Width           =   1455
         End
         Begin VB.TextBox txtF204 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   49
            ToolTipText     =   "Add"
            Top             =   2400
            Width           =   1455
         End
         Begin VB.TextBox txtF205 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   48
            ToolTipText     =   "Add"
            Top             =   2880
            Width           =   1455
         End
         Begin VB.TextBox txtF206 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   47
            ToolTipText     =   "Add"
            Top             =   3360
            Width           =   1455
         End
         Begin VB.TextBox txtF207 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   46
            ToolTipText     =   "Add"
            Top             =   3840
            Width           =   1455
         End
         Begin VB.TextBox txtF208 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   45
            ToolTipText     =   "Add"
            Top             =   4440
            Width           =   1455
         End
         Begin VB.TextBox txtF209 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   44
            ToolTipText     =   "Add"
            Top             =   4850
            Width           =   1455
         End
         Begin VB.TextBox txtF210 
            Appearance      =   0  'Flat
            Height          =   360
            Left            =   6240
            TabIndex        =   43
            ToolTipText     =   "Add"
            Top             =   5280
            Width           =   1455
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "R.M.Inspection No."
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
            Index           =   36
            Left            =   8280
            TabIndex        =   157
            Top             =   4920
            Width           =   1935
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "No of Coil"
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
            Index           =   35
            Left            =   0
            TabIndex        =   155
            Top             =   5040
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "T M No."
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
            Index           =   34
            Left            =   0
            TabIndex        =   154
            Tag             =   "WPL"
            Top             =   3000
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Req. Weight Per Pcs (Finish)"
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
            Index           =   33
            Left            =   8280
            TabIndex        =   150
            Top             =   3840
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Req. Weight Per Pcs (RM)"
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
            Index           =   32
            Left            =   8280
            TabIndex        =   149
            Top             =   3240
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Q A Del. Date"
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
            Left            =   8280
            TabIndex        =   148
            Top             =   2880
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "No of Draw"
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
            Index           =   31
            Left            =   0
            TabIndex        =   147
            Top             =   840
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "No of Draw"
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
            Index           =   30
            Left            =   0
            TabIndex        =   146
            Tag             =   "WSL"
            Top             =   840
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Qty (Meters)"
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
            Index           =   29
            Left            =   4920
            TabIndex        =   145
            Top             =   1440
            Width           =   1335
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "EL / RL"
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
            Index           =   28
            Left            =   8280
            TabIndex        =   136
            Top             =   2400
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "AVG / MIN"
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
            Index           =   27
            Left            =   8280
            TabIndex        =   135
            Top             =   1920
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Finish Kgs"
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
            Index           =   26
            Left            =   8280
            TabIndex        =   134
            Top             =   1440
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Extra Qty in %"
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
            Index           =   25
            Left            =   8280
            TabIndex        =   92
            Top             =   960
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "Extra Qty in Kgs. "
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
            Index           =   24
            Left            =   8280
            TabIndex        =   91
            Top             =   480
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
            Left            =   0
            TabIndex        =   83
            Top             =   4560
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
            Left            =   0
            TabIndex        =   82
            Top             =   3960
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
            Left            =   0
            TabIndex        =   81
            Top             =   3480
            Width           =   1695
         End
         Begin VB.Label Label14 
            BackStyle       =   0  'Transparent
            Caption         =   "To Make Lot"
            Height          =   15
            Index           =   5
            Left            =   0
            TabIndex        =   80
            Top             =   0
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
            Left            =   0
            TabIndex        =   79
            Top             =   2520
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
            Left            =   0
            TabIndex        =   78
            Tag             =   "WPL"
            Top             =   -240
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
            Left            =   0
            TabIndex        =   77
            Tag             =   "WPL"
            Top             =   1440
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
            Left            =   0
            TabIndex        =   76
            Tag             =   "WSL"
            Top             =   -480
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
            Left            =   0
            TabIndex        =   75
            Tag             =   "WSL"
            Top             =   240
            Width           =   1695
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
            Left            =   0
            TabIndex        =   74
            Tag             =   "WSL"
            Top             =   1440
            Visible         =   0   'False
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
            Left            =   4920
            TabIndex        =   73
            Top             =   0
            Width           =   3975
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
            Left            =   4920
            TabIndex        =   72
            Top             =   480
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
            Left            =   4920
            TabIndex        =   71
            Top             =   960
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
            Left            =   4920
            TabIndex        =   70
            Top             =   1920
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
            Left            =   4920
            TabIndex        =   69
            Top             =   2400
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
            Left            =   4920
            TabIndex        =   68
            Top             =   2880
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
            Left            =   4920
            TabIndex        =   67
            Top             =   3360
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
            Left            =   4920
            TabIndex        =   66
            Top             =   3840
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
            Left            =   4920
            TabIndex        =   65
            Top             =   4440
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
            Left            =   4920
            TabIndex        =   64
            Top             =   4800
            Width           =   1695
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
            Left            =   4920
            TabIndex        =   63
            Top             =   5280
            Width           =   1695
         End
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BackColor       =   &H0070FAEF&
         ForeColor       =   &H80000008&
         Height          =   615
         Left            =   -74760
         ScaleHeight     =   585
         ScaleWidth      =   13425
         TabIndex        =   200
         Top             =   3150
         Width           =   13455
         Begin VB.TextBox txtF262 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   10080
            TabIndex        =   187
            Top             =   120
            Width           =   1215
         End
         Begin VB.TextBox txtF261 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   8520
            TabIndex        =   186
            Top             =   120
            Width           =   1215
         End
         Begin VB.TextBox txtF260 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   7200
            TabIndex        =   185
            Top             =   120
            Width           =   855
         End
         Begin VB.TextBox txtF259 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   6000
            TabIndex        =   184
            Top             =   120
            Width           =   975
         End
         Begin VB.TextBox txtF258 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   4920
            TabIndex        =   183
            Top             =   120
            Width           =   855
         End
         Begin VB.TextBox txtF263 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   11880
            TabIndex        =   188
            Top             =   120
            Width           =   1215
         End
         Begin VB.TextBox txtF254 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   120
            TabIndex        =   179
            Top             =   120
            Width           =   855
         End
         Begin VB.TextBox txtF255 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   1200
            TabIndex        =   180
            Top             =   120
            Width           =   855
         End
         Begin VB.TextBox txtF256 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   2280
            TabIndex        =   181
            Top             =   120
            Width           =   735
         End
         Begin VB.TextBox txtF257 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   3240
            TabIndex        =   182
            Top             =   120
            Width           =   1335
         End
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "33"
         Height          =   255
         Index           =   21
         Left            =   -74520
         TabIndex        =   356
         Top             =   4680
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "29"
         Height          =   255
         Index           =   22
         Left            =   -74520
         TabIndex        =   355
         Top             =   4200
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "25"
         Height          =   255
         Index           =   24
         Left            =   -74520
         TabIndex        =   354
         Top             =   3720
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "21"
         Height          =   255
         Index           =   25
         Left            =   -74520
         TabIndex        =   353
         Top             =   3240
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "35"
         Height          =   255
         Index           =   20
         Left            =   -67920
         TabIndex        =   352
         Top             =   4680
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "34"
         Height          =   255
         Index           =   26
         Left            =   -71280
         TabIndex        =   351
         Top             =   4680
         Width           =   375
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "32"
         Height          =   255
         Index           =   27
         Left            =   -64680
         TabIndex        =   350
         Top             =   4200
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "31"
         Height          =   255
         Index           =   28
         Left            =   -67920
         TabIndex        =   349
         Top             =   4200
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "30"
         Height          =   255
         Index           =   29
         Left            =   -71280
         TabIndex        =   348
         Top             =   4200
         Width           =   375
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "28"
         Height          =   255
         Index           =   30
         Left            =   -64680
         TabIndex        =   347
         Top             =   3720
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "27"
         Height          =   255
         Index           =   31
         Left            =   -67920
         TabIndex        =   346
         Top             =   3720
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "26"
         Height          =   255
         Index           =   32
         Left            =   -71280
         TabIndex        =   345
         Top             =   3720
         Width           =   375
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "23"
         Height          =   255
         Index           =   33
         Left            =   -67920
         TabIndex        =   344
         Top             =   3240
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "22"
         Height          =   255
         Index           =   34
         Left            =   -71280
         TabIndex        =   343
         Top             =   3240
         Width           =   375
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "24"
         Height          =   255
         Index           =   35
         Left            =   -64680
         TabIndex        =   342
         Top             =   3240
         Width           =   255
      End
      Begin VB.Label Label45 
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL MAXIMUM"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   1
         Left            =   -69600
         TabIndex        =   322
         Top             =   4320
         Width           =   2295
      End
      Begin VB.Label Label33 
         BackStyle       =   0  'Transparent
         Caption         =   "Size (OD)"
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
         Index           =   1
         Left            =   -74520
         TabIndex        =   321
         Top             =   2520
         Width           =   495
      End
      Begin VB.Label Label34 
         BackStyle       =   0  'Transparent
         Caption         =   "BORE"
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
         Index           =   1
         Left            =   -73320
         TabIndex        =   320
         Top             =   2640
         Width           =   495
      End
      Begin VB.Label Label36 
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
         Height          =   255
         Index           =   1
         Left            =   -72240
         TabIndex        =   319
         Top             =   2640
         Width           =   375
      End
      Begin VB.Label Label37 
         BackStyle       =   0  'Transparent
         Caption         =   "DRILL HOLE"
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
         Index           =   1
         Left            =   -71280
         TabIndex        =   318
         Top             =   2520
         Width           =   735
      End
      Begin VB.Label Label38 
         BackStyle       =   0  'Transparent
         Caption         =   "PCD"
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
         Index           =   1
         Left            =   -69840
         TabIndex        =   317
         Top             =   2640
         Width           =   495
      End
      Begin VB.Label Label39 
         BackStyle       =   0  'Transparent
         Caption         =   "HUB DIA"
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
         Index           =   1
         Left            =   -68760
         TabIndex        =   316
         Top             =   2640
         Width           =   975
      End
      Begin VB.Label Label40 
         BackStyle       =   0  'Transparent
         Caption         =   "HUB LENGTH"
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
         Index           =   1
         Left            =   -67560
         TabIndex        =   315
         Top             =   2520
         Width           =   975
      End
      Begin VB.Label Label41 
         BackStyle       =   0  'Transparent
         Caption         =   "RAISE FACE DIA"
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
         Index           =   1
         Left            =   -66240
         TabIndex        =   314
         Top             =   2520
         Width           =   975
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label42 
         BackStyle       =   0  'Transparent
         Caption         =   "RAISE FACE LENGTH"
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
         Index           =   1
         Left            =   -64680
         TabIndex        =   313
         Top             =   2520
         Width           =   1215
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label65 
         BackStyle       =   0  'Transparent
         Caption         =   "SOCKET DEPTH RING"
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
         Index           =   1
         Left            =   -62880
         TabIndex        =   312
         Top             =   2520
         Width           =   1215
         WordWrap        =   -1  'True
      End
      Begin VB.Shape Shape9 
         BackColor       =   &H0070FAEF&
         BackStyle       =   1  'Opaque
         Height          =   5775
         Left            =   -74880
         Top             =   633
         Width           =   13695
      End
      Begin VB.Label lblqty 
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   -68280
         TabIndex        =   297
         Top             =   3273
         Width           =   1575
      End
      Begin VB.Label Label73 
         BackStyle       =   0  'Transparent
         Caption         =   "Pilger No. 5"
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
         Left            =   -70440
         TabIndex        =   268
         Top             =   4473
         Width           =   1215
      End
      Begin VB.Label Label72 
         BackStyle       =   0  'Transparent
         Caption         =   "Pilger No. 6"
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
         Left            =   -70440
         TabIndex        =   267
         Top             =   4953
         Width           =   1215
      End
      Begin VB.Label Label71 
         BackStyle       =   0  'Transparent
         Caption         =   "Pilger No. 7"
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
         Left            =   -70440
         TabIndex        =   266
         Top             =   5433
         Width           =   1215
      End
      Begin VB.Label Label70 
         BackStyle       =   0  'Transparent
         Caption         =   "Pilger No. 8"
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
         Left            =   -70440
         TabIndex        =   265
         Top             =   5913
         Width           =   1215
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
         Height          =   615
         Index           =   12
         Left            =   -65880
         TabIndex        =   214
         Tag             =   "WSL"
         Top             =   4593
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
         Left            =   -65880
         TabIndex        =   212
         Tag             =   "WPL"
         Top             =   4593
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label Label69 
         BackStyle       =   0  'Transparent
         Caption         =   "Pilger No. 4"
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
         Left            =   -74520
         TabIndex        =   209
         Top             =   5913
         Width           =   1215
      End
      Begin VB.Label Label68 
         BackStyle       =   0  'Transparent
         Caption         =   "Pilger No. 3"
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
         Left            =   -74520
         TabIndex        =   207
         Top             =   5433
         Width           =   1215
      End
      Begin VB.Label Label67 
         BackStyle       =   0  'Transparent
         Caption         =   "Pilger No. 2"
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
         Left            =   -74520
         TabIndex        =   205
         Top             =   4953
         Width           =   1215
      End
      Begin VB.Label Label66 
         BackStyle       =   0  'Transparent
         Caption         =   "Pilger No. 1"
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
         Left            =   -74520
         TabIndex        =   203
         Top             =   4473
         Width           =   1215
      End
      Begin VB.Label Label65 
         BackStyle       =   0  'Transparent
         Caption         =   "SOCKET DEPTH RING"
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
         Index           =   0
         Left            =   -63000
         TabIndex        =   202
         Top             =   753
         Width           =   1215
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label45 
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL MINIMUM"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   255
         Index           =   0
         Left            =   -69600
         TabIndex        =   199
         Top             =   2073
         Width           =   2295
      End
      Begin VB.Label Label42 
         BackStyle       =   0  'Transparent
         Caption         =   "RAISE FACE LENGTH"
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
         Index           =   0
         Left            =   -64800
         TabIndex        =   167
         Top             =   753
         Width           =   1215
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label41 
         BackStyle       =   0  'Transparent
         Caption         =   "RAISE FACE DIA"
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
         Index           =   0
         Left            =   -66240
         TabIndex        =   166
         Top             =   753
         Width           =   975
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label40 
         BackStyle       =   0  'Transparent
         Caption         =   "HUB LENGTH"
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
         Index           =   0
         Left            =   -67440
         TabIndex        =   165
         Top             =   753
         Width           =   975
      End
      Begin VB.Label Label39 
         BackStyle       =   0  'Transparent
         Caption         =   "HUB DIA"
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
         Index           =   0
         Left            =   -68760
         TabIndex        =   164
         Top             =   873
         Width           =   975
      End
      Begin VB.Label Label38 
         BackStyle       =   0  'Transparent
         Caption         =   "PCD"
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
         Index           =   0
         Left            =   -69600
         TabIndex        =   163
         Top             =   873
         Width           =   495
      End
      Begin VB.Label Label37 
         BackStyle       =   0  'Transparent
         Caption         =   "DRILL HOLE"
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
         Index           =   0
         Left            =   -70800
         TabIndex        =   162
         Top             =   753
         Width           =   735
      End
      Begin VB.Label Label36 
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
         Height          =   255
         Index           =   0
         Left            =   -71760
         TabIndex        =   161
         Top             =   873
         Width           =   375
      End
      Begin VB.Label Label34 
         BackStyle       =   0  'Transparent
         Caption         =   "BORE"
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
         Index           =   0
         Left            =   -72720
         TabIndex        =   160
         Top             =   873
         Width           =   495
      End
      Begin VB.Label Label33 
         BackStyle       =   0  'Transparent
         Caption         =   "Size (OD)"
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
         Index           =   0
         Left            =   -73680
         TabIndex        =   159
         Top             =   753
         Width           =   495
      End
      Begin VB.Label Label32 
         BackStyle       =   0  'Transparent
         Caption         =   "NPS"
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
         Left            =   -74640
         TabIndex        =   158
         Top             =   870
         Width           =   735
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H0070FAEF&
         BackStyle       =   1  'Opaque
         Height          =   5895
         Left            =   -74880
         Top             =   633
         Width           =   13695
      End
      Begin VB.Label Label31 
         BackStyle       =   0  'Transparent
         Caption         =   "Heat No"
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
         Left            =   -74520
         TabIndex        =   143
         Top             =   3753
         Width           =   2055
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "20"
         Height          =   255
         Index           =   19
         Left            =   -64920
         TabIndex        =   131
         Top             =   2910
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "19"
         Height          =   255
         Index           =   18
         Left            =   -68160
         TabIndex        =   129
         Top             =   2910
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "18"
         Height          =   255
         Index           =   17
         Left            =   -71400
         TabIndex        =   127
         Top             =   2910
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "17"
         Height          =   255
         Index           =   16
         Left            =   -74520
         TabIndex        =   125
         Top             =   2910
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "16"
         Height          =   255
         Index           =   15
         Left            =   -64920
         TabIndex        =   123
         Top             =   2430
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "15"
         Height          =   255
         Index           =   14
         Left            =   -68160
         TabIndex        =   121
         Top             =   2430
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "14"
         Height          =   255
         Index           =   13
         Left            =   -71400
         TabIndex        =   119
         Top             =   2430
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "13"
         Height          =   255
         Index           =   12
         Left            =   -74520
         TabIndex        =   117
         Top             =   2430
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "12"
         Height          =   255
         Index           =   11
         Left            =   -64920
         TabIndex        =   115
         Top             =   1950
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "11"
         Height          =   255
         Index           =   10
         Left            =   -68160
         TabIndex        =   113
         Top             =   1950
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "10"
         Height          =   255
         Index           =   9
         Left            =   -71400
         TabIndex        =   111
         Top             =   1950
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "9"
         Height          =   255
         Index           =   8
         Left            =   -74520
         TabIndex        =   109
         Top             =   1950
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "8"
         Height          =   255
         Index           =   7
         Left            =   -64920
         TabIndex        =   107
         Top             =   1350
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "7"
         Height          =   255
         Index           =   6
         Left            =   -68160
         TabIndex        =   105
         Top             =   1470
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "6"
         Height          =   255
         Index           =   5
         Left            =   -71400
         TabIndex        =   103
         Top             =   1470
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "5"
         Height          =   255
         Index           =   4
         Left            =   -74520
         TabIndex        =   101
         Top             =   1470
         Width           =   255
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "4"
         Height          =   255
         Index           =   3
         Left            =   -64920
         TabIndex        =   99
         Top             =   870
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "3"
         Height          =   255
         Index           =   2
         Left            =   -68160
         TabIndex        =   97
         Top             =   870
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "2"
         Height          =   255
         Index           =   1
         Left            =   -71400
         TabIndex        =   95
         Top             =   870
         Width           =   495
      End
      Begin VB.Label lblProcessCycleNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         Height          =   255
         Index           =   0
         Left            =   -74520
         TabIndex        =   93
         Top             =   870
         Width           =   255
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
         Left            =   -74760
         TabIndex        =   88
         Top             =   4713
         Width           =   1095
      End
      Begin VB.Shape Shape10 
         BackColor       =   &H0070FAEF&
         BackStyle       =   1  'Opaque
         Height          =   5895
         Left            =   -74880
         Top             =   633
         Width           =   13695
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
         Left            =   -73080
         TabIndex        =   41
         Top             =   6033
         Width           =   3015
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "RM Store"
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
         Left            =   -74520
         TabIndex        =   40
         Top             =   3273
         Width           =   2055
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
         Left            =   -74520
         TabIndex        =   35
         Top             =   1593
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
         Left            =   -74520
         TabIndex        =   34
         Top             =   2073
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
         Left            =   -68520
         TabIndex        =   33
         Top             =   1113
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
         Left            =   -74520
         TabIndex        =   32
         Top             =   2553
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
         Left            =   -71280
         TabIndex        =   31
         Top             =   2553
         Width           =   1215
      End
      Begin VB.Shape Shape8 
         BackColor       =   &H0070FAEF&
         BackStyle       =   1  'Opaque
         Height          =   5895
         Left            =   -74880
         Top             =   633
         Width           =   13695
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
         Left            =   480
         TabIndex        =   26
         Top             =   1713
         Width           =   1575
      End
      Begin VB.Line Line6 
         X1              =   120
         X2              =   13800
         Y1              =   1353
         Y2              =   1353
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
         Left            =   480
         TabIndex        =   21
         Top             =   753
         Width           =   3015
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
         Left            =   5400
         TabIndex        =   20
         Top             =   753
         Width           =   3495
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
         Left            =   10920
         TabIndex        =   19
         Top             =   753
         Width           =   3495
      End
      Begin VB.Shape Shape6 
         BackColor       =   &H0070FAEF&
         BackStyle       =   1  'Opaque
         Height          =   5895
         Left            =   -74880
         Top             =   600
         Width           =   13695
      End
      Begin VB.Shape Shape5 
         BackColor       =   &H0070FAEF&
         BackStyle       =   1  'Opaque
         Height          =   5895
         Left            =   -74880
         Top             =   633
         Width           =   13695
      End
      Begin VB.Shape Shape7 
         BackColor       =   &H0070FAEF&
         BackStyle       =   1  'Opaque
         Height          =   5895
         Left            =   120
         Top             =   633
         Width           =   13695
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H0080FFFF&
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
      TabIndex        =   8
      Top             =   9120
      Width           =   14895
      Begin VB.ComboBox CmbF315 
         Appearance      =   0  'Flat
         Height          =   360
         ItemData        =   "frmlot.frx":033C
         Left            =   4800
         List            =   "frmlot.frx":0349
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   310
         Top             =   120
         Visible         =   0   'False
         Width           =   3735
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12990
         TabIndex        =   9
         Top             =   120
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "frmlot.frx":036B
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   133248
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   11880
         TabIndex        =   10
         Top             =   120
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "frmlot.frx":08C5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   133248
      End
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   10755
         TabIndex        =   13
         Top             =   120
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "frmlot.frx":0E1F
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   133248
      End
      Begin XButtons.XButton cmdaddon 
         Height          =   465
         Left            =   120
         TabIndex        =   14
         Top             =   120
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&AddOn"
         Picture         =   "frmlot.frx":1379
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   133248
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Planning Copy Type"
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
         Left            =   2400
         TabIndex        =   311
         Top             =   120
         Visible         =   0   'False
         Width           =   3015
      End
      Begin VB.Line Line3 
         X1              =   -600
         X2              =   20000
         Y1              =   0
         Y2              =   0
      End
   End
   Begin VB.TextBox txtfinishqty2 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   3360
      TabIndex        =   6
      Top             =   1800
      Width           =   1095
   End
   Begin VB.TextBox txtfinishqty 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   375
      Left            =   1560
      TabIndex        =   5
      Top             =   1800
      Width           =   975
   End
   Begin VB.ComboBox cmbworkord 
      Height          =   360
      Left            =   1560
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1200
      Width           =   3975
   End
   Begin XButtons.XButton cmdexit 
      Height          =   405
      Left            =   14085
      TabIndex        =   7
      Top             =   45
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "frmlot.frx":3F13
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   133218
   End
   Begin SSLProd.datecontrol txtDate 
      Height          =   315
      Left            =   1560
      TabIndex        =   11
      Top             =   720
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridFinishSize 
      Height          =   1575
      Left            =   9480
      TabIndex        =   84
      Top             =   600
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   2778
      _Version        =   393216
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      GridColorFixed  =   1752550
      WordWrap        =   -1  'True
      FocusRect       =   2
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   "Allocation   |                                         Value"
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
   Begin VB.Label Label30 
      BackStyle       =   0  'Transparent
      Caption         =   "Stock WO"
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
      Left            =   5880
      TabIndex        =   141
      Top             =   600
      Width           =   735
   End
   Begin VB.Label Label24 
      BackStyle       =   0  'Transparent
      Caption         =   "Finish Product"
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
      Left            =   5880
      TabIndex        =   85
      Top             =   1080
      Width           =   1695
   End
   Begin VB.Line Line2 
      X1              =   9381.087
      X2              =   9381.087
      Y1              =   481.543
      Y2              =   2407.717
   End
   Begin VB.Line Line1 
      X1              =   5652.706
      X2              =   5652.706
      Y1              =   481.543
      Y2              =   2407.717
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
      TabIndex        =   12
      Top             =   720
      Width           =   1695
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
      TabIndex        =   4
      Top             =   1800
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
      TabIndex        =   3
      Top             =   1800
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
      TabIndex        =   1
      Top             =   1200
      Width           =   1215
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
    Public msrl As String
    Dim mtype As String, mYearCode As String, mwotype As String, mprefix As String
    Dim i As Integer, mWoParent As String, rsFind As New ADODB.Recordset
    Dim rsItemCode As New ADODB.Recordset
    Dim mRow As Integer, mCol As Integer, mRowSel As Integer, mColSel As Integer
    Dim mSave As Boolean, mPrint As Boolean, mGradeRM As String
    Dim mWType As String, mWPrefix As String, mWSrl As String, mWYearCode As String, mWSno As String
    Public mPend As String, mWoPend As String
    Public mTempAlloc As String
        
Private Sub allocation_GotFocus()
    allocation.mAllocationCanEdit = "OD THK LENGTH SPEC NOI WFI"
End Sub

Private Sub allocation_LostFocus()
   allocation.mAllocationCanEdit = "OD THK LENGTH SPEC NOI WFI"
End Sub

Private Sub allocation_nextsetfocus()
    txtqty.SetFocus
End Sub

Private Sub allocation_Validate(Cancel As Boolean)
    allocation.mAllocationCanEdit = "OD THK LENGTH SPEC NOI WFI"
End Sub

Private Sub cmbitemcode_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        rsItemCode.CursorLocation = adUseClient
        rsItemCode.Open "select Name,Unit from ItemMaster where code='" & cmbitemcode.text & "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsItemCode.EOF = False Then
            cmbitemname.text = rsItemCode.Fields("name")
            'lblunit.Caption = rsItemCode.Fields("unit")
            Call allocation.GetData(cmbitemcode.text)
            'allocation.ChangeAllocation "Grade", mGradeRM
            allocation.GetFirstRow
        End If
        rsItemCode.Close
        '''jjjCollectHeatNo
    End If
End Sub

Private Sub CmbRefWo_Click()
    If CmbRefWo.text = "" Then Exit Sub
    mWYearCode = Left(CmbRefWo.text, 11)
    mWType = Mid(CmbRefWo.text, 13, 3)
    mWSrl = Right(CmbRefWo.text, 6)
    mWSno = Mid(CmbRefWo.text, 17, 5)
    mWoParent = mWYearCode + mWType + Space(8) + mWSno + mWSrl
    
    'Added By Ritesh For Pending Qty WO Accept on 15-May-2012
    mPend = FindValue("Select Sum(Qty) from workorder where WOParent='" + mWoParent + "'")
    mWoPend = FindValue("Select Sum(Qty) from workorder where Yearcode+Type+Prefix+Srl ='" + mWoParent + "'")
    
    If Val(mWoPend) - Val(mPend) <= 0 Then
        If FindValue("Select Srl from workorder where WOParent='" + mWoParent + "'") <> "" Then
            MsgBox "Dear " + gUser + ", Lot already created for this work Order", vbOKOnly + vbInfoBackground
            Exit Sub
        End If
    End If
    
    mGradeRM = ""
    
    GridProcess.Rows = 1
    
    With rsFind
        OpenRsView rsFind, "WorkOrder", "Yearcode='" + mWYearCode + "' and Type='" + mWType + "' and Srl='" + mWSrl + "'", ""
        If .EOF = False Then
            txtfinishqty.text = !Qty
            txtfinishqty2.text = !Qty2
            'Call allocation.UnitConvertion(cmbitemcode.text, mType, mPrefix, mSrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, False)
            txtitem.text = FindValue("Select IsNull(Code+' '+Name,'') from ItemMaster where Code='" + rsFind!Code + "'")
            
            gridFinishSize.Rows = 1
            For i = 0 To rsFind.Fields.Count - 1
                If Left(UCase(rsFind.Fields(i).Name), 1) = "X" Then
                    If Trim(rsFind.Fields(i).Value) <> "" Then
                        gridFinishSize.AddItem Mid(rsFind.Fields(i).Name, 2) + vbTab + rsFind.Fields(i).Value
                        If UCase(rsFind.Fields(i).Name) = "XGRADE" Then
                            mGradeRM = rsFind.Fields(i).Value
                        End If
                    End If
                End If
            Next
            If gridFinishSize.Rows <= 1 Then gridFinishSize.Rows = 2
            gridFinishSize.FixedRows = 1
            
            gridFinishSize.ColAlignment(1) = 1
        End If
        .Close
        
        OpenRsView rsFind, "WorkOrderStk", "Yearcode='" + mWYearCode + "' and Type='" + mWType + "' and Srl='" + mWSrl + "'", ""
        If .EOF = False Then
            cmbitemcode.text = rsFind!Code
            cmbitemcode_KeyPress 13
            
            Dim mAlloc As String
            For i = 0 To rsFind.Fields.Count - 1
                If Left(UCase(rsFind.Fields(i).Name), 1) = "X" Then
                    allocation.ChangeAllocation Mid(UCase(rsFind.Fields(i).Name), 2), rsFind.Fields(i).Value
                End If
            Next
        End If
        .Close
        
        OpenRsView rsFind, "WorkOrderProcess", "Yearcode='" + mWYearCode + "' and Type='" + mWType + "' and Srl='" + mWSrl + "'", ""
        If .EOF = False Then
            rsFind.MoveFirst
            Do While rsFind.EOF = False
                GridProcess.AddItem rsFind!Sno + vbTab _
                    & rsFind!Process + vbTab _
                    & FindValue("Select Top 1 IsNull(Name,'') from ProcessMaster where ProcessCode='" + rsFind!Process + "'") + vbTab _
                    & rsFind!Store + vbTab _
                    & FindValue("Select Top 1 IsNull(Name,'') from Stores where Code='" + rsFind!Store + "' and branch='" + gBranch + "'") + vbTab _
                    & rsFind!QtyEqsn + vbTab _
                    & FindValue("Select Top 1 IsNull(Name,'') from Machines where Code='" + rsFind!QtyEqsn + "' and branch='" + gBranch + "'") + vbTab _
                    & MMddYY(rsFind!TargetDate) + vbTab _
                    & CStr(rsFind!Dely) + vbTab _
                    & rsFind!Narr + vbTab _
                    & CStr(rsFind!PQty) + vbTab
                rsFind.MoveNext
            Loop
        End If
        rsFind.Close
    End With
    
    If GridProcess.Rows <= 1 Then GridProcess.Rows = 2
    GridProcess.FixedRows = 1
    
    Set rsFind = Nothing
    With rsFind
        OpenRsView rsFind, "AddonWO", "Yearcode='" + mWYearCode + "' and Type='" + mWType + "' and Srl='" + mWSrl + "'", ""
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

Private Sub cmbworkord_LostFocus()
    If cmbworkord.text = "" And UCase(gEntrymode) <> "ADD" Then Exit Sub
    mWYearCode = Left(cmbworkord.text, 11)
    mWType = Mid(cmbworkord.text, 13, 3)
    mWSrl = Right(cmbworkord.text, 6)
    mWSno = Mid(cmbworkord.text, 17, 5)
    mWoParent = mWYearCode + mWType + Space(8) + mWSno + mWSrl
    
    'Added By Ritesh For Pending Qty WO Accept on 15-May-2012
    mPend = FindValue("Select Sum(Qty) from workorder where WOParent='" + mWoParent + "'")
    mWoPend = FindValue("Select Sum(Qty) from workorder where Yearcode+Type+Prefix+Srl ='" + mWoParent + "'")
    
    If Val(mWoPend) - Val(mPend) <= 0 Then
        If FindValue("Select Srl from workorder where WOParent='" + mWoParent + "'") <> "" Then
            MsgBox "Dear " + gUser + ", Lot already created for this work Order", vbOKOnly + vbInfoBackground
            Exit Sub
        End If
    End If
    
    mGradeRM = ""
    
    GridProcess.Rows = 1
    
    With rsFind
        OpenRsView rsFind, "WorkOrder", "Yearcode='" + mWYearCode + "' and Type='" + mWType + "' and Srl='" + mWSrl + "' And Sno = '" + mWSno + "'", ""
        If .EOF = False Then
            txtfinishqty.text = !Qty
            txtfinishqty2.text = !Qty2
            'Call allocation.UnitConvertion(cmbitemcode.text, mType, mPrefix, mSrl, txtsno.text, txtqty, txtqty2, lblunit.Caption, cmbunit2.text, mTempAlloc, False)
            txtitem.text = FindValue("Select IsNull(Code+' '+Name,'') from ItemMaster where Code='" + rsFind!Code + "'")
            
            gridFinishSize.Rows = 1
            For i = 0 To rsFind.Fields.Count - 1
                If Left(UCase(rsFind.Fields(i).Name), 1) = "X" Then
                    If Trim(rsFind.Fields(i).Value) <> "" Then
                        gridFinishSize.AddItem Mid(rsFind.Fields(i).Name, 2) + vbTab + rsFind.Fields(i).Value
                        If UCase(rsFind.Fields(i).Name) = "XGRADE" Then
                            mGradeRM = rsFind.Fields(i).Value
                        End If
                    End If
                End If
            Next
            If gridFinishSize.Rows <= 1 Then gridFinishSize.Rows = 2
            gridFinishSize.FixedRows = 1
            gridFinishSize.ColAlignment(1) = 1
        End If
        .Close
        
        OpenRsView rsFind, "WorkOrderStk", "Yearcode='" + mWYearCode + "' and Type='" + mWType + "' and Srl='" + mWSrl + "' And Sno ='" + mWSno + "'", ""
        If .EOF = False Then
            cmbitemcode.text = rsFind!Code
            cmbitemcode_KeyPress 13
            
            txtqty.text = rsFind!Qty
            txtqty2.text = rsFind!Qty2
            
            Dim mw As String
            mw = mWYearCode + mWType + mWPrefix + mWSno + mWSrl
            lblqty.Caption = Val(rsFind!Qty) - Val(FindValue("Select isnull(sum(w1.Qty),0) From WorkOrder W Inner Join Workorderstk w1 on W.Branch=W1.branch and w.yearcode=w1.yearcode and w.type=w1.type and w.prefix =w1.prefix and w.srl=w1.srl Where WoParent='" + mw + "'"))
            
            txtNarr.text = rsFind!Narr
            Dim mAlloc As String
            For i = 0 To rsFind.Fields.Count - 1
                If Left(UCase(rsFind.Fields(i).Name), 1) = "X" Then
                    allocation.ChangeAllocation Mid(UCase(rsFind.Fields(i).Name), 2), rsFind.Fields(i).Value
                End If
            Next
        End If
        .Close
     
      
     
     'Addon Process Added by Ritesh on 16th OCt
     OpenRsView rsFind, "AddonWo", "Yearcode='" + mWYearCode + "' and Type='" + mWType + "' and Srl='" + mWSrl + "'", ""
        If .EOF = False Then
            'Dim mAlloc As String
            For i = 0 To rsFind.Fields.Count - 1
                'If UCase(gUser) <> "SUPER" Then
                '    cmbProcess(0).Enabled = False
                '    cmbProcess(1).Enabled = False
                '    cmbProcess(2).Enabled = False
                '    cmbProcess(3).Enabled = False
                '    cmbProcess(4).Enabled = False
                '    cmbProcess(5).Enabled = False
                '    cmbProcess(6).Enabled = False
                '    cmbProcess(7).Enabled = False
                '    cmbProcess(8).Enabled = False
                '    cmbProcess(9).Enabled = False
                '    cmbProcess(10).Enabled = False
                '    cmbProcess(11).Enabled = False
                '    cmbProcess(12).Enabled = False
                '    cmbProcess(13).Enabled = False
                '    cmbProcess(14).Enabled = False
                '    cmbProcess(15).Enabled = False
                '    cmbProcess(16).Enabled = False
                '    cmbProcess(17).Enabled = False
                '    cmbProcess(18).Enabled = False
                '    cmbProcess(19).Enabled = False
                'Else
                    cmbProcess(0).Enabled = True
                    cmbProcess(1).Enabled = True
                    cmbProcess(2).Enabled = True
                    cmbProcess(3).Enabled = True
                    cmbProcess(4).Enabled = True
                    cmbProcess(5).Enabled = True
                    cmbProcess(6).Enabled = True
                    cmbProcess(7).Enabled = True
                    cmbProcess(8).Enabled = True
                    cmbProcess(9).Enabled = True
                    cmbProcess(10).Enabled = True
                    cmbProcess(11).Enabled = True
                    cmbProcess(12).Enabled = True
                    cmbProcess(13).Enabled = True
                    cmbProcess(14).Enabled = True
                    cmbProcess(15).Enabled = True
                    cmbProcess(16).Enabled = True
                    cmbProcess(17).Enabled = True
                    cmbProcess(18).Enabled = True
                    cmbProcess(19).Enabled = True
                'End If
                If rsFind!F213 <> "" Then
                    'cmbProcess(0).text = rsFind!F213
                    ComboDataSelect cmbProcess(0), rsFind!F213
                End If
                If rsFind!F214 <> "" Then
                    'cmbProcess(1).text = rsFind!F214
                    ComboDataSelect cmbProcess(1), rsFind!F214
                End If
                If rsFind!F215 <> "" Then
                    'cmbProcess(2).text = rsFind!F215
                    ComboDataSelect cmbProcess(2), rsFind!F215
                End If
                If rsFind!F216 <> "" Then
                    'cmbProcess(3).text = rsFind!F216
                    ComboDataSelect cmbProcess(3), rsFind!F216
                End If
                If rsFind!F217 <> "" Then
                    'cmbProcess(4).text = rsFind!F217
                    ComboDataSelect cmbProcess(4), rsFind!F217
                End If
                If rsFind!F218 <> "" Then
                    'cmbProcess(5).text = rsFind!F218
                    ComboDataSelect cmbProcess(5), rsFind!F218
                End If
                If rsFind!F219 <> "" Then
                    'cmbProcess(6).text = rsFind!F219
                    ComboDataSelect cmbProcess(6), rsFind!F219
                End If
                If rsFind!F220 <> "" Then
                    'cmbProcess(7).text = rsFind!F220
                    ComboDataSelect cmbProcess(7), rsFind!F220
                End If
                If rsFind!F221 <> "" Then
                    'cmbProcess(8).text = rsFind!F221
                    ComboDataSelect cmbProcess(8), rsFind!F221
                End If
                If rsFind!F222 <> "" Then
                    'cmbProcess(9).text = rsFind!F222
                    ComboDataSelect cmbProcess(9), rsFind!F222
                End If
                If rsFind!F223 <> "" Then
                    ComboDataSelect cmbProcess(10), rsFind!F223
                    'ComboDataSelect cmbProcess(0), rsFind!F213
                End If
                If rsFind!F224 <> "" Then
                    'cmbProcess(11).text = rsFind!F224
                    ComboDataSelect cmbProcess(11), rsFind!F224
                End If
                If rsFind!F225 <> "" Then
                    'cmbProcess(12).text = rsFind!F225
                    ComboDataSelect cmbProcess(12), rsFind!F225
                End If
                If rsFind!F226 <> "" Then
                    'cmbProcess(13).text = rsFind!F226
                    ComboDataSelect cmbProcess(13), rsFind!F226
                End If
                If rsFind!F227 <> "" Then
                    'cmbProcess(14).text = rsFind!F227
                    ComboDataSelect cmbProcess(14), rsFind!F227
                End If
                If rsFind!F228 <> "" Then
                    'cmbProcess(15).text = rsFind!F228
                    ComboDataSelect cmbProcess(15), rsFind!F228
                End If
                If rsFind!F229 <> "" Then
                    'cmbProcess(16).text = rsFind!F229
                    ComboDataSelect cmbProcess(16), rsFind!F229
                End If
                If rsFind!F230 <> "" Then
                    'cmbProcess(17).text = rsFind!F230
                    ComboDataSelect cmbProcess(17), rsFind!F230
                End If
                If rsFind!F231 <> "" Then
                    'cmbProcess(18).text = rsFind!F231
                    ComboDataSelect cmbProcess(18), rsFind!F231
                End If
                If rsFind!F232 <> "" Then
                    'cmbProcess(19).text = rsFind!F232
                    ComboDataSelect cmbProcess(19), rsFind!F232
                End If
                If rsFind!F319 <> "" Then
                    ComboDataSelect cmbProcessF319, rsFind!F319
                End If
                If rsFind!F320 <> "" Then
                    ComboDataSelect cmbProcessF320, rsFind!F320
                End If
                If rsFind!F321 <> "" Then
                    ComboDataSelect cmbProcessF321, rsFind!F321
                End If
                If rsFind!F322 <> "" Then
                    ComboDataSelect cmbProcessF322, rsFind!F322
                End If
                If rsFind!F323 <> "" Then
                    ComboDataSelect cmbProcessF323, rsFind!F323
                End If
                If rsFind!F324 <> "" Then
                    ComboDataSelect cmbProcessF324, rsFind!F324
                End If
                If rsFind!F325 <> "" Then
                    ComboDataSelect cmbProcessF325, rsFind!F325
                End If
                If rsFind!F326 <> "" Then
                    ComboDataSelect cmbProcessF326, rsFind!F326
                End If
                If rsFind!F327 <> "" Then
                    ComboDataSelect cmbProcessF327, rsFind!F327
                End If
                If rsFind!F328 <> "" Then
                    ComboDataSelect cmbProcessF328, rsFind!F328
                End If
                If rsFind!F329 <> "" Then
                    ComboDataSelect cmbProcessF329, rsFind!F329
                End If
                If rsFind!F330 <> "" Then
                    ComboDataSelect cmbProcessF330, rsFind!F330
                End If
                If rsFind!F331 <> "" Then
                    ComboDataSelect cmbProcessF331, rsFind!F331
                End If
                If rsFind!F332 <> "" Then
                    ComboDataSelect cmbProcessF332, rsFind!F332
                End If
                If rsFind!F333 <> "" Then
                    ComboDataSelect cmbProcessF333, rsFind!F333
                End If
                
                
            Next
        End If
        .Close
        
        'Machine pLanning
    OpenRsView rsFind, "WorkOrderProcess", "Yearcode='" + mWYearCode + "' and Type='" + mWType + "' and Srl='" + mWSrl + "" + mWSno + "'", ""
        If .EOF = False Then
            rsFind.MoveFirst
            Do While rsFind.EOF = False
                GridProcess.AddItem rsFind!Sno + vbTab _
                    & rsFind!Process + vbTab _
                    & FindValue("Select Top 1 IsNull(Name,'') from ProcessMaster where ProcessCode='" + rsFind!Process + "'") + vbTab _
                    & rsFind!Store + vbTab _
                    & FindValue("Select Top 1 IsNull(Name,'') from Stores where Code='" + rsFind!Store + "' and branch='" + gBranch + "'") + vbTab _
                    & rsFind!QtyEqsn + vbTab _
                    & FindValue("Select Top 1 IsNull(Name,'') from Machines where Code='" + rsFind!QtyEqsn + "' and branch='" + gBranch + "'") + vbTab _
                    & MMddYY(rsFind!TargetDate) + vbTab _
                    & CStr(rsFind!Dely) + vbTab _
                    & rsFind!Narr + vbTab _
                    & CStr(rsFind!PQty) + vbTab
                rsFind.MoveNext
            Loop
        End If
        rsFind.Close
    End With
    
    If GridProcess.Rows <= 1 Then GridProcess.Rows = 2
    GridProcess.FixedRows = 1
    
    Set rsFind = Nothing
    With rsFind
        OpenRsView rsFind, "AddonWO", "Yearcode='" + mWYearCode + "' and Type='" + mWType + "' and Srl='" + mWSrl + "'", ""
        If .EOF = False Then
            txtF005.GetData Val(!F005)
            txtF006.GetData Val(!F006)
            txtF007.GetData Val(!F007)
            txtF008.GetData Val(!F008)
        End If
        .Close
    End With
    
End Sub

Private Sub cmdAddon_Click()
    If FrameAddon.Visible = True Then
        FrameAddon.Visible = False
    Else
        'FrameAddon.Move (Me.Width - FrameAddon.Width) / 2, (Me.Height - FrameAddon.Height) / 2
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
        .cmbProcess.ListIndex = -1
        .cmbStore.ListIndex = -1
        .txtTargetDate.Value = Date
        .txtQtyEqsn.text = ""
        .cmbPQty.ListIndex = -1
        .Show vbModal
        If .Tag <> "" Then
            'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark
            If GridProcess.Rows = 2 Then If GridProcess.TextMatrix(1, 1) = "" Then GridProcess.Rows = 1
            GridProcess.AddItem CStr(GridProcess.Rows) + vbTab _
                & .cmbProcess.text + vbTab _
                & .cmbProcess.text + vbTab _
                & FindValue("Select IsNull(Code,'') from Stores where Name='" + .cmbStore.text + "' And Branch='" + gBranch + "'") + vbTab _
                & .cmbStore.text + vbTab _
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
    Unload Me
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
        ComboDataSelect .cmbProcess, GridProcess.TextMatrix(mRow, 2)
        ComboDataSelect .cmbMachine, GridProcess.TextMatrix(mRow, 6)
        ComboDataSelect .cmbStore, GridProcess.TextMatrix(mRow, 4)
        .txtTargetDate.Value = GridProcess.TextMatrix(mRow, 7)
        .txtQtyEqsn.text = GridProcess.TextMatrix(mRow, 9)
        .txtDely.text = GridProcess.TextMatrix(mRow, 8)
        ComboDataSelect .cmbPQty, GridProcess.TextMatrix(mRow, 10)
        
        If GridProcess.TextMatrix(mRow, 6) = "" Then .cmbMachine.ListIndex = -1
        If GridProcess.TextMatrix(mRow, 4) = "" Then .cmbStore.ListIndex = -1
        
        .Show vbModal
        If .Tag <> "" Then
            GridProcess.TextMatrix(mRow, 1) = .cmbProcess.text
            GridProcess.TextMatrix(mRow, 2) = .cmbProcess.text
            GridProcess.TextMatrix(mRow, 3) = FindValue("Select IsNull(Code,'') from Stores where Name='" + .cmbStore.text + "' And Branch='" + gBranch + "'")
            GridProcess.TextMatrix(mRow, 4) = .cmbStore.text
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

Private Sub cmdExit_Click()
    Unload FrmMachinePlan
    Unload frmmain
End Sub

Private Sub cmdFetch_Click()
    If cmbworkord.text = "" Then Exit Sub
    Dim rsIndent As New ADODB.Recordset
    OpenRsView rsIndent, "IndentStk", "WoNumber Like '%" + cmbworkord.text + "%'"
    If rsIndent.EOF = False Then
        cmbitemcode.text = rsIndent!Code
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
    
    
    If Round(Val(txtF005.text) * Val(txtF006.text), 0) > Round(Val(lblqty.Caption), 0) Then
        MsgBox "Dear " + gUser + ", Lot qty not accept greater then Workorder Qty RM"
        'txtF008.SetFocus
        Exit Sub
    End If
    
    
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
    
    Dim mCy As String
    
    If GridLotFinish.Cols = 5 Then mCy = GridLotFinish.TextMatrix(1, 4)
    
    With GridLotFinish
        .Rows = 1
        'Dim mRow As Integer
        For i = txtF007.text To txtF008.text
            .Rows = .Rows + 1
            mRow = .Rows - 1
            .TextMatrix(mRow, 1) = docnofillzero(Trim(Str(i)), 3)
            If mCy <> "" Then
                .TextMatrix(mRow, 4) = "C"
            Else
                .TextMatrix(mRow, 4) = ""
            End If
            If GridLotFinish.TextMatrix(mRow, 4) = "" Then
               .TextMatrix(mRow, 2) = txtF005.text
            End If
            .TextMatrix(mRow, 3) = txtF013.text
            
        Next
        If .Rows > 1 Then .FixedRows = 1
    End With
    GridCycle.RowSel = GridCycle.Rows - 1
    'gridcycle_DblClick
    txtCycle_Change
    cmbworkord.Enabled = False
End Sub

Private Sub cmdsave_Click()
    If UCase(cmdSave.Caption) = "DELETE" Then
        If FindValue("Select Wonumber From Stock Where Wonumber = '" & gYearcode + gType + gPrefix + gSrl & "'") Then
            MsgBox "Production is done for this can't delete ", vbOKOnly + vbInformation
            Exit Sub
        Else
            DeleteTransaction
            Exit Sub
        End If
    End If
    
'    If CmbF315.text = "" Then
'            MsgBox "Planning Copy type blank not allowed..!", vbOKOnly + vbCritical
'            Exit Sub
'    End If
    
    Dim m As String, m1 As String
    m = Round((Val(Val(GridLotFinish.TextMatrix(1, 2)) * Val(txtF006.text)) + Val(txtF281.text) + Val(txtF283.text) + Val(txtF275.text) + Val(txtF284.text) + Val(txtF277.text) + Val(txtF279.text)), 2)
    m1 = Round(Val(Val(GridLot.TextMatrix(1, 2)) * Val(txtF006.text)), 2)
    If Val(Round(m, 2)) > Val(Round(m1, 2)) Then
            MsgBox "Extra Qty in kgs not accepted more than RM Qty..!", vbOKOnly + vbInformation
            'txtF283.SetFocus
            Exit Sub
    End If
    
    If Round(Val(txtF005.text) * Val(txtF006.text), 0) > Round(Val(lblqty.Caption), 0) Then
        MsgBox "Dear " + gUser + ", Lot qty not accept greater then Workorder Qty RM"
        Exit Sub
    End If
    
    Dim xx As Integer, mTotalQty As Double
    For xx = 1 To GridLot.Rows - 1
        mTotalQty = mTotalQty + Val(GridLot.TextMatrix(xx, 2))
    Next
   '' MsgBox "Total Qty lot is + " + CStr(mTotalQty), vbOKOnly + vbInformation
    
    
    If Round(mTotalQty, 0) > Round(Val(lblqty.Caption), 0) Then
        MsgBox "Dear " + gUser + ", Lot qty not accept greater then Workorder Qty RM"
        Exit Sub
    End If
    
    
    If txtaF017.text = "" Then
            MsgBox "Delivey date not entered...!", vbOKOnly + vbInformation
            Exit Sub
    End If
    If TxtF239.text = "" Then
            MsgBox "Q.A. Delivey date not entered...!", vbOKOnly + vbInformation
            Exit Sub
    End If

    If DateDiff("D", Format(txtDate.mDocDate, "DD/MM/YYYY"), Format(txtaF017.text, "DD/MM/YYYY")) < 0 Then
            MsgBox "Delivey date not accept less than Pl. Copy Date...!", vbOKOnly + vbInformation
            Exit Sub
    End If
    
    If DateDiff("D", Format(txtDate.mDocDate, "DD/MM/YYYY"), Format(TxtF239.text, "DD/MM/YYYY")) < 0 Then
            MsgBox "Q.A.Delivey date not accept less than Pl. Copy Date...!", vbOKOnly + vbInformation
            Exit Sub
    End If
     
    
    'Checking if entry already exist..
    If UCase(gEntrymode) = "ADD" Then
        If FindValue("Select srl from workorder where yearcode='" + gYearcode + "' and type='" + mtype + "' and (srl between '" + Right(cmbworkord.text, 6) + mWSno + docnofillzero(Trim(txtF007.text), 3) + "' and '" + Right(cmbworkord.text, 6) + mWSno + docnofillzero(Trim(txtF008.text), 3) + "')") <> "" Then
           MsgBox "Dear " + gUser + ", Lot entry for this workorder between this lot range is already exist.." + Chr(13) + "You can't create new entry with same Lot No.", vbOKOnly + vbInformation
           Exit Sub
        End If
        
        If FindValue("Select srl from workorderstk where yearcode='" + gYearcode + "' and type='" + mtype + "' and (srl between '" + Right(cmbworkord.text, 6) + mWSno + docnofillzero(Trim(txtF007.text), 3) + "' and '" + Right(cmbworkord.text, 6) + mWSno + docnofillzero(Trim(txtF008.text), 3) + "')") <> "" Then
           MsgBox "Dear " + gUser + ", Lot entry for this workorder between this lot range is already exist.." + Chr(13) + "You can't create new entry with same Lot No.", vbOKOnly + vbInformation
           Exit Sub
        End If
    End If
    
    If TxtF242.text = "" Then
         MsgBox "Dear " + gUser + ", RM inspection number not allowed blank", vbOKOnly + vbInformation
         TxtF242.SetFocus
         Exit Sub
    End If
    
    allocation.ChangeAllocation "Grade", mGradeRM
    
    Dim mTouchdate As String, mTouchdate1 As String, mRemark As String
    Dim mTouchValue As String, mTime As String, mFinishCode As String
    Dim rsWork As New ADODB.Recordset, msrl As String, mprefix As String
    
    rsWork.CursorLocation = adUseClient
    rsWork.Open "Select getdate() as touchdate", CnnDatabase, adOpenStatic, adLockReadOnly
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
    
    Dim mHeatNo As String, mAllotqty As Currency
    For i = 0 To GridHeat.Rows - 1
        GridHeat.Row = i
        GridHeat.Col = 0
        If GridHeat.CellBackColor = vbGreen Then
            mHeatNo = GridHeat.TextMatrix(i, 0)
            mAllotqty = Val(GridHeat.TextMatrix(i, 2))
        End If
    Next
    
    
        If mAllotqty <> 0 And Val(mAllotqty) > Val(txtqty.text) Then
            MsgBox "Dear " + gUser + ", Heat no. wise qty. not allow grater than RM Qty. Can't Save...", vbOKOnly + vbInformation
            Exit Sub
        End If
    
    
    
    'Added by Ritesh on 06-Oct-2012
    If mtype <> "WPL" And CmbRefWo.text = "" And InStr(UCase(txtitem.text), "SCRAP") = 0 Then
        If mAllotqty = 0 Then
            MsgBox "Dear " + gUser + ", Heat no. wise qty. not allot. Can't Save...", vbOKOnly + vbInformation
            Exit Sub
        End If
    End If
    Dim mFinalStore As String, n As Integer, m2ndCycle As String, m2ndCycleTo As String, mOrganiser As String
    'If cmbFinalStore.text <> "" And (mtype = "WSL" Or mtype = "WDL") Then mFinalStore = FindValue("select code from stores where name='" + cmbFinalStore.text + "' and branch='" + gBranch + "'")
    If cmbFinalStore.text <> "" Then mFinalStore = FindValue("select code from stores where name='" + cmbFinalStore.text + "' and branch='" + gBranch + "'")
    'Added Cycle
    m2ndCycle = FindValue("Select IsNull(Code,'') from Stores where Branch='" + gBranch + "' And Name='" + cmb2ndCycle.text + "'")
    m2ndCycleTo = FindValue("Select IsNull(Code,'') from Stores where Branch='" + gBranch + "' And Name='" + cmb2ndCycleTo.text + "'")
    mOrganiser = GetSnoIncrease("", 6, "WorkOrder", "Organiser", "Type='" + mtype + "' and YearCode='" + gYearcode + "'")
    
    pointerglass
    CnnDatabase.BeginTrans
    
    'Changes by Ritesh on 08-Oct-2012 By Ritesh
    'DeleteData "", "delete from workorder Where WoParent = '"+mWOParent+"'"
'    If UCase(gEntrymode) <> "ADD" Then
'        DeleteData "", "delete from workorder Where yearcode='" + gYearcode + "' and type='" + mtype + "' and Srl = '" + gSrl + "'"
'        DeleteData "", "delete from addonwo   where yearcode='" + gYearcode + "' and type='" + mtype + "' and Srl = '" + gSrl + "'"
'        DeleteData "", "delete from WorkOrderProcess where yearcode='" + gYearcode + "' and type='" + mtype + "' and Srl = '" + gSrl + "'"
'        DeleteData "", "delete from WorkOrderStk where yearcode='" + gYearcode + "' and type='" + mtype + "' and Srl = '" + gSrl + "'"
'    End If
'
    'Workorder
    OpenRsView rsWork, "WorkOrder", "Yearcode='" + mWYearCode + "' and Type='" + mWType + "' and Srl='" + mWSrl + "' And Sno = '" + mWSno + "'"
    
    If rsWork.RecordCount > 0 Then
        Label1.Caption = Label1.Caption
        Dim rsWoStk As New ADODB.Recordset, rsAddon As New ADODB.Recordset, rsWOProcess As New ADODB.Recordset
        Dim mNo As Integer, mfld As String, x As Integer, mx As Integer
        
        'rsWork!Srl + Trim(GridLot.TextMatrix(i, 1))
        'rsWork!Prefix
        'mType
        If FindValue("Select IsNull(WoNumber,'') from Stock where WoNumber='" + gYearcode + mtype + gPrefix + gSrl + "'") <> "" Then
            MsgBox "Dear " + gUser + ", This work order is already selected in some Mfg & GTN entry. Can't Accept", vbOKOnly + vbInformation
            CnnDatabase.RollbackTrans
            Exit Sub
        End If
        
        'If UCase(gEntrymode) = "ADD" Then
            mRemark = rsWork!YearCode + rsWork!Branch + mtype + rsWork!Prefix + "~"
        'Else
        '    mRemark = gYearcode + gBranch + mtype + gPrefix + "~"
        'End If
        
        For i = 1 To GridLot.Rows - 1
            mRemark = mRemark + rsWork!srl + rsWork!Sno + Trim(GridLot.TextMatrix(i, 1)) + "^"
            If UCase(gEntrymode) <> "ADD" Then
                CnnDatabase.Execute "Delete from Workorder where YearCode='" + rsWork!YearCode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + rsWork!Prefix + "' and Srl='" + rsWork!srl + rsWork!Sno + Trim(GridLot.TextMatrix(i, 1)) + "'"
                CnnDatabase.Execute "Delete from WorkorderStk where YearCode='" + rsWork!YearCode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + rsWork!Prefix + "' and Srl='" + rsWork!srl + rsWork!Sno + Trim(GridLot.TextMatrix(i, 1)) + "'"
                CnnDatabase.Execute "Delete from addonwo where YearCode='" + rsWork!YearCode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + rsWork!Prefix + "' and Srl='" + rsWork!srl + rsWork!Sno + Trim(GridLot.TextMatrix(i, 1)) + "'"
                CnnDatabase.Execute "Delete from WorkorderProcess where YearCode='" + rsWork!YearCode + "' and Branch='" + gBranch + "' and Type='" + mtype + "' and Prefix='" + rsWork!Prefix + "' and Srl='" + rsWork!srl + rsWork!Sno + Trim(GridLot.TextMatrix(i, 1)) + "'"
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
                If UCase(gType) = "WML" Then
                    !Qty = txtF188.text / txtF006.text
                    !Qty2 = Val(GridLotFinish.TextMatrix(i, 3))
                Else
                    !Qty = Val(GridLotFinish.TextMatrix(i, 2))
                    !Qty2 = Val(GridLotFinish.TextMatrix(i, 3))
                End If
                '!Unit = rsWork!Unit
                !Unit2 = rsWork!Unit2
                !Priority = "Low"
                !TouchValue = mTouchValue
                !Authids = gUser
                !zQty = Trim(Str(Val(GridLotFinish.TextMatrix(i, 2))))
                !Docdate = txtDate.mDocDate
                !MainType = "IV"
                !Type = mtype
                !srl = rsWork!srl + rsWork!Sno + Trim(GridLot.TextMatrix(i, 1))
                msrl = rsWork!srl + rsWork!Sno + Trim(GridLot.TextMatrix(i, 1))
                !Wono = rsWork!Type + "/" + rsWork!Sno + rsWork!srl + "/0"
                !WODesc = ""
                !WoParent = mWYearCode + mWType + mWPrefix + mWSno + mWSrl
                !ReqDate = rsWork!Docdate
                !Authorise = "A00"
                !WOAction = "A"
                !YearCode = gYearcode
                !HWserial = rsWork!HWserial
                !RevNo = "00001"
                !Organiser = mOrganiser
                For mx = 0 To rsWork.Fields.Count - 1
                    If UCase(Left(rsWork.Fields(mx).Name, 1)) = "X" Then
                        rsLot.Fields(mx) = rsWork.Fields(mx)
                    End If
                Next
                !HWserial2 = rsWork!HWserial2
                !RevDate = rsWork!Docdate
                !Pending = Val(GridLotFinish.TextMatrix(i, 2))
                !Pending2 = !Qty2
                !DeliveryDate = rsWork!Docdate
                !Docdate = txtDate.mDocDate
                !EnteredBy = gUser
                !Sno = ""
                !Narr = txtNarr.text
                !Remark = txtNarr.text
                rsLot.Update
                
                'WorkorderStk Table Append
                rsWoStk.AddNew
                Call NullValueChange(rsWoStk)
                rsWoStk!YearCode = gYearcode
                rsWoStk!MainType = "IV"
                rsWoStk!SubType = "WO"
                rsWoStk!Type = mtype
                rsWoStk!Prefix = mprefix
                rsWoStk!srl = rsWork!srl + rsWork!Sno + Trim(GridLot.TextMatrix(i, 1))
                rsWoStk!Branch = gBranch
                rsWoStk!Sno = "00001"
                rsWoStk!Code = cmbitemcode.text
                'rsWoStk!Qty = txtqty.text
                'rsWoStk!Qty2 = txtqty2.text
                rsWoStk!Qty = Val(GridLot.TextMatrix(i, 2))
                rsWoStk!Qty2 = Val(GridLot.TextMatrix(i, 3))
                rsWoStk!Pending2 = rsWoStk!Qty2
                rsWoStk!Unit2 = "Pcs"
                rsWoStk!unit = FindValue("Select Unit from ItemMaster where Code='" + cmbitemcode.text + "'")
                rsWoStk!Docdate = txtDate.mDocDate
                Call allocation.SaveData(rsWoStk)
                rsWoStk.Update
                
                'WorkorderProcess
                OpenRsAdd rsWOProcess, "", "Select * from WorkOrderProcess where 1=2"
                For x = 1 To GridProcess.Rows - 1
                    If GridProcess.TextMatrix(x, 2) <> "" Then
                        With rsWOProcess
                            'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark
                            '                                              5
                            .AddNew
                            NullValueChange rsWOProcess
                            rsWOProcess!Authids = gUser
                            rsWOProcess!Authorise = "A00"
                            rsWOProcess!Branch = gBranch
                            rsWOProcess!Code = mFinishCode
                            rsWOProcess!Completed = 0
                            rsWOProcess!CompletedDate = txtDate.mDocDate
                            rsWOProcess!DeliveryDate = txtDate.mDocDate
                            rsWOProcess!Docdate = txtDate.mDocDate
                            rsWOProcess!HWserial = gHWSerial
                            rsWOProcess!MainType = "IV"
                            rsWOProcess!Prefix = mprefix
                            rsWOProcess!Process = GridProcess.TextMatrix(x, 1)
                            rsWOProcess!ProcessType = FindValue("select ProcessType from processmaster where processcode='" + GridProcess.TextMatrix(x, 2) + "' and branch='" + gBranch + "'")
                            rsWOProcess!RevDate = txtDate.mDocDate
                            rsWOProcess!RevNo = "00001"
                            rsWOProcess!Sno = Val(GridProcess.TextMatrix(x, 0))
                            'If UCase(gEntrymode) = "ADD" Then
                            '    rsWOProcess!srl = msrl
                            'Else
                            rsWOProcess!srl = rsWork!srl + rsWork!Sno + Trim(GridLot.TextMatrix(i, 1))
                            'End If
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
                            rsWOProcess!YearCode = gYearcode
                            rsWOProcess!HWserial2 = gHWSerial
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
                rsAddon!YearCode = gYearcode
                rsAddon!Type = mtype
                rsAddon!Prefix = mprefix
                'If UCase(gEntrymode) = "ADD" Then
                '    rsAddon!srl = msrl
                'Else
                rsAddon!srl = rsWork!srl + rsWork!Sno + Trim(GridLot.TextMatrix(i, 1))
                'End If
                rsAddon!Docdate = txtDate.mDocDate
                rsAddon!Authids = gUser
                rsAddon!Authorise = "A00"
                rsAddon!HWserial = gHWSerial
                rsAddon!HWserial2 = gHWSerial2
                rsAddon!EnteredBy = gUser
                rsAddon!F001 = txtfinishqty2.text 'Pcs of Pipe
                'Lot Detail
                'This is For PLanning Copy No
                Dim mF237 As String
                mF237 = GetSnoIncrease("", 6, "AddonWo", "F237", "Type='" + mtype + "' and YearCode='" + gYearcode + "'")
                
                If mF237 = "" Then
                    mF237 = "000001"
                End If
                rsAddon!F237 = mF237
                
                rsAddon!F005 = txtF005.text 'Lot Qty in Kgs.
                rsAddon!F013 = txtF013.text 'Lot Qty in Pcs.
                rsAddon!F006 = txtF006.text 'Total Lot
                rsAddon!F007 = txtF007.text 'Start Lot No.
                rsAddon!F008 = txtF008.text 'End Lot No.
                'Add For STD Plant
                rsAddon!F020 = mHeatNo      'Heat No. allotment
                rsAddon!F014 = CStr(mAllotqty)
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
                
                'rsAddon!F274 = DateRm.mDocDate
                'txtF056.text = rsFind!F056
                'txtF067.text = rsFind!F067
                'txtF078.text = rsFind!F078
                
                
                
                If mtype = "WSL" Or mtype = "WTL" Or mtype = "WDL" Or mtype = "WPL" Or mtype = "WIL" Or mtype = "WTL" Then
                    'No. of Cycle for SPD,STD Plant
                    rsAddon!F026 = txtF026.text 'No. of Cycle
                    mNo = 27
                    Dim mno2 As String
                    mno2 = 285
                        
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
                        For x = 10 To 10
                            rsAddon.Fields("F" + IIf(mno2 < 100, "0", "") + Trim(Str(mno2))) = GridCycle.TextMatrix(n, x)
                            mno2 = mno2 + 1
                        Next
                    Next
                    
                ElseIf mtype = "WML" Then
                    'For MPD Plant
                    Dim mStore As String
                    
                    'as per discuss with mihir for mpd and spd plant merge on date 25/09/2023
                    'No. of Cycle for SPD,STD Plant
                    rsAddon!F026 = txtF026.text 'No. of Cycle
                    mNo = 27
                   ' Dim mno2 As String
                    mno2 = 285
                        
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
                        For x = 10 To 10
                            rsAddon.Fields("F" + IIf(mno2 < 100, "0", "") + Trim(Str(mno2))) = GridCycle.TextMatrix(n, x)
                            mno2 = mno2 + 1
                        Next
                    Next
                    
                    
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
                    rsAddon!F175 = txtF175.text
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
                
                
                rsAddon!F045 = txtF045.text
                rsAddon!F056 = txtF056.text
                rsAddon!F067 = txtF067.text
                rsAddon!F078 = txtF078.text
                rsAddon!F089 = txtF089.text
                rsAddon!f100 = txtF100.text
                rsAddon!F111 = txtF111.text
                rsAddon!F122 = txtF122.text
                
              
                
                If mtype <> "WML" Then
                    rsAddon!F186 = txtULength.text
                End If
                
                rsAddon!F211 = txtF211.text
                rsAddon!F212 = txtF212.text
                rsAddon!F233 = txtF233.text
                rsAddon!F234 = txtF234.text
                rsAddon!F235 = TxtF235.text
                rsAddon!F236 = CmbRefWo.text
                rsAddon!F238 = txtF238.text
                rsAddon!F239 = TxtF239.text
                rsAddon!F240 = TxtF240.text
                rsAddon!F241 = TxtF241.text
                rsAddon!F242 = TxtF242.text
                
                
                rsAddon!F243 = txtF243.text
                rsAddon!F244 = txtF244.text
                rsAddon!F245 = txtF245.text
                rsAddon!F246 = txtF246.text
                rsAddon!F247 = txtF247.text
                rsAddon!F248 = txtF248.text
                rsAddon!F249 = txtF249.text
                rsAddon!F250 = txtF250.text
                rsAddon!F251 = txtF251.text
                rsAddon!F252 = txtF252.text
                rsAddon!F253 = txtF253.text
                rsAddon!F254 = txtF254.text
                rsAddon!F255 = txtF255.text
                rsAddon!F256 = txtF256.text
                rsAddon!F257 = txtF257.text
                rsAddon!F258 = txtF258.text
                rsAddon!F259 = txtF259.text
                rsAddon!F260 = txtF260.text
                rsAddon!F261 = txtF261.text
                rsAddon!F262 = txtF262.text
                rsAddon!F263 = txtF263.text
                rsAddon!F264 = txtF264.text
                rsAddon!F265 = txtF265.text
                rsAddon!F266 = txtF266.text
                rsAddon!F267 = txtF267.text
                rsAddon!F268 = txtF268.text
                rsAddon!F269 = txtF269.text
                rsAddon!F270 = txtF270.text
                rsAddon!F271 = txtF271.text
                rsAddon!F272 = txtF272.text
                rsAddon!F273 = txtF273.text
                
                
                'rsAddon!F274 = txtF274.text
                rsAddon!F275 = txtF275.text
                rsAddon!F276 = txtF276.text
                rsAddon!F277 = txtF277.text
                rsAddon!F278 = txtF278.text
                rsAddon!F279 = txtF279.text
                rsAddon!F280 = txtF280.text
                rsAddon!F281 = txtF281.text
                rsAddon!F282 = txtF282.text
                rsAddon!F283 = txtF283.text
                rsAddon!F284 = txtF284.text
                
                For n = 0 To cmbProcess.Count - 1
                    rsAddon.Fields(cmbProcess(n).DataField) = cmbProcess(n).text
                Next
                
                rsAddon!F315 = CmbF315.text
            
                rsAddon!F319 = cmbProcessF319.text
                rsAddon!F320 = cmbProcessF320.text
                rsAddon!F321 = cmbProcessF321.text
                rsAddon!F322 = cmbProcessF322.text
                rsAddon!F323 = cmbProcessF323.text
                rsAddon!F324 = cmbProcessF324.text
                rsAddon!F325 = cmbProcessF325.text
                rsAddon!F326 = cmbProcessF326.text
                rsAddon!F327 = cmbProcessF327.text
                rsAddon!F328 = cmbProcessF328.text
                rsAddon!F329 = cmbProcessF329.text
                rsAddon!F330 = cmbProcessF330.text
                rsAddon!F331 = cmbProcessF331.text
                rsAddon!F332 = cmbProcessF332.text
                rsAddon!F333 = cmbProcessF333.text
                rsAddon.Update
                rsAddon.Close
            Next
        
        
        End With
        rsLot.Close
        rsWoStk.Close
    End If
    rsWork.Close
    
    'AuditTrail
    OpenRsAdd rsWork, "", "Select * from " + gnTfatSet + ".dbo.AuditTrail where 1=2"
    With rsWork
        .AddNew
        NullValueChange rsWork
        !TouchValue = mTouchValue
        !Ids = gUser
        !EntryDate = mTouchdate
        !Type = mtype
        !Prefix = mprefix
        'If UCase(gEntrymode) = "ADD" Then
        !srl = msrl
        'Else
        '    !srl = msrl
        'End If
        !Docdate = txtDate.mDocDate
        !Amt = 0
        !Branch = gBranch
        !CompCode = gCompcode
        !Opmode = "A"
        !Party = ""
        !OptionName = "STD LotCreate "
        !WorkStation = "LotCreate"
        !Authorise = "A00"
        !Authids = gUser
        !HWserial = gHWSerial
        .Update
    End With
    rsWork.Close
    
    CnnDatabase.CommitTrans
    
    cmdExit_Click
    
    pointerdefault
    
End Sub

Private Sub cmdStandard_Click()
    'FrameStandardProcess.Visible = True
End Sub

Private Sub CmdWO_Click()
    If gCompany <> "SURAJ" Then Exit Sub
    With frmpickdata
        If gCompany = "SURAJ" Then
                If mtype = "WPL" Then mwotype = "WRK":
                If mtype = "WSL" Then mwotype = "WST":
                If mtype = "WML" Then mwotype = "WMK":
                If mtype = "WDL" Then mwotype = "WDK"
                If mtype = "WIL" Then mwotype = "WSK"
                If mtype = "WTL" Then mwotype = "WTK"
                
                .mRepStr = "Select YearCode+' '+type+' '+Sno+' '+srl as Link,YearCode,Type,Sno,Srl,Convert(Varchar(10),Docdate,103) as Date,Code,Qty,Qty2  from Workorder where  Left(Authorise,1) ='A'  And  type='" + mwotype + "'  Group By YearCode+' '+type+' '+srl,Workorder.Yearcode,Workorder.Type,WorkOrder.Srl,Workorder.Sno,Workorder.Docdate,Workorder.Qty,Workorder.Code,Workorder.qty2 Order BY YearCode+' '+type+' '+Srl "
        End If
        .mRepCode = "PICKDATA - WORKORDER"
        .lblheading.Caption = "Pick from WorkOrder"
        .Tag = "WorkOrderP"
        .mMultiSelect = False
        .Show vbModal
        cmbworkord.AddItem .Tag
        ComboDataSelect cmbworkord, .Tag
        cmbworkord_LostFocus
    End With
    Unload frmpickdata
    'End If
End Sub
Private Function comboboxaddfromdataprocess(msqlstr As String, fldname As String)
    'cmbdata.Clear
    Dim rscnn As New ADODB.Recordset
    
                cmbProcessF319.Clear
                cmbProcessF320.Clear
                cmbProcessF321.Clear
                cmbProcessF322.Clear
                cmbProcessF323.Clear
                cmbProcessF324.Clear
                cmbProcessF325.Clear
                cmbProcessF326.Clear
                cmbProcessF327.Clear
                cmbProcessF328.Clear
                cmbProcessF329.Clear
                cmbProcessF330.Clear
                cmbProcessF331.Clear
                cmbProcessF332.Clear
                cmbProcessF333.Clear
    
    rscnn.CursorLocation = adUseClient
    rscnn.Open msqlstr, CnnDatabase, adOpenKeyset, adLockReadOnly
    If rscnn.EOF = False Then
        rscnn.MoveFirst
        If fldname <> "" Then
            Do Until rscnn.EOF
                cmbProcessF319.AddItem rscnn.Fields(fldname)
                cmbProcessF320.AddItem rscnn.Fields(fldname)
                cmbProcessF321.AddItem rscnn.Fields(fldname)
                cmbProcessF322.AddItem rscnn.Fields(fldname)
                cmbProcessF323.AddItem rscnn.Fields(fldname)
                cmbProcessF324.AddItem rscnn.Fields(fldname)
                cmbProcessF325.AddItem rscnn.Fields(fldname)
                cmbProcessF326.AddItem rscnn.Fields(fldname)
                cmbProcessF327.AddItem rscnn.Fields(fldname)
                cmbProcessF328.AddItem rscnn.Fields(fldname)
                cmbProcessF329.AddItem rscnn.Fields(fldname)
                cmbProcessF330.AddItem rscnn.Fields(fldname)
                cmbProcessF331.AddItem rscnn.Fields(fldname)
                cmbProcessF332.AddItem rscnn.Fields(fldname)
                cmbProcessF333.AddItem rscnn.Fields(fldname)
                rscnn.MoveNext
            Loop
        Else
            Do Until rscnn.EOF
                cmbProcessF319.AddItem rscnn.Fields(fldname)
                cmbProcessF320.AddItem rscnn.Fields(fldname)
                cmbProcessF321.AddItem rscnn.Fields(fldname)
                cmbProcessF322.AddItem rscnn.Fields(fldname)
                cmbProcessF323.AddItem rscnn.Fields(fldname)
                cmbProcessF324.AddItem rscnn.Fields(fldname)
                cmbProcessF325.AddItem rscnn.Fields(fldname)
                cmbProcessF326.AddItem rscnn.Fields(fldname)
                cmbProcessF327.AddItem rscnn.Fields(fldname)
                cmbProcessF328.AddItem rscnn.Fields(fldname)
                cmbProcessF329.AddItem rscnn.Fields(fldname)
                cmbProcessF330.AddItem rscnn.Fields(fldname)
                cmbProcessF331.AddItem rscnn.Fields(fldname)
                cmbProcessF332.AddItem rscnn.Fields(fldname)
                cmbProcessF333.AddItem rscnn.Fields(fldname)
                rscnn.MoveNext
            Loop
        End If
    End If
    rscnn.Close
End Function

Private Sub Form_Load()
    Dim mFrmBackColor As String, mgridBackColor As String, mColCode As String
    'For Back Color
    'mColCode = FindValue("Select ColScheme from nTfatSet.dbo.TfatPass  Where User = '" + gUser + "'")
    'mFrmBackColor = FindValue("Select BackClr From " + gnTfatSet + ".dbo.ColourScheme Where Name = 'Deep Blue'")
    'mgridBackColor = FindValue("Select GridClr From nSuraj.dbo.ColourScheme Where Name ='Dark Jamun'")
    'FrmLot.BackColor = mFrmBackColor
    'FrmLot.GridLot.BackColorFixed = mFrmBackColor
    'FrmLot.GridHeat.BackColorFixed = mFrmBackColor
    'gridFinishSize.BackColorFixed = mFrmBackColor
    'FrmLot.Shape5.BackColor = mFrmBackColor
    'FrmLot.Shape6.BackColor = mFrmBackColor
    'FrmLot.Shape7.BackColor = mFrmBackColor
    'FrmLot.Shape10.BackColor = mFrmBackColor
    'FrmLot.Shape8.BackColor = mFrmBackColor
    'FrmLot.Shape9.BackColor = mFrmBackColor
    'Frame1.BackColor = mFrmBackColor
    'FrameAddon.BackColor = mFrmBackColor
    'FrameMPD.BackColor = mFrmBackColor
    'GridCycle.BackColorFixed = mFrmBackColor
    
    txtDate.periodcheck = "YES"
    formcenter FrmLot
    mtype = gType
    mYearCode = gYearcode
    mTempAlloc = tempfileallocation
    Dim mStoreName As String
        If UCase(gEntrymode) <> "ADD" Then
            msrl = gSrl
            mtype = gType
            mprefix = gPrefix
            mYearCode = gYearcode
            'MsgBox " " + gSrl + " ", vbOKOnly
        Else
            TxtF239.text = Format(Now, "DD/MM/YYYY")
        End If
    
    If mtype = "WPL" Then mwotype = "WRK": mStoreName = "WPD"
    If mtype = "WSL" Then mwotype = "WST": mStoreName = "STD"
    If mtype = "WML" Then mwotype = "WMK": mStoreName = "M.P.D"
    If mtype = "WDL" Then mwotype = "WDK"
    If mtype = "WIL" Then mwotype = "WSK"
    If mtype = "WTL" Then mwotype = "WTK"

    'For Frame hide
    FrameAddon.Visible = True
    
    If UCase(gEntrymode) = "ADD" Then
        'comboboxaddfromdata cmbworkord, "Select YearCode+' '+type+' '+Sno+' '+srl as Name from Workorder where  Left(Authorise,1) ='A'  And  type='" + mwotype + "'  Group By YearCode+' '+type+' '+srl,Workorder.Yearcode,Workorder.Type,WorkOrder.Srl,Workorder.Sno Order BY YearCode+' '+type+' '+Srl ", "Name"
    Else
        comboboxaddfromdata cmbworkord, "Select YearCode+' '+type+' '+Sno+' '+srl as Name from Workorder where type='" + mwotype + "'  And Left(Authorise,1) ='A' Order By YearCode+' '+type+' '+Srl+' '+Sno", "Name"
    End If
    
    If UCase(mtype) = "WPL" Then
        comboboxaddfromdata CmbRefWo, "Select YearCode+' '+type+' '+Sno+' '+srl as Name from Workorder where  Left(Authorise,1) ='A'  And  type='" + mwotype + "'  and (Qty) - (Select Isnull(Sum(Qty),0) From Workorder a Where Type = '" + mtype + "' And Woparent = WorkOrder.Yearcode+Workorder.Type+WorkOrder.SNo+ Workorder.Srl)>1 Group By YearCode+' '+type+' '+srl,Workorder.Yearcode,Workorder.Type,WorkOrder.Srl,Workorder.Sno Order BY YearCode+' '+type+' '+Srl ", "Name"
    End If
    
    comboboxaddfromdata cmbitemcode, "Select Code from ItemMaster where Flag='L' order by Code", "Code"
    comboboxaddfromdata cmbitemname, "Select Name from ItemMaster where Flag='L' order by Name", "Name"
    
    For i = 0 To cmbProcess.Count - 1
        comboboxaddfromdata cmbProcess(i), "Select ProcessCode from ProcessMaster order by 1", "ProcessCode"
    Next
    comboboxaddfromdataprocess "Select ProcessCode from ProcessMaster order by 1", "ProcessCode"
    If UCase(gEntrymode) = "ADD" Then
        ComboDataSelect cmbProcess(0), "RM INSPECTION"
        ComboDataSelect cmbProcess(1), "Coating"
        ComboDataSelect cmbProcess(2), "Draw Bench"
        ComboDataSelect cmbProcess(3), "Heat Treatment"
        ComboDataSelect cmbProcess(4), "Straightening"
        ComboDataSelect cmbProcess(5), "Cutting"
        ComboDataSelect cmbProcess(6), "Anneld Pickling"
        ComboDataSelect cmbProcess(7), "Q.A. Hydro"
        ComboDataSelect cmbProcess(8), "Final Pickling"
        ComboDataSelect cmbProcess(9), "Inspection"
        ComboDataSelect cmbProcess(10), "Marking"
        ComboDataSelect cmbProcess(11), "Despatch"
        
        ComboDataSelect cmbProcess(12), ""
        ComboDataSelect cmbProcess(13), ""
        ComboDataSelect cmbProcess(14), ""
        ComboDataSelect cmbProcess(15), ""
        ComboDataSelect cmbProcess(16), ""
        ComboDataSelect cmbProcess(17), ""
        ComboDataSelect cmbProcess(18), ""
        ComboDataSelect cmbProcess(19), ""
        
        
    End If
    
    'Added By Ritesh for pending second qty add for Suraj
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'WorkOrder'  And COLUMN_NAME ='Pending2'") = "" Then
        CnnDatabase.Execute "Alter Table WorkOrder Add Pending2 Money"
        CnnDatabase.Execute "Update WorkOrder Set Pending2= 0 "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'WorkOrderstk'  And COLUMN_NAME ='Pending2'") = "" Then
        CnnDatabase.Execute "Alter Table WorkOrderStk Add Pending2 Money"
        CnnDatabase.Execute "Update WorkOrderStk Set Pending2= 0 "
    End If
    
    'If mType = "WPL" Then
        'comboboxaddfromdata cmbStore, "Select Name from Stores where Branch='" + gBranch + "' and name like '%" + mStoreName + "%' and name like '%Raw Material%' order by Name", "Name"
        comboboxaddfromdata cmbStore, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        cmbStore.Visible = True
    'End If
    If cmbStore.ListCount > 0 Then cmbStore.ListIndex = 0
    'If mtype = "WSL" Or mtype = "WDL" Then
        comboboxaddfromdata cmbFinalStore, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        comboboxaddfromdata cmb2ndCycle, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        comboboxaddfromdata cmb2ndCycleTo, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
    'ElseIf mtype = "WML" Then
        comboboxaddfromdata cmbPeelingStore, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        comboboxaddfromdata cmbFinalSize, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        comboboxaddfromdata cmbHotFinish, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
        comboboxaddfromdata cmbRBarCutting, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
     If mtype = "WML" Then
        FrameMPD.Visible = True
     End If

'    ElseIf mtype = "WPL" Then
'        cmb2ndCycle.Visible = False
'        cmb2ndCycleTo.Visible = False
'        lblcyclefrom.Visible = False
'        lblcycleto.Visible = False
'        lblDrawbench.Visible = False
'        cmbFinalStore.Visible = False
'        GridCycle.Visible = False
'        cmdcycle.Visible = False
'        lblnoofcycle.Visible = False
'        txtF026.Visible = False
'   End If
    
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
    
    With GridLotFinish
        .Rows = 2
        .Cols = 5
        .FixedCols = 1
        .TextMatrix(0, 1) = "LotNo"
        .TextMatrix(0, 2) = "(Kgs)"
        .TextMatrix(0, 3) = "(Pcs)"
        .ColWidth(0) = 0
        .ColWidth(1) = 800
        .ColWidth(2) = 1000
        .ColWidth(3) = 1000
        .ColWidth(4) = 100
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
         .Cols = 11
         .TextMatrix(0, 0) = "Process"
         .TextMatrix(0, 1) = "Plug/Mandril"
         .TextMatrix(0, 2) = "DIE"
         .TextMatrix(0, 3) = "OD"
         .TextMatrix(0, 4) = "Actual THK"
         .TextMatrix(0, 5) = "Nos."
         .TextMatrix(0, 6) = "Sent To"
         .TextMatrix(0, 7) = "Length"
         .TextMatrix(0, 8) = "Machine"
         .TextMatrix(0, 9) = "Finish Qty"
         .TextMatrix(0, 10) = "Final THK"
         .ColWidth(0) = 600
         .ColWidth(1) = 1000
         .ColWidth(2) = 1000
         .ColWidth(3) = 1000
         .ColWidth(4) = 1000
         .ColWidth(5) = 1000
         .ColWidth(6) = 2000
         .ColWidth(7) = 1000
         .ColWidth(8) = 2000
         .ColWidth(9) = 1000
         .ColWidth(10) = 1000
    End With
    txtDate.getdate Date
   ' DateRm.getdate Date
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
    If gType = "WDL" Then
        Label14(11).Visible = True
        Label14(12).Visible = True
        txtaF193.Visible = True
        txtaF192.Visible = True
        txtaF195.Visible = True
    Else
        'Label14(11).Visible = True
        'Label14(12).Visible = True
        txtaF193.Visible = True
        txtaF192.Visible = True
        txtaF195.Visible = True
    End If
    Load FrmMachinePlan
    
    If txtaF009.Visible = True Then Label14(34).Visible = True
    If txtaF002.Visible = True Then Label14(35).Visible = True
    If UCase(gEntrymode) <> "ADD" Then GetDataEdit
    If UCase(gEntrymode) = "PRINT" Then cmdSave.Enabled = False
    
    If UCase(gUser) <> "SUPER" Then
        cmbitemcode.Enabled = False
        cmbitemname.Enabled = False
        cmdaddprocess.Visible = False
        cmdEditProcess.Visible = False
        cmdeleteprocess.Visible = False
    End If
'    allocation.mAllocationCanEdit = "OD THK GRADE LENGTH"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    cmdExit_Click
End Sub



Private Sub gridcycle_DblClick()
    If GridCycle.ColSel < 1 Then
        txtCycle.Visible = False
        Exit Sub
    End If
    
    If GridCycle.ColSel = 9 Then
        txtCycle.Visible = False
        Exit Sub
    End If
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
    If GridHeat.TextMatrix(mRow, mCol) = "" Then Exit Sub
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
        GridHeat.Col = mCol
        txtBatchQty.Move GridHeat.Left + GridHeat.CellLeft, GridHeat.Top + GridHeat.CellTop, GridHeat.CellWidth, GridHeat.CellHeight
        txtBatchQty.text = Val(GridHeat.TextMatrix(mRow, mCol))
        txtBatchQty.Visible = True
        txtBatchQty.SetFocus
    End If
End Sub

Private Sub gridlot_DblClick()
    mRow = GridLot.RowSel
    mCol = GridLot.ColSel
    If Val(GridLot.TextMatrix(mRow, mCol)) <> 0 And mCol <> 1 Then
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

Private Sub GridLotFinish_Click()
    mRow = GridLotFinish.RowSel
    mCol = GridLotFinish.ColSel
    If Val(GridLotFinish.TextMatrix(mRow, mCol)) <> 0 And mCol <> 1 And mCol <> 2 And mCol <> 4 Then
        GridLotFinish.Row = mRow
        GridLotFinish.Col = mCol
        txtLotFinish.text = Val(GridLotFinish.TextMatrix(mRow, mCol))
        txtLotFinish.Top = GridLotFinish.Top + GridLotFinish.CellTop
        txtLotFinish.Left = GridLotFinish.Left + GridLotFinish.CellLeft
        txtLotFinish.Height = GridLotFinish.CellHeight
        txtLotFinish.Width = GridLotFinish.CellWidth
        txtLotFinish.Visible = True
        txtLotFinish.SetFocus
    End If
End Sub

Private Sub Text1_Change()

End Sub

Private Sub txtaF010_Change()
    If Val(txtaF010.text) <> 0 And Val(txtF211.text) <> 0 Then
        txtF279.text = Round(txtF005.text * (txtaF010.text) / 100, 2)
        
        If Val(txtF279.text) <= Val(txtF211.text) Then
            txtF277.text = Round(txtF279.text - txtF211.text, 2)
        Else
            txtF279.text = ""
            txtF277.text = ""
        End If
    Else
        txtF279.text = ""
        txtF277.text = ""
    End If
End Sub

Private Sub txtaF017_Click()
    If txtaF017.text = "" Then txtaF017.text = Format(Now, "DD/MM/YYYY")
End Sub

Private Sub txtaF017_LostFocus()
    If IsDate(txtaF017.text) = True Then
        txtaF017.text = Format(txtaF017.text, "DD/MM/YYYY")
    Else
        MsgBox "Date format not ok ", vbOKOnly + vbInformation
        txtaF017.SetFocus
    End If
End Sub

Private Sub txtBatchQty_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(GridHeat.TextMatrix(mRow, mCol)) > Val(GridHeat.TextMatrix(mRow, 1)) Then
            GridHeat.TextMatrix(mRow, mCol) = Val(GridHeat.TextMatrix(mRow, 1))
        Else
            GridHeat.TextMatrix(mRow, mCol) = Val(txtBatchQty.text)
        End If
        txtBatchQty.Visible = False
        'If mCol = 0 Then CollectHeatNo
    End If
    'numtxt KeyAscii, txtBatchQty
End Sub

Private Sub txtCycle_Change()
    GridCycle.TextMatrix(mRowSel, mColSel) = IIf(Trim(txtCycle.text) <> 0, txtCycle.text, "")
    If Val(GridCycle.TextMatrix(mRowSel, 3)) <> 0 Then
        Dim mPlug As Double, mDie As Double
        
        Dim mOd1 As Double, mThk As Double, mNos As Double, mLength As Double
        If mColSel = 3 Then
            GridCycle.TextMatrix(mRowSel, 2) = GridCycle.TextMatrix(mRowSel, 3)
        End If
        If GridCycle.TextMatrix(mRowSel, 3) <> "" And GridCycle.TextMatrix(mRowSel, 4) <> "" Then
            If mColSel <> 1 Then GridCycle.TextMatrix(mRowSel, 1) = Val(GridCycle.TextMatrix(mRowSel, 3)) - (Val(GridCycle.TextMatrix(mRowSel, 4)) * 2)
        End If
        
        GridCycle.TextMatrix(mRowSel, 9) = Round(Val(Val(Val(GridCycle.TextMatrix(mRowSel, 3)) - Val(GridCycle.TextMatrix(mRowSel, 4)))) * Val(Val(GridCycle.TextMatrix(mRowSel, 4)) * 0.02503) * Val(Val(GridCycle.TextMatrix(mRowSel, 7)) * Val(GridCycle.TextMatrix(mRowSel, 5))), 2)
        
        With GridLotFinish
            For i = 1 To .Rows - 1
                If Val(GridCycle.TextMatrix(mRowSel, 9)) <> 0 Then .TextMatrix(i, 2) = GridCycle.TextMatrix(mRowSel, 9)
                If Val(GridCycle.TextMatrix(mRowSel, 9)) <> 0 Then .TextMatrix(i, 4) = "C"
            Next
        End With
        
        If Val(GridCycle.TextMatrix(mRowSel, 9)) <> 0 Then
            If Val(txtF005.text) <> 0 Then
                txtF211.text = Round(Val(txtF005.text) - Val(GridCycle.TextMatrix(mRowSel, 9)), 2)
                txtF212.text = Round(Val(txtF211.text) / Val(txtF005.text) * 100, 2)
                TxtF240.text = Round(Val(txtF005.text) / Val(txtF013.text), 2)
                
            End If
            If Val(GridLotFinish.TextMatrix(1, 2)) <> 0 And Val(GridLotFinish.TextMatrix(1, 3)) <> 0 Then
                TxtF241.text = Round(Val(GridLotFinish.TextMatrix(1, 2)) / Val(GridLotFinish.TextMatrix(1, 3)), 2)
                
            End If
            txtF233.text = Round(Val(GridCycle.TextMatrix(mRowSel, 9)), 2)
        End If
    End If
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
    ElseIf KeyCode = 13 Then
        txtCycle.Visible = False
        
    End If
End Sub

Private Sub txtLot_nextsetfocus()
    GridLot.TextMatrix(mRow, mCol) = txtLot.text
    txtLot.Visible = False
End Sub

Private Sub txtCycle_KeyPress(KeyAscii As Integer)
    If InStr("6 1", CStr(mColSel)) = 0 Then numtxt KeyAscii, txtCycle
End Sub

Private Sub txtF005_Validate(Cancel As Boolean)
    Dim mWOP As String, mQtyW As String
    'Validation for now allow more than RM Qty from Workorder
'    mWOP = mWYearCode + mWType + mWPrefix + mWSno + mWSrl
'    mQtyW = Val(FindValue("Select isnull(Sum(Qty),0) From Workorder Where WOParent = '" + mWOP + "' And right(Type,1)='L'"))
'    If Val(mQtyW) = 0 Then
'        If Val(TxtF005.text) > Val(txtQty.text) Then
'            MsgBox "RM qty not allow more than workorder RM Qty", vbOKOnly + vbInformation
'            TxtF005.GetData 0
'            TxtF005.SetFocus
'        End If
'    Else
'        If Val(mQtyW) + Val(TxtF005.text) > Val(txtQty.text) Then
'            MsgBox "RM qty not allow more than workorder RM Qty", vbOKOnly + vbInformation
'            TxtF005.GetData 0
'            TxtF005.SetFocus
'        End If
'    End If
End Sub

Private Sub TxtF239_Change()
    If TxtF239.text = "" Then TxtF239.text = Format(Now, "DD/MM/YYYY")
End Sub

Private Sub TxtF239_LostFocus()
    If IsDate(TxtF239.text) = True Then
        TxtF239.text = Format(TxtF239.text, "DD/MM/YYYY")
    Else
        MsgBox "Date format not ok ", vbOKOnly + vbInformation
        TxtF239.SetFocus
    End If
End Sub

Private Sub txtF275_LostFocus()
    Dim m As String, m1 As String
    m = Round((Val(Val(GridLotFinish.TextMatrix(1, 2)) * Val(txtF006.text)) + Val(txtF281.text) + Val(txtF283.text) + Val(txtF275.text) + Val(txtF284.text) + Val(txtF277.text) + Val(txtF279.text)), 2)
    m1 = Round(Val(Val(GridLot.TextMatrix(1, 2)) * Val(txtF006.text)), 2)
    If Val(Round(m, 2)) > Val(Round(m1, 2)) Then
            MsgBox "Extra Qty in kgs not accepted more than RM Qty..!", vbOKOnly + vbInformation
            'txtF283.SetFocus
            Exit Sub
    End If
End Sub

Private Sub txtF277_LostFocus()
   Dim m As String, m1 As String
    m = Round((Val(Val(GridLotFinish.TextMatrix(1, 2)) * Val(txtF006.text)) + Val(txtF281.text) + Val(txtF283.text) + Val(txtF275.text) + Val(txtF284.text) + Val(txtF277.text) + Val(txtF279.text)), 2)
    m1 = Round(Val(Val(GridLot.TextMatrix(1, 2)) * Val(txtF006.text)), 2)
    If Val(Round(m, 2)) > Val(Round(m1, 2)) Then
            MsgBox "Extra Qty in kgs not accepted more than RM Qty..!", vbOKOnly + vbInformation
            'txtF283.SetFocus
            Exit Sub
    End If

End Sub

Private Sub txtF279_LostFocus()
       Dim m As String, m1 As String
        m = Round((Val(Val(GridLotFinish.TextMatrix(1, 2)) * Val(txtF006.text)) + Val(txtF281.text) + Val(txtF283.text) + Val(txtF275.text) + Val(txtF284.text) + Val(txtF277.text) + Val(txtF279.text)), 2)
        m1 = Round(Val(Val(GridLot.TextMatrix(1, 2)) * Val(txtF006.text)), 2)
    If Val(Round(m, 2)) > Val(Round(m1, 2)) Then
            MsgBox "Extra Qty in kgs not accepted more than RM Qty..!", vbOKOnly + vbInformation
            'txtF283.SetFocus
            Exit Sub
    End If
End Sub

Private Sub txtF281_LostFocus()
    Dim m As String, m1 As String
    m = Round((Val(Val(GridLotFinish.TextMatrix(1, 2)) * Val(txtF006.text)) + Val(txtF281.text) + Val(txtF283.text) + Val(txtF275.text) + Val(txtF284.text) + Val(txtF277.text) + Val(txtF279.text)), 2)
    m1 = Round(Val(Val(GridLot.TextMatrix(1, 2)) * Val(txtF006.text)), 2)
    If Val(Round(m, 2)) > Val(Round(m1, 2)) Then
            MsgBox "Extra Qty in kgs not accepted more than RM Qty..!", vbOKOnly + vbInformation
            'txtF283.SetFocus
            Exit Sub
    End If
End Sub

Private Sub txtF283_LostFocus()
    Dim m As String, m1 As String
    m = Round((Val(Val(GridLotFinish.TextMatrix(1, 2)) * Val(txtF006.text)) + Val(txtF281.text) + Val(txtF283.text) + Val(txtF275.text) + Val(txtF284.text) + Val(txtF277.text) + Val(txtF279.text)), 2)
    m1 = Round(Val(Val(GridLot.TextMatrix(1, 2)) * Val(txtF006.text)), 2)
    If Val(Round(m, 2)) > Val(Round(m1, 2)) Then
            MsgBox "Extra Qty in kgs not accepted more than RM Qty..!", vbOKOnly + vbInformation
            'txtF283.SetFocus
            Exit Sub
    End If
End Sub

Private Sub txtF284_LostFocus()
Dim m As String, m1 As String
    m = Round((Val(Val(GridLotFinish.TextMatrix(1, 2)) * Val(txtF006.text)) + Val(txtF281.text) + Val(txtF283.text) + Val(txtF275.text) + Val(txtF284.text) + Val(txtF277.text) + Val(txtF279.text)), 2)
    m1 = Round(Val(Val(GridLot.TextMatrix(1, 2)) * Val(txtF006.text)), 2)
    If Val(Round(m, 2)) > Val(Round(m1, 2)) Then
            MsgBox "Extra Qty in kgs not accepted more than RM Qty..!", vbOKOnly + vbInformation
            'txtF283.SetFocus
            Exit Sub
    End If

End Sub

Private Sub TxtHeatNo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        CollectHeatNo
    End If
End Sub

Private Sub TxtHeatNo_LostFocus()
    CollectHeatNo
End Sub

Private Sub txtLot_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Round(Val(txtLot.text), 0) > Round(Val(lblqty.Caption), 0) Then
            MsgBox "Dear " + gUser + ", Lot qty not accept greater then Workorder Qty RM"
            txtLot.SetFocus
            Exit Sub
        End If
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
     If Round(Val(txtLot.text), 0) > Round(Val(lblqty.Caption), 0) Then
            MsgBox "Dear " + gUser + ", Lot qty not accept greater then Workorder Qty RM"
            txtLot.SetFocus
            Exit Sub
    End If
End Sub

Private Sub CollectHeatNo()
    If cmbitemcode.text = "" Or allocation.mblankgrid = True Then
        MsgBox gUser + ", Raw Material product code or Allocation not entered. Can't accept.", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If cmbStore.ListIndex = -1 Then
        MsgBox gUser + ", Raw Material Store not selected", vbOKOnly + vbInformation
        cmbStore.SetFocus
        Exit Sub
    End If
    
    Dim rsBatch As New ADODB.Recordset, mHeatNo As String, mStore As String
    
    GridHeat.FixedRows = 0: GridHeat.FixedCols = 0: GridHeat.Rows = 1
    GridHeat.Cols = 3
    mStore = FindValue("Select IsNull(Code,'') from Stores where Branch='" + gBranch + "' and Name='" + cmbStore.text + "'")
    GridHeat.ColWidth(0) = 5000
    Dim mAllotqty As Currency, mBatchQty As Currency
    
    Dim mGradeList As String
    Dim mGrade As String
    mGrade = allocation.AllocationString("xLength", "xGrade")
    mGrade = Replace(mGrade, "xGRADE='", "")
    mGrade = Replace(mGrade, "' ", "")
    Dim mArr() As String
    mArr = Split(ReadFile1(App.Path + "\TfatLotGrade.Inf"), "^")
    For i = 0 To UBound(mArr)
            If InStr(Trim(mArr(i)), mGrade) <> 0 Then
                mGradeList = mArr(i)
                
            Else
                If mGradeList = "" Then mGradeList = "'" + mGrade + "'"
            End If
    Next
    
    rsBatch.CursorLocation = adUseClient
    'rsBatch.Open "Select Code,Batch From Stock Where Code='" + cmbitemcode.text + "' And SubType in ('IC','RP','MP') And NotinStock=0 And QCDone=1 And Batch<>'' " + IIf(cmbStore.Visible = True, " and Store='" + mStore + "'", "") + " " + IIf(allocation.AllocationString("xLength") <> "", " And " + allocation.AllocationString("xLength", "xOD xThk xGrade"), "") + "  order by Batch", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
     
     Dim xstr As String
    
    xstr = "Select Code,Batch From Stock Where Code='" + cmbitemcode.text + "' And SubType in ('IC','RP','MP','IA','GT') And NotinStock=0 And QCDone=1 And Qty>0 And Batch='" + txtHeatNo.text + "' " + IIf(cmbStore.Visible = True, " and Store='" + mStore + "'", "") + " and  xgrade in (" + mGradeList + ")  order by Batch"
    
    rsBatch.Open xstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsBatch.EOF = False Then
        'rsBatch.MoveFirst
        'Do While rsBatch.EOF = False
            mBatchQty = FindValue("Select IsNull(sum(Qty),0) from Stock Where Code='" + rsBatch!Code + "' and Batch='" + rsBatch!Batch + "' and Store='" + mStore + "' And NotinStock=0 And QCDone=1 and  xgrade in (" + mGradeList + ") ")
            Dim mICode As String, mWoLink As String
            mICode = rsBatch!Code
            'Changed on 17-09-2010
            'mAllotQty = FindValue("Select IsNull(Sum(Cast(F014 as Money)),0) from AddonWo where Type='" + mType + "' and F020='" + rsBatch!Batch + "'")
            If FindValue("Select Top 1 IsNull((Cast(F014 as Money)),0) From AddonWO Inner Join WorkOrderStk on WorkOrderStk.Branch = AddonWo.BRanch And WorkOrderStk.YearCode = AddonWO.YearCode And WorkOrderStk.Type = AddonWO.Type And WorkOrderStk.Prefix = AddonWO.Prefix And WorkOrderStk.Srl = AddonWo.Srl Where F020='" + rsBatch!Batch + "' And WorkOrderStk.Code = '" + rsBatch!Code + "'  and  xgrade in (" + mGradeList + ")") <> "" Then
                mAllotqty = FindValue("Select Top 1 IsNull((Cast(F014 as Money)),0) From AddonWO Inner Join WorkOrderStk on WorkOrderStk.Branch = AddonWo.BRanch And WorkOrderStk.YearCode = AddonWO.YearCode And WorkOrderStk.Type = AddonWO.Type And WorkOrderStk.Prefix = AddonWO.Prefix And WorkOrderStk.Srl = AddonWo.Srl Where F020='" + rsBatch!Batch + "' And WorkOrderStk.Code = '" + rsBatch!Code + "'  and  xgrade in (" + mGradeList + ")")
            Else
                mAllotqty = 0
            End If
                If (mBatchQty - mAllotqty) > 0 Then
                    GridHeat.AddItem rsBatch!Batch + vbTab + CStr(mBatchQty - mAllotqty) + vbTab + CStr(mBatchQty - mAllotqty)
                ElseIf (mBatchQty - mAllotqty) < 0 Then
                    MsgBox "Heat No. is already Reserverd", vbOKOnly + vbInformation
                Else
                    MsgBox "Heat No. Not found", vbOKOnly + vbInformation
                End If
         '   rsBatch.MoveNext
        'Loop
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
    Dim mRemark As String, rsData As New ADODB.Recordset, mWOP As String
    OpenRsView rsData, "WorkOrder", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Left(Srl,11)='" + gSrl + "'"
    If rsData.EOF = False Then
        Dim mNo As Integer, n As Integer, x As Integer
        mWOP = Left(rsData!WoParent, 11) + " " + Mid(rsData!WoParent, 12, 3) + " " + Mid(rsData!WoParent, 15, 5) + " " + Right(rsData!WoParent, 6)
        cmbworkord.AddItem mWOP
        ComboDataSelect cmbworkord, mWOP
        cmbworkord.Enabled = False
        mWYearCode = Left(cmbworkord.text, 11)
        mWType = Mid(cmbworkord.text, 13, 3)
        mWSrl = Right(cmbworkord.text, 6)
        mWSno = Mid(cmbworkord.text, 17, 5)
        txtDate.getdate rsData!Docdate
        txtNarr.text = rsData!Narr
        mRemark = rsData!Remark
        txtfinishqty.text = rsData!Qty
        txtfinishqty2.text = rsData!Qty2
        txtitem.text = FindValue("Select IsNull(Code+' '+Name,'') from ItemMaster where Code='" + rsData!Code + "'")
        Dim rsAddon As New ADODB.Recordset, rsStock As New ADODB.Recordset
        OpenRsView rsStock, "WorkOrderStk", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and left(Srl,11)='" + gSrl + "'"
        If rsStock.EOF = False Then
            cmbitemcode.text = rsStock!Code
            cmbitemname.text = FindValue("Select IsNull(Name,'') from ItemMaster where code='" + rsStock!Code + "'")
            'lblunit.Caption = rsItemCode.Fields("unit")
            Call allocation.GetData(cmbitemcode.text)
            allocation.PickDataFromTable rsStock
            
            txtqty.text = rsStock!Qty
            txtqty2.text = rsStock!Qty2
        End If
        rsStock.Close
        
        OpenRsView rsAddon, "AddonWO", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "'  and left(Srl,11)='" + gSrl + "'"
        
        If rsAddon.EOF = False Then
        Dim rsFind As New ADODB.Recordset
        OpenRsView rsFind, "AddonWo", "Yearcode='" + gYearcode + "' and Type='" + gType + "'  and left(Srl,11)='" + gSrl + "'", ""
        If rsFind.EOF = False Then
            'Dim mAlloc As String
            Dim mHeatNo As String, mAllotqty As String
                txtF005.GetData rsFind!F005
                txtF013.GetData rsFind!F013
                txtF006.GetData rsFind!F006
                txtF007.GetData rsFind!F007
                txtF008.GetData rsFind!F008
                mHeatNo = rsFind!F020 'Heat No. allotment
                mAllotqty = rsFind!F014
                txtaF002.text = rsFind!F002
                txtaF003.text = rsFind!F003
                txtaF004.text = rsFind!F004
                txtaF009.text = rsFind!F009
                txtaF010.text = rsFind!F010
                txtaF011.text = rsFind!F011
                txtaF016.text = rsFind!F016
                txtaF017.text = rsFind!F017
                txtaF191.text = rsFind!F191
                txtaF192.text = rsFind!F192
                txtaF193.text = rsFind!F193
                txtaF195.text = rsFind!F195
                txtF026.text = Val(rsFind!F026)
                
                txtF045.text = rsFind!F045
                txtF056.text = rsFind!F056
                txtF067.text = rsFind!F067
                txtF078.text = rsFind!F078
                txtF089.text = rsFind!F089
                txtF100.text = rsFind!f100
                txtF111.text = rsFind!F111
                txtF122.text = rsFind!F122
                ComboDataSelect CmbF315, rsFind!F315
                If mtype = "WML" Then
                    'For MPD Plant
                    Dim mStore As String, mStoreName As String
                    'Peeling Size
                    mStore = FindValue("Select IsNull(Code,'') from Stores where Code='" + rsFind!F159 + "' And Branch ='" + gBranch + "'")
                    mStoreName = FindValue("Select IsNull(Name,'') from Stores where Code='" + rsFind!F159 + "' And Branch ='" + gBranch + "'")
                    ComboDataSelect cmbRBarCutting, mStoreName
                    txtF151.text = rsFind!F151
                    txtF152.text = rsFind!F152
                    txtF153.text = rsFind!F153
                    txtF154.text = rsFind!F154
                    'R.Bar Cutting Planning
                    mStore = FindValue("Select IsNull(Code,'') from Stores where Code='" + rsFind!F169 + "' And Branch ='" + gBranch + "'")
                    mStoreName = FindValue("Select IsNull(Name,'') from Stores where Code='" + rsFind!F169 + "' And Branch ='" + gBranch + "'")
                    txtF162.text = rsFind!F162
                    txtF163.text = rsFind!F163
                    txtF164.text = rsFind!F164
                    txtF166.text = rsFind!F166
                    txtF167.text = rsFind!F167
                     txtF168.text = rsFind!F168
                    
                    'Hot Finish Size
                    mStore = FindValue("Select IsNull(Code,'') from Stores where Code='" + rsFind!F179 + "' And Branch ='" + gBranch + "'")
                    mStoreName = FindValue("Select IsNull(Name,'') from Stores where Code='" + rsFind!F169 + "' And Branch ='" + gBranch + "'")
                    ComboDataSelect cmbHotFinish, mStoreName
                    txtF171.text = rsFind!F171
                    txtF173.text = rsFind!F173
                    txtF174.text = rsFind!F174
                    txtF175.text = rsFind!F175
                    txtF176.text = rsFind!F176
                    txtF177.text = rsFind!F177
                    txtF178.text = rsFind!F178
                    'Final Size
                    mStore = FindValue("Select IsNull(Code,'') from Stores where Code='" + rsFind!F189 + "' And Branch ='" + gBranch + "'")
                    mStoreName = FindValue("Select IsNull(Name,'') from Stores where Code='" + rsFind!F189 + "' And Branch ='" + gBranch + "'")
                    ComboDataSelect cmbFinalSize, mStoreName
                    txtF181.text = rsFind!F181
                    txtF182.text = rsFind!F182
                    txtF183.text = rsFind!F183
                    txtF184.text = rsFind!F184
                    txtF185.text = rsFind!F185
                    txtF186.text = rsFind!F186
                    txtF187.text = rsFind!F187
                    txtF188.text = rsFind!F188
                End If
                'Standard Process And Final Size
                txtF201.text = rsFind!F201
                txtF202.text = rsFind!F202
                txtF203.text = rsFind!F203
                txtF204.text = rsFind!F204
                txtF205.text = rsFind!F205
                txtF206.text = rsFind!F206
                txtF207.text = rsFind!F207
                txtF208.text = rsFind!F208
                txtF209.text = rsFind!F209
                txtF210.text = rsFind!F210
                If mtype <> "WML" Then
                     txtULength.text = rsFind!F186
                End If
                txtF211.text = rsFind!F211
                txtF212.text = rsFind!F212
                txtF233.text = rsFind!F233
                txtF234.text = rsFind!F234
                TxtF235.text = rsFind!F235
                
                ComboDataSelect CmbRefWo, rsFind!F236
                txtF238.text = rsFind!F238
                TxtF239.text = rsFind!F239
                TxtF240.text = rsFind!F240
                TxtF241.text = rsFind!F241
                        
                txtF243.text = rsFind!F243
                txtF244.text = rsFind!F244
                txtF245.text = rsFind!F245
                txtF246.text = rsFind!F246
                txtF247.text = rsFind!F247
                txtF248.text = rsFind!F248
                txtF249.text = rsFind!F249
                txtF249.text = rsFind!F250
                txtF251.text = rsFind!F251
                txtF252.text = rsFind!F252
                txtF253.text = rsFind!F253
                txtF254.text = rsFind!F254
                txtF255.text = rsFind!F255
                txtF256.text = rsFind!F256
                txtF257.text = rsFind!F257
                txtF258.text = rsFind!F258
                txtF259.text = rsFind!F259
                txtF260.text = rsFind!F260
                txtF261.text = rsFind!F261
                txtF262.text = rsFind!F262
                txtF263.text = rsFind!F263
                txtF264.text = rsFind!F264
                txtF265.text = rsFind!F265
                txtF266.text = rsFind!F266
                txtF267.text = rsFind!F267
                txtF268.text = rsFind!F268
                txtF269.text = rsFind!F269
                txtF270.text = rsFind!F270
                txtF271.text = rsFind!F271
                txtF272.text = rsFind!F272
                txtF273.text = rsFind!F273
                
                'txtF274.text = rsFind!F274
                txtF275.text = rsFind!F275
                txtF276.text = rsFind!F276
                txtF277.text = rsFind!F277
                txtF278.text = rsFind!F278
                txtF279.text = rsFind!F279
                txtF280.text = rsFind!F280
                txtF281.text = rsFind!F281
                txtF282.text = rsFind!F282
                txtF283.text = rsFind!F283
                txtF284.text = rsFind!F284
                 
                
                'DateRm.mDate = rsFind!F274
                'DateRm.mDocDate = rsFind!F274
                
            For i = 0 To rsFind.Fields.Count - 1
'                If UCase(gUser) <> "SUPER" Then
'                    cmbProcess(0).Enabled = False
'                    cmbProcess(1).Enabled = False
'                    cmbProcess(2).Enabled = False
'                    cmbProcess(3).Enabled = False
'                    cmbProcess(4).Enabled = False
'                    cmbProcess(5).Enabled = False
'                    cmbProcess(6).Enabled = False
'                    cmbProcess(7).Enabled = False
'                    cmbProcess(8).Enabled = False
'                    cmbProcess(9).Enabled = False
'                    cmbProcess(10).Enabled = False
'                    cmbProcess(11).Enabled = False
'                    cmbProcess(12).Enabled = False
'                    cmbProcess(13).Enabled = False
'                    cmbProcess(14).Enabled = False
'                    cmbProcess(15).Enabled = False
'                    cmbProcess(16).Enabled = False
'                    cmbProcess(17).Enabled = False
'                    cmbProcess(18).Enabled = False
'                    cmbProcess(19).Enabled = False
'                Else
                    cmbProcess(0).Enabled = True
                    cmbProcess(1).Enabled = True
                    cmbProcess(2).Enabled = True
                    cmbProcess(3).Enabled = True
                    cmbProcess(4).Enabled = True
                    cmbProcess(5).Enabled = True
                    cmbProcess(6).Enabled = True
                    cmbProcess(7).Enabled = True
                    cmbProcess(8).Enabled = True
                    cmbProcess(9).Enabled = True
                    cmbProcess(10).Enabled = True
                    cmbProcess(11).Enabled = True
                    cmbProcess(12).Enabled = True
                    cmbProcess(13).Enabled = True
                    cmbProcess(14).Enabled = True
                    cmbProcess(15).Enabled = True
                    cmbProcess(16).Enabled = True
                    cmbProcess(17).Enabled = True
                    cmbProcess(18).Enabled = True
                    cmbProcess(19).Enabled = True
                'End If
                If rsFind!F213 <> "" Then
                     ComboDataSelect cmbProcess(0), rsFind!F213
                End If
                If rsFind!F214 <> "" Then
                    ComboDataSelect cmbProcess(1), rsFind!F214
                End If
                If rsFind!F215 <> "" Then
                    ComboDataSelect cmbProcess(2), rsFind!F215
                End If
                If rsFind!F216 <> "" Then
                    ComboDataSelect cmbProcess(3), rsFind!F216
                End If
                If rsFind!F217 <> "" Then
                    ComboDataSelect cmbProcess(4), rsFind!F217
                End If
                If rsFind!F218 <> "" Then
                    ComboDataSelect cmbProcess(5), rsFind!F218
                End If
                
                If rsFind!F219 <> "" Then
                    ComboDataSelect cmbProcess(6), rsFind!F219
                End If
                If rsFind!F220 <> "" Then
                    ComboDataSelect cmbProcess(7), rsFind!F220
                End If
                If rsFind!F221 <> "" Then
                    ComboDataSelect cmbProcess(8), rsFind!F221
                End If
                If rsFind!F222 <> "" Then
                    ComboDataSelect cmbProcess(9), rsFind!F222
                End If
                If rsFind!F223 <> "" Then
                    ComboDataSelect cmbProcess(10), rsFind!F223
                End If
                If rsFind!F224 <> "" Then
                    ComboDataSelect cmbProcess(11), rsFind!F224
                End If
                If rsFind!F225 <> "" Then
                    ComboDataSelect cmbProcess(12), rsFind!F225
                End If
                If rsFind!F226 <> "" Then
                    ComboDataSelect cmbProcess(13), rsFind!F226
                End If
                If rsFind!F227 <> "" Then
                    ComboDataSelect cmbProcess(14), rsFind!F227
                End If
                If rsFind!F228 <> "" Then
                    ComboDataSelect cmbProcess(15), rsFind!F228
                End If
                If rsFind!F229 <> "" Then
                    ComboDataSelect cmbProcess(16), rsFind!F229
                End If
                If rsFind!F230 <> "" Then
                    ComboDataSelect cmbProcess(17), rsFind!F230
                End If
                If rsFind!F231 <> "" Then
                    ComboDataSelect cmbProcess(18), rsFind!F231
                End If
                If rsFind!F232 <> "" Then
                    ComboDataSelect cmbProcess(19), rsFind!F232
                End If
                If rsFind!F319 <> "" Then
                    ComboDataSelect cmbProcessF319, rsFind!F319
                End If
                If rsFind!F320 <> "" Then
                    ComboDataSelect cmbProcessF320, rsFind!F320
                End If
                If rsFind!F321 <> "" Then
                    ComboDataSelect cmbProcessF321, rsFind!F321
                End If
                If rsFind!F322 <> "" Then
                    ComboDataSelect cmbProcessF322, rsFind!F322
                End If
                If rsFind!F323 <> "" Then
                    ComboDataSelect cmbProcessF323, rsFind!F323
                End If
                If rsFind!F324 <> "" Then
                    ComboDataSelect cmbProcessF324, rsFind!F324
                End If
                If rsFind!F325 <> "" Then
                    ComboDataSelect cmbProcessF325, rsFind!F325
                End If
                If rsFind!F326 <> "" Then
                    ComboDataSelect cmbProcessF326, rsFind!F326
                End If
                If rsFind!F327 <> "" Then
                    ComboDataSelect cmbProcessF327, rsFind!F327
                End If
                If rsFind!F328 <> "" Then
                    ComboDataSelect cmbProcessF328, rsFind!F328
                End If
                If rsFind!F329 <> "" Then
                    ComboDataSelect cmbProcessF329, rsFind!F329
                End If
                If rsFind!F330 <> "" Then
                    ComboDataSelect cmbProcessF330, rsFind!F330
                End If
                If rsFind!F331 <> "" Then
                    ComboDataSelect cmbProcessF331, rsFind!F331
                End If
                If rsFind!F332 <> "" Then
                    ComboDataSelect cmbProcessF332, rsFind!F332
                End If
                If rsFind!F333 <> "" Then
                    ComboDataSelect cmbProcessF333, rsFind!F333
                End If
            Next
        End If
        rsFind.Close
            
            txtfinishqty2.text = rsAddon!F001 'Pcs of Pipe
            
            'Dim mHeatNo As String
            mHeatNo = rsAddon!F020     'Heat No. allotment
            mAllotqty = rsAddon!F014
            'For i = 0 To rsAddon.RecordCount
            For i = 0 To 1
            'If InStr(GridHeat.text, mHeatNo) <> 0 Then
                    GridHeat.Row = i
                    GridHeat.Col = 0
                    If i = 0 Then
                        GridHeat.TextMatrix(i, 0) = "Heat No"
                        GridHeat.TextMatrix(i, 1) = "Qty"
                        GridHeat.TextMatrix(i, 2) = "Allot Qty"
                    Else
                    'If GridHeat.CellBackColor = vbGreen Then
                        GridHeat.TextMatrix(i, 0) = mHeatNo
                        GridHeat.TextMatrix(i, 1) = mAllotqty
                        GridHeat.TextMatrix(i, 2) = mAllotqty
                    End If
            'End If
            Next
            
            ComboDataSelect cmbFinalStore, FindValue("Select IsNull(Name,'') from Stores where Code='" + rsAddon!F021 + "' and Branch='" + gBranch + "'")
            ComboDataSelect cmb2ndCycle, FindValue("Select IsNull(Name,'') from Stores where Code='" + rsAddon!F024 + "' and Branch='" + gBranch + "'")
            ComboDataSelect cmb2ndCycleTo, FindValue("Select IsNull(Name,'') from Stores where Code='" + rsAddon!F025 + "' and Branch='" + gBranch + "'")
            
            'If mtype = "WSL" Or mtype = "WTL" Or mtype = "WDL" Then
                'No. of Cycle for SPD,STD Plant
                txtF026.text = Val(rsAddon!F026) 'No. of Cycle
                
                GridCycle.Rows = Val(txtF026.text) + 1
                mNo = 27
                Dim mno2 As String
                mno2 = 285
                For n = 1 To GridCycle.Rows - 1
                    'For X = 1 To 6  'Change
                    For x = 1 To 8  'Add
                        GridCycle.TextMatrix(n, x) = rsAddon.Fields("F" + IIf(mNo < 100, "0", "") + Trim(Str(mNo)))
                        mNo = mNo + 1
                    Next
                    
                    For x = 9 To 11 'Add
                        mNo = mNo + 1
                    Next
                    'For x = 10 To 10
                    '    GridCycle.TextMatrix(n, x) = rsAddon!f285
                    'Next
                    For x = 10 To 10  'Add
                        GridCycle.TextMatrix(n, x) = rsAddon.Fields("F" + IIf(mno2 < 100, "0", "") + Trim(Str(mno2)))
                        mno2 = mno2 + 1
                    Next
                    
                Next
            'ElseIf mtype = "WML" Then
                'For MPD Plant
                'Dim mStore As String
            'End If
        End If
        rsAddon.Close
    End If
    rsData.Close
    
    'If InStr(mRemark, "~") <> 0 Then
        mRemark = Mid(mRemark, InStr(mRemark, "~") + 1)
        GridLot.Rows = 1
        OpenRsView rsData, "WorkOrder", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and Left(Srl,11) = '" + gSrl + "'", , "Srl,Qty,Qty2"
        If rsData.EOF = False Then
            rsData.MoveFirst
            Do While rsData.EOF = False
                Dim mLno As String
                mLno = Right(rsData!srl, 3)
                GridLot.AddItem "" + vbTab _
                    & Right(rsData!srl, 3) + vbTab _
                    & CStr(rsData!Qty) + vbTab _
                    & CStr(rsData!Qty2) + vbTab
                rsData.MoveNext
            Loop
            GridLot.FixedRows = 1
        End If
        rsData.Close
    'End If
    
    Dim rsWOProcess As New ADODB.Recordset
        OpenRsView rsWOProcess, "WorkOrderProcess", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "'  and Srl='" + gSrl + "" + mLno + "' order by Sno"
        If rsWOProcess.EOF = False Then
            GridProcess.Rows = 1
            rsWOProcess.MoveFirst
            Do While rsWOProcess.EOF = False
                'Sno|Process Code|Process|Store Code|Store|Machine Code| Machine Name |Planning Date|Process Days|Remark
                '                                               5
                GridProcess.AddItem CStr(Val(rsWOProcess!Sno)) + vbTab _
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
    
    If UCase(gUser) <> "SUPER" Then
        GridLot.Enabled = False
        GridProcess.Enabled = False
        cmbitemcode.Enabled = False
        cmbitemname.Enabled = False
        GridHeat.Enabled = False
        cmdlot.Enabled = False
    End If
    
    If UCase(gEntrymode) = "PRINT" Then
        cmdSave.Enabled = False
    ElseIf UCase(gEntrymode) = "DELETE" Then
        cmdSave.Caption = "Delete"
    End If
End Sub
Private Sub DeleteTransaction()
    Dim mDeleans As Integer
    mDeleans = MsgBox("Are you sure to Delete", vbYesNo)
    If mDeleans = vbYes Then
                DeleteData "Workorder", "", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and   Left(Srl,11)='" + gSrl + "'"
                DeleteData "WorkorderStk", "", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and   Left(Srl,11)='" + gSrl + "'"
                DeleteData "AddonWO", "", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and   Left(Srl,11)='" + gSrl + "'"
                DeleteData "Workorder", "", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and   Left(Srl,11)='" + gSrl + "'"
                DeleteData "WorkorderProcess", "", "YearCode='" + gYearcode + "' and Branch='" + gBranch + "' and Type='" + gType + "' and Prefix='" + gPrefix + "' and   Left(Srl,11)='" + gSrl + "'"
                
    End If
    cmdExit_Click
End Sub

 

Private Sub txtLotFinish_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Val(txtLotFinish.text) <> 0 Then GridLotFinish.TextMatrix(mRow, mCol) = Val(txtLotFinish.text)
        If GridLotFinish.TextMatrix(1, 2) <> 0 And GridLotFinish.TextMatrix(1, 3) <> 0 Then
                TxtF241.text = Val(GridLotFinish.TextMatrix(1, 2)) / Val(GridLotFinish.TextMatrix(1, 3))
            End If
        txtLotFinish.Visible = False
    End If
End Sub

Private Sub txtqty_LostFocus()
'        If Val(txtqty2.text) = 0 Then Call allocation.UnitConvertion(cmbitemcode.text, mtype, mprefix, msrl, "00001", txtqty, txtqty2, "Kgs", "Nos", mTempAlloc, True)
End Sub

Private Sub txtqty2_LostFocus()
'    If Val(txtqty.text) = 0 Then Call allocation.UnitConvertion(cmbitemcode.text, mtype, mprefix, msrl, "00001", txtqty, txtqty2, "Kgs", "Nos", mTempAlloc, True)
End Sub
Private Sub Extra()
    If (Val(Val(GridLotFinish.TextMatrix(1, 2)) * Val(txtF006.text)) + Val(txtF281.text) + Val(txtF283.text) + Val(txtF275.text) + Val(txtF284.text) + Val(txtF277.text) + Val(txtF279.text)) > Val(Val(GridLot.TextMatrix(1, 2)) * Val(txtF006.text)) Then
            MsgBox "Extra Qty in kgs not accepted more than RM Qty..!", vbOKOnly + vbInformation
    End If
End Sub
Public Function GetToStoreCode(mtype As String) As String
    If Dir(App.Path + "\TfatLotGrade.Inf") = "" Then Exit Function
    
    Dim mArr() As String, mToStore As String
    'TfatGTToStore.Inf wrte --> Type^000023~000024~100002%Type2^100020~100021~%
    GetToStoreCode = ""
    mToStore = ReadFile1(App.Path + "\TfatLotGrade.Inf")
    If InStr(mToStore, mtype) <> 0 Then
        mToStore = Mid(mToStore, InStr(mToStore, mtype), InStr(mToStore, "^"))
        mToStore = Mid(mToStore, 1, InStr(mToStore, "^") - 1)
        mArr = Split(mToStore, "^")
        Dim i As Integer
        For i = 0 To UBound(mArr())
            GetToStoreCode = GetToStoreCode + "'" + mArr(i) + "',"
        Next
    End If
    If GetToStoreCode <> "" Then GetToStoreCode = Mid(GetToStoreCode, 1, Len(GetToStoreCode) - 1)
End Function

