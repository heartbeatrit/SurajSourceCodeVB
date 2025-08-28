VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{4AF2E72A-DCAC-11D4-8416-002018C0154A}#2.0#0"; "NewDateC.ocx"
Object = "{4FA875B7-EC86-11D4-91BA-000021F158E4}#1.0#0"; "NumberC.ocx"
Object = "{88B5849D-DAF2-41EB-A3D0-1BC126D401C6}#1.2#0"; "NatureContainer.ocx"
Object = "{2D0144C1-4E90-11D4-9DF4-002018C01558}#24.2#0"; "NatureInputGrid.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmMonthly 
   BackColor       =   &H0085FAF1&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "."
   ClientHeight    =   7785
   ClientLeft      =   45
   ClientTop       =   405
   ClientWidth     =   11790
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7785
   ScaleWidth      =   11790
   StartUpPosition =   2  'CenterScreen
   Begin NatureContainer.NatContainer SSPanel1 
      Height          =   6390
      Left            =   240
      Top             =   465
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   11271
      BackColor       =   2736808
      Begin VB.Frame Frame1 
         Appearance      =   0  'Flat
         BackColor       =   &H0029C2A8&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   564
         Left            =   48
         TabIndex        =   3
         Top             =   36
         Width           =   11340
         Begin VB.ComboBox dbcYr 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            ItemData        =   "FrmMonthly.frx":0000
            Left            =   690
            List            =   "FrmMonthly.frx":0070
            TabIndex        =   1
            Text            =   "Combo1"
            Top             =   225
            Width           =   855
         End
         Begin VB.ComboBox dbcMonth 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            ItemData        =   "FrmMonthly.frx":014C
            Left            =   0
            List            =   "FrmMonthly.frx":0174
            Style           =   2  'Dropdown List
            TabIndex        =   0
            Top             =   225
            Width           =   672
         End
         Begin VB.ComboBox cboEmpType 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            ItemData        =   "FrmMonthly.frx":01B4
            Left            =   1530
            List            =   "FrmMonthly.frx":01C1
            MousePointer    =   1  'Arrow
            OLEDragMode     =   1  'Automatic
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   225
            Width           =   1185
         End
         Begin XButtons.XButton cmdRefresh 
            Height          =   270
            Left            =   10260
            TabIndex        =   7
            ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
            Top             =   -30
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   476
            Caption         =   "&Refresh"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ContainerID     =   1180586
         End
         Begin MSDataListLib.DataCombo dbcID 
            Bindings        =   "FrmMonthly.frx":01DD
            Height          =   330
            Left            =   5295
            TabIndex        =   5
            Top             =   225
            Width           =   1320
            _ExtentX        =   2328
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            ListField       =   "EmpCompID"
            BoundColumn     =   "EmpID"
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo dbcEmp 
            Bindings        =   "FrmMonthly.frx":01F2
            Height          =   330
            Left            =   6735
            TabIndex        =   6
            Top             =   240
            Width           =   4560
            _ExtentX        =   8043
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            ListField       =   "Name"
            BoundColumn     =   "EmpID"
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo dbcCate 
            Bindings        =   "FrmMonthly.frx":0207
            Height          =   330
            Left            =   3030
            TabIndex        =   4
            Top             =   225
            Width           =   2085
            _ExtentX        =   3678
            _ExtentY        =   582
            _Version        =   393216
            MatchEntry      =   -1  'True
            Appearance      =   0
            Style           =   2
            ListField       =   ""
            BoundColumn     =   ""
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label lblEmpId 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Category"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   210
            Index           =   0
            Left            =   3030
            TabIndex        =   13
            Top             =   -15
            Width           =   750
         End
         Begin VB.Label lblmonthly 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "&Name"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   210
            Index           =   41
            Left            =   6735
            TabIndex        =   12
            Top             =   0
            Width           =   465
         End
         Begin VB.Label lblEmpId 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Type"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   210
            Index           =   27
            Left            =   1515
            TabIndex        =   11
            Top             =   -15
            Width           =   405
         End
         Begin VB.Label lblmonthly 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Year"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   210
            Index           =   31
            Left            =   705
            TabIndex        =   10
            Top             =   -15
            Width           =   375
         End
         Begin VB.Label lblmonthly 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "&Employee ID"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   210
            Index           =   1
            Left            =   5280
            TabIndex        =   9
            Top             =   -15
            Width           =   1005
         End
         Begin VB.Label lblmonthly 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Month"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   210
            Index           =   0
            Left            =   0
            TabIndex        =   8
            Top             =   -15
            Width           =   525
         End
      End
      Begin TabDlg.SSTab sstMonth 
         Height          =   5700
         Left            =   45
         TabIndex        =   14
         Top             =   615
         Width           =   11355
         _ExtentX        =   20029
         _ExtentY        =   10054
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   529
         BackColor       =   13227714
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   10.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "&Basic Calculations"
         TabPicture(0)   =   "FrmMonthly.frx":021D
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "SSPanelBasic"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Allowances / &Deductions "
         TabPicture(1)   =   "FrmMonthly.frx":0239
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "SSPanelAllDed"
         Tab(1).ControlCount=   1
         Begin NatureContainer.NatContainer SSPanelBasic 
            Height          =   5235
            Left            =   60
            Top             =   375
            Width           =   11220
            _ExtentX        =   19791
            _ExtentY        =   9234
            BackColor       =   8780529
            Begin VB.Frame PnlTime 
               Appearance      =   0  'Flat
               BackColor       =   &H0085FAF1&
               Caption         =   " Time BreakUp "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   1512
               Left            =   75
               TabIndex        =   121
               Top             =   3000
               Width           =   5004
               Begin NatureInputGrids.NatureInputGrid flxT 
                  Height          =   960
                  Left            =   96
                  TabIndex        =   122
                  Top             =   216
                  Width           =   4884
                  _ExtentX        =   8625
                  _ExtentY        =   1693
                  ColumnHeadings  =   "             |Regular            |OT1          |OT2         |Late  | Under  "
                  AllowUserResizing=   0
                  ColResize       =   0   'False
                  TextMatrix      =   " "
                  Cols            =   6
                  Rows            =   3
                  FixedFontBold   =   -1  'True
                  FixedFontItalic =   0   'False
                  Col             =   0
                  Row             =   0
                  BackColor       =   -2147483643
                  BackColorBkg    =   16777215
                  BackColorFixed  =   -2147483633
                  BackColorSel    =   16777215
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   -2147483640
                  ForeColorFixed  =   -2147483630
                  ForeColorSel    =   -2147483634
                  FocusRect       =   0
                  GridColor       =   -2147483630
                  GridColorFixed  =   12632256
                  ListMatching    =   0
                  AllowUserResizing=   0
                  ColWidth        =   0
                  RowHeightMin    =   282
                  DateColumns     =   ","
                  LockedColumns   =   ","
                  NumericColumns  =   ",1,2,3,4,5,"
                  FixedRows       =   1
                  FixedCols       =   1
                  ColumnRound     =   0
                  ColDecimal      =   ", 0, 2, 2, 2, 2, 2"
                  OnEnterAddRow   =   0   'False
                  EditBackColor   =   12640511
                  CheckBoxcols    =   ","
                  Redraw          =   -1  'True
                  WordWrap        =   0   'False
                  SortColumns     =   0   'False
                  DisablePopUpMenu=   -1  'True
                  SetColWidth     =   ",600,948,948,948,948,970"
               End
               Begin VB.Label lblmonthly 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Amt. :"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   192
                  Index           =   8
                  Left            =   192
                  TabIndex        =   123
                  Top             =   1260
                  Width           =   444
               End
            End
            Begin VB.Frame PnlBank 
               Appearance      =   0  'Flat
               BackColor       =   &H0085FAF1&
               Caption         =   " Bank Details "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   1635
               Left            =   7215
               TabIndex        =   110
               Top             =   2760
               Width           =   3744
               Begin VB.TextBox txtCheque 
                  Appearance      =   0  'Flat
                  ForeColor       =   &H00000000&
                  Height          =   312
                  Left            =   756
                  MaxLength       =   15
                  TabIndex        =   112
                  Top             =   1164
                  Width           =   1032
               End
               Begin VB.TextBox txtAccNo 
                  Appearance      =   0  'Flat
                  Height          =   312
                  Left            =   756
                  MaxLength       =   20
                  TabIndex        =   111
                  Top             =   540
                  Width           =   1716
               End
               Begin NewDateC.NewDate txtChequeDt 
                  Height          =   315
                  Left            =   1815
                  TabIndex        =   113
                  Top             =   1170
                  Width           =   1830
                  _ExtentX        =   3228
                  _ExtentY        =   556
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Text            =   "29/03/03"
               End
               Begin MSDataListLib.DataCombo dbcBank 
                  Bindings        =   "FrmMonthly.frx":0255
                  Height          =   330
                  Left            =   750
                  TabIndex        =   114
                  Top             =   195
                  Width           =   2910
                  _ExtentX        =   5133
                  _ExtentY        =   582
                  _Version        =   393216
                  Appearance      =   0
                  Style           =   2
                  ListField       =   "Bank"
                  BoundColumn     =   "BkCode"
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin XButtons.XButton cmdBank 
                  Height          =   204
                  Left            =   3420
                  TabIndex        =   115
                  Top             =   885
                  Width           =   255
                  _ExtentX        =   0
                  _ExtentY        =   0
                  Caption         =   "..."
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ContainerID     =   722276
               End
               Begin Numbers.NumberC txtBankCharges 
                  Height          =   315
                  Left            =   750
                  TabIndex        =   116
                  Top             =   855
                  Width           =   1710
                  _ExtentX        =   3016
                  _ExtentY        =   556
                  Decimals        =   0
                  HighValue       =   "99999999999"
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
               End
               Begin VB.Label lblBank 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Charges"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   204
                  Index           =   2
                  Left            =   48
                  TabIndex        =   120
                  Top             =   912
                  Width           =   624
               End
               Begin VB.Label lblBank 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "Che&q.No."
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   204
                  Index           =   1
                  Left            =   -96
                  TabIndex        =   119
                  Top             =   1236
                  Width           =   804
               End
               Begin VB.Label lblBank 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Name"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   192
                  Index           =   0
                  Left            =   72
                  TabIndex        =   118
                  Top             =   276
                  Width           =   540
               End
               Begin VB.Label lblAccNo 
                  BackStyle       =   0  'Transparent
                  Caption         =   "A/C No."
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   180
                  Left            =   72
                  TabIndex        =   117
                  Top             =   600
                  Width           =   612
                  WordWrap        =   -1  'True
               End
            End
            Begin VB.Frame pnlLeave 
               Appearance      =   0  'Flat
               BackColor       =   &H0085FAF1&
               Caption         =   " Leaves "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   1680
               Left            =   7215
               TabIndex        =   108
               Top             =   360
               Width           =   3744
               Begin NatureInputGrids.NatureInputGrid flxL 
                  Height          =   1116
                  Left            =   60
                  TabIndex        =   109
                  Top             =   180
                  Width           =   3624
                  _ExtentX        =   6403
                  _ExtentY        =   1958
                  ColumnHeadings  =   "Leave                  |Total        |Balance  |Current    "
                  AllowUserResizing=   0
                  ColResize       =   0   'False
                  TextMatrix      =   " "
                  Cols            =   4
                  Rows            =   2
                  FixedFontBold   =   -1  'True
                  FixedFontItalic =   0   'False
                  Col             =   0
                  Row             =   0
                  BackColor       =   -2147483643
                  BackColorBkg    =   16777215
                  BackColorFixed  =   -2147483633
                  BackColorSel    =   16777215
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   -2147483640
                  ForeColorFixed  =   -2147483630
                  ForeColorSel    =   -2147483634
                  FocusRect       =   0
                  GridColor       =   -2147483630
                  GridColorFixed  =   12632256
                  ListMatching    =   0
                  AllowUserResizing=   0
                  ColWidth        =   0
                  RowHeightMin    =   0
                  DateColumns     =   ","
                  LockedColumns   =   ",0,1,2,3,"
                  NumericColumns  =   ",1,2,3,"
                  FixedRows       =   1
                  FixedCols       =   1
                  ColumnRound     =   0
                  ColDecimal      =   ", 1, 1, 1, 1"
                  OnEnterAddRow   =   0   'False
                  EditBackColor   =   -2147483643
                  CheckBoxcols    =   ","
                  Redraw          =   -1  'True
                  WordWrap        =   0   'False
                  SortColumns     =   0   'False
                  DisablePopUpMenu=   -1  'True
                  SetColWidth     =   ",1170,735,750,720"
               End
            End
            Begin VB.Frame pnlDays 
               Appearance      =   0  'Flat
               BackColor       =   &H0085FAF1&
               Caption         =   " Days "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   1680
               Left            =   105
               TabIndex        =   77
               Top             =   360
               Width           =   7065
               Begin VB.TextBox txtAdjDays 
                  Alignment       =   1  'Right Justify
                  Appearance      =   0  'Flat
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   336
                  Left            =   2976
                  TabIndex        =   78
                  Top             =   1065
                  Width           =   492
               End
               Begin Numbers.NumberC txtTot 
                  Height          =   330
                  Left            =   30
                  TabIndex        =   79
                  Top             =   630
                  Width           =   660
                  _ExtentX        =   1164
                  _ExtentY        =   582
                  Decimals        =   1
                  CheckRange      =   -1  'True
                  HighValue       =   "31"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   16777215
                  ForeColor       =   0
               End
               Begin Numbers.NumberC txtWH 
                  Height          =   330
                  Left            =   4845
                  TabIndex        =   80
                  Top             =   630
                  Width           =   660
                  _ExtentX        =   1164
                  _ExtentY        =   582
                  Decimals        =   1
                  CheckRange      =   -1  'True
                  HighValue       =   "31"
                  MaxLength       =   2
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   16776942
               End
               Begin Numbers.NumberC txtPresent 
                  Height          =   330
                  Left            =   720
                  TabIndex        =   81
                  Top             =   630
                  Width           =   660
                  _ExtentX        =   1164
                  _ExtentY        =   582
                  Decimals        =   1
                  CheckRange      =   -1  'True
                  HighValue       =   "31"
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   16772846
               End
               Begin Numbers.NumberC txtAbsent 
                  Height          =   330
                  Left            =   3480
                  TabIndex        =   82
                  Top             =   630
                  Width           =   660
                  _ExtentX        =   1164
                  _ExtentY        =   582
                  Decimals        =   1
                  CheckRange      =   -1  'True
                  HighValue       =   "31"
                  MaxLength       =   31
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   14145535
               End
               Begin Numbers.NumberC txtTravel 
                  Height          =   330
                  Left            =   4170
                  TabIndex        =   83
                  Top             =   630
                  Width           =   645
                  _ExtentX        =   1138
                  _ExtentY        =   582
                  Decimals        =   1
                  CheckRange      =   -1  'True
                  HighValue       =   "31"
                  MaxLength       =   31
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   16053492
               End
               Begin Numbers.NumberC txtH 
                  Height          =   330
                  Left            =   5535
                  TabIndex        =   84
                  Top             =   630
                  Width           =   660
                  _ExtentX        =   1164
                  _ExtentY        =   582
                  Decimals        =   1
                  CheckRange      =   -1  'True
                  HighValue       =   "31"
                  MaxLength       =   31
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   16704511
               End
               Begin Numbers.NumberC txtLeave 
                  Height          =   330
                  Left            =   1410
                  TabIndex        =   85
                  Top             =   630
                  Width           =   660
                  _ExtentX        =   1164
                  _ExtentY        =   582
                  Decimals        =   1
                  CheckRange      =   -1  'True
                  HighValue       =   "31"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   15269887
               End
               Begin Numbers.NumberC txtTRate 
                  Height          =   330
                  Left            =   3885
                  TabIndex        =   86
                  Top             =   1065
                  Visible         =   0   'False
                  Width           =   480
                  _ExtentX        =   847
                  _ExtentY        =   582
                  Decimals        =   0
                  HighValue       =   "99999999999"
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   16053492
               End
               Begin Numbers.NumberC txtTAmt 
                  Height          =   330
                  Left            =   3885
                  TabIndex        =   87
                  Top             =   1065
                  Visible         =   0   'False
                  Width           =   1065
                  _ExtentX        =   1879
                  _ExtentY        =   582
                  Decimals        =   0
                  HighValue       =   "99999999999"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   16053492
               End
               Begin Numbers.NumberC txtAct 
                  Height          =   330
                  Left            =   6225
                  TabIndex        =   88
                  Top             =   630
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   582
                  Decimals        =   1
                  CheckRange      =   -1  'True
                  HighValue       =   "31"
                  MaxLength       =   31
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   14745316
                  ForeColor       =   0
               End
               Begin Numbers.NumberC txtHD 
                  Height          =   330
                  Left            =   2100
                  TabIndex        =   89
                  Top             =   630
                  Width           =   660
                  _ExtentX        =   1164
                  _ExtentY        =   582
                  Decimals        =   1
                  CheckRange      =   -1  'True
                  HighValue       =   "31"
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   15658751
               End
               Begin Numbers.NumberC txtOTDays 
                  Height          =   330
                  Left            =   510
                  TabIndex        =   90
                  Top             =   1065
                  Width           =   495
                  _ExtentX        =   873
                  _ExtentY        =   582
                  HighValue       =   "99999999999"
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
               End
               Begin Numbers.NumberC txtOTHours 
                  Height          =   330
                  Left            =   1500
                  TabIndex        =   91
                  Top             =   1065
                  Width           =   495
                  _ExtentX        =   873
                  _ExtentY        =   582
                  HighValue       =   "99999999999"
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
               End
               Begin Numbers.NumberC txtQD 
                  Height          =   330
                  Left            =   2790
                  TabIndex        =   92
                  Top             =   630
                  Width           =   660
                  _ExtentX        =   1164
                  _ExtentY        =   582
                  Decimals        =   1
                  CheckRange      =   -1  'True
                  HighValue       =   "31"
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   14671871
               End
               Begin VB.Label lblmonthly 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Holiday"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   210
                  Index           =   27
                  Left            =   5535
                  TabIndex        =   107
                  Top             =   435
                  Width           =   525
               End
               Begin VB.Label lblmonthly 
                  BackStyle       =   0  'Transparent
                  Caption         =   "Work. Holi."
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   405
                  Index           =   3
                  Left            =   4845
                  TabIndex        =   106
                  Top             =   210
                  Width           =   450
                  WordWrap        =   -1  'True
               End
               Begin VB.Label lblmonthly 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Present"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   210
                  Index           =   4
                  Left            =   720
                  TabIndex        =   105
                  Top             =   435
                  Width           =   555
               End
               Begin VB.Label lblmonthly 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  Caption         =   "Total Days"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   390
                  Index           =   2
                  Left            =   75
                  TabIndex        =   104
                  Top             =   225
                  Width           =   405
               End
               Begin VB.Label lblmonthly 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Absent"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   210
                  Index           =   18
                  Left            =   3480
                  TabIndex        =   103
                  Top             =   420
                  Width           =   525
               End
               Begin VB.Label lblmonthly 
                  Alignment       =   2  'Center
                  BackStyle       =   0  'Transparent
                  Caption         =   "Travel Days"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   390
                  Index           =   21
                  Left            =   4170
                  TabIndex        =   102
                  Top             =   210
                  Width           =   525
               End
               Begin VB.Label lblmonthly 
                  Alignment       =   2  'Center
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Leave"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   210
                  Index           =   9
                  Left            =   1425
                  TabIndex        =   101
                  Top             =   435
                  Width           =   465
               End
               Begin VB.Label lblmonthly 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Rate :"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   195
                  Index           =   12
                  Left            =   3465
                  TabIndex        =   100
                  Top             =   1140
                  Visible         =   0   'False
                  Width           =   420
               End
               Begin VB.Label lblmonthly 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Amt :"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   195
                  Index           =   13
                  Left            =   3510
                  TabIndex        =   99
                  Top             =   1140
                  Visible         =   0   'False
                  Width           =   390
               End
               Begin VB.Label lblmonthly 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "Act. Pres."
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   408
                  Index           =   32
                  Left            =   6225
                  TabIndex        =   98
                  Top             =   204
                  Width           =   576
               End
               Begin VB.Label lblmonthly 
                  Alignment       =   2  'Center
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Half Day"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   420
                  Index           =   33
                  Left            =   2100
                  TabIndex        =   97
                  Top             =   210
                  Width           =   330
                  WordWrap        =   -1  'True
               End
               Begin VB.Label lblmonthly 
                  Alignment       =   2  'Center
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "O.T. Days                Hours"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   360
                  Index           =   36
                  Left            =   105
                  TabIndex        =   96
                  Top             =   1020
                  Width           =   360
                  WordWrap        =   -1  'True
               End
               Begin VB.Label lblmonthly 
                  Alignment       =   2  'Center
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "O.T. Hours"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   360
                  Index           =   37
                  Left            =   1065
                  TabIndex        =   95
                  Top             =   1035
                  Width           =   405
                  WordWrap        =   -1  'True
               End
               Begin VB.Label lblmonthly 
                  Alignment       =   2  'Center
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Adjustment Days (+/-)"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   360
                  Index           =   39
                  Left            =   2040
                  TabIndex        =   94
                  Top             =   1035
                  Width           =   975
                  WordWrap        =   -1  'True
               End
               Begin VB.Label lblmonthly 
                  Alignment       =   2  'Center
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Qrtr. Day"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   420
                  Index           =   40
                  Left            =   2790
                  TabIndex        =   93
                  Top             =   210
                  Width           =   510
                  WordWrap        =   -1  'True
               End
            End
            Begin VB.OptionButton optPayMode 
               Appearance      =   0  'Flat
               BackColor       =   &H00DBE0CB&
               Caption         =   "Transfer"
               ForeColor       =   &H80000008&
               Height          =   225
               Index           =   2
               Left            =   3720
               TabIndex        =   75
               Top             =   2310
               Width           =   1035
            End
            Begin VB.OptionButton optPayMode 
               Appearance      =   0  'Flat
               BackColor       =   &H00DBE0CB&
               Caption         =   "Cheque"
               ForeColor       =   &H80000008&
               Height          =   204
               Index           =   1
               Left            =   2628
               TabIndex        =   74
               Top             =   2310
               Value           =   -1  'True
               Width           =   972
            End
            Begin VB.OptionButton optPayMode 
               Appearance      =   0  'Flat
               BackColor       =   &H00DBE0CB&
               Caption         =   "Cash"
               ForeColor       =   &H80000008&
               Height          =   204
               Index           =   0
               Left            =   1656
               TabIndex        =   73
               Top             =   2310
               Width           =   972
            End
            Begin VB.Frame pnlLoan 
               Appearance      =   0  'Flat
               BackColor       =   &H0085FAF1&
               Caption         =   " Loan Details"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   1875
               Left            =   75
               TabIndex        =   64
               Top             =   2670
               Width           =   7065
               Begin VB.CheckBox chkLoan 
                  Appearance      =   0  'Flat
                  BackColor       =   &H00DBE0CB&
                  Caption         =   "Don't Deduct "
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H80000008&
                  Height          =   216
                  Left            =   60
                  TabIndex        =   67
                  Tag             =   "0"
                  Top             =   1545
                  Width           =   1230
               End
               Begin VB.TextBox txtLnAmt 
                  Alignment       =   1  'Right Justify
                  Appearance      =   0  'Flat
                  BorderStyle     =   0  'None
                  BeginProperty DataFormat 
                     Type            =   1
                     Format          =   "0.00"
                     HaveTrueFalseNull=   0
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1033
                     SubFormatType   =   1
                  EndProperty
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   240
                  Left            =   2625
                  TabIndex        =   65
                  Text            =   "0.00"
                  Top             =   480
                  Visible         =   0   'False
                  Width           =   1092
               End
               Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxLoan 
                  Height          =   1275
                  Left            =   30
                  TabIndex        =   66
                  ToolTipText     =   "Doubleclick To Mark/Unmark"
                  Top             =   195
                  Width           =   6990
                  _ExtentX        =   12330
                  _ExtentY        =   2249
                  _Version        =   393216
                  Cols            =   7
                  BackColorBkg    =   16777215
                  BackColorUnpopulated=   16777215
                  Appearance      =   0
                  FormatString    =   "      |Code     |Sanc.Cd|Rec.Cd|>Amount        |>Interest|>Balance    "
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  _NumberOfBands  =   1
                  _Band(0).Cols   =   7
               End
               Begin Numbers.NumberC txtLoan 
                  Height          =   315
                  Left            =   3690
                  TabIndex        =   68
                  Top             =   1500
                  Width           =   1065
                  _ExtentX        =   1879
                  _ExtentY        =   556
                  Decimals        =   3
                  CheckRange      =   -1  'True
                  HighValue       =   "9999999999"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   16772846
               End
               Begin Numbers.NumberC txtLoanInterest 
                  Height          =   315
                  Left            =   4755
                  TabIndex        =   69
                  Top             =   1500
                  Width           =   705
                  _ExtentX        =   1244
                  _ExtentY        =   556
                  Decimals        =   3
                  CheckRange      =   -1  'True
                  HighValue       =   "9999999999"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   16772846
               End
               Begin Numbers.NumberC txtLoanBalance 
                  Height          =   315
                  Left            =   5445
                  TabIndex        =   70
                  Top             =   1500
                  Width           =   1005
                  _ExtentX        =   1773
                  _ExtentY        =   556
                  Decimals        =   3
                  CheckRange      =   -1  'True
                  HighValue       =   "9999999999"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   16772846
               End
               Begin VB.Label lblmonthly 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Interest"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   225
                  Index           =   35
                  Left            =   3690
                  TabIndex        =   72
                  Top             =   1545
                  Width           =   570
               End
               Begin VB.Label lblmonthly 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Loan Install. "
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   7.5
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   180
                  Index           =   24
                  Left            =   2595
                  TabIndex        =   71
                  Tag             =   "0"
                  Top             =   1545
                  Width           =   855
               End
            End
            Begin NewDateC.NewDate txtDate 
               Height          =   330
               Left            =   1290
               TabIndex        =   76
               Top             =   45
               Width           =   1830
               _ExtentX        =   3228
               _ExtentY        =   582
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Text            =   "29/03/19"
            End
            Begin Numbers.NumberC txtNet 
               Height          =   330
               Left            =   9480
               TabIndex        =   124
               Top             =   4785
               Width           =   1590
               _ExtentX        =   2805
               _ExtentY        =   582
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
            End
            Begin Numbers.NumberC txtTotDed 
               Height          =   330
               Left            =   6720
               TabIndex        =   125
               Top             =   4785
               Width           =   1350
               _ExtentX        =   2381
               _ExtentY        =   582
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
            End
            Begin Numbers.NumberC txtTotAll 
               Height          =   330
               Left            =   4305
               TabIndex        =   126
               Top             =   4785
               Width           =   1350
               _ExtentX        =   2381
               _ExtentY        =   582
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Salary Date :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   17
               Left            =   120
               TabIndex        =   131
               Top             =   90
               Width           =   1170
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Payment Mode  :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   34
               Left            =   120
               TabIndex        =   130
               Top             =   2325
               Width           =   1290
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Total Earnings"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   10
               Left            =   3135
               TabIndex        =   129
               Top             =   4860
               Width           =   1095
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Net Salary:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   10.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Index           =   26
               Left            =   8265
               TabIndex        =   128
               Top             =   4830
               Width           =   1110
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Deductions"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   16
               Left            =   5775
               TabIndex        =   127
               Top             =   4845
               Width           =   840
            End
         End
         Begin NatureContainer.NatContainer SSPanelAllDed 
            Height          =   5235
            Left            =   -74925
            Top             =   390
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   9234
            BackColor       =   8780529
            Begin VB.Frame fraAllow 
               BackColor       =   &H0085FAF1&
               BorderStyle     =   0  'None
               Height          =   3615
               Left            =   90
               TabIndex        =   23
               Top             =   552
               Width           =   6165
               Begin Numbers.NumberC txtAmount 
                  Height          =   330
                  Index           =   5
                  Left            =   1200
                  TabIndex        =   155
                  Top             =   2880
                  Visible         =   0   'False
                  Width           =   2085
                  _ExtentX        =   3678
                  _ExtentY        =   582
                  CheckRange      =   -1  'True
                  HighValue       =   "99999999999999"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   14155775
               End
               Begin Numbers.NumberC txtAmount 
                  Height          =   330
                  Index           =   4
                  Left            =   1200
                  TabIndex        =   154
                  Top             =   2520
                  Visible         =   0   'False
                  Width           =   2085
                  _ExtentX        =   3678
                  _ExtentY        =   582
                  CheckRange      =   -1  'True
                  HighValue       =   "99999999999999"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   14155775
               End
               Begin Numbers.NumberC txtAmount 
                  Height          =   330
                  Index           =   3
                  Left            =   1200
                  TabIndex        =   153
                  Top             =   2160
                  Visible         =   0   'False
                  Width           =   2085
                  _ExtentX        =   3678
                  _ExtentY        =   582
                  CheckRange      =   -1  'True
                  HighValue       =   "99999999999999"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   14155775
               End
               Begin Numbers.NumberC txtAmount 
                  Height          =   330
                  Index           =   2
                  Left            =   1200
                  TabIndex        =   152
                  Top             =   1800
                  Visible         =   0   'False
                  Width           =   2085
                  _ExtentX        =   3678
                  _ExtentY        =   582
                  CheckRange      =   -1  'True
                  HighValue       =   "99999999999999"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   14155775
               End
               Begin Numbers.NumberC txtAmount 
                  Height          =   330
                  Index           =   1
                  Left            =   1200
                  TabIndex        =   151
                  Top             =   1440
                  Visible         =   0   'False
                  Width           =   2085
                  _ExtentX        =   3678
                  _ExtentY        =   582
                  CheckRange      =   -1  'True
                  HighValue       =   "99999999999999"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   14155775
               End
               Begin VB.VScrollBar vscrAllow 
                  Height          =   3570
                  Left            =   5940
                  TabIndex        =   29
                  Top             =   45
                  Width           =   192
               End
               Begin VB.PictureBox Picflds 
                  AutoRedraw      =   -1  'True
                  BackColor       =   &H0085FAF1&
                  BorderStyle     =   0  'None
                  ClipControls    =   0   'False
                  Height          =   360
                  Left            =   0
                  ScaleHeight     =   360
                  ScaleWidth      =   3990
                  TabIndex        =   24
                  Top             =   0
                  Width           =   3996
                  Begin Numbers.NumberC txtcharges 
                     Height          =   330
                     Index           =   0
                     Left            =   1920
                     TabIndex        =   25
                     Top             =   30
                     Width           =   1050
                     _ExtentX        =   1852
                     _ExtentY        =   582
                     CheckRange      =   -1  'True
                     LowValue        =   "-9999999999"
                     HighValue       =   "99999999999"
                     Text            =   "0.00"
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   9
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Appearance      =   0
                     BackColor       =   15007464
                  End
                  Begin Numbers.NumberC txtAllResult 
                     Height          =   330
                     Index           =   0
                     Left            =   2970
                     TabIndex        =   26
                     TabStop         =   0   'False
                     Top             =   30
                     Width           =   1020
                     _ExtentX        =   1799
                     _ExtentY        =   582
                     CheckRange      =   -1  'True
                     LowValue        =   "-9999999999"
                     HighValue       =   "99999999999"
                     Text            =   "0.00"
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   9
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Appearance      =   0
                     BackColor       =   13762263
                  End
                  Begin VB.Label lblSign 
                     AutoSize        =   -1  'True
                     BackColor       =   &H00E0E0E0&
                     BackStyle       =   0  'Transparent
                     Caption         =   "+"
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   9.75
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   240
                     Index           =   0
                     Left            =   1740
                     TabIndex        =   28
                     Top             =   60
                     Width           =   168
                  End
                  Begin VB.Label lblCharges 
                     BackStyle       =   0  'Transparent
                     Caption         =   "Basic Salar&y :"
                     BeginProperty Font 
                        Name            =   "Arial"
                        Size            =   7.5
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   264
                     Index           =   0
                     Left            =   12
                     TabIndex        =   27
                     Top             =   48
                     Width           =   1668
                  End
               End
               Begin Numbers.NumberC txtAmount 
                  Height          =   330
                  Index           =   0
                  Left            =   1200
                  TabIndex        =   30
                  Top             =   990
                  Visible         =   0   'False
                  Width           =   2085
                  _ExtentX        =   3678
                  _ExtentY        =   582
                  CheckRange      =   -1  'True
                  HighValue       =   "99999999999999"
                  Enabled         =   0   'False
                  Text            =   ""
                  BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "Arial"
                     Size            =   9
                     Charset         =   0
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Appearance      =   0
                  BackColor       =   14155775
               End
               Begin MSHierarchicalFlexGridLib.MSHFlexGrid flxPayslip 
                  Height          =   3105
                  Left            =   45
                  TabIndex        =   31
                  Top             =   465
                  Visible         =   0   'False
                  Width           =   5835
                  _ExtentX        =   10292
                  _ExtentY        =   5477
                  _Version        =   393216
                  Cols            =   4
                  FixedRows       =   0
                  FixedCols       =   0
                  WordWrap        =   -1  'True
                  GridLines       =   0
                  GridLinesFixed  =   0
                  BorderStyle     =   0
                  Appearance      =   0
                  _NumberOfBands  =   1
                  _Band(0).Cols   =   4
               End
            End
            Begin VB.Frame fraDeduct 
               BackColor       =   &H0085FAF1&
               BorderStyle     =   0  'None
               Height          =   2820
               Left            =   6435
               TabIndex        =   16
               Top             =   1236
               Width           =   4548
               Begin VB.PictureBox picDeduct 
                  AutoRedraw      =   -1  'True
                  BackColor       =   &H0085FAF1&
                  BorderStyle     =   0  'None
                  ClipControls    =   0   'False
                  Height          =   375
                  Left            =   36
                  ScaleHeight     =   375
                  ScaleWidth      =   4200
                  TabIndex        =   18
                  Top             =   -12
                  Width           =   4200
                  Begin Numbers.NumberC txtDeduction 
                     Height          =   315
                     Index           =   0
                     Left            =   2070
                     TabIndex        =   19
                     Top             =   60
                     Width           =   1050
                     _ExtentX        =   1852
                     _ExtentY        =   556
                     LowValue        =   "-9999999999"
                     Text            =   "0.00"
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   8.25
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Appearance      =   0
                     BackColor       =   15330302
                  End
                  Begin Numbers.NumberC txtDedResult 
                     Height          =   315
                     Index           =   0
                     Left            =   3150
                     TabIndex        =   20
                     TabStop         =   0   'False
                     Top             =   60
                     Width           =   1050
                     _ExtentX        =   1852
                     _ExtentY        =   556
                     LowValue        =   "-9999999999"
                     Text            =   "0.00"
                     BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                        Name            =   "Arial"
                        Size            =   8.25
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Appearance      =   0
                     BackColor       =   14080510
                  End
                  Begin VB.Label lblDeduction 
                     BackStyle       =   0  'Transparent
                     Caption         =   "Basic Salary :"
                     BeginProperty Font 
                        Name            =   "Arial"
                        Size            =   7.5
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   276
                     Index           =   0
                     Left            =   12
                     TabIndex        =   22
                     Top             =   96
                     Width           =   1668
                  End
                  Begin VB.Label lblSignDed 
                     AutoSize        =   -1  'True
                     BackColor       =   &H00E0E0E0&
                     BackStyle       =   0  'Transparent
                     BeginProperty Font 
                        Name            =   "MS Sans Serif"
                        Size            =   9.75
                        Charset         =   0
                        Weight          =   400
                        Underline       =   0   'False
                        Italic          =   0   'False
                        Strikethrough   =   0   'False
                     EndProperty
                     Height          =   240
                     Index           =   0
                     Left            =   1860
                     TabIndex        =   21
                     Top             =   36
                     Width           =   48
                  End
               End
               Begin VB.VScrollBar vscrDeduct 
                  Height          =   2748
                  Left            =   4272
                  TabIndex        =   17
                  Top             =   36
                  Width           =   192
               End
            End
            Begin VB.TextBox txtTDSBank 
               Appearance      =   0  'Flat
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   4992
               MaxLength       =   50
               TabIndex        =   15
               Top             =   4785
               Width           =   3912
            End
            Begin Numbers.NumberC txtBasic 
               Height          =   330
               Left            =   2010
               TabIndex        =   32
               Top             =   225
               Width           =   2085
               _ExtentX        =   3678
               _ExtentY        =   582
               CheckRange      =   -1  'True
               HighValue       =   "99999999999999"
               Enabled         =   0   'False
               Text            =   ""
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   14155775
            End
            Begin Numbers.NumberC txtFPF 
               Height          =   330
               Left            =   8340
               TabIndex        =   33
               Top             =   255
               Width           =   870
               _ExtentX        =   1535
               _ExtentY        =   582
               Enabled         =   0   'False
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16772846
            End
            Begin Numbers.NumberC txtPf 
               Height          =   330
               Left            =   7440
               TabIndex        =   34
               Top             =   255
               Width           =   870
               _ExtentX        =   1535
               _ExtentY        =   582
               Enabled         =   0   'False
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16772846
            End
            Begin Numbers.NumberC txtEsic 
               Height          =   330
               Left            =   9225
               TabIndex        =   35
               Top             =   255
               Width           =   840
               _ExtentX        =   1482
               _ExtentY        =   582
               Enabled         =   0   'False
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16772846
            End
            Begin Numbers.NumberC txtPFAmtComp 
               Height          =   330
               Left            =   7440
               TabIndex        =   36
               Top             =   585
               Width           =   870
               _ExtentX        =   1535
               _ExtentY        =   582
               Enabled         =   0   'False
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16769505
            End
            Begin Numbers.NumberC txtFPFAmtComp 
               Height          =   330
               Left            =   8340
               TabIndex        =   37
               Top             =   585
               Width           =   870
               _ExtentX        =   1535
               _ExtentY        =   582
               Enabled         =   0   'False
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16769505
            End
            Begin Numbers.NumberC txtEsicComp 
               Height          =   330
               Left            =   9225
               TabIndex        =   38
               Top             =   585
               Width           =   840
               _ExtentX        =   1482
               _ExtentY        =   582
               Enabled         =   0   'False
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16769505
            End
            Begin Numbers.NumberC txtTDS 
               Height          =   330
               Left            =   2565
               TabIndex        =   39
               Top             =   4785
               Width           =   1530
               _ExtentX        =   2699
               _ExtentY        =   582
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16772846
            End
            Begin Numbers.NumberC txtTDSAmt 
               Height          =   345
               Left            =   2565
               TabIndex        =   40
               Top             =   4410
               Width           =   1530
               _ExtentX        =   2699
               _ExtentY        =   609
               Decimals        =   0
               Enabled         =   0   'False
               Text            =   ""
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16769505
            End
            Begin NewDateC.NewDate txtTDSDt 
               Height          =   330
               Left            =   5010
               TabIndex        =   41
               Top             =   4410
               Width           =   1890
               _ExtentX        =   3334
               _ExtentY        =   582
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Text            =   "29/03/19"
            End
            Begin Numbers.NumberC txtProfTax 
               Height          =   315
               Left            =   8535
               TabIndex        =   42
               Top             =   915
               Width           =   1050
               _ExtentX        =   1852
               _ExtentY        =   556
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16772846
            End
            Begin Numbers.NumberC txtLWF 
               Height          =   330
               Left            =   10080
               TabIndex        =   43
               Top             =   255
               Width           =   840
               _ExtentX        =   1482
               _ExtentY        =   582
               Enabled         =   0   'False
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16772846
            End
            Begin Numbers.NumberC txtLWFComp 
               Height          =   330
               Left            =   10080
               TabIndex        =   44
               Top             =   585
               Width           =   840
               _ExtentX        =   1482
               _ExtentY        =   582
               Enabled         =   0   'False
               Text            =   "0.00"
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   16769505
            End
            Begin Numbers.NumberC txtBF 
               Height          =   285
               Left            =   735
               TabIndex        =   45
               Top             =   4845
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   503
               Enabled         =   0   'False
               Text            =   ""
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   12640511
            End
            Begin Numbers.NumberC txtCF 
               Height          =   315
               Left            =   7770
               TabIndex        =   46
               Top             =   4425
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               Enabled         =   0   'False
               Text            =   ""
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Appearance      =   0
               BackColor       =   12640511
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Allowances"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   216
               Index           =   5
               Left            =   96
               TabIndex        =   63
               Top             =   48
               Width           =   948
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Basic Salary (Actual)"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   192
               Index           =   11
               Left            =   84
               TabIndex        =   62
               Top             =   312
               Width           =   1572
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "E.S.I.C."
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   15
               Left            =   9390
               TabIndex        =   61
               Top             =   45
               Width           =   555
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Family P.F."
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   14
               Left            =   8340
               TabIndex        =   60
               Top             =   45
               Width           =   870
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "P.F. "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   7
               Left            =   7800
               TabIndex        =   59
               Top             =   45
               Width           =   345
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Employee's"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   19
               Left            =   6450
               TabIndex        =   58
               Top             =   300
               Width           =   810
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Employer's"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   20
               Left            =   6450
               TabIndex        =   57
               Top             =   600
               Width           =   780
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Deductions"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   210
               Index           =   6
               Left            =   6435
               TabIndex        =   56
               Top             =   30
               Width           =   810
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "On Amount :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   29
               Left            =   1560
               TabIndex        =   55
               Top             =   4470
               Width           =   900
            End
            Begin VB.Label lblmonthly 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "TDS Applied And Bank Details"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C00000&
               Height          =   390
               Index           =   30
               Left            =   15
               TabIndex        =   54
               Top             =   4410
               Width           =   1455
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "TDS :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   23
               Left            =   2070
               TabIndex        =   53
               Top             =   4815
               Width           =   405
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Date :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   25
               Left            =   4470
               TabIndex        =   52
               Top             =   4470
               Width           =   420
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Bank :"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   28
               Left            =   4470
               TabIndex        =   51
               Top             =   4815
               Width           =   450
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Profession Tax"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   22
               Left            =   6495
               TabIndex        =   50
               Top             =   960
               Width           =   1095
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "L.W.F."
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   38
               Left            =   10230
               TabIndex        =   49
               Top             =   45
               Width           =   495
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "B/F"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Index           =   43
               Left            =   135
               TabIndex        =   48
               Top             =   4890
               Width           =   255
            End
            Begin VB.Label lblmonthly 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "C/F"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Index           =   42
               Left            =   7380
               TabIndex        =   47
               Top             =   4470
               Width           =   255
            End
         End
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Earnings"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   44
         Left            =   120
         TabIndex        =   133
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label lblmonthly 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Earnings"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   7.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   192
         Index           =   45
         Left            =   168
         TabIndex        =   132
         Top             =   36
         Width           =   1092
      End
   End
   Begin NatureContainer.NatContainer SSPanel2 
      Height          =   540
      Left            =   240
      Tag             =   "0"
      Top             =   6975
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   953
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Index           =   1
         Left            =   7035
         TabIndex        =   134
         Top             =   30
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         Caption         =   "Month. S&tatement"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2622440
      End
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Index           =   0
         Left            =   8130
         TabIndex        =   135
         Top             =   30
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         Caption         =   "Print"
         Picture         =   "FrmMonthly.frx":026B
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2622440
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   2220
         TabIndex        =   136
         Top             =   30
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         Caption         =   "&Delete"
         Picture         =   "FrmMonthly.frx":08A5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2622440
      End
      Begin XButtons.XButton cmdChange 
         Height          =   465
         Left            =   1125
         TabIndex        =   137
         Top             =   30
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         Caption         =   "C&hange"
         Picture         =   "FrmMonthly.frx":0ED3
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2622440
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   10320
         TabIndex        =   138
         Top             =   30
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmMonthly.frx":1315
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2622440
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   9225
         TabIndex        =   139
         Top             =   30
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         Caption         =   "&Save"
         Picture         =   "FrmMonthly.frx":1AD3
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2622440
      End
      Begin XButtons.XButton cmdAll 
         Height          =   465
         Left            =   5940
         TabIndex        =   140
         Top             =   30
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         Caption         =   "Refresh All - Save"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2622440
      End
      Begin XButtons.XButton cmdTDSBankDetail 
         Height          =   465
         Left            =   4845
         TabIndex        =   141
         Top             =   30
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         Caption         =   "TDS Bank Details"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2622440
      End
      Begin XButtons.XButton cmdAdd 
         Height          =   465
         Left            =   30
         TabIndex        =   142
         Top             =   30
         Width           =   1095
         _ExtentX        =   0
         _ExtentY        =   0
         Caption         =   "&Add"
         Picture         =   "FrmMonthly.frx":2025
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   2622440
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   " Deduction"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   135
         Left            =   3765
         TabIndex        =   146
         Tag             =   "0"
         Top             =   360
         Width           =   945
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   " Statutory Ded."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   135
         Left            =   3765
         TabIndex        =   145
         Tag             =   "0"
         Top             =   240
         Width           =   945
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   " Allowance"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   135
         Left            =   3765
         TabIndex        =   144
         Tag             =   "0"
         Top             =   120
         Width           =   945
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Salary"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   135
         Left            =   3765
         TabIndex        =   143
         Tag             =   "0"
         Top             =   0
         Width           =   945
      End
      Begin VB.Shape Shape4 
         BackColor       =   &H00D6D9FE&
         BackStyle       =   1  'Opaque
         Height          =   105
         Left            =   3615
         Top             =   390
         Width           =   135
      End
      Begin VB.Shape Shape3 
         BackColor       =   &H00FFE1E1&
         BackStyle       =   1  'Opaque
         Height          =   105
         Left            =   3615
         Top             =   270
         Width           =   135
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H00D7FFFF&
         BackStyle       =   1  'Opaque
         Height          =   105
         Left            =   3615
         Top             =   30
         Width           =   135
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00D1FED7&
         BackStyle       =   1  'Opaque
         Height          =   105
         Left            =   3615
         Top             =   150
         Width           =   135
      End
   End
   Begin MSAdodcLib.Adodc datBank 
      Height          =   312
      Left            =   5856
      Top             =   144
      Visible         =   0   'False
      Width           =   1524
      _ExtentX        =   2699
      _ExtentY        =   556
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   1
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Bank"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc datEmp 
      Height          =   312
      Left            =   4236
      Top             =   132
      Visible         =   0   'False
      Width           =   1452
      _ExtentX        =   2566
      _ExtentY        =   556
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   4
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Emp"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc datCate 
      Height          =   312
      Left            =   6780
      Top             =   0
      Visible         =   0   'False
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   556
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Cate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin XButtons.XButton cmdClose 
      Height          =   405
      Left            =   11280
      TabIndex        =   147
      ToolTipText     =   "Close the Form"
      Top             =   15
      Width           =   405
      _ExtentX        =   714
      _ExtentY        =   714
      ImageLeft       =   1
      Picture         =   "FrmMonthly.frx":259F
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2098022
   End
   Begin XButtons.XButton cmdHelp 
      Height          =   405
      Left            =   10875
      TabIndex        =   148
      ToolTipText     =   "Nature's Guide"
      Top             =   15
      Width           =   405
      _ExtentX        =   714
      _ExtentY        =   714
      ImageLeft       =   1
      Picture         =   "FrmMonthly.frx":2D5D
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2098022
   End
   Begin VB.Label lblCaption 
      AutoSize        =   -1  'True
      BackColor       =   &H009B9859&
      BackStyle       =   0  'Transparent
      Caption         =   "Monthly Entry "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   315
      Left            =   210
      TabIndex        =   150
      Tag             =   "0"
      Top             =   75
      Width           =   1695
   End
   Begin VB.Label lblMode 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Add"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0E0FF&
      Height          =   276
      Left            =   8076
      TabIndex        =   149
      Tag             =   "0"
      Top             =   168
      Width           =   600
   End
End
Attribute VB_Name = "FrmMonthly"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'0 - Daily emp
'1 - Monthly
'2 - hourly
'3 - Daily/Hourly
Option Explicit
    Dim mAllSave As Boolean
    Dim rsDaily As New ADODB.Recordset
    Dim mSave As Boolean, mPfUpLimit As Currency, mfPfUpLimit As Currency
    Dim mOp As String * 1
    Dim mCateno As String, mHolDay As String, mTDS As Currency
    Dim mTotAllowance As Currency
    Dim mTotdeduction As Currency
    Dim mNetSalary As Currency
    Dim cBranch As String
    Dim lRefresh As Boolean, mProfCalc As Boolean
    '
    Dim AllowEqsn()
    Dim DeductEsqn()
    Dim arAllow()
    Dim arDeduct()
    '
    Dim arAllowESIC() As Boolean
    Dim arAllowPF() As Boolean
    Dim arAllowFPF() As Boolean
    Dim arAllowPT() As Boolean
    Dim arAllowTDS() As Boolean
    Dim arAllowLWF() As Boolean
    Dim arAllowMisc() As Boolean
    '
    Dim arDedESIC() As Boolean
    Dim arDedPF() As Boolean
    Dim arDedFPF() As Boolean
    Dim arDedPT() As Boolean
    Dim arDedTDS() As Boolean
    Dim arDedLWF() As Boolean
    Dim arDedMisc() As Boolean
    '
    Dim arAllowESICfix() As Boolean
    Dim arAllowPFfix() As Boolean
    Dim arAllowFPFfix() As Boolean
    Dim arAllowPTfix() As Boolean
    Dim arAllowTDSfix() As Boolean
    Dim arAllowLWFfix() As Boolean
    '
    Dim arDedESICfix() As Boolean
    Dim arDedPFfix() As Boolean
    Dim arDedFPFfix() As Boolean
    Dim arDedPTfix() As Boolean
    Dim arDedTDSfix() As Boolean
    Dim arDedLWFfix() As Boolean
    '
    Dim mMthcode As String
    Dim mMonDate As Date
    Dim mBoundDt  As Date
    Dim OldLeaves() As Single
    '----------------------------------
    Dim rsEmp As New ADODB.Recordset
    Dim rsmonthly As New ADODB.Recordset
    Dim rsLeave As New ADODB.Recordset
    Dim rsDays As New ADODB.Recordset
    Dim rsMonYear As New ADODB.Recordset
    Dim rsMonthlyLoan As New ADODB.Recordset
    Dim msql As String
    Dim mEmpId As String
    Dim i As Integer
    Dim mDate  As Date
    Dim mEmpType As Byte
    Dim LastIndexDeduct As Integer
    Dim LastIndexAllow As Integer
    Dim mFilterSql As String
    Dim cPayMode As Byte
    Public cSalType As String

Private Sub cboEmpType_Validate(Cancel As Boolean)
    dbcMonth_Validate False
End Sub

Private Sub cmdTDSBankDetail_Click()
    Dim msql As String
    If cmdTDSBankDetail.Caption = "TDS Bank Save" Then
        If XStd.nMsgBox("Wish To Save " & cmdTDSBankDetail.Caption, vbQuestion + vbYesNo) = vbYes Then
            msql = "Delete From TDSBank where Mondate=" & XStd.MMddYY(mDate)
            msql = msql & " And Empid='" & mEmpId & "' And Branch='" & cBranch & "' And SalType = '" & cSalType & "'"
            Xmain.gsDbDbf.Execute msql
            msql = "Insert Into TDSBank (MonDate,Bank,Dt,Amt,EmpID,Branch,SalType)  values ('"
            msql = msql & mDate & "','" & txtTDSBank.Text & "','"
            msql = msql & XStd.CtoD(txtTDSDt.Text) & "'," & Val(txtTDS.Text)
            msql = msql & ",'" & mEmpId & "','" & cBranch & "','" & cSalType & "' )"
            Xmain.gsDbDbf.Execute msql
        End If
        txtTDS.Enabled = True
        cmdTDSBankDetail.Caption = "TDS Bank Detail"
    Else
        SSPanelAllDed.Enabled = True
        cmdTDSBankDetail.Caption = "TDS Bank Save"
        sstMonth.Tab = 1
        txtTDSDt.Enabled = True
        txtTDSBank.Enabled = True
        txtTDS.Enabled = False
        txtTDSDt.SetFocus
    End If
End Sub

Private Sub dbcCate_Validate(Cancel As Boolean)
    dbcMonth_Validate False
End Sub

Private Sub dbcEmp_Click(Area As Integer)
    dbcID.BoundText = dbcEmp.BoundText
End Sub

Private Sub dbcID_Click(Area As Integer)
    dbcEmp.BoundText = dbcID.BoundText
End Sub

Private Sub flxLoan_DblClick()
    If flxLoan.TextMatrix(flxLoan.Row, 1) <> "" Then
        flxLoan.Col = 0
        If flxLoan.CellPicture <> 0 Then
            Set flxLoan.CellPicture = Nothing
        Else
            Set flxLoan.CellPicture = cmdSave.Picture
        End If
        Call CalculateLoanGrid
    End If
End Sub

Sub CalculateLoanGrid()
    Dim X As Long
    txtLoan.Text = 0
    txtLoanInterest.Text = 0
    txtLoanBalance.Text = 0
    For X = 1 To flxLoan.Rows - 1
        If flxLoan.TextMatrix(X, 1) <> "" Then
            flxLoan.Col = 0
            flxLoan.Row = X
            If flxLoan.CellPicture <> 0 Then
                txtLoan.Text = Val(txtLoan.Text) + flxLoan.TextMatrix(X, 4)
                txtLoanInterest.Text = Val(txtLoanInterest.Text) + flxLoan.TextMatrix(X, 5)
            End If
            txtLoanBalance.Text = Val(txtLoanBalance.Text) + flxLoan.TextMatrix(X, 6)
        End If
    Next
    CalculateAllValue
End Sub

Private Sub flxLoan_EnterCell()
    If flxLoan.Row > 0 And flxLoan.Col = 4 Then
        'txtLnAmt.Height = flxLoan.CellHeight - 50
        'txtLnAmt.Width = flxLoan.CellWidth
        'txtLnAmt.Top = (flxLoan.CellTop + flxLoan.CellHeight) - 50 '* flxLoan.Row)
        'txtLnAmt.Left = flxLoan.CellLeft + 30 '* flxLoan.Col)
        txtLnAmt.Top = flxLoan.CellTop + flxLoan.Top  '* flxLoan.Row)
        txtLnAmt.Left = flxLoan.CellLeft + flxLoan.Left '* flxLoan.Col)
        txtLnAmt.Visible = True
        txtLnAmt.ZOrder (0)
        txtLnAmt.Text = flxLoan.TextMatrix(flxLoan.Row, 4)
        txtLnAmt.SelLength = Len(txtLnAmt.Text)
        txtLnAmt.SetFocus
    Else
        txtLnAmt.Text = ""
        txtLnAmt.Visible = False
    End If
End Sub

Private Sub flxLoan_LeaveCell()
    If flxLoan.Row > 0 And flxLoan.Col = 4 And txtLnAmt.Visible = True Then
        If Val(txtLnAmt.Text) > 0 And Val(txtLnAmt.Text) <= Val(flxLoan.TextMatrix(flxLoan.Row, 6)) Then
            flxLoan.TextMatrix(flxLoan.Row, 4) = txtLnAmt.Text
            Call CalculateLoanGrid
        Else
            XStd.nMsgBox "Amount Should Be Less than Balance And Greater Than Zero", vbInformation
        End If
    End If
End Sub

Private Sub flxLoan_Scroll()
    txtLnAmt.Visible = False
End Sub

Private Sub Form_Load()
    cSalType = "S"
    
    'XStd.FormResize Me
    sstMonth.Width = SSPanel1.Width - 136
    sstMonth.Height = SSPanel1.Height - sstMonth.Top - 36
    SSPanelBasic.Width = sstMonth.Width - 150
    SSPanelBasic.Height = sstMonth.Height - 436
    SSPanelAllDed.Width = SSPanelBasic.Width
    SSPanelAllDed.Height = SSPanelBasic.Height
    'XStd.SetColours Me
    ' UpdateTabs "A"
    XStd.UpdateAuditTrail lblCaption.Caption
    '''jjjLoad frmUnBasic
    cBranch = Xmain.gsCurBranch
    '== To Connect With Nature Fill This Combo With Account Master Bank's =======
    ComboBankInitialise
    If cSalType = "S" Then lblCaption = lblCaption & " (Salary)"
    If cSalType = "B" Then lblCaption = lblCaption & " (Bonus)"
    If cSalType = "I" Then lblCaption = lblCaption & " (Incentive)"
    If cSalType = "O" Then lblCaption = lblCaption & " (Others)"
    
    If cSalType = "S" Then
       lblmonthly(17).Caption = "Salary Date :"
    Else
       lblmonthly(17).Caption = "Payment Date :"
    End If
    '============================================================================
    'Xmain.gsDbDbf.ConnectionString = Xmain.gsConStrDbf
    datCate.ConnectionString = Xmain.gsConStrDbf
    datCate.RecordSource = "Select * from EmpCategory order by category"
    datCate.Refresh
    dbcCate.BoundColumn = "Cateno"
    dbcCate.ListField = "Category"
    dbcCate.Refresh
    If Not Xmain.gsAccess Then rsEmp.CursorLocation = adUseClient
    If Not Xmain.gsAccess Then rsLeave.CursorLocation = adUseClient
    If Not Xmain.gsAccess Then rsDaily.CursorLocation = adUseClient
    If Not Xmain.gsAccess Then rsDays.CursorLocation = adUseClient
    If Not Xmain.gsAccess Then rsmonthly.CursorLocation = adUseClient
    If Not Xmain.gsAccess Then rsMonthlyLoan.CursorLocation = adUseClient
    If Not Xmain.gsAccess Then rsMonYear.CursorLocation = adUseClient
    '
    datEmp.ConnectionString = Xmain.gsConStrDbf
    'rsEmp.Open "Select * from Employee where Branch='" & CBranch & "'", xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
'    mdate = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text) & "/" & dbcMonth.ListIndex + 1 & "/" & dbcYr.Text
    
    'Changed By Jignesh 09-07-2010 for SLS shown only authorise='A00'
    'rsEmp.Open "Select * from Employee", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    rsEmp.Open "Select * from Employee where Left(Authorise,1)='A'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    
    If rsEmp.RecordCount <= 0 Then Me.Tag = "No Emp": Exit Sub
    '
'    rsmonthly.Open "Select * from Monthly ", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    '
    rsMonthlyLoan.CursorLocation = adUseClient
    rsMonthlyLoan.Open "Select * From MonthlyLoan", Xmain.gsDbDbf, adOpenKeyset, adLockBatchOptimistic
    '
    dbcMonth.ListIndex = Month(Date) - 1
    dbcYr.Text = Year(Date)
    flxL.FixedCols = 0
    flxL.FixedCols = 1
    flxL.Cols = 4
    flxL.Connect
    flxL.ColWidth(0) = 1176
    flxL.ColWidth(1) = 732
    flxL.ColWidth(2) = 744
    flxL.ColWidth(3) = 720
    
'    dbcMonth_Validate False
    cmdDelete.Enabled = False
    cmdChange.Enabled = False
    cmdDelete.Enabled = False
    
    SSPanelBasic.Enabled = False
    SSPanelAllDed.Enabled = False
    cmdSave.Enabled = False
    cmdCancel.Enabled = False
    cmdAll.Enabled = True
    flxT.RowHeightMin = 320
    cboEmpType.ListIndex = 1
    flxLoan.ColWidth(3) = 0
    txtBF.Visible = gsBalance
    txtCF.Visible = gsBalance
    lblmonthly(42).Visible = gsBalance
    lblmonthly(43).Visible = gsBalance
End Sub

Private Sub ComboBankInitialise()
    If gsNature Then
        datBank.ConnectionString = gsDBNature.ConnectionString
        datBank.RecordSource = "select Code,Name from Master where Branch ='" _
            & cBranch & "' And BaseGr='B' And Flag='L' and Hide=0 order by Name;"
    Else
        datBank.ConnectionString = Xmain.gsConStrDbf
        datBank.RecordSource = "Select * from Master where Flag='L' And BaseGr='B' And Hide=0 Order by Name"
    End If
    datBank.Refresh
    dbcBank.ListField = "Name"
    dbcBank.BoundColumn = "Code"
    dbcBank.Refresh
End Sub
    
Private Sub Form_Activate()
    'Me.BackColor = &HE0E0E0
    On Error Resume Next
    If Me.Tag = "" Then Exit Sub
    '
    If Me.Tag = "No Emp" Then
        XStd.nMsgBox "No Employee Details Found...", vbOKOnly
        cmdClose_Click
        Exit Sub
    End If
    
    Me.Tag = ""
    cboEmpType.ListIndex = 1
    dbcMonth.SetFocus
    'Daily
    'Monthly
    'Hourly
    'Daily/Hourly
End Sub

Private Sub dbcyr_Validate(Cancel As Boolean)
    dbcMonth_Validate False
End Sub

'== Here On selection of Month and Year Employee's are Fiiled
'   Employee filled have date of join >= Month Year Selected
Private Sub dbcMonth_Validate(Cancel As Boolean)
    Dim rsEply As New ADODB.Recordset
    Dim mMonDt As Date
    '
    mBoundDt = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text) & "/" & dbcMonth.ListIndex + 1 & "/" & dbcYr.Text
    mDate = mBoundDt
'    If gsDaily Then
'        msql = "Select M.Empid, Trim(E.ename)+' '+ trim(E.efname)+' ' "
'        msql = msql & " + trim(E.esname) as Name from dailyatten M, employee E "
'        msql = msql & " where M.empid = E.empid and "
'        msql = msql & " E.EmpType = " & cboEmpType.ListIndex & " order by E.ename,E.efname,E.esname;"
'    Else
        If Xmain.gsAccess Then
            msql = "Select empid,Name, Branch, EmpCompID "
        Else
            msql = "Select empid,Name, Branch, EmpCompID "
        End If
        'msql = msql & " from employee where DOJ <= #" & Format(mDate, "dd-MMM-yyyy") & "# and DOL >= #" & Format(DateAdd("m", -1, mDate) + 1, "dd-MMM-yyyy") & "# and EmpType = " & cboEmpType.ListIndex
        'Changed By Jignesh 09-07-2010 for SLS shown only authorise employee
        'mSQL = mSQL & " from Employee where DOJ <= " & XStd.MmDdYy(mDate) & " and DOL >= " & XStd.MmDdYy(DateAdd("m", -1, mDate) + 1) & " and EmpType = " & cboEmpType.ListIndex
        msql = msql & " from Employee where Left(Authorise,1)='A' And DOJ <= '" + MMddYY(CDate(mDate)) + "' and DOL >= '" & MMddYY(CDate(DateAdd("m", -1, mDate) + 1)) & "' and EmpType = " & cboEmpType.ListIndex
        msql = msql & " And CateNo = '" & dbcCate.BoundText & "'"
        msql = msql & " order by Name;"
'    End If
    If cboEmpType.ListIndex = -1 Then
        XStd.nMsgBox "Select Employee Type .."
        Exit Sub
    End If
    '
    datEmp.RecordSource = msql
    datEmp.Refresh
    Set datEmp.Recordset.ActiveConnection = Nothing
    If Not Xmain.gsAccess Then
        msql = "Select E.empid,Name, E.Branch , EmpCompID "
        msql = msql & " from employee E, Monthly M "
        msql = msql & " Where M.MonDate = '" & MMddYY(CDate(mDate)) & "' And M.EmpId = E.EmpId and E.EmpType = " & cboEmpType.ListIndex
        msql = msql & " And M.SalType = '" & cSalType & "' And M.Branch = '" & Xmain.gsCurBranch & "'"
        msql = msql & " order by Name;"
    Else
        msql = "Select E.empid,Name, E.Branch , EmpCompID "
        msql = msql & " from employee E, Monthly M "
        msql = msql & " Where M.MonDate = '" & MMddYY(CDate(mDate)) & " And M.EmpId = E.EmpId and E.EmpType = " & cboEmpType.ListIndex
        msql = msql & " And M.SalType = '" & cSalType & "' And M.Branch = '" & Xmain.gsCurBranch & "'"
        msql = msql & " order by Name;"
    End If
    If rsEply.State = adStateOpen Then rsEply.Close
    If Not Xmain.gsAccess Then rsEply.CursorLocation = adUseClient
    rsEply.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If datEmp.Recordset.RecordCount > 0 Then
       Do While Not datEmp.Recordset.EOF
          If datEmp.Recordset!Branch <> Xmain.gsCurBranch Then
             If rsEply.RecordCount > 0 Then
                rsEply.MoveFirst
                rsEply.Find "EmpId = '" & datEmp.Recordset!EmpID & "'"
                If rsEply.EOF = False Then
                Else
                   '''jjjdatEmp.Recordset.Delete
                End If
             Else
                '''jjjdatEmp.Recordset.Delete
             End If
          End If
          If Not datEmp.Recordset.EOF Then datEmp.Recordset.MoveNext
       Loop
    End If
    '
    If rsEply.State = adStateOpen Then rsEply.Close
    dbcEmp.Refresh
    dbcID.Refresh
End Sub

'== To Refresh All Employee At a Time and it saves immediately
Private Sub cmdALL_Click()
    Dim mRs As New ADODB.Recordset
    mRs.CursorLocation = adUseClient
'    rsEmp.Open "select * from Employee Where Branch ='" & Xmain.gsCurBranch & "' And cateno = '" & dbcCate.BoundText & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
    'Changed By Jignesh 09-07-2010 for SLS shown only authorise='A00'
    'mRs.Open "Select * from Employee where CateNo='" + dbcCate.BoundText + "' And Branch='" + Xmain.gsCurBranch + "' order by Cast(EmpID as numeric)", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    mRs.Open "Select * from Employee where Left(Authorise,1)='A' And CateNo='" + dbcCate.BoundText + "' And Branch='" + Xmain.gsCurBranch + "' order by Cast(EmpID as numeric)", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    With mRs
        If .RecordCount <> 0 Then .MoveFirst
        While Not .EOF
            mEmpId = !EmpID
            dbcEmp.BoundText = !EmpID
            dbcID.BoundText = !EmpID
            XStd.IamReady "Saving Details Of : " & !EmpID
            mFilterSql = " EmpId='" & mEmpId & "' And mondate=" & XStd.MMddYY(mDate) & " And SalType = '" & cSalType & "'"
            Xmain.gsDbDbf.Execute "Delete From Monthly where " & mFilterSql
            Xmain.gsDbDbf.Execute "Delete From MonthlyLeave where " & mFilterSql
            Xmain.gsDbDbf.Execute "Delete From Monthly_Hourly where " & mFilterSql
            Xmain.gsDbDbf.Execute "Delete From TDSBank where " & mFilterSql
            'rsmonthly.Requery
'            cmdDelete_Click
            cmdRefresh_Click
            'If mAllSave Then
            cmdSave_Click
            .MoveNext
        Wend
'        XStd.WaitProcess False, ""
        .Close
    End With
    XStd.IamReady
    Set mRs = Nothing
End Sub

'== To get ixStd.nFormation about employee =================================
Private Sub cmdRefresh_Click()
    Dim YestDay  As Date, StrMonth As String, lAddItem As Boolean
    '
    ' Validation
    mProfCalc = True
    If datEmp.Recordset.State = 0 Then Exit Sub
    If datEmp.Recordset.RecordCount = 0 Then
        XStd.nMsgBox "No Employee Entry Available...", vbInformation + vbOKOnly
        dbcMonth.SetFocus
        Exit Sub
    End If
'    If mId(dbcID.BoundText, 1, 1) = "0" Or Trim(dbcID.BoundText) = "" Or _
        mId(dbcEmp.BoundText, 1, 1) = "0" Or Trim(dbcEmp.BoundText) = "" Then
'        XStd.nMsgBox "Please Select Employee Properly..", vbCritical + vbOKOnly
'        Exit Sub
'    End If
    '
    '============================================================================
    rsMonthlyLoan.Requery
    '
    cBranch = Xmain.gsCurBranch
    mDate = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text) & "/" & dbcMonth.ListIndex + 1 & "/" & dbcYr.Text
    mEmpId = dbcEmp.BoundText
    'mFilterSql = " EmpId='" & mEmpid & "' And mondate=" & xStd.MmDdYy(mDate) & " And branch='" & CBranch & "'"
    mFilterSql = " EmpId='" & mEmpId & "' And mondate='" & MMddYY(CDate(mDate)) & "' And SalType = '" & cSalType & "'"
    
    '
    '== Finding Seleted Employee
    rsEmp.MoveFirst
    rsEmp.Find "Empid ='" & Trim(mEmpId) & "'"
    '
    If rsEmp.EOF = True Then dbcEmp.Enabled = True: dbcEmp.SetFocus: Exit Sub
    '
    mEmpType = rsEmp!Emptype
    cPayMode = rsEmp!PayMode
    mHolDay = rsEmp!WkHoli1
    mTDS = rsEmp!TDSAmt
    '
    txtCF.Text = 0
    '
    '============================================================================
    lRefresh = False
    '
    With rsmonthly
        lAddItem = False
        If Xmain.gsDemo = True Then
'            .Filter = " EmpId='" & mEmpID & "'"
'            If .RecordCount > 6 Then lAddItem = True
'            .Filter = ""
        End If
        If .State = adStateOpen Then .Close
        .Open "Select * from Monthly Where " + mFilterSql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
'        .Filter = mFilterSql
        '== Allowances and deductions are set from emp allow deductions
        If .RecordCount = 0 Then
            '== Add Mode
            If rsEmp.RecordCount > 0 Then
               '''jjjIf rsEmp!Branch <> Xmain.gsCurBranch Then
               '''jjj   XStd.nMsgBox "Employee Is Of " & rsEmp!Branch & " Branch", vbInformation + vbOKOnly
               '''jjj   Exit Sub
               '''jjjEnd If
            End If
            '
            If lAddItem = True Then
                mOp = "V"
                cmdSave.Enabled = False
                XStd.nMsgBox "Can't Add More Than 6 Payment Slips Per Employee", vbInformation + vbOKOnly
                Exit Sub
            End If
            cBranch = Xmain.gsCurBranch
'            .Filter = mFilterSql & " And Branch = '" & cBranch & "'"
            mCateno = rsEmp!cateno
            mEmpType = rsEmp!Emptype
            cPayMode = rsEmp!PayMode
            
            mPfUpLimit = FindValue("Select IsNull(PfUpLimit,0) From " + gnTfatSet + ".dbo.PFESIC")
            mfPfUpLimit = FindValue("Select IsNull(fPfUpLimit,0) From " + gnTfatSet + ".dbo.PFESIC")
            
            '''jjj
            'mPfUpLimit = XStd.FieldOfTable("EmpCategory", "PfUpLimit", "CateNo='" + mCateno + "'", , "N")
            '''jjj
            'mfPfUpLimit = XStd.FieldOfTable("EmpCategory", "fPfUpLimit", "CateNo='" + mCateno + "'", , "N")
            'mPfUpLimit = FindValue("Select IsNull(PfUpLimit,0) From " + gnTfatSet + ".dbo.PFESIC")
            'mfPfUpLimit = FindValue("Select IsNull(fPfUpLimit,0) From " + gnTfatSet + ".dbo.PFESIC")
            On Error Resume Next
               If Trim(rsEmp!BKCode) <> "" Then dbcBank.BoundText = rsEmp!BKCode
               txtAccNo.Text = rsEmp!Accno
            On Error GoTo 0
            lblMode.Caption = "Add"
            cmdTDSBankDetail.Caption = "TDS Bank Detail"
            cmdTDSBankDetail.Enabled = False
            mOp = "A"
            '
            '== Display Leave
            msql = "Select Leave , Total , Balance From EmployeeLeave "
            msql = msql & "  where EmpID='" & mEmpId & "' And Branch='" & cBranch & "'"
            msql = msql & "  And SalType = '" & cSalType & "' "
            'mSQL = mSQL & "  And SalType = '" & cSalType & "' And '" & MMddYY(CDate(mDate)) & "' Between FromDate And ToDate "
            '
            If rsLeave.State = 1 Then rsLeave.Close
            rsLeave.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            '
            lRefresh = True
            flxL.FixedCols = 0
            flxL.DataSource = rsLeave
            flxL.FixedCols = 1
            flxL.Cols = 4
            flxL.TextMatrix(0, 3) = "Current"
            flxL.Connect
            flxL.ColWidth(0) = 1176
            flxL.ColWidth(1) = 732
            flxL.ColWidth(2) = 744
            flxL.ColWidth(3) = 720
            SetCharges
            SetDeduct
            EDControl True
            AddModeFields    ' Setting Employee's Details if add mode
            On Error Resume Next
               If Trim(rsEmp!BKCode) <> "" Then dbcBank.BoundText = rsEmp!BKCode
               txtAccNo.Text = rsEmp!Accno
            On Error GoTo 0
            mAllSave = True
            CalculateAllValue
        Else
            ' Edit Mode
            ' Category of employee is saved in the monthly table
            If !Branch <> Xmain.gsCurBranch Then
                If XStd.nMsgBox("Employee Is Of " & !Branch & " Branch", vbInformation + vbYesNo) = vbNo Then
                'If xStd.nMsgBox("Employee Is Not Of This Branch, Continue...", vbInformation + vbYesNo) = vbNo Then
                    Exit Sub
                End If
            End If
            If rsEmp!Emptype <> !Emptype Then
               XStd.nMsgBox "Check Employee Type", vbInformation + vbOK
               Exit Sub
            End If
            ' display the loan interest - sam
            txtLoanInterest.Text = rsmonthly!LoanInterest
            cBranch = !Branch
            '.Filter = mFilterSql & " And Branch = '" & cBranch & "'"
            ' If .RecordCount = 0 Then Exit Sub
            '
            mCateno = !Category
            'mPfUpLimit = XStd.FieldOfTable("EmpCategory", "PfUpLimit", "CatNo='" + mCateno + "'", , "N")
            'mfPfUpLimit = XStd.FieldOfTable("EmpCategory", "fPfUpLimit", "CatNo='" + mCateno + "'", , "N")
            mPfUpLimit = FindValue("Select IsNull(PfUpLimit,0) From " + gnTfatSet + ".dbo.PFESIC")
            mfPfUpLimit = FindValue("Select IsNull(fPfUpLimit,0) From " + gnTfatSet + ".dbo.PFESIC")
            
            lblMode.Caption = "View"
            mOp = "V"
            cmdTDSBankDetail.Caption = "TDS Bank Detail"
            cmdTDSBankDetail.Enabled = True
            '
            '== Display Leave
            msql = "Select Leave , Total , Balance From EmployeeLeave "
            msql = msql & "  Where EmpID='" & mEmpId & "' And Branch='" & cBranch & "'"
            msql = msql & "  And SalType = '" & cSalType & "' "
            'mSQL = mSQL & "  And SalType = '" & cSalType & "' and '" & MMddYY(CDate(mDate)) & "' Between FromDate And ToDate "
            '
            
            If rsLeave.State = 1 Then rsLeave.Close
            rsLeave.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            '
            flxL.FixedCols = 0
            flxL.DataSource = rsLeave
            flxL.FixedCols = 1
            flxL.Cols = 4
            flxL.TextMatrix(0, 3) = "Current"
            flxL.Connect
            flxL.ColWidth(0) = 1176
            flxL.ColWidth(1) = 732
            flxL.ColWidth(2) = 744
            flxL.ColWidth(3) = 720
            SetCharges
            SetDeduct
            EDControl False
            EditModeFields   ' Setting details from monthly tables
            '  txtTDS.Text = !TDS
            ' MsgBox txtTDS.Text
            'If mAllSave = False Then
            '   mAllSave = True
            '   cmdRefresh.Value = True
            'Else
               mAllSave = False
            'End If
        End If
        '
        EnableOnEmpType
        ' temporarily allowed to edit for Milton Pune
'''''        For i = 0 To txtAllResult.count - 1
'''''            txtAllResult(i).Enabled = False
'''''        Next
'''''        For i = 0 To txtDedResult.count - 1
'''''            txtDedResult(i).Enabled = False
'''''        Next
        optPayMode(cPayMode).Value = True
        '.Filter = ""
    End With
    CalculateAllValue
'    If rsmonthly.State = adStateOpen Then rsmonthly.Close
End Sub

'== Setting Employee details from add mode
'   details are come from employee, dailyleave, hourlyAtten tables depending of emp type
Private Sub AddModeFields()
    Dim Rs As New ADODB.Recordset
    Dim rs1 As New ADODB.Recordset
    Dim L As Long
    '
    txtTot.Text = Format(mDate, "d")
    txtPresent.Text = 0
    txtHD.Text = 0
    txtQD.Text = 0
    txtAbsent.Text = 0
    txtWH.Text = 0
    txtH.Text = 0
    txtTravel.Text = 0
    txtLeave.Text = 0
    txtAct.Text = 0
    
    txtTRate.Text = 0
    txtDate.Text = ""
    txtAccNo.Text = ""
    txtCheque.Text = ""
    txtChequeDt.Text = ""
    dbcBank.BoundText = ""
    txtBankCharges.Text = 0
    txtBasic.Text = 0
    txtPf.Text = 0
    txtPFAmtComp.Text = 0
    txtFPF.Text = 0
    txtFPFAmtComp.Text = 0
    txtEsic.Text = 0
    txtEsicComp.Text = 0
    txtLWF.Text = 0
    txtLWFComp.Text = 0
    txtProfTax.Text = 0

    txtTotAll.Text = 0
    txtTotDed.Text = 0
    txtNet.Text = 0
    txtBF.Text = BFLastCf
    txtCF.Text = 0
    '
    txtTDSAmt.Text = 0
    txtTDS.Text = 0
'    txtProfTax.Text = 0
    txtLoan.Tag = ""
    txtLoan.Text = 0
    txtLoanInterest.Text = 0
    chkLoan.Tag = ""

    txtTDSDt.Text = ""
    txtTDSBank.Text = ""
    
    L = 0
    ReDim OldLeaves(L)
    For L = 0 To UBound(OldLeaves)
        OldLeaves(L) = 0
    Next
    Select Case mEmpType
    Case 0, 1, 3
        '===== Present Absent And Leave Days ==================================================
        msql = "Select * from DailyLeave where " & mFilterSql
        With Rs
            .CursorLocation = adUseClient
            ' from HourlyAtten
            Dim mP As Currency, mW As Currency, mH As Currency, mHRS As New ADODB.Recordset, mOT As Currency
            Dim mDt As Date, mAbs As Currency, mCutHr As Currency, mOTD As Currency, mWH As Boolean
            '
            mP = 0
            mAbs = 0
            mW = 0
            mOT = 0
            mOTD = 0
            mH = 0
            mHRS.CursorLocation = adUseClient
            mHRS.Open "Select * from Holidays where branch='" + Xmain.gsCurBranch + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            For mDt = XStd.FirstDate(mDate) To mDate
'                If WeekdayName(Weekday(mDt), , vbSunday) = mHolDay Then mW = mW + 1         ' thursday
                If mHRS.RecordCount > 0 Then mHRS.MoveFirst
                mHRS.Find "HolidayDt='" & MMddYY(CDate(mDt)) & "'"
                mWH = False
                If mHRS.EOF = False Then
                    If mHRS!HolidayByBank <> 0 Then
                        mH = mH + 1    ' holiday
                    ElseIf mHRS!HolidayByCompany <> 0 Then
                        mWH = True
                        mW = mW + 1
                    End If
                End If
                If .State = adStateOpen Then .Close
                '.Open "Select * from HourlyAtten where EmpID='" & mEmpID & "' And aDate='" & MMddYY(CDate(mDt)) & "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
                .Open "Select * from HoursDetails where EmpID='" & mEmpId & "' And aDate='" & MMddYY(CDate(mDt)) & "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
                If .EOF = False Then
                   ' If !Worked = 0 Then
                    If !Worked = 0 Then
'                        If mHRS.EOF = True And WeekdayName(Weekday(mDt), , vbSunday) <> mHolDay Then mAbs = mAbs + 1
                        If mWH = False Then mAbs = mAbs + 1
                    ElseIf XStd.Between(!Worked, !ShiftHour - 0.15, !ShiftHour + 0.15) Then
                        If mWH Then     'WeekdayName(Weekday(mDt), , vbSunday) = mHolDay Then
                            mOTD = mOTD + 1
                            mOT = XStd.AddTime(mOT, !Worked)
                        Else
                            mP = mP + 1  ' present days
                        End If
                    ElseIf !Worked > !ShiftHour Then
                        If mWH Then     'WeekdayName(Weekday(mDt), , vbSunday) = mHolDay Then
                            'mOTD = XStd.AddTime(mOTD, !Worked)
                            mOTD = mOTD + 1
                            mOT = XStd.AddTime(mOT, !Worked)
                        Else
                            mP = mP + 1
                            mOT = XStd.AddTime(mOT, XStd.RoundTime(!OT1, 0))
                        End If
                    ElseIf !Worked < !ShiftHour Then
                        If mWH Then 'WeekdayName(Weekday(mDt), , vbSunday) = mHolDay Then
                            mOT = XStd.AddTime(mOT, !Worked)
                            mOTD = mOTD + 1
                        Else
'                            mP = mP + 1
    '                        mCutHr = mCutHr + !Under
                            If !Under < 0.3 Then
                                mP = mP + 1
                            Else
'                                mCutHr = mCutHr + !Worked
                                mCutHr = XStd.AddTime(mCutHr, !Worked)
                            End If
                        End If
                    End If
'                    If !Worked <> 0 And !Worked >= !ShiftHour Then mP = mP + 1  ' present days
'                    If !Worked <> 0 Then mP = mP + 1  ' present days
'''''                    Debug.Print mDt, !OT1, mOT, XStd.RoundTime(!OT1, 0)
                Else
                    ' if not holiday then absent
'                    If mHRS.EOF = True And WeekdayName(Weekday(mDt), , vbSunday) <> mHolDay Then
                    If mWH = False And mHRS.EOF = True Then
                        mAbs = mAbs + 1
                    End If
                End If
                .Close
            Next
            mHRS.Close
            Set mHRS = Nothing
            '
            Dim mChr As Currency, mChr2 As Currency, mChr3 As Currency
            mChr = Int(Int(mCutHr) / 8)
            mChr = Round(mChr + (mCutHr - (mChr * 8)) / 8, 3)
            mP = mP + mChr
            '
            .Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            '== For EmpType=Daily or Daily-Hourly Present Absent days are
            '   available in the DailyLeave Table
            ' P-Present    A- Absent     WH-Week Holiday     H- Holidays    QD-QuarterDay
            ' T-Travelling     L- leave days ie. Total of Various leaves taken
            ' LeaveShortName - Individual Leave taken
            If mP <> 0 Then
                txtPresent.Text = XStd.nFormat(mP, 3)
            Else
                .Filter = "Type='P'": If .RecordCount = 0 Then txtPresent.Text = 0 Else txtPresent.Text = XStd.nFormat(!Days, 3)
            End If
            .Filter = "Type='HD'": If .RecordCount = 0 Then txtHD.Text = 0 Else txtHD.Text = !Days: txtPresent.Text = Val(txtPresent.Text) + (!Days / 2)
            .Filter = "Type='QD'": If .RecordCount = 0 Then txtQD.Text = 0 Else txtQD.Text = !Days: txtPresent.Text = Val(txtPresent.Text) + (!Days / 4)
            If mAbs <> 0 Then
                txtAbsent.Text = XStd.nFormat(mAbs, 3)
            Else
                .Filter = "Type='A'": If .RecordCount = 0 Then txtAbsent.Text = 0 Else txtAbsent.Text = XStd.nFormat(!Days, 3)
            End If
            If mW <> 0 Then ' weekly holiday
                txtWH.Text = mW
            Else
                .Filter = "Type='WH'": If .RecordCount = 0 Then txtWH.Text = 0 Else txtWH.Text = !Days
            End If
            If mH <> 0 Then ' holiday
                txtH.Text = mH
            Else
                .Filter = "Type='H'": If .RecordCount = 0 Then txtH.Text = 0 Else txtH.Text = !Days
            End If
            .Filter = "Type='T'": If .RecordCount = 0 Then txtTravel.Text = 0 Else txtTravel.Text = !Days
            .Filter = "Type='L'": If .RecordCount = 0 Then txtLeave.Text = 0 Else txtLeave.Text = !Days
            If mOTD <> 0 Then
                txtOTDays.Text = mOTD
            Else
                .Filter = "Type='OD'": If .RecordCount = 0 Then txtOTDays.Text = 0 Else txtOTDays.Text = !Days
            End If
            If mOT <> 0 Then
                txtOTHours.Text = mOT
            Else
                .Filter = "Type='OH'": If .RecordCount = 0 Then txtOTHours.Text = 0 Else txtOTHours.Text = !Days
            End If
            .Filter = "Type='AD'": If .RecordCount = 0 Then txtAdjDays.Text = 0 Else txtAdjDays.Text = !Days
            For i = 1 To flxL.Rows - 1
                .Filter = "Type='" & flxL.TextMatrix(i, 0) & "'"
                If .RecordCount = 0 Then
                    flxL.TextMatrix(i, 3) = 0
                Else
                    flxL.TextMatrix(i, 3) = !Days
                    txtLeave.Text = txtLeave.Text + !Days
                End If
            Next
            .Close
            Set Rs = Nothing
        End With
        '============================================================================
        With Rs
            If mEmpType = 3 Then
                '== If EmpType=Daily/Hourly then Hours worked are come from
                '   HourlyAtten table
                'mSQL = "Select sum(regular) as [regularT], sum(OT1) as [OT1T], sum(OT2) As [OT2T], sum(Under) As [UnderT], sum(Late) As [LateT] from HourlyAtten where " & mFilterSql
                msql = "Select sum(regular) as [regularT], sum(OT1) as [OT1T], sum(OT2) As [OT2T], sum(Under) As [UnderT], sum(Late) As [LateT] from HoursDetails where " & mFilterSql
                .CursorLocation = adUseClient
                .Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
                If .RecordCount <> 0 Then
                    flxT.TextMatrix(1, 1) = !RegularT
                    flxT.TextMatrix(1, 2) = !OT1T
                    flxT.TextMatrix(1, 3) = !OT2T
                    flxT.TextMatrix(1, 4) = !LateT
                    flxT.TextMatrix(1, 5) = !UnderT
                Else
                    flxT.TextMatrix(1, 1) = 0
                    flxT.TextMatrix(1, 2) = 0
                    flxT.TextMatrix(1, 3) = 0
                    flxT.TextMatrix(1, 4) = 0
                    flxT.TextMatrix(1, 5) = 0
                End If
                flxT.TextMatrix(2, 1) = rsEmp!Basic
                flxT.TextMatrix(2, 2) = 0
                flxT.TextMatrix(2, 3) = 0
                flxT.TextMatrix(2, 4) = 0
                flxT.TextMatrix(2, 5) = 0
                .Close
            End If
        End With
    Case 2
        For i = 1 To flxL.Rows - 1
            flxL.TextMatrix(i, 3) = 0
        Next
    End Select
    For i = 1 To txtcharges.Count - 1
        txtcharges(i).Text = 0
    Next
    For i = 1 To txtDeduction.Count - 1
        txtDeduction(i).Text = 0
    Next
    CalculateLoan
    'If Right(Xmain.gsHwSerial, 3) > 100 Then
    FindActPresentDays
    '
    If rsEmp!MonthlyBasic Then
        '''jjjfrmUnBasic.txtBasic.Text = IIf(Val(txtAct.Text) = 0, 0, Val(rsEmp!Basic) * Val(txtAct.Text) / Val(txtTot.Text))
        '''jjjfrmUnBasic.txtUnBasic.Text = IIf(Val(txtAct.Text) = 0, 0, Val(rsEmp!UnBasic) * Val(txtAct.Text) / Val(txtTot.Text))
    Else
        '''jjjfrmUnBasic.txtBasic.Text = Val(rsEmp!Basic) * Val(txtAct.Text)
        '''jjjfrmUnBasic.txtUnBasic.Text = Val(rsEmp!UnBasic) * Val(txtAct.Text)
    End If
    '''jjjfrmUnBasic.txtTot.Text = txtTot.Text
    '''jjjfrmUnBasic.txtPresent.Text = txtTot.Text
    '''jjjfrmUnBasic.txtAbsent.Text = 0
    '''jjjfrmUnBasic.txtPaid.Text = ""
End Sub

'== Setting Employee details for Edit mode
'   details are come from Monthly, Monthlyleave, Monthly_Hourly tables depending on emp type

Private Sub EditModeFields()
    Dim Rs As New ADODB.Recordset
    Dim L As Long
    With rsmonthly
'        If .State = adStateOpen Then .Close
'        .Open "Select * from Monthly where " + mFilterSql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        '
        txtTRate.Text = !TravelRate
        txtDate.Text = !saldate
        txtCheque.Text = !Cheque
        txtChequeDt.Text = !ChequeDt
        dbcBank.BoundText = !BKCode
        txtBankCharges.Text = !BankCharges
        cPayMode = !PayMode
        txtAccNo.Text = !Accno
        txtBasic.Text = !Basic
        'txtBF.Text = BFLastCf
        txtBF.Text = !BalBf
'        On Error GoTo 1
        '== Putting allowance values from Monthly
        For i = 1 To txtcharges.Count
            If txtcharges.Count >= i Then
               If XStd.Exist(rsmonthly, "ALL" & i) = True Then
                  txtcharges(i - 1).Text = .Fields("ALL" & i) 'arallow
                  If i <> 1 Then
                     txtAllResult(i - 1).Text = IIf(IsNull(.Fields("ALLAMt" & i)), 0, .Fields("Allamt" & i)) 'arallow
                     ReDim Preserve arAllow(i - 1)
                     arAllow(i - 1) = txtAllResult(i - 1).Text
                  Else
                     ReDim Preserve arAllow(0)
                     txtAllResult(0).Text = .Fields("ALLAMT1")
                     arAllow(0) = txtAllResult(0).Text
                  End If
               Else
                  txtcharges(i - 1).Text = 0
                  txtAllResult(i - 1).Text = 0
                  ReDim Preserve arAllow(i - 1)
                  arAllow(i - 1) = txtAllResult(i - 1).Text
               End If
            End If
       Next i
'1
'      On Error GoTo 2
      '== Putting Deductions values from Monthly
        For i = 1 To txtDeduction.Count
            If txtDeduction.Count >= i Then
               If XStd.Exist(rsmonthly, "DED" & i) = True Then
                  txtDeduction(i - 1).Text = .Fields("DED" & i) 'arDeduct(i - 1)
                  If i <> 1 Then
                     txtDedResult(i - 1).Text = .Fields("DEDAMt" & i)
                     ReDim Preserve arDeduct(i - 1)
                     arDeduct(i - 1) = txtDedResult(i - 1).Text
                  Else
                     txtDedResult(0).Text = .Fields("DED1")
                     ReDim Preserve arDeduct(0)
                     arDeduct(0) = txtDedResult(0).Text
                  End If
               Else
                  txtDeduction(i - 1).Text = 0
                  txtDedResult(i - 1).Text = 0
                  ReDim Preserve arDeduct(i - 1)
                  arDeduct(i - 1) = txtDedResult(i - 1).Text
               End If
            End If
        Next i
'2
'        On Error GoTo 0
        txtcharges(0).Tag = Str(!CalculateBasic)
        txtcharges(0).Text = !All1
        txtAllResult(0).Text = !AllAmt1
        txtDeduction(0).Text = !DED1
        txtDedResult(0).Text = !DED1
        '== Other Details from Monthly
        txtPf.Text = !PFAmtEmp
        txtPFAmtComp.Text = !PFamtcomp
        txtFPF.Text = !FpfAmtEmp
        txtFPFAmtComp.Text = !FPFamtcomp
        txtEsic.Text = !ESICEmp
        txtEsicComp.Text = !ESICcomp
        txtLWF.Text = !LWFEmp
        txtLWFComp.Text = !LWFcomp
        'txtTDS.Text = !TDSAmt
        txtProfTax.Text = !Proftax

        txtTotAll.Text = !TotalAllow
        txtTotDed.Text = !Totalded
        txtNet.Text = !NetSalary
        txtBF.Text = !BalBf
        txtCF.Text = !BalCf
        '
        txtTDSAmt.Text = !TDSAmt
        txtTDS.Text = !TDS
        mTDS = !TDS
'        txtProfTax.Text = !ProfTax
    End With
    
    '===== Loan Details ============================
    'With Rs
    '    .Open "Select * from LoanRecover where Branch='" & cBranch & _
    '    "' And Empid='" & mEmpId & "' And Code='" & rsmonthly!LnRecCode & "'", _
    '    xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    '
    '    If .RecordCount <> 0 Then
    '        txtLoan.Tag = !LnCode & !LoanEntry
    '        txtLoan.Text = !amt
    '        chkLoan.Tag = !amt
    '    End If
    'End With
    
    '== Tax Bank Details
    With Rs
        If .State = 1 Then .Close
        .CursorLocation = adUseClient
        .Open "Select * from TDSBank where " & mFilterSql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        If .RecordCount = 0 Then
            txtTDSDt.Text = Date
            txtTDSBank.Text = ""
        Else
            txtTDSDt.Text = !Dt
            txtTDSBank.Text = !Bank
        End If
        .Close
    End With
    '============================================================================
    '
    '== If Emp as Daily- Hourly Or Hourly then Saved details are taken from Monthly_Hourly Table
    With Rs
        If mEmpType = 2 Or mEmpType = 3 Then
            .CursorLocation = adUseClient
            .Open "Select * from Monthly_Hourly where " & mFilterSql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            If .RecordCount <> 0 Then
                flxT.TextMatrix(1, 1) = !Regular
                flxT.TextMatrix(1, 2) = !OT1
                flxT.TextMatrix(1, 3) = !OT2
                flxT.TextMatrix(1, 4) = !Late
                flxT.TextMatrix(1, 5) = !Under
                '
                flxT.TextMatrix(2, 1) = !RegularRt
                flxT.TextMatrix(2, 2) = !Ot1rt
                flxT.TextMatrix(2, 3) = !OT2Rt
                flxT.TextMatrix(2, 4) = !LateRt
                flxT.TextMatrix(2, 5) = !UnderRt
            End If
            .Close
        End If
    End With
    '============================================================================
    
    '== Present Absent And Leave Days are come from Monthly Leave Table
    msql = "Select * from MonthlyLeave where " & mFilterSql
    With Rs
        .CursorLocation = adUseClient
        .Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        txtTot.Text = Format(mDate, "d")
        .Filter = "Type='P'": If .RecordCount = 0 Then txtPresent.Text = 0 Else txtPresent.Text = XStd.nFormat(!Days, 3)
        .Filter = "Type='HD'": If .RecordCount = 0 Then txtHD.Text = 0 Else txtHD.Text = !Days
        .Filter = "Type='QD'": If .RecordCount = 0 Then txtQD.Text = 0 Else txtQD.Text = !Days
        .Filter = "Type='A'": If .RecordCount = 0 Then txtAbsent.Text = 0 Else txtAbsent.Text = XStd.nFormat(!Days, 3)
        .Filter = "Type='WH'": If .RecordCount = 0 Then txtWH.Text = 0 Else txtWH.Text = !Days
        .Filter = "Type='H'": If .RecordCount = 0 Then txtH.Text = 0 Else txtH.Text = !Days
        .Filter = "Type='T'": If .RecordCount = 0 Then txtTravel.Text = 0 Else txtTravel.Text = !Days
        .Filter = "Type='L'": If .RecordCount = 0 Then txtLeave.Text = 0 Else txtLeave.Text = !Days
        .Filter = "Type='OD'": If .RecordCount = 0 Then txtOTDays.Text = 0 Else txtOTDays.Text = !Days
        .Filter = "Type='OH'": If .RecordCount = 0 Then txtOTHours.Text = 0 Else txtOTHours.Text = !Days
        .Filter = "Type='AD'": If .RecordCount = 0 Then txtAdjDays.Text = 0 Else txtAdjDays.Text = !Days
        
        L = 0
        ReDim OldLeaves(L)
        For L = 0 To UBound(OldLeaves)
            OldLeaves(L) = 0
        Next
        L = 0
        For i = 1 To flxL.Rows - 1
            L = L + 1
            ReDim Preserve OldLeaves(L)
            .Filter = "Type='" & flxL.TextMatrix(i, 0) & "'"
            If .RecordCount = 0 Then
                'txtLeave.Text = 0
                flxL.TextMatrix(i, 3) = 0
            Else
                flxL.TextMatrix(i, 3) = !Days
                'txtLeave.Text = txtLeave.Text + !Days
            End If
            OldLeaves(L) = Val(flxL.TextMatrix(i, 3))
        Next
        '
        If Dir(App.Path + "\NoSundays.Inf") <> "" Then
            txtAct.Text = Val(txtPresent.Text) + Val(txtLeave.Text) + Val(txtTravel.Text) + Val(txtH.Text) '+ (val(txtHD.Text) / 2) + (val(txtQD.Text) / 4)    '- (val(txtHD.Text) / 2)
        Else
            txtAct.Text = Val(txtPresent.Text) + Val(txtLeave.Text) + Val(txtWH.Text) + Val(txtTravel.Text) + Val(txtH.Text) '+ (val(txtHD.Text) / 2) + (val(txtQD.Text) / 4)    '- (val(txtHD.Text) / 2)
        End If
        '
        .Close
        Set Rs = Nothing
        '''jjjfrmUnBasic.txtBasic.Text = Val(txtBasic.Text)
        '''jjjfrmUnBasic.txtUnBasic.Text = Val(rsmonthly!UnBasic)
        '''jjjfrmUnBasic.txtTot.Text = txtTot.Text
        '''jjjfrmUnBasic.txtAbsent.Text = rsmonthly!UnAbsent
        '''jjjfrmUnBasic.txtPresent.Text = Val(txtTot.Text) - Val(rsmonthly!UnAbsent)
        '''jjjfrmUnBasic.txtPaid.Text = rsmonthly!UnPaid
    End With
    CalculateLoan
'    rsmonthly.Close
End Sub

'== Finding actual present days
'   First finging Week day holiday
Private Sub FindActPresentDays()
    Dim ctr As String
    Dim ms1 As String
    Dim ms2 As String
'    If mOp = "A" And mEmpType = 1 Then
    If mEmpType = 1 Then
        ctr = 0
        If rsEmp!WkHoli1 <> "(none)" Or rsEmp!WkHoli2 <> "(none)" Then
            For i = 1 To XStd.LastDayOfMonth(Month(mDate), Year(mDate))
                ms1 = Trim(UCase(XStd.CDay(i & "/" & Month(mDate) & "/" & Year(mDate))))
                ms2 = Trim(UCase(rsEmp!WkHoli1))
                If ms2 = ms1 Then
                    ctr = ctr + 1
                Else
                    ms2 = UCase(rsEmp!WkHoli2)
                    If ms2 = ms1 Then ctr = ctr + 1
                End If
            Next
        End If
        If lRefresh = True Then txtWH.Text = ctr
        lRefresh = False
        'txtH.Text = 0
        'txtLeave.Text = 0
        'txtTravel.Text = 0
        'txtAbsent.Text = 0
        
        ' The Commented line is used again to calculate the present days - Sam.
        'txtPresent.Text = (txtTot.Text) - ctr - val(txtAbsent.Text) - val(txtTravel.Text) - val(txtH.Text)
    End If
    'If Right(Xmain.gsHwSerial, 3) > 100 Then
'        txtPresent.Text = (txtTot.Text) - val(txtWH.Text) - val(txtLeave.Text) - val(txtAbsent.Text) - val(txtTravel.Text) - val(txtH.Text) - (val(txtHD.Text) / 2) - (val(txtQD.Text) / 4)
        txtAbsent.Text = XStd.nFormat((txtTot.Text) - Val(txtWH.Text) - Val(txtLeave.Text) - Val(txtPresent.Text) - Val(txtTravel.Text) - Val(txtH.Text) - (Val(txtHD.Text) / 2) - (Val(txtQD.Text) / 4), 3)
    'End If
    '
    If Dir(App.Path + "\NoSundays.Inf") <> "" Then
        txtAct.Text = Val(txtPresent.Text) + Val(txtLeave.Text) + Val(txtTravel.Text) + Val(txtH.Text) '+ (val(txtHD.Text) / 2) + (val(txtQD.Text) / 4)       ' - (val(txtHD.Text) / 2)
    Else
        txtAct.Text = Val(txtPresent.Text) + Val(txtLeave.Text) + Val(txtWH.Text) + Val(txtTravel.Text) + Val(txtH.Text) '+ (val(txtHD.Text) / 2) + (val(txtQD.Text) / 4)       ' - (val(txtHD.Text) / 2)
    End If
End Sub

'== Changing the Monthly entry
Private Sub cmdChange_Click()
    Dim ToDay As Date
    Dim StrMonth As String * 20
'    Frame1.Enabled = False
    With rsmonthly
        '== check for is next month slip is prepared or not
        '   If prepared then don't allow to change entry
        'If .State = adStateOpen Then .Close
        '.Open "Select * from Monthly where MonDate >" & XStd.MmDdYy(mDate) & " And empid = '" & Trim(mEmpID) & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
        '.Filter = "MonDate>" & XStd.MmDdYy(mDate) & " And empid = '" & Trim(mEmpID) & "'"
        If .RecordCount = 0 Then  ' next month slip is not prepared
            mOp = "E"
            lblMode.Caption = "Edit"
            EDControl True
            cmdTDSBankDetail.Caption = "TDS Bank Detail"
            cmdTDSBankDetail.Enabled = False
        Else
            If CheckNextMonth() = True Then
            'MsgBox "Next Month Slip Is Already Prepared..", vbCritical + vbOKOnly
                mOp = "V"
                lblMode.Caption = "View"
            Else
                mOp = "E"
                lblMode.Caption = "Edit"
                EDControl True
                cmdTDSBankDetail.Caption = "TDS Bank Detail"
                cmdTDSBankDetail.Enabled = False
            End If
'            If XStd.nMsgBox("Next Month Slip Is Already Prepared Still To Change ", vbYesNo + vbInformation) = vbNo Then
'                mOp = "V"
'                lblMode.Caption = "View"
'            Else
'                mOp = "E"
'                lblMode.Caption = "Edit"
'                EDControl True
'                cmdTDSBankDetail.Caption = "TDS Bank Detail"
'                cmdTDSBankDetail.Enabled = False
'            End If
        End If
'        .Close
'        .Filter = mFilterSql
    End With
End Sub

Private Sub cmdCancel_Click()
    Frame1.Enabled = True
'    If rsmonthly.State = 1 Then rsmonthly.Requery
    'If mOp = "A" Then
    'Else
        cmdRefresh_Click
    'End If
End Sub

'== Deleting/Updating details from
'   Delete
'   Monthly - single entry
'   MonthlyLeave - Multiple entry
'   Monthly_hourly - Multiple entry
'   LoanRecover  - Single if loan installment is given
'   TDSBank - Single
'   Update
'   Employee Leave - Multiple for Balance leaves
'   LoanDet - Single if loan installment is given

Private Function CheckNextMonth() As Boolean
    Dim rstmp As New ADODB.Recordset
    rstmp.CursorLocation = adUseClient
    CheckNextMonth = False
    With rstmp
        .Open "Select Mondate From Monthly where Mondate>'" & MMddYY(CDate(mDate)) & "' And EmpID='" & mEmpId & "' And SalType = '" & cSalType & "' And Branch='" & cBranch & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        If .RecordCount <> 0 Then
            XStd.nMsgBox "Next Month's Slip Is Already Prepared, So You Can't Delete It", vbCritical + vbOKOnly
            CheckNextMonth = True
            .Close
            Set rstmp = Nothing
            Exit Function
        End If
        .Close
        Set rstmp = Nothing
    End With
End Function

Private Sub cmdDelete_Click()
    Frame1.Enabled = True
    If CheckNextMonth() = True Then Exit Sub
'    Dim rstmp As New ADODB.Recordset
'    If Not Xmain.gsAccess Then rstmp.CursorLocation = adUseClient
'    With rstmp
'        .Open "Select Mondate From Monthly where Mondate>" & XStd.MmDdYy(mDate) & " And EmpID='" & mEmpID & "' And SalType = '" & cSalType & "' And Branch='" & cBranch & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
'        If .RecordCount <> 0 Then
'            XStd.nMsgBox "Next Month's Slip Is Already Prepared, So You Can't Delete It", vbCritical + vbOKOnly
'            .Close
'            Set rstmp = Nothing
'            Exit Sub
'        End If
'        .Close
'        Set rstmp = Nothing
'    End With
    '===== Loan Details =====================================================
    If XStd.nMsgBox("Are you sure to Delete ?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    On Error GoTo DeleteErr
    '
    Xmain.gsDbDbf.BeginTrans
    '
'''    If rsmonthly!LnRecCode <> "" And rsmonthly!Totln <> 0 Then
'''        msql = "Update Employee Set TotLoan=TotLoan+" & rsmonthly!Totln
'''        msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
'''        xmain.gsDbDbf.Execute msql
'''
'''        msql = "Update LoanDet L, LoanRecover LR set  TotLnBal=TotLnBal+LR.Amt "
'''        msql = msql & " where LR.EmpID='" & mEmpId & "'"
'''        msql = msql & " And LR.Code ='" & rsmonthly!LnRecCode & "'"
'''        msql = msql & " And L.LoanEntry =LR.LoanEntry"
'''        msql = msql & " And LR.Branch='" & cBranch & "'"
'''        msql = msql & " And L.Branch='" & cBranch & "'"
'''
'''        xmain.gsDbDbf.Execute msql
'''
'''        msql = "Delete from LoanRecover"
'''        msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
'''        msql = msql & " And Code='" & rsmonthly!LnRecCode & "'"
'''        xmain.gsDbDbf.Execute msql
'''
'''    End If
    '=======================================================================
    '
    SaveLoan True  ' SDS  milton
    '
'    With rsmonthly
 '       .Delete
 '       .Requery
'    End With
    Xmain.gsDbDbf.Execute "Delete From Monthly where " & mFilterSql
    Xmain.gsDbDbf.Execute "Delete From MonthlyLeave where " & mFilterSql
    Xmain.gsDbDbf.Execute "Delete From Monthly_Hourly where " & mFilterSql
    Xmain.gsDbDbf.Execute "Delete From TDSBank where " & mFilterSql
    '
    'If mEmpType = 1 Then
        For i = 1 To flxL.Rows - 1
            If Trim(flxL.TextMatrix(i, 0)) <> "" Then
                '''jjjimportant
                '''jjjmSQL = QueryUpdate("EmployeeLeave", "+", "EmpID='" & mEmpID & _
                '''jjj"' And Branch='" & cBranch & "' And Leave='" & flxL.TextMatrix(i, 0) & _
                '''jjj"' and SalType = '" & cSalType & "' and " & XStd.MMddYY(mDate) & " Between FromDate And ToDate ", Array("Balance"), flxL.TextMatrix(i, 3))
                '''jjjXmain.gsDbDbf.Execute "Update EmployeeLeave Set "
                '''jjjXmain.gsDbDbf.Execute mSQL
            End If
        Next
    'End If
    '
    Xmain.gsDbDbf.CommitTrans
    On Error GoTo 0
    Call cmdCancel_Click
    Exit Sub
DeleteErr:
'Resume
    Xmain.gsDbDbf.RollbackTrans
    XStd.nMsgBox "Error Occured, Can Not Delete...", vbCritical
    Call cmdCancel_Click
End Sub

Private Function checkInputData() As Boolean
    If gsNature And dbcBank.Text = "" Then
        XStd.nMsgBox "Please select Cash/Bank", vbCritical + vbOKOnly
        checkInputData = False
    ElseIf Val(txtAct.Text) > Val(txtTot.Text) Then
        XStd.nMsgBox "Please check Act.Present Days", vbCritical + vbOKOnly
        checkInputData = False
    Else
        checkInputData = True
    End If
End Function

'== Saving various details for one Monthly Entry
Private Sub cmdSave_Click()
    Dim n As Integer
    Dim YestDay As Date
    Dim StrMonth As String
    If Not checkInputData Then Exit Sub
    '''jjjOn Error GoTo mError
    'rsmonthly.Requery
    Xmain.gsDbDbf.BeginTrans
    Frame1.Enabled = True
    Screen.MousePointer = vbHourglass
    With rsmonthly
        If .State = adStateOpen Then .Close
        .Open "Select * from Monthly where Empid = '" & Trim(mEmpId) & "' and SalType = '" & cSalType & "' And Mondate='" & MMddYY(CDate(mDate)) & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic, adCmdText
        If .RecordCount = 0 Then
            mOp = "A"
            .AddNew
            XStd.ReplFields rsmonthly, Xmain.gsCurBranch
            SaveLoan   ' Saveing Loan detail ' sds milton
        Else
            mOp = "E"
            ' sds milton
            SaveLoan      '!LnRecCode, !Totln  ' Updationg Loan Detail Depending on LoanRecover code
        End If
        '
        !Totln = Val(txtLoan.Text)
        ' loaninterest is kept separate from the loan amt deducted -sam
        !LoanInterest = Val(txtLoanInterest.Text)
        '
        !EmpID = mEmpId
        !saldate = XStd.CtoD(txtDate.Text)
        !mondate = mDate
        !SalType = cSalType
        If cPayMode = 0 Then
            !Cheque = " "
            !ChequeDt = DateValue("00:00:00")
            !Accno = " "
            !BKCode = " "
            !BankCharges = 0
        Else
            !Cheque = txtCheque.Text
            !ChequeDt = XStd.CtoD(txtChequeDt.Text)
            !Accno = txtAccNo.Text
            !BKCode = dbcBank.BoundText
            !BankCharges = Val(txtBankCharges.Text)
        End If
        '
        '''jjj!UnBasic = Val(frmUnBasic.txtUnBasic.Text)
        '''jjj!UnAbsent = Val(frmUnBasic.txtAbsent.Text)
        '''jjj!UnPaid = Val(frmUnBasic.txtPaid.Text)
        
        !PayMode = cPayMode
        
        !PFAmtEmp = Val(txtPf.Text)
        !PFamtcomp = Val(txtPFAmtComp.Text)
        
        !FpfAmtEmp = Val(txtFPF.Text)
        !FPFamtcomp = Val(txtFPFAmtComp.Text)
        
        !ESICEmp = Val(txtEsic.Text)
        !ESICcomp = Val(txtEsicComp.Text)
        
        !LWFEmp = Val(txtLWF.Text)
        !LWFcomp = Val(txtLWFComp.Text)
        '
        !Basic = Val(txtBasic.Text)
        !TotalAllow = txtTotAll.Text
        !Totalded = txtTotDed.Text
        !NetSalary = txtNet.Text
        !BalCf = txtCF.Text
        !BalBf = txtBF.Text
        !Emptype = mEmpType
        !PresentDay = txtPresent.Text
        !CalculateBasic = Val(txtcharges(0).Tag)
        '
        .Fields("ALL" & (1)) = Val(txtcharges(0).Text)
        .Fields("ALLAMT" & (1)) = arAllow(0)
        For n = 1 To UBound(arAllow) '- 1
            .Fields("ALL" & (n + 1)) = Val(txtcharges(n).Text)
            .Fields("ALLAMT" & (n + 1)) = arAllow(n)
        Next
        '
        .Fields("DED" & (1)) = Val(txtDeduction(0).Text)
        For n = 1 To UBound(arDeduct)
            .Fields("DED" & (n + 1)) = Val(txtDeduction(n).Text)
            .Fields("DEDAMT" & (n + 1)) = arDeduct(n)
        Next
        '
        If mOp = "A" Then
           !Category = mCateno
           If rsEmp.RecordCount > 0 Then rsEmp.MoveFirst
           rsEmp.Find "EmpID='" + mEmpId + "'"
           If rsEmp.EOF = False Then
               !Post = rsEmp!Postno
               !Dept = rsEmp!DeptNo
               !Grade = rsEmp!Gradeno
            End If
        End If
        !Branch = cBranch
        !TravelRate = Val(txtTRate.Text)
        '
        '===== Tax Details In Monthly
        !TDSAmt = Val(txtTDSAmt.Text)
        !TDS = Val(txtTDS.Text)
        '
        !Proftax = Val(txtProfTax.Text)
        '
        !AssYear = IIf(Month(mDate) = 1 Or Month(mDate) = 2 Or Month(mDate) = 3, Year(mDate), Year(mDate) + 1)
        '
        '== TDS Bank details are saved in TDSBank
        If mOp = "E" Then
        On Error Resume Next
            msql = "Delete From TDSBank where Mondate=" & XStd.MMddYY(mDate)
            msql = msql & " And Empid='" & mEmpId & "' And Branch='" & cBranch & "'"
            msql = msql & " And SalType='" & cSalType & "'"
            Xmain.gsDbDbf.Execute msql
        End If
        If Not Xmain.gsAccess Then
            msql = "Insert Into TDSBank (MonDate,Bank,Dt,Amt,EmpID,Branch,SalType)  values ("
            msql = msql & "'" + MMddYY(CDate(mDate)) + "','" & txtTDSBank.Text & "',"
            msql = msql & "'" + MMddYY(CDate(txtTDSDt.Text)) & "'," & Val(txtTDS.Text)
            msql = msql & ",'" & mEmpId & "','" & cBranch & "','" & cSalType & "')"
        Else
            msql = "Insert Into TDSBank (MonDate,Bank,Dt,Amt,EmpID,Branch,SalType)  values ("
            msql = msql & XStd.MMddYY(mDate) & ",'" & txtTDSBank.Text & "','"
            msql = msql & XStd.CtoD(txtTDSDt.Text) & "'," & Val(txtTDS.Text)
            msql = msql & ",'" & mEmpId & "','" & cBranch & "','" & cSalType & "')"
        End If
        Xmain.gsDbDbf.Execute msql
        '============================================================================
        .Update
        .Filter = ""
    End With
    '== If EmpType= Monthly Then Update Leave Status in Employee Leave for Balance Leave
    '   For other type it is already updated from daily attendance
    With flxL
    If mOp = "E" Then
        msql = "Delete From MonthlyLeave where EmpID='" & mEmpId & "'"
        msql = msql & " And Mondate =" & XStd.MMddYY(mDate) & " And SalType = '" & cSalType & "'"
        Xmain.gsDbDbf.Execute msql
    
'''        If mEmpType = 1 Then
'''           If rsLeave.RecordCount > 0 Then
'''              rsLeave.MoveFirst
'''              Do While Not rsLeave.EOF
'''                 msql = "Update EmployeeLeave E , MonthlyLeave M Set Balance="
'''                 msql = msql & " Balance+" & val(.TextMatrix(i, 3)) & " "   '        "+ Days "
'''                 msql = msql & "Where E.EmpID='" & mEmpid & "' And M.EmpID=E.EmpID"
'''                 msql = msql & " And E.Leave='" & .TextMatrix(i, 0) & "' "
'''                 msql = msql & " and " & xStd.MmDdYy(mDate) & " Between E.FromDate And E.ToDate "
'''                 msql = msql & " And M.Type=E.Leave And M.Mondate=#" & mDate & "#"
'''                 xmain.gsDbDbf.Execute msql
'''                 If Not rsLeave.EOF Then rsLeave.MoveNext
'''              Loop
'''           End If
'''        End If
    
    End If
        
    For i = 1 To .Rows - 1
        If Trim(.TextMatrix(i, 0)) <> "" Then
            msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch, SalType,Authorise,Authids,Touchvalue,HWSerial,HwSerial2) values"
            msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','" & .TextMatrix(i, 0)
            msql = msql & "'," & Val(.TextMatrix(i, 3)) & ",'" & cBranch & "','" & cSalType & "','A00','" + Xmain.gsUserId + "'," & Xmain.gsLoginValue & ",'" + Xmain.gsBranchLocation + "','" + Xmain.gsBranchLocation + "' )"
            Xmain.gsDbDbf.Execute msql
            '
               If mOp = "E" Then
'                  mSql = "Update EmployeeLeave E , MonthlyLeave M Set Balance="
'                  mSql = mSql & " Balance+" & val(OldLeaves(i)) & " "   '        "+ Days "
'                  mSql = mSql & "Where E.EmpID='" & mEmpID & "' And M.EmpID=E.EmpID"
'                  mSql = mSql & " And E.Leave='" & .TextMatrix(i, 0) & "' "
'                  mSql = mSql & " and " & XStd.MmDdYy(mDate) & " Between E.FromDate And E.ToDate "
'                  mSql = mSql & " And M.Type=E.Leave And M.Mondate=" & XStd.MmDdYy(mDate) & ""
'                  mSql = mSql & " And M.SalType = E.SalType And M.SalType = '" & cSalType & "'"
                  msql = "Update EmployeeLeave Set Balance="
                  msql = msql & " Balance+" & Val(OldLeaves(i)) & " "   '        "+ Days "
                  msql = msql & "Where EmpID='" & mEmpId & "' "
                  msql = msql & " And Leave='" & .TextMatrix(i, 0) & "' "
                  'mSQL = mSQL & " And " & XStd.MMddYY(mDate) & " Between FromDate And ToDate "
                  Xmain.gsDbDbf.Execute msql
               End If
'                mSql = "Update EmployeeLeave E , MonthlyLeave M Set Balance="
'                mSql = mSql & " Balance-" & val(.TextMatrix(i, 3)) & " "   '        "+ Days "
'                mSql = mSql & "Where E.EmpID='" & mEmpID & "' And M.EmpID=E.EmpID"
'                mSql = mSql & " And E.Leave='" & .TextMatrix(i, 0) & "' "
'                mSql = mSql & " and " & XStd.MmDdYy(mDate) & " Between E.FromDate And E.ToDate "
'                mSql = mSql & " And M.Type=E.Leave And M.Mondate=" & XStd.MmDdYy(mDate) & ""
'                mSql = mSql & " And M.SalType = E.SalType And M.SalType = '" & cSalType & "'"
                msql = "Update EmployeeLeave Set Balance="
                msql = msql & " Balance-" & Val(.TextMatrix(i, 3)) & " "   '        "+ Days "
                msql = msql & "Where EmpID='" & mEmpId & "'"
                msql = msql & " And Leave='" & .TextMatrix(i, 0) & "' "
                'mSQL = mSQL & " And '" & MMddYY(CDate(mDate)) & "' Between FromDate And ToDate "
                Xmain.gsDbDbf.Execute msql
            'End If
        End If
    Next
    
    Xmain.gsDbDbf.Execute "Update EmployeeLeave Set Balance=0 where Balance<0 and SalType = '" & cSalType & "' And '" & MMddYY(CDate(mDate)) & "' Between FromDate And ToDate"
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','P'"
    msql = msql & "," & txtPresent.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    '== Entering details about Present,absent,holiday,Leaves in MonthlyLeave
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','A'"
    msql = msql & "," & txtAbsent.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','HD'"
    msql = msql & "," & txtHD.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','QD'"
    msql = msql & "," & txtQD.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','H'"
    msql = msql & "," & txtH.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','WH'"
    msql = msql & "," & txtWH.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','L'"
    msql = msql & "," & txtLeave.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','T'"
    msql = msql & "," & txtTravel.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','WD'"
    msql = msql & "," & txtTot.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','AP'"
    msql = msql & "," & txtAct.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','OD'"
    msql = msql & "," & txtOTDays.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','OH'"
    msql = msql & "," & txtOTHours.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    
    msql = "Insert Into MonthlyLeave(Mondate,EmpID,Type,Days,Branch,SalType) values"
    msql = msql & "('" & MMddYY(CDate(mDate)) & "','" & mEmpId & "','AD'"
    msql = msql & "," & txtAdjDays.Text & ",'" & cBranch & "','" & cSalType & "' )"
    Xmain.gsDbDbf.Execute msql
    '
    '============================================================================
    '
    '== if hourly then hours worked are stored in Mnthly_hourly
    If mEmpType = 2 Or mEmpType = 3 Then
        With flxT
            '''jjjmSQL = QueryInsert("Monthly_Hourly", Array("Regular", "OT1", "OT2", _
            "Late", "Under", "RegularRt", "OT1Rt", "OT2Rt", "LateRt", "UnderRt", _
            "Mondate", "EmpID", "Branch", "SalType"), Val(.TextMatrix(1, 1)), Val(.TextMatrix(1, 2)), _
            Val(.TextMatrix(1, 3)), Val(.TextMatrix(1, 4)), Val(.TextMatrix(1, 5)), _
            Val(.TextMatrix(2, 1)), Val(.TextMatrix(2, 2)), Val(.TextMatrix(2, 3)), _
            Val(.TextMatrix(2, 4)), Val(.TextMatrix(2, 5)), XStd.MMddYY(mDate), mEmpID, cBranch, cSalType)
            msql = "Insert Into Monthly_Hourly Regular,OT1,OT2,Late,Under,RegularRt,OT1Rt,OT2Rt,LateRt,UnderRt,Mondate,EmpID,Branch,SalType" _
                & " Values (" + CStr(Val(.TextMatrix(1, 1))) + "," + CStr(Val(.TextMatrix(1, 2))) + "," _
                & CStr(Val(.TextMatrix(1, 3))) + "," + CStr(Val(.TextMatrix(1, 4))) + "," + CStr(Val(.TextMatrix(1, 5))) + "," _
                & CStr(Val(.TextMatrix(2, 1))) + "," + CStr(Val(.TextMatrix(2, 2))) + "," + CStr(Val(.TextMatrix(2, 3))) + "," _
                & CStr(Val(.TextMatrix(2, 4))) + "," + CStr(Val(.TextMatrix(2, 5))) + ",'" + XStd.MMddYY(mDate) + "'," _
                & "'" + mEmpId + "','" + cBranch + "','" + cSalType + "')"

            
        End With

        Xmain.gsDbDbf.Execute msql
    End If
    '============================================================================
    '
    End With
    EDControl False
    Screen.MousePointer = vbNormal
    Xmain.gsDbDbf.CommitTrans
    
    ExecutePostSave  'Add By Jignesh 12-06-2009
    '
'    If mOp = "A" And DatEmp.Recordset.RecordCount > 0 Then
'       DatEmp.Recordset.MoveFirst
'       DatEmp.Recordset.Find "EmpID = '" & mEmpID & "'"
'       If DatEmp.Recordset.EOF = False Then
'          DatEmp.Recordset.MoveNext
'          If DatEmp.Recordset.EOF = False Then
'             dbcEmp.BoundText = DatEmp.Recordset!Empid
'             dbcID.BoundText = dbcEmp.BoundText
'          End If
'       End If
'    End If
'    rsmonthly.Close
    cmdRefresh_Click
    Exit Sub
mError:
Resume
    Screen.MousePointer = vbNormal
    XStd.nMsgBox "Error! " + Err.Description, vbInformation + vbOKOnly
    Xmain.gsDbDbf.RollbackTrans
'    rsmonthly.Requery
    rsEmp.Requery
End Sub

'== Saving Loan Details Installments
Private Sub SaveLoan(Optional OnlyDelete As Boolean)
    Dim rsRec As New ADODB.Recordset
    Dim mCode As String
    Dim X As Long
    If Not Xmain.gsAccess Then rsRec.CursorLocation = adUseClient
    With rsRec
        If mOp <> "A" Then
            msql = "Select * from MonthlyLoan "
            .Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            If .RecordCount <> 0 Then
                .Filter = rsmonthly.Filter
                If .RecordCount > 0 Then
                    .MoveFirst
                    Do While Not .EOF
            
                     msql = "Delete  from LoanRecover where Branch='" & cBranch & "'"
                     msql = msql & " And EmpID='" & mEmpId & "'"
                     msql = msql & " And Code='" & !LnRecCode & "'"
                     msql = msql & " And LnCode='" & !Lncode & "'"
                     msql = msql & " And LoanEntry='" & !LoanEntry & "'"
                     Xmain.gsDbDbf.Execute msql
                     
                     msql = "Update Employee Set TotLoan=TotLoan+" & !LoanAmt
                     msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
                     Xmain.gsDbDbf.Execute msql
        
                     msql = "Update LoanDet Set TotLnBal=TotLnBal+" & !LoanAmt
                     msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
                     msql = msql & " And LnCode='" & !Lncode & "'"
                     msql = msql & " And LoanEntry='" & !LoanEntry & "'"
                     Xmain.gsDbDbf.Execute msql
                     
                     If Not .EOF Then .MoveNext
                  Loop
               End If
               .Filter = ""
            End If
            .Close
            
            msql = "Delete  from MonthlyLoan Where Branch = '" & cBranch & "' And " & mFilterSql
            'rsmonthly.Filter
            Xmain.gsDbDbf.Execute msql
            
            If OnlyDelete = True Then
               Set rsRec = Nothing
               Exit Sub
            End If
        
        End If
        
        If txtLoan.Text <> 0 Then
           For X = 1 To flxLoan.Rows - 1
              flxLoan.Row = X
              flxLoan.Col = 0
              If flxLoan.TextMatrix(X, 1) <> "" And flxLoan.CellPicture <> 0 Then
                
                  .Open "Select Max(Code) as mCode From LoanRecover", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
                  If IsNull(!mCode) Then
                      mCode = "000001"
                  Else
                      mCode = XStd.IncrOne(!mCode, 6)
                  End If
                  .Close
                  'Xmain.gsDbDbf.Execute QueryInsert("LoanRecover", Array("code", "LoanEntry", "Lncode", "Amt", _
                  '          "EmpID", "Monthly", "bank", "Paydate", "Branch"), _
                  '          mCode, flxLoan.TextMatrix(X, 2), flxLoan.TextMatrix(X, 1), _
                  '          Val(flxLoan.TextMatrix(X, 4)), mEmpID, 1, "#" & dbcBank.BoundText, XStd.MMddYY(txtDate.Text), cBranch)
                  Xmain.gsDbDbf.Execute "Insert Into LoanRecover (code,LoanEntry,Lncode,Amt,EmpID,Monthly,bank,Paydate,Branch)" _
                      & " Values ('" + mCode + "','" + flxLoan.TextMatrix(X, 2) + "','" + flxLoan.TextMatrix(X, 1) + "'" _
                      & CStr(Val(flxLoan.TextMatrix(X, 4))) + "','" + mEmpId + "',1,'#'" & dbcBank.BoundText + "','" + XStd.MMddYY(txtDate.Text) + "','" + cBranch + "')"
                  
                  msql = "Update Employee Set TotLoan=TotLoan-" & Val(flxLoan.TextMatrix(X, 4))
                  msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
                  Xmain.gsDbDbf.Execute msql
                
                  msql = "Update LoanDet Set TotLnBal=TotLnBal-" & Val(flxLoan.TextMatrix(X, 4))
                  msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
                  msql = msql & " And LoanEntry='" & flxLoan.TextMatrix(X, 2) & "'"
                  Xmain.gsDbDbf.Execute msql
                  
                  rsMonthlyLoan.AddNew
                  rsMonthlyLoan!Branch = cBranch
                  rsMonthlyLoan!EmpID = mEmpId
                  rsMonthlyLoan!mondate = mDate
                  rsMonthlyLoan!SalType = cSalType
                  rsMonthlyLoan!LnRecCode = mCode
                  rsMonthlyLoan!Lncode = flxLoan.TextMatrix(X, 1)
                  rsMonthlyLoan!LoanEntry = flxLoan.TextMatrix(X, 2)
                  rsMonthlyLoan!LoanAmt = Val(flxLoan.TextMatrix(X, 4))
                  rsMonthlyLoan!LoanInt = Val(flxLoan.TextMatrix(X, 5))
                  rsMonthlyLoan.Update
              End If
           Next
           rsMonthlyLoan.UpdateBatch
        End If
    End With
Set rsRec = Nothing
End Sub

Private Sub Save_Loan(Optional mLoanCode = "", Optional mLoanAmt As Currency)
    Dim rsRec As New ADODB.Recordset
    Dim mCode As String
    If Not Xmain.gsAccess Then rsRec.CursorLocation = adUseClient
    With rsRec
        '== Loan installement is saved only if it's value is more then ZERO
        '== Loan Recover code is saved in Monthly table for editing purpose
        If mOp = "A" And txtLoan.Text <> 0 Then
            .Open "Select Max(Code) as mCode From LoanRecover", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
            If IsNull(!mCode) Then
                mCode = "000001"
            Else
                mCode = XStd.IncrOne(!mCode, 6)
            End If
            .Close
            Set rsRec = Nothing
            
            '''jjjXmain.gsDbDbf.Execute QueryInsert("LoanRecover", Array("code", "LoanEntry", "Lncode", "Amt", _
            '''jjj            "EmpID", "Monthly", "bank", "Paydate", "Branch"), _
            '''jjj            mCode, Mid(txtLoan.Tag, 7), Mid(txtLoan.Tag, 1, 6), _
            '''jjj            txtLoan.Text, mEmpID, True, "#" & dbcBank.BoundText, XStd.MMddYY(txtDate.Text), cBranch)
            Xmain.gsDbDbf.Execute " Insert Into LoanRecover (code,LoanEntry,Lncode,Amt,EmpID,Monthly,bank,Paydate.Branch)" _
                & " Values ('" + mCode + "','" + Mid(txtLoan.Tag, 7) + "','" + Mid(txtLoan.Tag, 1, 6) + "'," _
                & "'" + txtLoan.Text + "','" + mEmpId + "',1,'#" + dbcBank.BoundText + "','" + XStd.MMddYY(txtDate.Text) + "','" + cBranch + "')"
            
            rsmonthly!LnRecCode = mCode
            
            msql = "Update Employee Set TotLoan=TotLoan-" & txtLoan.Text
            msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
            Xmain.gsDbDbf.Execute msql
            
            msql = "Update LoanDet Set TotLnBal=TotLnBal-" & txtLoan.Text
            msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
            msql = msql & " And LoanEntry='" & Mid(txtLoan.Tag, 7) & "'"
            Xmain.gsDbDbf.Execute msql
        Else
            msql = "Select * from LoanRecover where Branch='" & cBranch & "'"
            msql = msql & " And EmpID='" & mEmpId & "'"
            msql = msql & " And Code='" & mLoanCode & "'"
            
            .Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            
            If .RecordCount <> 0 Then
                If mLoanAmt > 0 Then
                   msql = "Update Employee Set TotLoan=TotLoan+" & mLoanAmt & " + " & !Amt
                   msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
                   Xmain.gsDbDbf.Execute msql
                    
                   msql = "Update LoanDet Set TotLnBal=TotLnBal+" & mLoanAmt & " + " & !Amt
                   msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
                   msql = msql & " And LoanEntry='" & Mid(txtLoan.Tag, 7) & "'"
                   Xmain.gsDbDbf.Execute msql
                End If
                
                msql = "Update Employee Set TotLoan=TotLoan-" & txtLoan.Text & " + " & !Amt
                msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
                Xmain.gsDbDbf.Execute msql
                
                msql = "Update LoanDet Set TotLnBal=TotLnBal-" & txtLoan.Text & " + " & !Amt
                msql = msql & " where Branch='" & cBranch & "' And EmpID='" & mEmpId & "'"
                msql = msql & " And LoanEntry='" & Mid(txtLoan.Tag, 7) & "'"
                Xmain.gsDbDbf.Execute msql
                
                If txtLoan.Text = 0 Then
                    .Delete
                Else
                    !Amt = txtLoan.Text
                    !Paydate = txtDate.Text
                    !Bank = "#" & dbcBank.BoundText
                    .Update
                End If
            End If
            .Close
            Set rsRec = Nothing
        End If
    End With
End Sub

'== Calculating Loan Installment
Private Sub CalculateLoan()
    Dim pLoanAmt As Currency
    Dim X As Long
    Dim lFlg As Boolean
    txtLoan.Text = 0
'    Exit Sub
    If chkLoan.Value = 1 Then
        txtLoan.Text = IIf(mOp = "A", 0, Val(chkLoan.Tag))
        Exit Sub
    End If
    Dim Rs As New ADODB.Recordset
    If Not Xmain.gsAccess Then Rs.CursorLocation = adUseClient
    If mOp = "A" Then
        txtLoan.Text = 0
        txtLoanInterest.Text = 0
        txtLoanBalance.Text = 0
        flxLoan.FixedRows = 0
        flxLoan.Rows = 1
        flxLoan.Rows = 2
        '
        With Rs
            msql = "Select * from LoanDet where FirstInstalDt<='" & MMddYY(CDate(mDate)) & "'"
            msql = msql & " And Empid='" & mEmpId & "' And Branch='" & cBranch & "'"
            msql = msql & " And TotLnBal>0"
            If Not Xmain.gsAccess Then Rs.CursorLocation = adUseClient
            .Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            If .RecordCount <> 0 Then
                .MoveFirst
                Do While Not .EOF
                    flxLoan.Col = 0
                    flxLoan.Row = flxLoan.Rows - 1
                    Set flxLoan.CellPicture = cmdSave.Picture
            
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 1) = !Lncode
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 2) = !LoanEntry
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 3) = 0
                    
                    pLoanAmt = IIf(!TotLnBal < (!instalmentAmt + ((!TotLnBal * !Rate) / 100)), !TotLnBal, !instalmentAmt + ((!TotLnBal * !Rate) / 100))
                    
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 4) = IIf(pLoanAmt < !instalmentAmt, pLoanAmt, !instalmentAmt)
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 5) = IIf(pLoanAmt < flxLoan.TextMatrix(flxLoan.Rows - 1, 4), 0, ((!TotLnBal * !Rate) / 100))   ' pLoanAmt - txtLoan.Text)
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 6) = !TotLnBal
                    
                    txtLoan.Text = Val(txtLoan.Text) + Val(flxLoan.TextMatrix(flxLoan.Rows - 1, 4))
                    txtLoanInterest.Text = Val(txtLoanInterest.Text) + Val(flxLoan.TextMatrix(flxLoan.Rows - 1, 5))
                    txtLoanBalance.Text = Val(txtLoanBalance.Text) + Val(flxLoan.TextMatrix(flxLoan.Rows - 1, 6))
                    
                    flxLoan.Rows = flxLoan.Rows + 1
                    
                    If Not .EOF Then .MoveNext
                Loop
                flxLoan.Rows = flxLoan.Rows - 1
                'txtLoan.Text = val(txtLoan.Text) + IIf(pLoanAmt < !instalmentAmt, pLoanAmt, !instalmentAmt)
                'txtLoanInterest.Text = val(txtLoanInterest.Text) + IIf(pLoanAmt < txtLoan.Text, 0, ((!TotLnBal * !Rate) / 100))   ' pLoanAmt - txtLoan.Text)
                chkLoan.Enabled = True
            Else
                txtLoan.Text = 0
                txtLoan.Tag = ""
                txtLoan.Enabled = False
                txtLoanInterest.Enabled = False
                txtLoanBalance.Enabled = False
                chkLoan.Enabled = False
                chkLoan.Value = 0
            End If
            .Close
            Set Rs = Nothing
        End With
    Else
        txtLoan.Text = 0
        txtLoanInterest.Text = 0
        txtLoanBalance.Text = 0
        flxLoan.FixedRows = 0
        flxLoan.Rows = 1
'        flxLoan.Rows = 2
        
        With Rs
            msql = "Select * from MonthlyLoan Where " + mFilterSql
            .CursorLocation = adUseClient
            .Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            
            If .RecordCount <> 0 Then
               .Filter = rsmonthly.Filter
               If .RecordCount <> 0 Then
                  .MoveFirst
                  Do While Not .EOF
                    
                    flxLoan.Col = 0
                    flxLoan.Row = flxLoan.Rows - 1
                    Set flxLoan.CellPicture = cmdSave.Picture
            
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 1) = !Lncode
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 2) = !LoanEntry
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 3) = !LnRecCode
                    
                    
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 4) = !LoanAmt
                    flxLoan.TextMatrix(flxLoan.Rows - 1, 5) = !LoanInt
                    
                    txtLoan.Text = Val(txtLoan.Text) + Val(flxLoan.TextMatrix(flxLoan.Rows - 1, 4))
                    txtLoanInterest.Text = Val(txtLoanInterest.Text) + Val(flxLoan.TextMatrix(flxLoan.Rows - 1, 5))
                    'txtLoanBalance.Text = val(txtLoanBalance.Text) + val(flxLoan.TextMatrix(flxLoan.Rows - 1, 6))
 '                   flxLoan.Rows = flxLoan.Rows + 1
                    If Not .EOF Then .MoveNext
                  Loop
'                  flxLoan.Rows = flxLoan.Rows - 1
               End If
                'txtLoan.Text = val(txtLoan.Text) + IIf(pLoanAmt < !instalmentAmt, pLoanAmt, !instalmentAmt)
                'txtLoanInterest.Text = val(txtLoanInterest.Text) + IIf(pLoanAmt < txtLoan.Text, 0, ((!TotLnBal * !Rate) / 100))   ' pLoanAmt - txtLoan.Text)
                chkLoan.Tag = txtLoan.Text
                chkLoan.Enabled = True
            End If
            .Filter = ""
            .Close
            Set Rs = Nothing
        End With
        
        With Rs
            msql = "Select * from LoanDet where FirstInstalDt<='" & MMddYY(CDate(mDate)) & "'"
            msql = msql & " And Empid='" & mEmpId & "' And Branch='" & cBranch & "'"
            msql = msql & " And TotLnBal>0"
            .CursorLocation = adUseClient
            .Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            If .RecordCount > 0 Then
                .MoveFirst
                Do While Not .EOF
                    lFlg = False
                    For X = 1 To flxLoan.Rows - 1
                       If flxLoan.TextMatrix(X, 1) = !Lncode And flxLoan.TextMatrix(X, 2) = !LoanEntry Then
                          lFlg = True
                          Exit For
                       End If
                    Next
                    If lFlg = False Then
                        flxLoan.Rows = flxLoan.Rows + 1
                        flxLoan.TextMatrix(flxLoan.Rows - 1, 1) = !Lncode
                        flxLoan.TextMatrix(flxLoan.Rows - 1, 2) = !LoanEntry
                        pLoanAmt = IIf(!TotLnBal < (!instalmentAmt + ((!TotLnBal * !Rate) / 100)), !TotLnBal, !instalmentAmt + ((!TotLnBal * !Rate) / 100))
                        flxLoan.TextMatrix(flxLoan.Rows - 1, 4) = IIf(pLoanAmt < !instalmentAmt, pLoanAmt, !instalmentAmt)
                        flxLoan.TextMatrix(flxLoan.Rows - 1, 5) = IIf(pLoanAmt < flxLoan.TextMatrix(flxLoan.Rows - 1, 4), 0, ((!TotLnBal * !Rate) / 100))
                        flxLoan.TextMatrix(flxLoan.Rows - 1, 6) = !TotLnBal
                        txtLoanBalance.Text = Val(txtLoanBalance.Text) + Val(flxLoan.TextMatrix(flxLoan.Rows - 1, 6))
                   Else
                        flxLoan.TextMatrix(X, 6) = !TotLnBal + flxLoan.TextMatrix(X, 4)
                        txtLoanBalance.Text = Val(txtLoanBalance.Text) + Val(flxLoan.TextMatrix(X, 6))
                   End If
                   lFlg = False
                    If Not .EOF Then .MoveNext
                Loop
            End If
            .Close
            Set Rs = Nothing
        End With
    End If
    If flxLoan.Rows < 2 Then flxLoan.Rows = 2
    flxLoan.FixedRows = 1
End Sub

Private Sub Calculate_Loan()
    Dim pLoanAmt As Currency
    If chkLoan.Value = 1 Then
        txtLoan.Text = IIf(mOp = "A", 0, chkLoan.Tag)
        Exit Sub
    End If
    Dim Rs As New ADODB.Recordset
    If Not Xmain.gsAccess Then Rs.CursorLocation = adUseClient
    If mOp = "A" Then
        With Rs
            msql = "Select * from LoanDet where FirstInstalDt<=" & XStd.MMddYY(mDate)
            msql = msql & " And Empid='" & mEmpId & "' And Branch='" & cBranch & "'"
            msql = msql & " And TotLnBal>0"
            .CursorLocation = adUseClient
            .Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            
            If .RecordCount <> 0 Then
                'txtLoan.Text = IIf(!TotLnBal < !instalmentAmt, !TotLnBal, !instalmentAmt)
                'txtLoan.Text = IIf(!TotLnBal < (!instalmentAmt + (((!TotLnBal - (!interestamt * !Instalments)) * !Rate) / 100)), !TotLnBal, !instalmentAmt + (((!TotLnBal - (!interestamt * !Instalments)) * !Rate) / 100))
                ' Interest amount to be calculated separately -Sam
''                txtLoan.Text = IIf(!TotLnBal < (!instalmentAmt + ((!TotLnBal * !Rate) / 100)), !TotLnBal, !instalmentAmt + ((!TotLnBal * !Rate) / 100))
                pLoanAmt = IIf(!TotLnBal < (!instalmentAmt + ((!TotLnBal * !Rate) / 100)), !TotLnBal, !instalmentAmt + ((!TotLnBal * !Rate) / 100))
                txtLoan.Text = IIf(pLoanAmt < !instalmentAmt, pLoanAmt, !instalmentAmt)
                txtLoanInterest.Text = IIf(pLoanAmt < txtLoan.Text, 0, ((!TotLnBal * !Rate) / 100)) ' pLoanAmt - txtLoan.Text)
                txtLoan.Tag = !Lncode & !LoanEntry
                'txtLoan.Enabled = True
                'txtLoanInterest.Enabled = True
                chkLoan.Enabled = True
            Else
                txtLoan.Text = 0
                txtLoan.Tag = ""
                txtLoan.Enabled = False
                txtLoanInterest.Enabled = False
                chkLoan.Enabled = False
                chkLoan.Value = 0
            End If
            .Close
            Set Rs = Nothing
        End With
    End If
End Sub

'== Enabling desabling the controls After add,edit,save, cancel modes
Private Sub EDControl(mFlag As Boolean)
    SSPanelBasic.Enabled = mFlag
    SSPanelAllDed.Enabled = mFlag
    txtLeave.Enabled = False
    PnlTime.Enabled = mFlag
    PnlBank.Enabled = mFlag
    pnlLeave.Enabled = mFlag
    pnlLoan.Enabled = mFlag
    pnlDays.Enabled = mFlag
    
    For i = 0 To txtcharges.Count - 1
    txtAllResult(i).Enabled = True
'        txtcharges(i).Enabled = mFlag
'        txtAllResult(i).Enabled = mFlag
        If lblCharges(i).Enabled = False Then
'            txtcharges(i).Enabled = False
'            txtAllResult(i).Enabled = False
        End If
    Next
    For i = 0 To txtDeduction.Count - 1
'        txtDeduction(i).Enabled = mFlag
'        txtDedResult(i).Enabled = mFlag
        If lblDeduction(i).Enabled = False Then
'            txtDeduction(i).Enabled = False
'            txtDedResult(i).Enabled = False
        End If
    Next
'    txtBasic.Enabled = mFlag
    
    cmdSave.Enabled = mFlag
    cmdCancel.Enabled = mFlag
    'cmdAdd.Enabled = Not mFlag
    cmdDelete.Enabled = Not mFlag
    cmdChange.Enabled = Not mFlag
    txtTot.Enabled = False
    'txtLoan.Enabled = mFlag
    'txtLoanInterest.Enabled = mFlag
    'txtPresent.Enabled = False
End Sub

'== To enable/disable various grids panels or locking rows, cols of grid
'   Depending on Employee type

'   EmpType       PresentDayPanel(Show) |  Leavegrid(Show)   |  Hours Grid/Panel
'   0 Daily=>     Not Edit              |  ColLock/No Edit   |  Not Shown
'   1 Monthly=>   Editable              |  Col4 editable     |  Not Shown
'   2 Hourly=>    edit                  |  ColLock/No edit   |  Show-Edit For Rate
'   3 DailyHourly=>No edit              |  Col4 Editabled    |  Show-Full Edit
    
Private Sub EnableOnEmpType()
    txtcharges(0).Enabled = False
    txtBasic.Enabled = False
    txtAllResult(0).Enabled = False
    txtDeduction(0).Enabled = False
    txtDedResult(0).Enabled = False
    If mEmpType = 0 Then
        pnlDays.Visible = True
        PnlTime.Visible = False
'        txtPresent.Enabled = False
'        txtHD.Enabled = False
'        txtQD.Enabled = False
'        txtAbsent.Enabled = False
'        txtLeave.Enabled = False
'        txtWH.Enabled = False
'        txtH.Enabled = False
'        txtTravel.Enabled = False
        txtPresent.Enabled = True
        txtHD.Enabled = True
        txtQD.Enabled = True
        txtAbsent.Enabled = True
        txtLeave.Enabled = True
        txtWH.Enabled = True
        txtH.Enabled = True
        txtTravel.Enabled = True
        
        flxL.LockedColumns = "0,1,2"
        flxL.Connect
    ElseIf mEmpType = 1 Then
        pnlDays.Visible = True
        PnlTime.Visible = False
        
        txtPresent.Enabled = True
        txtHD.Enabled = True
        txtQD.Enabled = True
        txtAbsent.Enabled = True
        txtLeave.Enabled = True
        txtWH.Enabled = True
        txtH.Enabled = True
        txtTravel.Enabled = True
        
        flxL.LockedColumns = "0,1,2"
        flxL.Connect
        If mOp = "A" Then
           txtcharges(0).Text = txtBasic.Text
           txtcharges(0).Tag = txtBasic.Text
        End If
    ElseIf mEmpType = 2 Then
        pnlDays.Visible = True
        PnlTime.Visible = True
        flxL.LockedColumns = "0,1,2"
        flxL.Connect
        flxT.LockedColumns = "0"
        flxT.Connect
    ElseIf mEmpType = 3 Then
        pnlDays.Visible = True
        PnlTime.Visible = True
        
        txtTot.Enabled = True
        txtHD.Enabled = False
        txtQD.Enabled = False
        txtPresent.Enabled = False
        txtAbsent.Enabled = False
        txtLeave.Enabled = False
        txtWH.Enabled = False
        txtH.Enabled = False
        txtTravel.Enabled = False
        flxL.LockedColumns = "0,1,2,3"
        flxL.Connect
        'flxT.LockedColumns = ",1,2,3,4,5"
        flxT.Connect
    End If
    If cSalType = "S" Then
       pnlDays.Visible = True
       pnlLeave.Visible = True
    Else
       pnlDays.Visible = True
       pnlLeave.Visible = True
    End If
    
'    txtLeave.Enabled = False
'    txtPresent.Enabled = False
End Sub

'== Calculating LeaveDays from Leave and Leave Setup Table
'== Depending on Leave setup finding the Payable days for Leave days
'   Depending on the remaining criteria payable days are calculated

'   If not payed then  => Leavedays = 0
'   if Leave Fully pay => Leavedays = + 1
'   if Partila Pay then accordingly


Private Sub CalculateLeaveDays()
    Dim rsLeaSet As New ADODB.Recordset
    If Not Xmain.gsAccess Then rsLeaSet.CursorLocation = adUseClient
    'If mOp <> "A" Then Exit Sub
    With rsLeaSet
        .CursorLocation = adUseClient
        .Open "Select * from Leave where Branch='" & cBranch & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
        
        txtLeave.Text = 0
        
        flxL.Cols = 4
        For i = 1 To flxL.Rows - 1
            .Filter = "Shortt='" & flxL.TextMatrix(i, 0) & "'"
            If .RecordCount <> 0 Then
                'If !WithPay <> 0 Then
                If !WithPay = 0 Then
                   If !FullPay = True Then
                        If Val(flxL.TextMatrix(i, 3)) > 1 Then
                            MsgBox "Only one leave Applicable for the month", vbOKOnly + vbInformation
                            flxL.SetFocus
                            Exit Sub
                        Else
                            txtLeave.Text = txtLeave.Text + Val(flxL.TextMatrix(i, 3))
                        End If
                   Else
                        If (Val(flxL.TextMatrix(i, 1)) - Val(flxL.TextMatrix(i, 3))) > !Days Then
                            txtLeave.Text = txtLeave.Text + Val(flxL.TextMatrix(i, 3))
                        Else
                            txtLeave.Text = txtLeave.Text + !Days
                            txtLeave.Text = txtLeave.Text + (Val(flxL.TextMatrix(i, 3)) - !Days) * !Rate / 100
                        End If
                   End If
                End If
            End If
        Next
    End With
    Set rsLeaSet = Nothing
End Sub

Private Sub cmdPrint_Click(Index As Integer)
'''jjj    Dim rsbank As New ADODB.Recordset
'''jjj    Dim rsCate As New ADODB.Recordset
'''jjj    Dim rsPost As New ADODB.Recordset
'''jjj    Dim rsdept As New ADODB.Recordset
'''jjj    Dim rsLoanDet As New ADODB.Recordset
'''jjj    Dim rsMonthlyLeave As New ADODB.Recordset
'''jjj    Dim rsEmpLeaves As New ADODB.Recordset
'''jjj    If mEmpID = "" Then Exit Sub
'''jjj    If Not Xmain.gsAccess Then
'''jjj        rsbank.CursorLocation = adUseClient
'''jjj        rsCate.CursorLocation = adUseClient
'''jjj        rsPost.CursorLocation = adUseClient
'''jjj        rsdept.CursorLocation = adUseClient
'''jjj        rsLoanDet.CursorLocation = adUseClient
'''jjj        rsMonthlyLeave.CursorLocation = adUseClient
'''jjj        rsEmpLeaves.CursorLocation = adUseClient
'''jjj    End If
'''jjj   ' If Not mSave Then cmdSave_Click
'''jjj   ' If mSave = False Then Exit Sub
'''jjj    'If lblmode = "Add" Then
'''jjj    cmdSave_Click
'''jjj    '
'''jjj    If Index = 0 Then
'''jjj        rsbank.Open "Select * from Master where Code = '" & dbcBank.BoundText & "' And Hide=0 And BaseGr='B'", Xmain.gsDbDbf, adOpenStatic, adLockPessimistic
'''jjj        rsCate.Open "Select * from EmpCategory ", Xmain.gsDbDbf, adOpenStatic, adLockPessimistic
'''jjj        rsdept.Open "Select * from Dept where Branch='" & cBranch & "'", Xmain.gsDbDbf, adOpenStatic, adLockPessimistic
'''jjj        rsPost.Open "Select * from Post where Branch='" & cBranch & "' ", Xmain.gsDbDbf, adOpenStatic, adLockPessimistic
'''jjj        rsLoanDet.Open "Select empid,sum(totlnbal) as TotalLnBal from LoanDet where DtIssue <= " & XStd.MMddYY(txtDate.Text) & " group by empid Having empid ='" & Trim(mEmpID) & "'", Xmain.gsDbDbf, adOpenStatic, adLockPessimistic
'''jjj        rsMonthlyLeave.Open "Select * from MonthlyLeave where " & mFilterSql, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
'''jjj        rsEmpLeaves.Open "Select * from EmployeeLeave WHERE EmpId = '" & mEmpID & "' And Branch='" & cBranch & "' And SalType = '" & cSalType & "' And " & XStd.MMddYY(mDate) & " Between FromDate And ToDate", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
        
'''jjj        'rsMonthly.Filter = mFilterSql
'''jjj        rsEmp.Find "Empid ='" & mEmpID & "'"
'''jjj        rsbank.Find "Code = '" & dbcBank.BoundText & "'"
'''jjj        rsPost.Find "Postno = '" & rsEmp!PostNo & "'"
'''jjj        rsdept.Find "deptno = '" & rsEmp!DeptNo & "'"
'''jjj        rsLoanDet.Find "empid = '" & Trim(mEmpID) & "'"
'''jjj        rsCate.Find "catno = '" & rsEmp!CateNo & "'"
        
'''jjj        ' fill details of employee in grid.
'''jjj        flxPayslip.Tag = "Payslip"
'''jjj        Call PaySlipDetails
'''jjj        PrintFlexGrid.mSlip = True
'''jjj        PrintFlexGrid.mAutoWidth = True
'''jjj        PrintFlexGrid.mDate1 = mDate
'''jjj        hFlexGridPrint flxPayslip, Array(""), mEmpID   ', "", "", 0, True, True, Array("Monthly", "Bank", "Cate", "Post", "Dept", "Emp", "LoanDet", "MonthlyLeave", "EmployeeLeave"), rsmonthly, rsbank, rsCate, rsPost, rsdept, rsEmp, rsLoanDet, rsMonthlyLeave, rsEmpLeaves
'       FlexGridPrintOld flxPayslip, "", "", "", 0, True, True, True, Array("Monthly", "Bank", "Cate", "Post", "Dept", "Emp", "LoanDet", "MonthlyLeave", "EmployeeLeave"), rsmonthly, rsbank, rsCate, rsPost, rsdept, rsEmp, rsLoanDet, rsMonthlyLeave, rsEmpLeaves
        
        'DocPrintPayCheck "PS", "PaySlip", "", 0, Array("Monthly", "Bank", "Cate", "Post", "Dept", "Emp", "LoanDet", "MonthlyLeave"), "SY1", 0, rsMonthly, rsbank, rsCate, rsPost, rsdept, rsEmp, rsLoanDet, rsMonthlyLeave
        
        'DocPrintPayCheck "PS", "PaySlip", "", 0, Array("Monthly", "Bank", "Cate", "Post", "Dept", "Emp", "MonthlyLeave"), "SY1", 0, rsMonthly, rsbank, rsCate, rsPost, rsdept, rsEmp, rsMonthlyLeave
        'rsMonthly.Find "mthcode = '" & mMthcode & "'"
        'rsMonthly!Print = True
        'rsMonthly.Update
        
        'rsMonthly.Filter = ""
'''jjj        rsbank.Close
'''jjj        rsdept.Close
'''jjj        rsPost.Close
'''jjj        rsCate.Close
'''jjj        rsLoanDet.Close
'''jjj        rsMonthlyLeave.Close
'''jjj        rsEmpLeaves.Close
'''jjj    Else
'''jjj        XStd.PlaySound "Button"
'''jjj        Screen.MousePointer = vbHourglass
'''jjj        Load frmAllDedReport
        'Load frmMonthlySumm
        'frmMonthlySumm.Tag = Month(mMonDate)
'''jjj        Screen.MousePointer = vbDefault
'''jjj        frmAllDedReport.Show
        'frmMonthlySumm.Show
'''jjj    End If
End Sub

Private Sub cmdClose_Click()
    Set rsmonthly = Nothing
    Set rsLeave = Nothing
    Set rsMonYear = Nothing
    Set rsEmp = Nothing
    Set rsMonthlyLoan = Nothing
    
    '''jjjUnload frmUnBasic
    '''jjjSet frmUnBasic = Nothing
    Unload Me
    Set FrmMonthly = Nothing
End Sub

'== Setting Allowances
'   If fixed amount => Amount is In txtcharges.tag
Private Sub SetCharges()
    Dim X As Integer
    Dim rsAllow As New ADODB.Recordset
    Dim n As Integer
    Dim m As Integer
    Dim arSize As Integer

    X = 1
    vscrAllow.Value = 0
    vscrAllow.Visible = False
    Picflds.Top = 0
    If Not Xmain.gsAccess Then rsAllow.CursorLocation = adUseClient
    If Xmain.gsAccess Then
        rsAllow.Open "Select * from EmpAllowDeduct where EmpID='" & mEmpId & "' and type <>0 and Branch ='" & cBranch & "' order by Val(Mid(fld,2));", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    Else
        rsAllow.Open "Select * from EmpAllowDeduct where EmpID='" & mEmpId & "' and type <>0 and Branch ='" & cBranch & "' order by cast(substring(fld,2,2) as integer)", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    End If
    For n = 1 To lblCharges.Count - 1
        Unload lblCharges(n)
        Unload lblSign(n)
        Unload txtcharges(n)
        Unload txtAllResult(n)
    Next
    '
    X = 2
    ReDim Preserve AllowEqsn(0)
    X = 3
    ReDim Preserve arAllow(0)
    '
    ReDim arAllowESIC(0)
    ReDim arAllowPF(0)
    ReDim arAllowFPF(0)
    ReDim arAllowPT(0)
    ReDim arAllowTDS(0)
    ReDim arAllowLWF(0)
    ReDim arAllowMisc(0)
    '
    ReDim arAllowESICfix(0)
    ReDim arAllowPFfix(0)
    ReDim arAllowFPFfix(0)
    ReDim arAllowPTfix(0)
    ReDim arAllowTDSfix(0)
    ReDim arAllowLWFfix(0)
    '
    txtAllResult(0).Enabled = False
    With rsAllow
        If .RecordCount <> 0 Then rsAllow.MoveFirst
        n = 0
        m = 0
        Do While Not .EOF
            If n > 0 Then
                Picflds.Height = Picflds.Height + 350
                Load lblCharges(n)
                Load lblSign(n)
                Load txtcharges(n)
                Load txtAllResult(n)
                '
                txtcharges(n).Decimals = Xmain.gsCurrDec
                txtAllResult(n).Decimals = Xmain.gsCurrDec
                '
                lblCharges(n).Top = lblCharges(n - 1).Top + 350
                lblSign(n).Top = lblSign(n - 1).Top + 350
                txtcharges(n).Top = txtcharges(n - 1).Top + 350
                lblCharges(n).Width = lblCharges(0).Width
                txtAllResult(n).Top = txtAllResult(n - 1).Top + 350
                m = m + 1
            End If
            txtcharges(n).TabIndex = txtcharges(0).TabIndex + n
            lblSign(n).Visible = True
            lblCharges(n).Visible = True
            lblCharges(n).Enabled = True
            txtcharges(n).Visible = True
            txtcharges(n).Enabled = True
            txtAllResult(n).Visible = True
            txtAllResult(n).Enabled = True
            X = 4
            ReDim Preserve AllowEqsn(n)
            X = 5
            ReDim Preserve arAllow(n)
            If rsAllow!ToConsider = True And IIf(cSalType = "S", Not rsAllow!AppMisc, rsAllow!AppMisc) = True Then
                AllowEqsn(n) = rsAllow!Equation
                If IsNull(rsAllow!EqAmt) Then
                    lblSign(n) = ""
                Else
                    If rsAllow!EqAmt <> "No" Then
                       lblSign(n) = Trim(rsAllow!EqAmt)
                    Else
                       lblSign(n) = ""
                    End If
                End If
                If IsNull(rsAllow!Head) = False Then lblCharges(n) = Trim(rsAllow!Head) + " :"
                txtcharges(n).Tag = rsAllow!CurrVal
            Else
                lblCharges(n).Enabled = False
'                txtcharges(n).Enabled = False
                AllowEqsn(n) = ""
                lblSign(n) = ""
                If IsNull(rsAllow!Head) = False Then lblCharges(n) = Trim(rsAllow!Head) + " :"
                txtcharges(n).Tag = 0
            End If
            ReDim Preserve arAllowESIC(n)
            ReDim Preserve arAllowPF(n)
            ReDim Preserve arAllowFPF(n)
            ReDim Preserve arAllowPT(n)
            ReDim Preserve arAllowTDS(n)
            ReDim Preserve arAllowLWF(n)
            ReDim Preserve arAllowMisc(n)
            If rsAllow!ToConsider = True And IIf(cSalType = "S", Not rsAllow!AppMisc, rsAllow!AppMisc) = True Then
                arAllowESIC(n) = rsAllow!AppEsic
                arAllowPF(n) = rsAllow!AppPF
                arAllowFPF(n) = rsAllow!AppFPF
                arAllowPT(n) = rsAllow!AppPT
                arAllowTDS(n) = rsAllow!AppTDS
                arAllowLWF(n) = rsAllow!AppLWF
                arAllowMisc(n) = rsAllow!AppMisc
            Else
                arAllowESIC(n) = False
                arAllowPF(n) = False
                arAllowFPF(n) = False
                arAllowPT(n) = False
                arAllowTDS(n) = False
                arAllowLWF(n) = False
                arAllowMisc(n) = False
            End If
            '
            ReDim Preserve arAllowESICfix(n)
            ReDim Preserve arAllowPFfix(n)
            ReDim Preserve arAllowFPFfix(n)
            ReDim Preserve arAllowPTfix(n)
            ReDim Preserve arAllowTDSfix(n)
            ReDim Preserve arAllowLWFfix(n)
            '
            If rsAllow!ToConsider = True And IIf(cSalType = "S", Not rsAllow!AppMisc, rsAllow!AppMisc) = True Then
                arAllowESICfix(n) = rsAllow!AppEsicFix
                arAllowPFfix(n) = rsAllow!AppPFFix
                arAllowFPFfix(n) = rsAllow!AppFPFFix
                arAllowPTfix(n) = rsAllow!AppPTFix
                arAllowTDSfix(n) = rsAllow!AppTDSFix
                arAllowLWFfix(n) = rsAllow!AppLWFFix
            Else
                arAllowESICfix(n) = False
                arAllowPFfix(n) = False
                arAllowFPFfix(n) = False
                arAllowPTfix(n) = False
                arAllowTDSfix(n) = False
                arAllowLWFfix(n) = False
            End If
            .MoveNext
            n = n + 1
        Loop
            
        If n > 5 Then
            vscrAllow.Visible = True
            vscrAllow.Min = 0
            vscrAllow.Max = n + 1 - 6
        Else
            vscrAllow.Visible = False
        End If
        txtDeduction(0).TabIndex = txtcharges(m).TabIndex + 1
    End With
'    txtcharges(0).Enabled = False
    Exit Sub
xxx:
    MsgBox Str(X) & "  SetCharges : " & Err.Number & Err.Description, vbOKOnly + vbCritical
End Sub

'== Setting Deductions
'   If fixed amount => Amount is In txtdeduction.tag

Private Sub SetDeduct()
    Dim rsAllow As New ADODB.Recordset
    Dim n As Integer
    Dim X As String
    If Not Xmain.gsAccess Then rsAllow.CursorLocation = adUseClient
    X = "1"

    vscrDeduct.Value = 0
    vscrDeduct.Visible = False
    picDeduct.Top = 0

'    rsAllow.Open "select * from EmpAllowDeduct where EmpID='" & mEmpid & "' and type =0 and Category =  '" & mCateno & "' and Branch ='" & CBranch & "' order by val(mid(fld,2))", xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
' If eqamt is set to 0, it should not be used - Sam
'''    rsAllow.Open "select * from EmpAllowDeduct where EmpID='" & mEmpid & "' and type =0 and Category =  '" & mCateno & "' and Branch ='" & cBranch & "' order by val(mid(fld,2))", xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    'rsAllow.Open "select * from EmpAllowDeduct where EmpID='" & mEmpId & "' and type =0 AND EqAmt<>'No' AND Category =  '" & mCateno & "' and Branch ='" & cBranch & "' order by val(mid(fld,2))", xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    If Xmain.gsAccess Then
        rsAllow.Open "select * from EmpAllowDeduct where EmpID='" & mEmpId & "' and type =0 AND Category =  '" & mCateno & "' and Branch ='" & cBranch & "' order by val(mid(fld,2))", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    Else
        rsAllow.Open "select * from EmpAllowDeduct where EmpID='" & mEmpId & "' and type =0 AND Category =  '" & mCateno & "' and Branch ='" & cBranch & "' order by SubString(fld,1,2)", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    End If
    For n = 1 To lblDeduction.Count - 1
        Unload lblDeduction(n)
        Unload lblSignDed(n)
        Unload txtDeduction(n)
        Unload txtDedResult(n)
    Next
    n = 0

    X = "2"
    ReDim Preserve DeductEsqn(0)
    X = "3"
    ReDim Preserve arDeduct(0)

    ReDim arDedESIC(0)
    ReDim arDedPF(0)
    ReDim arDedFPF(0)
    ReDim arDedPT(0)
    ReDim arDedTDS(0)
    ReDim arDedLWF(0)
    ReDim arDedMisc(0)

    ReDim arDedESICfix(0)
    ReDim arDedPFfix(0)
    ReDim arDedFPFfix(0)
    ReDim arDedPTfix(0)
    ReDim arDedTDSfix(0)
    ReDim arDedLWFfix(0)
    
    txtDedResult(0).Enabled = False
    txtAllResult(0).Enabled = True
    
    With rsAllow
        If .RecordCount <> 0 Then rsAllow.MoveFirst
        n = 0
        Do While Not .EOF
            If n > 0 Then
                picDeduct.Height = picDeduct.Height + 350
                Load lblDeduction(n)
                Load lblSignDed(n)
                Load txtDeduction(n)
                Load txtDedResult(n)

                txtDeduction(n).Decimals = Xmain.gsCurrDec
                txtDedResult(n).Decimals = Xmain.gsCurrDec

                lblDeduction(n).Top = lblDeduction(n - 1).Top + 350
                lblSignDed(n).Top = lblSignDed(n - 1).Top + 350
                txtDeduction(n).Top = txtDeduction(n - 1).Top + 350
                lblDeduction(n).Width = lblDeduction(0).Width
                txtDedResult(n).Top = txtDedResult(n - 1).Top + 350

                ReDim Preserve arDedESIC(n)
                ReDim Preserve arDedPF(n)
                ReDim Preserve arDedFPF(n)
                ReDim Preserve arDedPT(n)
                ReDim Preserve arDedTDS(n)
                ReDim Preserve arDedLWF(n)
                ReDim Preserve arDedMisc(n)
            
                ReDim Preserve arDedESICfix(n)
                ReDim Preserve arDedPFfix(n)
                ReDim Preserve arDedFPFfix(n)
                ReDim Preserve arDedPTfix(n)
                ReDim Preserve arDedTDSfix(n)
                ReDim Preserve arDedLWFfix(n)
            End If
            txtDeduction(n).TabIndex = txtDeduction(0).TabIndex + n
            lblSignDed(n).Visible = True
            lblDeduction(n).Visible = True
            lblDeduction(n).Enabled = True
            txtDeduction(n).Visible = True
            txtDeduction(n).Enabled = True
            txtDedResult(n).Visible = True
            txtDedResult(n).Enabled = False
            
            X = "4"
            ReDim Preserve DeductEsqn(n)
            X = "5"
            ReDim Preserve arDeduct(n)
            X = "6"
            
            If rsAllow!ToConsider = True And IIf(cSalType = "S", Not rsAllow!AppMisc, rsAllow!AppMisc) = True Then
            
                DeductEsqn(n) = rsAllow!Equation
                
                If IsNull(rsAllow!EqAmt) Then
                    lblSignDed(n) = ""
                Else
                    If rsAllow!EqAmt <> "No" Then
                       lblSignDed(n) = Trim(rsAllow!EqAmt)
                    Else
                       lblSignDed(n) = ""
                    End If
                End If
                lblDeduction(n) = Trim(rsAllow!Head) + " :"
                txtDeduction(n).Tag = rsAllow!CurrVal
                arDedESIC(n) = rsAllow!AppEsic
                arDedPF(n) = rsAllow!AppPF
                arDedFPF(n) = rsAllow!AppFPF
                arDedPT(n) = rsAllow!AppPT
                arDedMisc(n) = rsAllow!AppMisc
                arDedESICfix(n) = rsAllow!AppEsicFix
                arDedPFfix(n) = rsAllow!AppPFFix
                arDedFPFfix(n) = rsAllow!AppFPFFix
                arDedPTfix(n) = rsAllow!AppPTFix
            Else
                lblDeduction(n).Enabled = False
                txtDeduction(n).Enabled = False
                DeductEsqn(n) = ""
                lblSignDed(n) = ""
                lblDeduction(n) = Trim(rsAllow!Head) + " :"
                txtDeduction(n).Tag = 0
                arDedESIC(n) = False
                arDedPF(n) = False
                arDedFPF(n) = False
                arDedPT(n) = False
                arDedMisc(n) = False
                arDedESICfix(n) = False
                arDedPFfix(n) = False
                arDedFPFfix(n) = False
                arDedPTfix(n) = False
            End If
            txtDeduction(n).Text = 0
            rsAllow.MoveNext
            n = n + 1
        Loop
        '
        If n > 2 Then
            vscrDeduct.Visible = True
            vscrDeduct.Min = 0
            vscrDeduct.Max = n + 1 - 3
        Else
            vscrDeduct.Visible = False
        End If
    End With
    '
    On Error Resume Next
        lblBank(1).TabIndex = txtDeduction(n - 1).TabIndex + 1
        lblBank(0).TabIndex = txtCheque.TabIndex + 1
        txtDeduction(0).Enabled = False
    On Error GoTo 0
    '
    Exit Sub
xxx1:
    MsgBox X & "  Set Deduct : " & Err.Number & Err.Description, vbOKOnly + vbCritical
End Sub

Private Sub optPayMode_Click(Index As Integer)
    If Index = 0 Then
        PnlBank.Visible = False
    Else
        PnlBank.Visible = True
    End If
    cPayMode = CByte(Index)
End Sub

Private Sub txtAbsent_KeyUp(KeyCode As Integer, Shift As Integer)
    Dim nDays As Currency, nHalf As Integer, nQ As Integer
    If KeyCode = vbKeyPageDown And cSalType = "S" Then
      '''jjjfrmUnBasic.Show vbModal
      '''jjjnQ = 0
      '''jjjnHalf = 0
      '''jjjIf Trim(frmUnBasic.Tag) <> "" Then
      '''jjj   txtAbsent.Text = XStd.nFormat(Val(txtTot.Text) - Val(frmUnBasic.Tag), 3)
         '''jjjnDays = Val(txtTot.Text) - Val(frmUnBasic.Tag) - Val(txtAbsent.Text)
         '''jjjIf nDays > 0 And nDays <= 0.25 Then
'''jjj            nQ = 1
'''jjj         ElseIf nDays > 0 And nDays <= 0.5 Then
'''jjj            nHalf = 1
'''jjj         ElseIf nDays > 0 And nDays <= 0.75 Then
'''jjj            nHalf = 1
'''jjj            nQ = 1
'''jjj         ElseIf nDays > 0 And nDays > 0.75 Then
'''jjj            'txtAbsent.Text = txtAbsent.Text + 1
'''jjj         End If
         
'''jjj         txtQD.Text = nQ
'''jjj         txtHD.Text = nHalf
'''jjj      End If
   End If
End Sub

Private Sub txtAdjDays_LostFocus()
    CalculateAllValue
End Sub

Private Sub txtAdjDays_Validate(Cancel As Boolean)
   If Val(txtAdjDays.Text) >= -9999 And Val(txtAdjDays.Text) < 9999 Then
      txtAdjDays.Text = Val(txtAdjDays.Text)
   Else
      XStd.nMsgBox "Invalid Value", vbOKOnly
      Cancel = True
   End If
End Sub

'== for allowance & deductions scrolling
Private Sub txtDeduction_GotFocus(Index As Integer)
    If Index > LastIndexDeduct And Index > 3 Then
        If vscrDeduct.Value >= 0 And vscrDeduct.Value < vscrAllow.Max Then
            vscrDeduct.Value = Index - 3
        End If
    End If
    If Index < LastIndexDeduct And Index < (txtcharges.Count - 4) Then
        vscrDeduct.Value = Index - 1
    End If
End Sub

'== for allowance & deductions scrolling
Private Sub txtCharges_GotFocus(Index As Integer)
    If Index = 0 Then
    End If
    
    If Index > LastIndexAllow And Index > 5 Then
       If vscrAllow.Value >= 0 And vscrAllow.Value < vscrAllow.Max Then
            vscrAllow.Value = Index - 5
       End If
    End If
    If Index < LastIndexAllow And Index < (txtcharges.Count - 6) Then
            vscrAllow.Value = Index - 1
    End If
End Sub

Private Sub txtH_Validate(Cancel As Boolean)
    'If (val(txtAct.Text) + val(txtAbsent.Text) + val(txtH.Text)) > val(txtTot.Text) Then
     '   xStd.nMsgBox "You exeeds the no. of days of an Month...", vbCritical + vbOKOnly
      '  Cancel = True
    'End If
    CalculateAllValue
End Sub

Private Sub txtHD_LostFocus()
    CalculateAllValue
End Sub

Private Sub txtQD_LostFocus()
    CalculateAllValue
End Sub

Private Sub txtLeave_LostFocus()
    CalculateAllValue
End Sub

Private Sub txtLoanInterest_Validate(Cancel As Boolean)
    CalculateAllValue
End Sub

Private Sub txtOTDays_LostFocus()
    CalculateAllValue
End Sub

Private Sub txtOTHours_LostFocus()
    CalculateAllValue
End Sub

Private Sub txtProfTax_LostFocus()
'    txtTotDed.Text = (val(txtTotDed.Text) - val(txtProfTax.Tag)) + val(txtProfTax.Text)
'    txtProfTax.Tag = txtProfTax.Text
'    txtNet.Text = val(txtTotAll.Text) - val(txtTotDed.Text)
    mProfCalc = False
    CalculateAllValue ' False
End Sub

Private Sub txtTDS_GotFocus()
    txtTDS.Tag = txtTDS.Text
End Sub

Private Sub txtTDS_Validate(Cancel As Boolean)
    txtTotDed.Text = (Val(txtTotDed.Text) - Val(txtTDS.Tag)) + Val(txtTDS.Text)
    txtTDS.Tag = txtTDS.Text
    txtNet.Text = XStd.nFormat(Val(txtTotAll.Text) - Val(txtTotDed.Text), 0, False)
End Sub

Private Sub txtTDSBank_Validate(Cancel As Boolean)
    If cmdTDSBankDetail.Caption = "TDS Bank Save" And cmdTDSBankDetail.Enabled = True Then cmdTDSBankDetail.Value = True
End Sub

'== for allowance & deductions scrolling
Private Sub vScrdeduct_Change()
     picDeduct.Top = -(vscrDeduct.Value * 350)
End Sub
'== for allowance & deductions scrolling
Private Sub vscrAllow_Change()
    Picflds.Top = -(vscrAllow.Value * 350)
End Sub
'== for allowance & deductions scrolling
Private Sub txtCharges_Lostfocus(Index As Integer)
    If Index = 0 Then txtAllResult(0).Text = txtcharges(0).Text
    LastIndexAllow = Index
    CalculateAllValue
End Sub
'== for allowance & deductions scrolling
Private Sub txtDeduction_LostFocus(Index As Integer)
    If Me.ActiveControl Is cmdCancel Or Me.ActiveControl Is cmdClose Then Exit Sub
    If Index > 2 Then
        vScrdeduct_Change
    End If
    CalculateAllValue
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If Shift = 4 And KeyCode = vbKeyX Then
        cmdClose_Click
    ElseIf KeyCode = vbKeyF5 Then
        cmdRefresh_Click
    End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{tab}"
    End If
End Sub

'== Equation BreakUp for allowance & Deductions
' CHARGES POSITION ADDED SO THAT THE CHARGES FIELD IF NOT IN SERIAL ORDER WILL NOT PRODUCE ERROR -SAM.
''Function CalBreakUp(ByVal mEqsn As String,  Optional ByVal OperationAllow As Boolean = True) As Variant
Function CalBreakUp(ByVal mEqsn As String, Optional ByVal ChgPosition As Integer = 0, Optional ByVal OperationAllow As Boolean = True) As Variant
    Dim X As Integer, m As Integer, n As Integer, YesAlpha As Integer, mVal As Variant, mV As Variant, mFunc As Variant, mOpArr As Variant
    Dim mLastOpen As Integer, mLastClose As Integer, Ptg As Boolean, ml As Integer, mmEqsn As String, mFuncs As String, StrAdd As Boolean
    Dim ans As String, CountSpace As Integer, mCond As String, mValue As String, mResult As Boolean, mOp As String
    Dim mArg1 As Variant, mArg2 As Variant, mArg3 As Variant
    X = 1
    ml = Len(mEqsn)
    Do While True
        YesAlpha = 0
        For n = X To Len(mEqsn)
            If XStd.IsAlpha(Mid(mEqsn, n, 1)) Then
                YesAlpha = n
                Exit For
            End If
        Next
        If YesAlpha = 0 Then Exit Do
        mV = ""
        For n = YesAlpha To Len(mEqsn)
            If XStd.IsAlphaNum(Mid(mEqsn, n, 1)) Then
                mV = mV + Mid(mEqsn, n, 1)
            Else
                Exit For
            End If
        Next
'        x = 1
        If InStr("~ABS ~INT ~ROUND ~YEAR ~MONTH ~IIF ", UCase(mV) + " ") = 0 Then
            If UCase(Left(mV, 1)) = "F" Then
                '''jjjmVal = AddOnValueHRD(mEmpID, Mid(mV, 2))
            ElseIf UCase(Left(mV, 1)) = "V" Then
                If OperationAllow Then
                    mVal = Round(txtcharges(Val(Mid(mV, 2)) - 1).Text, Xmain.gsCurrDec)
                    ''mVal = txtcharges(ChgPosition).Text
                Else
                    mVal = Round(txtDeduction(Val(Mid(mV, 2)) - 1).Text, Xmain.gsCurrDec)
                    ''mVal = txtDeduction(ChgPosition).Text
                End If
            ElseIf UCase(Left(mV, 1)) = "X" Then
                If OperationAllow Then
                    mVal = Round(lblCharges(Val(Mid(mV, 2)) - 1).Tag, Xmain.gsCurrDec)
                    ''mVal = lblCharges(ChgPosition).Tag
                Else
                    mVal = Round(lblDeduction(Val(Mid(mV, 2)) - 1).Tag, Xmain.gsCurrDec)
                    ''mVal = lblDeduction(ChgPosition).Tag
                End If
            Else
                mVal = ""
                Ptg = False
                '************************
                mVal = CalculateValue(mV) 'Finding vales from fields
                '************************
                Ptg = True
            End If
            mmEqsn = Left(mEqsn, YesAlpha - 1) & mVal
            X = Len(mmEqsn) + 1
            mEqsn = mmEqsn + Mid(mEqsn, Len(mV) + YesAlpha)
        Else
            X = YesAlpha + Len(mV)
        End If
    Loop
    '
    mFunc = Array("~ABS", "~INT", "~ROUND", "~YEAR", "~MONTH", "~IIF")
    Do While True
        Ptg = False
        For m = 0 To 5
            mFuncs = UCase(mFunc(m))
            If InStr(UCase(mEqsn), mFuncs) <> 0 Then
                X = InStr(UCase(mEqsn), mFuncs) + Len(mFuncs) + 1
                For n = X To Len(mEqsn)
                    If Mid(mEqsn, n, 1) = "}" Then
                        mV = Mid(mEqsn, X, n - X)
                        Exit For
                    End If
                Next
                ml = n
                Select Case mFuncs
                Case "~ABS"
                    If InStr(mV, "+") Or InStr(mV, "-") Or InStr(mV, "*") Or InStr(mV, "/") Then
                        mV = CalBreakUp(mV, , OperationAllow)
                    End If
                    mVal = Abs(Val(mV))
                Case "~INT"
                    If InStr(mV, "+") Or InStr(mV, "-") Or InStr(mV, "*") Or InStr(mV, "/") Then
                        mV = CalBreakUp(mV, , OperationAllow)
                    End If
                    mVal = Int(Val(mV))
                Case "~ROUND"
                    mArg1 = Left(mV, InStr(mV, ",") - 1)
                    If InStr(mArg1, "+") Or InStr(mArg1, "-") Or InStr(mArg1, "*") Or InStr(mArg1, "/") Then
                        mArg1 = CalBreakUp(mArg1, , OperationAllow)
                    End If
                    mArg2 = Mid(mV, InStr(mV, ",") + 1)
                    If InStr(mArg2, "+") Or InStr(mArg2, "-") Or InStr(mArg2, "*") Or InStr(mArg2, "/") Then
                        mArg2 = CalBreakUp(mArg2, , OperationAllow)
                    End If
                    mVal = Round(Val(mArg1), Val(mArg2))
                Case "~YEAR"
                    If InStr(mV, "+") Or InStr(mV, "-") Or InStr(mV, "*") Or InStr(mV, "/") Then
                        mV = CalBreakUp(mV, , OperationAllow)
                    End If
                    mVal = Year(mV)
                Case "~MONTH"
                    If InStr(mV, "+") Or InStr(mV, "-") Or InStr(mV, "*") Or InStr(mV, "/") Then
                        mV = CalBreakUp(mV, , OperationAllow)
                    End If
                    mVal = Month(Val(mV))
                Case "~IIF"      '   iif(mCond,mValue1,mValue2)
                    mArg1 = Left(mV, InStr(mV, ",") - 1)
                    mV = Mid(mV, InStr(mV, ",") + 1)
'                    If InStr(mCond, "+") Or InStr(mCond, "-") Or InStr(mCond, "*") Or InStr(mCond, "/") Then
'                        mCond = CalBreakUp(mCond, , OperationAllow)
'                    End If
                    mOpArr = Array(">=", "=", "<", ">", "<>", "<=", "$")
                    mOp = ""
                    mArg2 = ""
                    For n = 0 To 6
                        If InStr(mArg1, mOpArr(n)) <> 0 Then
                            mOp = mOpArr(n)
                            mArg2 = Mid(mArg1, InStr(mArg1, mOpArr(n)) + Len(mOp))
                            mArg1 = Left(mArg1, InStr(mArg1, mOpArr(n)) - 1)
                            Exit For
                        End If
                    Next
                    If InStr(mArg1, "+") Or InStr(mArg1, "-") Or InStr(mArg1, "*") Or InStr(mArg1, "/") Then
                        mArg1 = Val(CalBreakUp(mArg1, , OperationAllow))
                    End If
                    If InStr(mArg2, "+") Or InStr(mArg2, "-") Or InStr(mArg2, "*") Or InStr(mArg2, "/") Then
                        mArg2 = CalBreakUp(mArg2, , OperationAllow)
                    End If
                    If mOp <> "" Then
                        mResult = False
                        Select Case mOp
                        Case "="
                            If mArg1 = mArg2 Then mResult = True
                        Case "<"
                            If mArg1 < mArg2 Then mResult = True
                        Case ">"
                            If mArg1 > mArg2 Then mResult = True
                        Case "<>"
                            If mArg1 <> mArg2 Then mResult = True
                        Case "<="
                            If mArg1 <= mArg2 Then mResult = True
                        Case ">="
                            If mArg1 >= mArg2 Then mResult = True
                        Case "$"
                            If InStr(mArg1, mArg2) <> 0 Then mResult = True
                        End Select
                    Else
                        mResult = IIf(mArg1 = "True", True, False)
                    End If
                    mVal = IIf(mResult, Left(mV, InStr(mV, ",") - 1), Mid(mV, InStr(mV, ",") + 1))
                    If InStr(mVal, "+") Or InStr(mVal, "-") Or InStr(mVal, "*") Or InStr(mVal, "/") Then
                        mVal = CalBreakUp(mVal, , OperationAllow)
                    End If
                End Select
                mEqsn = Left(mEqsn, X - Len(mFuncs) - 2) + CStr(mVal) + Mid(mEqsn, ml + 1)
                Ptg = True
                m = 0 ' again recursively go through all the functions
                ' typical example
                ' ~IIF{30=28,~ROUND{0*(6500/31),1},~ROUND{0*(6500/28),1}}
                ' round is calculated twice in the same equation
            End If
        Next
        If Not Ptg Then Exit Do
    Loop
    '
    YesAlpha = 0
    For n = 1 To Len(mEqsn)
        If XStd.IsAlpha(Mid(mEqsn, n, 1)) Then
            YesAlpha = n
            Exit For
        End If
    Next
    '
    If YesAlpha <> 0 Then
        Do While True
            If InStr(mEqsn, "+") Or InStr(mEqsn, "|") Then
                YesAlpha = InStr(mEqsn, "+")
                If YesAlpha <> 0 Then
                    mEqsn = Left(mEqsn, YesAlpha - 1) + Mid(mEqsn, YesAlpha + 1)
                End If
                YesAlpha = InStr(mEqsn, "|")
                If YesAlpha <> 0 Then
                    mEqsn = Left(mEqsn, YesAlpha - 1) + Mid(mEqsn, YesAlpha + 1)
                End If
            Else
                Exit Do
            End If
        Loop
    Else
        'mEqsn = EquationAmount(mEqsn)
        'If mEqsn = 0 Then
            Do While True
                mLastOpen = 0
                mLastClose = 0
                For n = 1 To Len(mEqsn)
                    If Mid(mEqsn, n, 1) = "(" Then
                        mLastOpen = n
                    End If
                    If Mid(mEqsn, n, 1) = ")" Then
                        mLastClose = n
                        Exit For
                    End If
                Next
                If mLastOpen = 0 Or mLastClose = 0 Then
                    mVal = XStd.CalExecute(mEqsn)
                    mEqsn = CStr(mVal)
                    Exit Do
                Else
                    mVal = XStd.CalExecute(Mid(mEqsn, mLastOpen + 1, mLastClose - mLastOpen - 1))
                    mEqsn = Left(mEqsn, mLastOpen - 1) & mVal & Mid(mEqsn, mLastClose + 1)
                End If
            Loop
        'End If
    End If
    CalBreakUp = Round(mEqsn, Xmain.gsCurrDec)
End Function

'== Finding vales of variables of equation form various fields
Function CalculateValue(ByVal mS As String) As Currency
    Dim mV As Currency
    Dim i As Integer
    ''Half day
    ''Absent day
    ''Wrk Days
    ''Travel Days
    ''Act Present Day
    'Public Holiday
    ''Week Holiday
    ''Basic
    '
    mS = UCase(mS)
    Select Case mS
    Case UCase("PresentDays"), UCase("PresentDay")
        mV = Val(txtPresent.Text)
    Case UCase("HalfDays")
        mV = Val(txtHD.Text)
    Case UCase("QuarterDays")
        mV = Val(txtQD.Text)
    Case UCase("AbsentDays")
        mV = Val(txtAbsent.Text)
    Case UCase("WorkDays"), UCase("WrkDays")
        mV = Val(txtTot.Text)
    Case UCase("TravelDays")
        mV = Val(txtTravel.Text)
    Case UCase("LeaveDays")
        mV = Val(txtLeave.Text)
    Case UCase("ActPresentDays")
        mV = Val(txtAct.Text)
    Case UCase("ActPresentDay")
        mV = Val(txtAct.Text)
    Case UCase("WeekHolidays"), UCase("WeekHoliday")
        mV = Val(txtWH.Text)
    Case UCase("Holidays")
        mV = Val(txtH.Text)
    Case UCase("Basic")
        mV = Val(txtBasic.Text)
    Case UCase("EarnedBasic")
        mV = Val(txtcharges(0).Text)
    Case UCase("CalculatedBasic")
        mV = Val(txtcharges(0).Tag)
    Case UCase("NetSalary")
        mV = Val(txtNet.Text)
    Case UCase("TDS")
        mV = Val(txtTDS.Text)
    Case UCase("OTDays")
        mV = Val(txtOTDays.Text)
    Case UCase("OTHours")
        mV = Val(txtOTHours.Text)
    Case UCase("AdjustedDays")
        mV = Val(txtAdjDays.Text)
    Case UCase("MonthDays")
        mV = Day(mDate)
    'Add By Jignesh 09-05-2009 for LWF calc If Month=6 or Month=12 then LWF Amt=0.5
    Case UCase("MonthofSalary")
        mV = Month(mDate)
    Case Else
        mV = 0
        If Len(mS) > 13 Then
            If Left(mS, 12) = "CURRENTMONTH" Then
                For i = 1 To flxL.Rows - 1
                    If Trim(Mid(mS, 13)) = flxL.TextMatrix(i, 0) Then
                        mV = Val(flxL.TextMatrix(i, 3))
                        Exit For
                    End If
                Next
            End If
        End If
    End Select
    CalculateValue = Round(mV, Xmain.gsCurrDec)
End Function

'== Calculationg then hours worked for hourly entries only
'   If mode="Add" then Entry come from hourlyatten
'   If mode="Edit" then Entry come from Monthly_hourly
'   Total Amount are calculated as Hours worked*rate
Private Sub CalculateHoursWorked()
    Dim rsHour As New ADODB.Recordset
    With flxT
        If mOp = "A" Then
            If Not Xmain.gsAccess Then rsHour.CursorLocation = adUseClient
            'rsHour.Open "Select sum(regular) as regularT,sum(OT1) as OT1T,sum(OT2) as OT2T,sum(Under) as UnderT,sum(Late) as LateT from HourlyAtten where EmpID='" & mEmpID & "' And Mondate=" & XStd.MMddYY(mDate) & " And Branch='" & cBranch & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            rsHour.Open "Select sum(regular) as regularT,sum(OT1) as OT1T,sum(OT2) as OT2T,sum(Under) as UnderT,sum(Late) as LateT from HoursDetails where EmpID='" & mEmpId & "' And Mondate=" & XStd.MMddYY(mDate) & " And Branch='" & cBranch & "'", Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
            If rsHour.RecordCount <> 0 Then
                .TextMatrix(1, 1) = rsHour!RegularT
                .TextMatrix(1, 2) = rsHour!OT1T
                .TextMatrix(1, 3) = rsHour!OT2T
                .TextMatrix(1, 4) = rsHour!LateT
                .TextMatrix(1, 5) = rsHour!UnderT
            Else
                .TextMatrix(1, 1) = 0
                .TextMatrix(1, 2) = 0
                .TextMatrix(1, 3) = 0
                .TextMatrix(1, 4) = 0
                .TextMatrix(1, 5) = 0
            End If
            .TextMatrix(2, 1) = txtBasic.Text
            .TextMatrix(2, 2) = 0
            .TextMatrix(2, 3) = 0
            .TextMatrix(2, 4) = 0
            .TextMatrix(2, 5) = 0
            For i = 1 To 5
                txtAmount(i).Text = Val(.TextMatrix(1, i)) * Val(.TextMatrix(2, i))
            Next
        Else
            .TextMatrix(1, 1) = rsmonthly!RegHr: .TextMatrix(2, 1) = rsmonthly!reghrrt
            .TextMatrix(1, 2) = rsmonthly!OT1: .TextMatrix(2, 2) = rsmonthly!Ot1rt
            .TextMatrix(1, 3) = rsmonthly!OT2: .TextMatrix(2, 3) = rsmonthly!OT2Rt
            .TextMatrix(1, 4) = rsmonthly!LateHr: .TextMatrix(2, 4) = rsmonthly!LateHrRt
            .TextMatrix(1, 5) = rsmonthly!Underhr: .TextMatrix(2, 5) = rsmonthly!UnderhrRt
        End If
    End With
End Sub

'== main function to calculate all value
Private Sub CalculateAllValue() 'Optional ByVal mProfCalc As Boolean = True)
    '== Finding Fixed Basic
    txtPresent.Decimals = 3
    txtAbsent.Decimals = 3
    If cSalType = "S" Then
        If mOp = "A" Then
            txtBasic.Text = rsEmp!Basic
        Else
            txtBasic.Text = rsmonthly!Basic
        End If
    Else
       If arAllowPF(0) = True Then
          If mOp = "A" Then
             txtBasic.Text = rsEmp!Basic
          Else
             txtBasic.Text = rsmonthly!Basic
          End If
       Else
          txtBasic.Text = 0
       End If
    End If
    
    Select Case mEmpType
    Case 0
        If mOp <> "V" Then
            ' if monthly wages option is available then
            '       basic=act present day*fixed basic/totaldays
            ' else
            '       fixed basic* act.presentdays
            FindActPresentDays
            If rsEmp!MonthlyBasic Then
                txtcharges(0).Text = Round(IIf(Val(txtAct.Text) = 0, 0, txtBasic.Text * Val(txtAct.Text) / Val(txtTot.Text)), Xmain.gsCurrDec)
            Else
                txtcharges(0).Text = Round(txtBasic.Text * Val(txtAct.Text), Xmain.gsCurrDec)
            End If
        End If
    Case 1
        FindActPresentDays
        If mOp <> "V" Then
            If rsEmp!MonthlyBasic Then
               txtcharges(0).Text = Round((txtBasic.Text * Val(txtAct.Text)) / Val(txtTot.Text), Xmain.gsCurrDec)
            Else
                'Ritesh txtcharges(0).Text = Round(txtBasic.Text * Val(txtAct.Text), Xmain.gsCurrDec)
                Dim Mproduction As String, MAddon As String, mSalMonth As String
                Dim mSalYear As String
                Mproduction = 0
                mSalMonth = CStr(Month(mDate))
                mSalYear = CStr(Year(mDate))
                
                MAddon = FindValue("Select Isnull(F002,'') From Addon@E Where Code = '" + rsEmp!EmpID + "'")
                Mproduction = FindValue("Select Isnull(Sum(Qty),0) From Stock Where Month(Docdate) = '" + mSalMonth + "' And year(Docdate) = '" + mSalYear + "' And Empid = '" + rsEmp!EmpID + "' And Subtype='MP' And QTy>0")
                If Val(Mproduction) = 0 Then
                    Mproduction = FindValue("Select Isnull(Sum(Qty),0) From Stock Inner Join Addon@D on Stock.branch = Addon@D.Branch And Stock.Prefix=Addon@D.Prefix And Stock.Type = Addon@D.Type And Stock.Srl = Addon@D.Srl And Stock.Sno = Addon@D.Sno Where Month(Stock.Docdate) = '" + mSalMonth + "' And year(Stock.Docdate) = '" + mSalYear + "' And Empid = '" + rsEmp!EmpID + "' And Stock.Subtype='MP' And stock.QTy>0 And Addon@D.F017 = '" + rsEmp!Name + "'")
                    If Val(Mproduction) = 0 Then
                        Mproduction = FindValue("Select Isnull(Sum(Qty),0) From Stock Inner Join Addon@D on Stock.branch = Addon@D.Branch And Stock.Prefix=Addon@D.Prefix And Stock.Type = Addon@D.Type And Stock.Srl = Addon@D.Srl And Stock.Sno = Addon@D.Sno Where Month(Stock.Docdate) = '" + mSalMonth + "' And year(Stock.Docdate) = '" + mSalYear + "' And Empid = '" + rsEmp!EmpID + "' And Stock.Subtype='MP' And stock.QTy>0 And Addon@D.F018 = '" + rsEmp!Name + "'")
                    End If
                End If
                txtcharges(0).Text = Round(Val(Val(Mproduction) * Val(MAddon)) * Val(txtAct.Text) / Val(txtTot.Text), Xmain.gsCurrDec)
            End If
        End If
    Case 2, 3
        For i = 1 To 5
            txtAmount(i).Text = Round(Val(flxT.TextMatrix(1, i)) * Val(flxT.TextMatrix(2, i)), Xmain.gsCurrDec)
        Next
        txtcharges(0).Text = Round(Val(txtAmount(1).Text) + Val(txtAmount(2).Text) + Val(txtAmount(3).Text) - Val(txtAmount(4).Text) - Val(txtAmount(5).Text), Xmain.gsCurrDec)
    End Select
            
    txtcharges(0).Tag = txtcharges(0).Text
            
    CalAllDed "All"    'Calculating Allowance
    CalAllDed "Ded"    'Calculating deduction
    CalculateChgs mProfCalc   'Calculating Total
    mProfCalc = False
    CalAllDedTotal True   'mProfCalc 'Calculating Total
    
    If Val(txtAct.Text) > Val(txtTot.Text) Then
        MsgBox "Invalid Act.Present Days", vbOKOnly + vbOKOnly
    End If
End Sub

' Calculating Allowance and  deduction using equation breakup & fixed amount
Private Sub CalAllDed(mString As String)
    Dim n As Integer
    If mString = "All" Then
        For n = 0 To UBound(AllowEqsn)
            'If equation = "" Then it means fixed amount is given which is available
            '   in Tag of txtcharges
            If Trim(AllowEqsn(n)) = "" Then
                arAllow(n) = Round(Val(txtcharges(n).Tag), Xmain.gsCurrDec)
                txtcharges(n).Text = arAllow(n)
            Else
                arAllow(n) = CalBreakUp(AllowEqsn(n), n, True)
                'If n = 0 Then txtcharges(n).Text = arAllow(n)
            End If
            lblCharges(n).Tag = Round(arAllow(n), Xmain.gsCurrDec)
            txtAllResult(n).Text = Round(arAllow(n), Xmain.gsCurrDec)
        Next n
    Else
        For n = 0 To UBound(DeductEsqn)
            If Trim(DeductEsqn(n)) = "" Then
                arDeduct(n) = Round(Val(txtDeduction(n).Tag), Xmain.gsCurrDec)
                txtDeduction(n).Text = Round(arDeduct(n), Xmain.gsCurrDec)
            Else
                arDeduct(n) = CalBreakUp(DeductEsqn(n), n, False)
            End If
            
            lblDeduction(n).Tag = Round(arDeduct(n), Xmain.gsCurrDec)
            txtDedResult(n).Text = Round(arDeduct(n), Xmain.gsCurrDec)
        Next n
    End If
End Sub

Private Sub CalculateChgs(ByVal mProfCalc As Boolean)
    Dim rsComp As New ADODB.Recordset ', mProfCalc As Boolean
    Dim bEarned As Currency     ' Earned Amount
    Dim bEarnedPFFix As Currency     ' Earned Amount Fixed
    Dim bEarnedFPFFix As Currency     ' Earned Amount Fixed
    Dim bEarnedESICFix As Currency     ' Earned Amount Fixed
    Dim bEarnedTDSFix As Currency     ' Earned Amount Fixed
    Dim bEarnedPTFix As Currency     ' Earned Amount Fixed
    Dim bEarnedLWFFix As Currency     ' Earned Amount Fixed
    'Dim bEarnedCal As Currency     ' Earned Amount Fixed
    'Dim bEarnedAmt As Currency     ' Earned Amount Fixed
    '
    Dim bPF As Currency         ' Amount on which PF is calculated
    Dim bFPF As Currency        '                 FPF
    Dim bEsic As Currency       '                 ESIC
    Dim bPT As Currency         '                 PT
    Dim bTDS As Currency        '                 TDS
    Dim bLWF As Currency        '                 TDS
    'mProfCalc = True
    'bTDS = txtAllResult(0).Text
    '== Cheking in allowances
    For i = 0 To txtAllResult.Count - 1
        If arAllowPF(i) Then bPF = Round(bPF + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowFPF(i) Then bFPF = Round(bFPF + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowESIC(i) Then bEsic = Round(bEsic + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowTDS(i) Then bTDS = Round(bTDS + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowLWF(i) Then bLWF = Round(bLWF + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowPT(i) Then bPT = Round(bPT + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        'If i = 0 Then bEarnedAmt = bEarnedAmt + val(txtAllResult(i).Text)
        bEarned = Round(bEarned + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        '
'        If arAllowPF(i) And arAllowPFfix(i) Then bEarnedPFFix = Round(bEarnedPFFix + val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowPF(i) Then bEarnedPFFix = Round(bEarnedPFFix + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
'        If arAllowFPF(i) And arAllowFPFfix(i) Then bEarnedFPFFix = Round(bEarnedFPFFix + val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowFPF(i) Then bEarnedFPFFix = Round(bEarnedFPFFix + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowESIC(i) And arAllowESICfix(i) Then bEarnedESICFix = Round(bEarnedESICFix + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowTDS(i) And arAllowTDSfix(i) Then bEarnedTDSFix = Round(bEarnedTDSFix + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowLWF(i) And arAllowLWFfix(i) Then bEarnedLWFFix = Round(bEarnedLWFFix + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
        If arAllowPT(i) And arAllowPTfix(i) Then bEarnedPTFix = Round(bEarnedPTFix + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
    Next i
    '
    '== Checking in deductions
    For i = 0 To txtDedResult.Count - 1
        If arDedPF(i) Then bPF = Round(bPF - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If arDedFPF(i) Then bFPF = Round(bFPF - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If arDedESIC(i) Then bEsic = Round(bEsic - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If arDedTDS(i) Then bTDS = Round(bTDS - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If arDedLWF(i) Then bLWF = Round(bLWF - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If arDedPT(i) Then bPT = Round(bPT - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If i <> 0 Then bEarned = Round(bEarned - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        '
        If i <> 0 And arDedPF(i) And arDedPFfix(i) Then bEarnedPFFix = Round(bEarnedPFFix - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If i <> 0 And arDedFPF(i) And arDedFPFfix(i) Then bEarnedFPFFix = Round(bEarnedFPFFix - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If i <> 0 And arDedESIC(i) And arDedESICfix(i) Then bEarnedESICFix = Round(bEarnedESICFix - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If i <> 0 And arDedTDS(i) And arDedTDSfix(i) Then bEarnedTDSFix = Round(bEarnedTDSFix - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If i <> 0 And arDedLWF(i) And arDedLWFfix(i) Then bEarnedLWFFix = Round(bEarnedLWFFix - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
        If i <> 0 And arDedPT(i) And arDedPTfix(i) Then bEarnedPTFix = Round(bEarnedPTFix - Val(txtDedResult(i).Text), Xmain.gsCurrDec)
    Next i
    '
    'If arAllowPF(i) Then bEarnedCal = bEarnedCal + bPF
    'If arAllowFPF(i) Then bEarnedCal = bEarnedCal + bFPF
    'If arAllowESIC(i) Then bEarnedCal = bEarnedCal + bEsic
    'If arAllowTDS(i) Then bEarnedCal = bEarnedCal + bTDS
    '
    '== Geting % of PF,FPF,ESIC from company Master & calculationg amount
    If Not Xmain.gsAccess Then rsComp.CursorLocation = adUseClient
    '''jjjrsComp.Open "select * from TfatCompInfo where code = '" & Xmain.gsCurComp & "'", Xmain.gsnTfat, adOpenKeyset, adLockReadOnly
    rsComp.Open "select * from " + gnTfatSet + ".Dbo.PFESIC", Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly, adCmdText
'    If Not xMain.gsAccess Then rsComp.CursorLocation = adUseClient
'    rsComp.Open "select * from TfatComp where code = '" & xMain.gsCurComp & "'", xMain.gsnTfat, adOpenKeyset, adLockReadOnly
'    If txtPF.Text = 0 Then
        If rsEmp!pfappl And bEarnedPFFix <= mPfUpLimit And bPF > 0 Then
            'txtPf.Text = rsComp!PFEmp * bEarned / 100
            'txtPFAmtComp.Text = rsComp!PFComp * bEarned / 100
            txtPf.Text = Round(rsComp!PFEmp * bPF / 100, rsComp!PFCurrDec)
            txtPFAmtComp.Text = Round(rsComp!PFComp * bPF / 100, rsComp!PFCurrDec)
        ElseIf rsEmp!pfappl And bPF > 0 Then
            txtPf.Text = Round(rsComp!PFEmp * mPfUpLimit / 100, rsComp!PFCurrDec)
            txtPFAmtComp.Text = Round(rsComp!PFComp * mPfUpLimit / 100, rsComp!PFCurrDec)
    '        txtPf.Text = Round(rsComp!PFEmp * rsComp!PFupLimit / 100, rsComp!PFCurrDec)
    '        txtPFAmtComp.Text = Round(rsComp!PFComp * rsComp!PFupLimit / 100, rsComp!PFCurrDec)
        Else
            txtPf.Text = 0
            txtPFAmtComp.Text = 0
        End If
'    End If
    '
'    If rsEmp!fpfappl And bEarnedFPFFix <= rsComp!FPFupLimit And bFPF > 0 Then
'    If txtFPF.Text = 0 Then
        If rsEmp!fpfappl And bEarnedFPFFix <= mfPfUpLimit And bFPF > 0 Then
            'txtFPF.Text = rsComp!FPFEmp * bEarned / 100
            'txtFPFAmtComp.Text = rsComp!FPFComp * bEarned / 100
            txtFPF.Text = Round(rsComp!FPFEmp * bFPF / 100, rsComp!PFCurrDec)
            txtFPFAmtComp.Text = Round(rsComp!FPFComp * bFPF / 100, rsComp!PFCurrDec)
        ElseIf rsEmp!fpfappl And bFPF > 0 Then
            txtFPF.Text = Round(rsComp!FPFEmp * mfPfUpLimit / 100, rsComp!PFCurrDec)
            txtFPFAmtComp.Text = Round(rsComp!FPFEmp * mfPfUpLimit / 100, rsComp!PFCurrDec)
    '        txtFPF.Text = Round(rsComp!FPFEmp * rsComp!FPFupLimit / 100, rsComp!PFCurrDec)
    '        txtFPFAmtComp.Text = Round(rsComp!FPFEmp * rsComp!FPFupLimit / 100, rsComp!PFCurrDec)
        Else
            txtFPF.Text = 0
            txtFPFAmtComp.Text = 0
        End If
'    End If
    '
    'If rsEmp!EsicAppl And bEarned <= rsComp!ESICLow Then
    If rsComp.EOF <> True Then
        If rsEmp!ESICappl And bEarnedESICFix <= rsComp!ESICLow And bEsic > 0 Then
            txtEsic.Text = XStd.Round5(rsComp!ESICEmp * bEsic / 100, 2)
            txtEsicComp.Text = XStd.Round5(rsComp!ESICcomp * bEsic / 100, 2)
        Else
            txtEsic.Text = 0
            txtEsicComp.Text = 0
        End If
   
    Else
        If rsEmp!ESICappl And bEsic > 0 Then
            txtEsic.Text = XStd.Round5(rsComp!ESICEmp * bEsic / 100, 2)
            txtEsicComp.Text = XStd.Round5(rsComp!ESICcomp * bEsic / 100, 2)
        Else
            txtEsic.Text = 0
            txtEsicComp.Text = 0
        End If
   
    End If
    '
    If rsComp.State = 1 Then rsComp.Close
    '
    'If rsEmp!pfappl Thens
    'If val(txtProfTax.Text) = 0 Then
    'If mProfCalc Then
        If rsEmp!ProfAppl Then
            txtProfTax.Text = "" 'Add By Jignesh 12-06-2009 Prof.Tax amount not refresh after change pre/absent days.
            If Val(txtProfTax.Text) = 0 Then
        'If mOp = "A" Then
            'txtProfTax.Text = FindPT(bEarned)
                'Add By Jignesh 09-05-2009 P.Tax calculation on state wise
                Dim mStateCode As String
                '''jjjmStateCode = XStd.FieldOfTable("Employee", "StateCode", " EmpID='" & mEmpID & "'", , "T")
                
                txtProfTax.Enabled = True
                'Change By Jignesh 09-05-2009
                'txtProfTax.Text = Round(FindPT(bPT), Xmain.gsCurrDec)
                '''txtProfTax.Text = Round(FindPT(bPT, mStateCode), Xmain.gsCurrDec)
                txtProfTax.Text = Round(FindPT(bPT), Xmain.gsCurrDec)
                
            'txtProfTax.Text = FindPT(bEarnedAmt)
            End If
        Else
            txtProfTax.Enabled = False
            txtProfTax.Text = 0
        End If
    'End If
    'Else
    '    txtProfTax.Text = 0
    'End If
    '== Caclulating TDS Amount
    If rsEmp!tdsappl Then
'''''        txtTDSAmt.Text = mTDS   '   bTDS
'''''        txtTDS.Text = Round(GetTDSAmount(mEmpID, mDate), Xmain.gsCurrDec)
'''''        If val(txtTDS.Text) = 0 Then
'''''            txtTDS.Text = FindTDSAmount(bTDS, mEmpID, mDate, txtProfTax.Text, mOp)
'''''        End If
        txtTDS.Text = mTDS
        txtTDS.Enabled = True
    Else
        txtTDS.Text = 0
        txtTDS.Enabled = False
    End If
    If rsEmp!LWFappl Then
        '''jjjtxtLWF.Text = Round(FindLWF("E", bLWF, mDate), Xmain.gsCurrDec)
        '''jjjtxtLWFComp.Text = Round(FindLWF("C", bLWF, mDate), Xmain.gsCurrDec)
    Else
        txtLWF.Text = 0
        txtLWFComp.Text = 0
    End If
End Sub

'== Calculationg PF,FPF,ESIC,TDS & other values
Private Sub CalAllDedTotal(Optional ByVal mProfCalc As Boolean = True)
    Dim i As Integer
'    Dim rsCompInfo As New ADODB.Recordset
    Dim bEarned As Currency     ' Earned Amount
''''''    Dim bEarnedPFFix As Currency     ' Earned Amount Fixed
''''''    Dim bEarnedFPFFix As Currency     ' Earned Amount Fixed
''''''    Dim bEarnedESICFix As Currency     ' Earned Amount Fixed
''''''    Dim bEarnedTDSFix As Currency     ' Earned Amount Fixed
''''''    Dim bEarnedPTFix As Currency     ' Earned Amount Fixed
''''''    Dim bEarnedLWFFix As Currency     ' Earned Amount Fixed
''''''    'Dim bEarnedCal As Currency     ' Earned Amount Fixed
''''''    'Dim bEarnedAmt As Currency     ' Earned Amount Fixed
''''''
    Dim bPF As Currency         ' Amount on which PF is calculated
''''''    Dim bFPF As Currency        '                 FPF
''''''    Dim bEsic As Currency       '                 ESIC
''''''    Dim bPT As Currency         '                 PT
''''''    Dim bTDS As Currency        '                 TDS
''''''    Dim bLWF As Currency        '                 TDS
''''''    'bTDS = txtAllResult(0).Text
''''''    '== Cheking in allowances
''''''    For i = 0 To txtAllResult.count - 1
''''''        If arAllowPF(i) Then bPF = Round(bPF + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        If arAllowFPF(i) Then bFPF = Round(bFPF + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        If arAllowESIC(i) Then bEsic = Round(bEsic + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        If arAllowTDS(i) Then bTDS = Round(bTDS + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        If arAllowLWF(i) Then bLWF = Round(bLWF + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        If arAllowPT(i) Then bPT = Round(bPT + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        'If i = 0 Then bEarnedAmt = bEarnedAmt + val(txtAllResult(i).Text)
''''''        bEarned = Round(bEarned + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        '
''''''        If arAllowPF(i) And arAllowPFfix(i) Then bEarnedPFFix = Round(bEarnedPFFix + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        If arAllowFPF(i) And arAllowFPFfix(i) Then bEarnedFPFFix = Round(bEarnedFPFFix + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        If arAllowESIC(i) And arAllowESICfix(i) Then bEarnedESICFix = Round(bEarnedESICFix + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        If arAllowTDS(i) And arAllowTDSfix(i) Then bEarnedTDSFix = Round(bEarnedTDSFix + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        If arAllowLWF(i) And arAllowLWFfix(i) Then bEarnedLWFFix = Round(bEarnedLWFFix + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''        If arAllowPT(i) And arAllowPTfix(i) Then bEarnedPTFix = Round(bEarnedPTFix + val(txtAllResult(i).Text), Xmain.gsCurrDec)
''''''    Next i
''''''    '
''''''    '== Checking in deductions
''''''    For i = 0 To txtDedResult.count - 1
''''''        If arDedPF(i) Then bPF = Round(bPF - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If arDedFPF(i) Then bFPF = Round(bFPF - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If arDedESIC(i) Then bEsic = Round(bEsic - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If arDedTDS(i) Then bTDS = Round(bTDS - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If arDedLWF(i) Then bLWF = Round(bLWF - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If arDedPT(i) Then bPT = Round(bPT - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If i <> 0 Then bEarned = Round(bEarned - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        '
''''''        If i <> 0 And arDedPF(i) And arDedPFfix(i) Then bEarnedPFFix = Round(bEarnedPFFix - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If i <> 0 And arDedFPF(i) And arDedFPFfix(i) Then bEarnedFPFFix = Round(bEarnedFPFFix - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If i <> 0 And arDedESIC(i) And arDedESICfix(i) Then bEarnedESICFix = Round(bEarnedESICFix - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If i <> 0 And arDedTDS(i) And arDedTDSfix(i) Then bEarnedTDSFix = Round(bEarnedTDSFix - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If i <> 0 And arDedLWF(i) And arDedLWFfix(i) Then bEarnedLWFFix = Round(bEarnedLWFFix - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''        If i <> 0 And arDedPT(i) And arDedPTfix(i) Then bEarnedPTFix = Round(bEarnedPTFix - val(txtDedResult(i).Text), Xmain.gsCurrDec)
''''''    Next i
''''''    '
''''''    'If arAllowPF(i) Then bEarnedCal = bEarnedCal + bPF
''''''    'If arAllowFPF(i) Then bEarnedCal = bEarnedCal + bFPF
''''''    'If arAllowESIC(i) Then bEarnedCal = bEarnedCal + bEsic
''''''    'If arAllowTDS(i) Then bEarnedCal = bEarnedCal + bTDS
''''''    '
''''''    '== Geting % of PF,FPF,ESIC from company Master & calculationg amount
''''''    If Not Xmain.gsAccess Then rsComp.CursorLocation = adUseClient
''''''    rsComp.Open "select * from TfatCompInfo where code = '" & Xmain.gsCurComp & "'", Xmain.gsnTfat, adOpenKeyset, adLockReadOnly
'''''''    If Not xMain.gsAccess Then rsComp.CursorLocation = adUseClient
'''''''    rsComp.Open "select * from TfatComp where code = '" & xMain.gsCurComp & "'", xMain.gsnTfat, adOpenKeyset, adLockReadOnly
''''''    'If rsEmp!pfappl Then
''''''    If rsEmp!pfappl And bEarnedPFFix <= rsComp!PFupLimit And bPF > 0 Then
''''''        'txtPf.Text = rsComp!PFEmp * bEarned / 100
''''''        'txtPFAmtComp.Text = rsComp!PFComp * bEarned / 100
''''''        txtPf.Text = Round(rsComp!PFEmp * bPF / 100, rsComp!PFCurrDec)
''''''        txtPFAmtComp.Text = Round(rsComp!PFComp * bPF / 100, rsComp!PFCurrDec)
''''''    ElseIf rsEmp!pfappl Then
''''''        txtPf.Text = Round(rsComp!PFEmp * rsComp!PFupLimit / 100, rsComp!PFCurrDec)
''''''        txtPFAmtComp.Text = Round(rsComp!PFComp * rsComp!PFupLimit / 100, rsComp!PFCurrDec)
'''''''        txtPf.Text = 0
'''''''        txtPFAmtComp.Text = 0
''''''    End If
''''''    '
''''''    'If rsEmp!fpfAppl Then
''''''    If rsEmp!fpfappl And bEarnedFPFFix <= rsComp!FPFupLimit And bFPF > 0 Then
''''''        'txtFPF.Text = rsComp!FPFEmp * bEarned / 100
''''''        'txtFPFAmtComp.Text = rsComp!FPFComp * bEarned / 100
''''''        txtFPF.Text = Round(rsComp!FPFEmp * bFPF / 100, rsComp!PFCurrDec)
''''''        txtFPFAmtComp.Text = Round(rsComp!FPFComp * bFPF / 100, rsComp!PFCurrDec)
''''''    ElseIf rsEmp!fpfappl Then
''''''        'txtFPF.Text = rsComp!FPFEmp * bEarned / 100
''''''        'txtFPFAmtComp.Text = rsComp!FPFComp * bEarned / 100
''''''        txtFPF.Text = Round(rsComp!FPFEmp * rsComp!FPFupLimit / 100, rsComp!PFCurrDec)
''''''        txtFPFAmtComp.Text = Round(rsComp!FPFEmp * rsComp!FPFupLimit / 100, rsComp!PFCurrDec)
'''''''        txtFPF.Text = 0
'''''''        txtFPFAmtComp.Text = 0
''''''    End If
''''''    '
''''''    'If rsEmp!EsicAppl And bEarned <= rsComp!ESICLow Then
''''''    If rsEmp!ESICappl And bEarnedESICFix <= rsComp!ESICLow And bEsic > 0 Then
''''''        'txtEsic.Text = rsComp!ESICEmp * bEarned / 100
''''''        'txtEsicComp.Text = rsComp!ESICcomp * bEarned / 100
''''''        txtEsic.Text = XStd.Round5(rsComp!ESICEmp * bEsic / 100, 2)
''''''        txtESICComp.Text = XStd.Round5(rsComp!ESICcomp * bEsic / 100, 2)
''''''    Else
''''''        txtEsic.Text = 0
''''''        txtESICComp.Text = 0
''''''    End If
''''''    '
''''''    If rsComp.State = 1 Then rsComp.Close
''''''    '
''''''    'If rsEmp!pfappl Then
''''''    'If val(txtProfTax.Text) = 0 Then
''''''    If mProfCalc Then
''''''        If rsEmp!ProfAppl Then   'And val(txtProfTax.Text) = 0 Then
''''''        'If mOp = "A" Then
''''''            'txtProfTax.Text = FindPT(bEarned)
''''''            txtProfTax.Enabled = True
''''''            txtProfTax.Text = Round(FindPT(bPT), Xmain.gsCurrDec)
''''''            'txtProfTax.Text = FindPT(bEarnedAmt)
''''''        Else
''''''            txtProfTax.Enabled = False
''''''            txtProfTax.Text = 0
''''''        End If
''''''    End If
''''''    'Else
''''''    '    txtProfTax.Text = 0
''''''    'End If
''''''    '== Caclulating TDS Amount
''''''    If rsEmp!tdsappl Then
''''''       txtTDSAmt.Text = bTDS
''''''       txtTDS.Text = Round(GetTDSAmount(mEmpID, mDate), Xmain.gsCurrDec)
''''''       If val(txtTDS.Text) = 0 Then
''''''          txtTDS.Text = FindTDSAmount(bTDS, mEmpID, mDate, txtProfTax.Text, mOp)
''''''       End If
''''''       txtTDS.Enabled = True
''''''    Else
''''''       txtTDS.Text = 0
''''''       txtTDS.Enabled = False
''''''    End If
''''''    If rsEmp!LWFappl Then
''''''        txtLWF.Text = Round(FindLWF("E", bLWF, mDate), Xmain.gsCurrDec)
''''''        txtLWFComp.Text = Round(FindLWF("C", bLWF, mDate), Xmain.gsCurrDec)
''''''    Else
''''''        txtLWF.Text = 0
''''''        txtLWFComp.Text = 0
''''''    End If
    '== Finding Total
    If mOp <> "V" Then
        txtTotAll.Text = 0
        txtTotDed.Text = 0
        For i = 0 To lblCharges.Count - 1
            If Trim(lblSign(i)) <> "" Then
               txtTotAll.Text = Round(Val(txtTotAll.Text) + Val(txtAllResult(i).Text), Xmain.gsCurrDec)
            End If
        Next
        For i = 1 To lblDeduction.Count - 1
            If Trim(lblSignDed(i)) <> "" Then
               txtTotDed.Text = Round(Val(txtTotDed.Text) + Val(txtDedResult(i).Text), Xmain.gsCurrDec)
            End If
        Next
        txtTotDed.Text = Round(Val(txtTotDed.Text) + Val(txtPf.Text) + Val(txtFPF.Text), Xmain.gsCurrDec)
        txtTotDed.Text = Round(Val(txtTotDed.Text) + Val(txtEsic.Text) + Val(txtLWF.Text) + Val(txtProfTax.Text), Xmain.gsCurrDec)
        txtTotDed.Text = Round(Val(txtTotDed.Text) + Val(txtTDS.Text), Xmain.gsCurrDec)
' deduction will include the loan interest and loan amount deducted -sam
''        txtTotDed.Text = val(txtTotDed.Text) + val(txtLoan.Text)
        txtTotDed.Text = Round(Val(txtTotDed.Text) + Val(txtLoan.Text) + Val(txtLoanInterest.Text), Xmain.gsCurrDec)
    End If
    If gsBalance Then txtTotAll.Text = Round(Val(txtTotAll.Text) + Val(txtBF.Text), Xmain.gsCurrDec)
    txtTotAll.Text = XStd.nFormat(Val(txtTotAll.Text), Xmain.gsCurrDec, False)
    If gsBalance Then
        'bEarned = val(txtTotAll.Text) - Int(txtTotAll.Text)
        'bPF = val(txtTotDed.Text) - Int(txtTotDed.Text)
        'txtCF.Text = IIf(bEarned > bPF, bEarned - bPF, 1 - bPF)
        'txtTotDed.Text = val(txtTotDed.Text) + val(txtCF.Text)
        '
        bEarned = Round(Val(txtTotAll.Text) - Int(txtTotAll.Text), Xmain.gsCurrDec)
        bPF = Round(Val(txtTotDed.Text) - Int(txtTotDed.Text), Xmain.gsCurrDec)
        If bEarned <> bPF Then
           txtCF.Text = (1 - bPF) + bEarned
           If Int((1 - bPF) + bEarned) > 0 Then
              txtCF.Text = Round(Val(txtCF.Text) - Int((1 - bPF) + bEarned), Xmain.gsCurrDec)
           End If
        ElseIf bPF = 0 Then
           txtCF.Text = bEarned
        Else
           txtCF.Text = 0
        End If
        txtTotDed.Text = Round(Val(txtTotDed.Text) + Val(txtCF.Text), Xmain.gsCurrDec)
    End If
    txtTotDed.Text = XStd.nFormat(Val(txtTotDed.Text), Xmain.gsCurrDec, False)
    txtNet.Text = XStd.nFormat(Val(txtTotAll.Text) - Val(txtTotDed.Text), 0, False)
End Sub

Private Sub txtTravel_LostFocus()
    If Val(txtTravel.Text) = 0 Then
       txtTRate.Text = 0
       txtTRate.Enabled = False
    Else
       txtTRate.Enabled = False
    End If
    txtTAmt.Text = Val(txtTravel.Text) * Val(txtTRate.Text)
    CalculateAllValue
End Sub

Private Sub txtTRate_LostFocus()
    txtTAmt.Text = Val(txtTravel.Text) * Val(txtTRate.Text)
    CalculateAllValue
End Sub

Private Sub txtPresent_LostFocus()
    CalculateAllValue
End Sub

Private Sub txtAbsent_LostFocus()
    CalculateAllValue
End Sub

Private Sub txtWH_LostFocus()
    CalculateAllValue
End Sub

Private Sub flxT_LeaveCell()
    With flxT
        For i = 1 To 5
            txtAmount(i).Text = Val(.TextMatrix(1, i)) * Val(.TextMatrix(2, i))
        Next
    End With
    CalculateAllValue
End Sub

Private Sub flxT_EnterCell()
    If mEmpType = 3 Then flxT.Locked = IIf(flxT.Row = 1, True, False)
End Sub

Private Sub chkLoan_Click()
'    CalculateLoan
'    CalculateAllValue
End Sub

'== if Monthly,Hourly emp type Validations for current is > balance then or not
Private Sub flxL_LeaveCell()
'    If mEmpType <> 0 Then
    If flxL.Col = 3 Then
        If Val(flxL.TextMatrix(flxL.Row, 3)) > Val(flxL.TextMatrix(flxL.Row, 2)) Then
            flxL.TextMatrix(flxL.Row, 3) = flxL.TextMatrix(flxL.Row, 2)
        End If
'        End If
        CalculateLeaveDays
        CalculateAllValue
    End If
End Sub

Private Sub flxL_LostFocus()
    If mEmpType <> 0 Then
        If flxL.Col = 3 Then
            If Val(flxL.TextMatrix(flxL.Row, 3)) > Val(flxL.TextMatrix(flxL.Row, 2)) Then
                flxL.TextMatrix(flxL.Row, 3) = flxL.TextMatrix(flxL.Row, 2)
            End If
        End If
        CalculateLeaveDays
        CalculateAllValue
    End If
End Sub

Private Sub txtLoan_Validate(Cancel As Boolean)
    CalculateAllValue
End Sub

'== To add new Bank
'Private Sub cmdbank_Click()
'    frmMaster.Tag = "Bank#Bank#BkCode#Bank"
'    frmMaster.Show vbModal
'    dbcBank.Refresh
'    dbcBank.SetFocus
'End Sub

'''''Private Sub printingdetails()
'''''    flxPayslip.Tag = "RDPayslip"
'''''    Set rsLoanDet = xmain.gsDbDbf.OpenRecordset("select empid,sum(totlnbal) as TotalLnBal from LoanDet where Branch ='" & xMain.gsCurBranch & "' and Deleted =false and DtIssue <= #" + xStd.MmDdYy(!Repdate) + "# group by empid Having empid ='" & Trim(!EmpId) & "';", dbOpenSnapshot, 0, dbPessimistic)
'''''    rsEmp.FindFirst "Empid ='" & Trim(!EmpId) & "'"
'''''    rsbank.FindFirst "BKCode = '" & Trim(!BkCode) & "'"
'''''    rsPost.FindFirst "Postno = '" & Trim(rsEmp!PostNo) & "'"
'''''    rsdept.FindFirst "deptno = '" & Trim(rsEmp!DeptNo) & "'"
'''''    rsCate.FindFirst "cateno = '" & Trim(rsEmp!cateno) & "'"
'''''    rsLoanDet.FindFirst "empid = '" & Trim(!EmpId) & "'"
'''''
'''''    mStr = "SELECT * From EmpallowDeduct "
'''''    mStr = mStr & " WHERE Branch ='" & xMain.gsCurBranch & "' "
'''''    mStr = mStr & " ORDER BY Val(mid(Fld,2));"
'''''    Set rsAllDed = xmain.gsDbDbf.OpenRecordset(mStr, dbOpenSnapshot, dbReadOnly)
'''''
'''''    ' fill details of employee in grid.
'''''    Call PayslipDetails
'''''    FlexGridPrint flxPayslip, "", "", "", 0, True, Array("Monthly", "Bank", "Cate", "Post", "Dept", "Emp", "LoanDet"), rsMonthly, rsbank, rsCate, rsPost, rsdept, rsEmp, rsLoanDet
'''''End Sub

Public Sub PaySlipDetails()
    Dim c As Integer, R As Integer, m As Integer
    Dim rsAllDed As New ADODB.Recordset
    Dim mFld As String, mStr As String
    
    mStr = "SELECT * From EmpallowDeduct "
    mStr = mStr & " WHERE Branch ='" & cBranch & "' "
    If Not Xmain.gsAccess Then
        mStr = mStr & " ORDER BY CAST(subString(Fld,2,Len(Fld))As Integer);"
    Else
        mStr = mStr & " ORDER BY Val(mid(Fld,2));"
    End If
    If Not Xmain.gsAccess Then rsAllDed.CursorLocation = adUseClient
    rsAllDed.Open mStr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly

    ' allowances & deductions of each employee.
    With flxPayslip
        .Redraw = False
        .RowHeightMin = 250
        .Rows = 2: .Clear
        .ColWidth(0) = 3575: .ColWidth(1) = 1500
        .ColWidth(2) = 3580: .ColWidth(3) = 1500
        .TextMatrix(0, 0) = Space(5) & "Earned Basic": .TextMatrix(0, 1) = Format(rsmonthly.Fields("AllAmt1"), "0.00")
        If gsBalance And rsmonthly!BalBf <> 0 Then
           R = 1: c = 0
           .TextMatrix(R, 0) = Space(5) & "Balance B/F"
           .TextMatrix(R, 1) = Format(rsmonthly!BalBf, "0.00")
           .Rows = .Rows + 1
           R = 2: c = 0
        Else
           R = 1: c = 0
        End If
        '
        ' (Type = True) - Allowance
        rsAllDed.Filter = "EmpID = '" & mEmpId & "' AND Category = '" & rsEmp!cateno & "' AND Type = true"
        If rsAllDed.RecordCount > 0 Then
           rsAllDed.MoveFirst
            Do While Not rsAllDed.EOF
                mFld = "AllAmt" & Mid(rsAllDed!Fld, 2) & ""
    '            If rsAllDed!fld <> "V1" And rsAllDed!ToConsider = True Then
                If rsAllDed!Fld <> "V1" And rsAllDed!ToConsider = True And rsAllDed!ToPrint = True Then
                    If gsPrintZero = False Then
                        If Val(rsmonthly.Fields(mFld)) <> 0 Then
                            .TextMatrix(R, c) = Space(5) & rsAllDed!Head
                            .TextMatrix(R, 1) = Format(rsmonthly.Fields(mFld), "0.00")
                            .Rows = .Rows + 1
                            R = R + 1
                        End If
                    Else    ' if all allowances to be shown.
                        .TextMatrix(R, c) = Space(5) & rsAllDed!Head
                        .TextMatrix(R, 1) = Format(rsmonthly.Fields(mFld), "0.00")
                        .Rows = .Rows + 1
                        R = R + 1
                    End If
                End If
                rsAllDed.MoveNext
            Loop
        End If
        rsAllDed.Filter = ""
        ' Fixed Deductions
        m = 0
        R = m
        If rsEmp!pfappl = 1 Then
            m = m + 1
            R = m - 1
            .TextMatrix(R, 2) = Space(10) & "Provident Fund": .TextMatrix(R, 3) = Format(rsmonthly!PFAmtEmp, "0.00")
            R = m
        End If
        '
        If rsEmp!fpfappl = 1 Then
            m = m + 1
            R = m - 1
            If .Rows < m Then .Rows = m
            .TextMatrix(R, 2) = Space(10) & "Family Provident Fund": .TextMatrix(R, 3) = Format(rsmonthly!FpfAmtEmp, "0.00")
            R = m
        End If
        
        If rsEmp!ESICappl = 1 Then
            m = m + 1
            R = m - 1
            If .Rows < m Then .Rows = m
            .TextMatrix(R, 2) = Space(10) & "E.S.I.C.": .TextMatrix(R, 3) = Format(rsmonthly!ESICEmp, "0.00")
            R = m
        End If
        '
        If rsEmp!LWFappl = 1 And Val(rsmonthly!LWFEmp) <> 0 Then
            m = m + 1
            R = m - 1
            If .Rows < m Then .Rows = m
            .TextMatrix(R, 2) = Space(10) & "L.W.F.": .TextMatrix(R, 3) = Format(rsmonthly!LWFEmp, "0.00")
            R = m
        End If
        '
        If rsEmp!ProfAppl = 1 Then
            m = m + 1
            R = m - 1
            If .Rows < m Then .Rows = m
            .TextMatrix(R, 2) = Space(10) & "Profession Tax": .TextMatrix(R, 3) = Format(rsmonthly!Proftax, "0.00")
            R = m
        End If
        '
        If rsEmp!tdsappl = 1 Then
            m = m + 1
            R = m - 1
            If .Rows < m Then .Rows = m
            .TextMatrix(R, 2) = Space(10) & "T.D.S.": .TextMatrix(R, 3) = Format(rsmonthly!TDS, "0.00")
            R = m
        End If
        '
        If Val(rsmonthly!Totln) <> 0 Then
            Dim mX As New ADODB.Recordset, mS As String
            'mX.Open "Select lncode,Amt from LoanRecover where PayDate <= " & xStd.MmDdYy(txtDate.Text) & " And Empid='" & Trim(mEmpId) & "'", xmain.gsDbDbf, adOpenStatic, adLockPessimistic
            If Not Xmain.gsAccess Then mX.CursorLocation = adUseClient
            mX.Open "Select R.lncode, L.loanType, R.Amt from LoanRecover R, Loan L where R.Branch = '" & Xmain.gsCurBranch & "' And R.PayDate <= " & XStd.MMddYY(txtDate.Text) & " And R.Empid='" & Trim(mEmpId) & "' And L.lnCode = R.lnCode And L.Branch = R.Branch ", Xmain.gsDbDbf, adOpenStatic, adLockPessimistic
            Do While Not mX.EOF
                m = m + 1
                R = m - 1
                If .Rows < m Then .Rows = m
                mS = mX!LoanType
                'ms = ""
                'Select Case mX!Lncode
                'Case "000003"
                '    ms = "Company Loan"
                'Case "000002"
                '    ms = "Bank Loan"
                'Case "000001"
                '    ms = "Other Loan"
                'Case "000004"
                '    ms = "LIC"
                'End Select
                .TextMatrix(R, 2) = Space(10) & mS: .TextMatrix(R, 3) = Format(mX!Amt, "0.00")
                R = m
                mX.MoveNext
            Loop
            mX.Close
            Set mX = Nothing
        End If
        '
        ' one row added to insert the loan interest.
        If Val(rsmonthly!LoanInterest) <> 0 Then
            m = m + 1
            R = m - 1
            If .Rows < m Then .Rows = m
            .TextMatrix(R, 2) = Space(10) & "Loan Interest": .TextMatrix(R, 3) = Format(rsmonthly!LoanInterest, "0.00")
            R = m
        End If
        c = 2
        '
        ' (Type = False) - Deduction
        rsAllDed.Filter = "EmpID = '" & mEmpId & "' AND Category = '" & rsEmp!cateno & "' AND Type = False"
        If rsAllDed.RecordCount > 0 Then
           rsAllDed.MoveFirst
            Do While Not rsAllDed.EOF
    '            If rsAllDed!fld <> "V1" And rsAllDed!ToConsider = True Then
                If rsAllDed!Fld <> "V1" And rsAllDed!ToConsider = True And rsAllDed!ToPrint = True Then
                    mFld = "DedAmt" & Mid(rsAllDed!Fld, 2) & ""
                    If gsPrintZero = False Then
                        If Val(rsmonthly.Fields(mFld)) <> 0 Then
                            m = m + 1
                            R = m - 1
                            If .Rows < m Then .Rows = m
                            'If .Rows < r + 1 Then .Rows = r + 1
                            .TextMatrix(R, c) = Space(10) & rsAllDed!Head
                            .TextMatrix(R, 3) = Format(rsmonthly.Fields(mFld), "0.00")
                            'r = r + 1
                            R = m
                        End If
                    Else ' if all deductions to be shown.
                        m = m + 1
                        R = m - 1
                        If .Rows < m Then .Rows = m
                        'If .Rows < r + 1 Then .Rows = r + 1
                        .TextMatrix(R, c) = Space(10) & rsAllDed!Head
                        .TextMatrix(R, 3) = Format(rsmonthly.Fields(mFld), "0.00")
                        'r = r + 1
                        R = m
                    End If
                End If
                rsAllDed.MoveNext
            Loop
        End If
        rsAllDed.Filter = ""
        If gsBalance And rsmonthly!BalCf <> 0 Then
            m = m + 1
            R = m - 1
            If .Rows < m Then .Rows = m
            .TextMatrix(R, c) = Space(10) & "Balance C/F"
            .TextMatrix(R, 3) = Format(rsmonthly!BalCf, "0.00")
            R = m
        End If
        '
        .ColAlignment(0) = flexAlignLeftCenter: .ColAlignment(1) = flexAlignRightCenter
        .ColAlignment(2) = flexAlignLeftCenter: .ColAlignment(3) = flexAlignRightCenter
        ' remove last row
        For R = .Rows - 1 To 1 Step -1
            If (Trim(.TextMatrix(R, 0)) = "" And Trim(.TextMatrix(R, 2)) = "") Then .RemoveItem (R)
        Next R
        .Redraw = True
    End With
End Sub

Private Function BFLastCf() As Currency
    Dim rsBF As New ADODB.Recordset
    BFLastCf = 0
    If rsBF.State = adStateOpen Then rsBF.Close
    rsBF.CursorLocation = adUseClient
    rsBF.Open rsmonthly.Source, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
    rsBF.Filter = "SalType = '" & cSalType & "' And MonDate <'" & MMddYY(CDate(mDate)) & "' And empid = '" & Trim(mEmpId) & "'"
    rsBF.Sort = "MonDate"
    If rsBF.RecordCount > 0 Then rsBF.MoveLast: BFLastCf = rsBF!BalCf
    If rsBF.State = adStateOpen Then rsBF.Close
    Set rsBF = Nothing
End Function

Private Sub ExecutePostSave()
    'Add By Jignesh 05-06-2009
    'mStr = "update employee set accno=EmpID where empid='~EMPID'^Select '~EMPID'as EmpID,'~MONTH' as month,'~YEAR' as year into abcdef^"
    Dim mArr() As String, mCN As Integer, mStr As String
    mStr = UCase(Xmain.ReadFile(Xmain.gsAppPath + "\TfatHRMPOSTSAVE.Inf"))
    If mStr = "" Then Exit Sub
    mArr = Split(mStr, "^")
    For mCN = 0 To UBound(mArr)
        mStr = Trim(mArr(mCN))
        If mStr <> "" Then
            mStr = Replace(mStr, "~EMPID", mEmpId)
            mStr = Replace(mStr, "~MONTH", dbcMonth.Text)
            mStr = Replace(mStr, "~YEAR", dbcYr.Text)
            On Error GoTo mError
            Xmain.gsDbDbf.Execute mStr
mError:
            Err.Clear
        End If
    Next
End Sub

'Transform Sum(Days) Select empid from monthlyleave  where MonDate = #31/10/2001#  group by  empid  Pivot  type

Private Function FindPT(mPFAble As Currency) As Currency
    FindPT = Val(FindValue("select IsNull(profamt,0) from pfmaster where  lowpf<=" + CStr(mPFAble) + " and highpf>=" + CStr(mPFAble)))
End Function

