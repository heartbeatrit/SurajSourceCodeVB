VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form Form1 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Form1"
   ClientHeight    =   3030
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   3030
   ScaleWidth      =   4560
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdPurch 
      Caption         =   "Purchase"
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   2415
   End
   Begin VB.PictureBox PicPurch 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   8925
      Left            =   120
      ScaleHeight     =   8895
      ScaleWidth      =   15495
      TabIndex        =   0
      Top             =   720
      Width           =   15525
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridPo 
         Height          =   4575
         Left            =   0
         TabIndex        =   1
         Top             =   1920
         Width           =   13935
         _ExtentX        =   24580
         _ExtentY        =   8070
         _Version        =   393216
         BackColor       =   16777152
         RowHeightMin    =   450
         BackColorFixed  =   16777215
         ForeColorFixed  =   16711680
         BackColorSel    =   16744576
         BackColorBkg    =   16777215
         GridColor       =   8388608
         GridColorFixed  =   0
         GridLinesFixed  =   5
         GridLinesUnpopulated=   1
         MergeCells      =   1
         AllowUserResizing=   3
         BorderStyle     =   0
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
         _Band(0).TextStyleBand=   0
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridINdent 
         Height          =   4575
         Left            =   0
         TabIndex        =   2
         Top             =   0
         Width           =   13935
         _ExtentX        =   24580
         _ExtentY        =   8070
         _Version        =   393216
         BackColor       =   12648384
         RowHeightMin    =   450
         BackColorFixed  =   16777215
         ForeColorFixed  =   16711680
         BackColorBkg    =   16777215
         GridColor       =   8388608
         GridColorFixed  =   4210816
         GridLinesFixed  =   1
         GridLinesUnpopulated=   1
         MergeCells      =   1
         AllowUserResizing=   3
         BorderStyle     =   0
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
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   2
         _Band(0).TextStyleBand=   0
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridGRN 
         Height          =   4575
         Left            =   0
         TabIndex        =   3
         Top             =   6600
         Width           =   13935
         _ExtentX        =   24580
         _ExtentY        =   8070
         _Version        =   393216
         BackColor       =   12648384
         RowHeightMin    =   450
         BackColorFixed  =   16777215
         ForeColorFixed  =   16711680
         BackColorSel    =   16744576
         BackColorBkg    =   16777215
         GridColor       =   8388608
         GridColorFixed  =   0
         GridLinesFixed  =   5
         GridLinesUnpopulated=   1
         MergeCells      =   1
         AllowUserResizing=   3
         BorderStyle     =   0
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
         _Band(0).TextStyleBand=   0
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
