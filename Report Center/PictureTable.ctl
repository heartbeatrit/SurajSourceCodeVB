VERSION 5.00
Begin VB.UserControl PictureTable 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   11505
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12360
   ScaleHeight     =   11505
   ScaleWidth      =   12360
   Begin VB.Frame FrameTable 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   14505
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   17535
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   60
         Left            =   5640
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   237
         Top             =   9960
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   60
            Left            =   600
            TabIndex        =   301
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   60
            Left            =   120
            TabIndex        =   240
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   60
            Left            =   0
            TabIndex        =   239
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   60
            Left            =   0
            TabIndex        =   238
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   59
         Left            =   4560
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   233
         Top             =   9960
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   59
            Left            =   600
            TabIndex        =   300
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   59
            Left            =   0
            TabIndex        =   236
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   59
            Left            =   0
            TabIndex        =   235
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   59
            Left            =   120
            TabIndex        =   234
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   58
         Left            =   3480
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   229
         Top             =   9960
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   58
            Left            =   600
            TabIndex        =   299
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   58
            Left            =   0
            TabIndex        =   232
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   58
            Left            =   0
            TabIndex        =   231
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   58
            Left            =   120
            TabIndex        =   230
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   57
         Left            =   2400
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   225
         Top             =   9960
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   57
            Left            =   600
            TabIndex        =   298
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   57
            Left            =   0
            TabIndex        =   228
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   57
            Left            =   0
            TabIndex        =   227
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   57
            Left            =   120
            TabIndex        =   226
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   56
         Left            =   1320
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   221
         Top             =   9960
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   56
            Left            =   600
            TabIndex        =   297
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   56
            Left            =   0
            TabIndex        =   224
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   56
            Left            =   0
            TabIndex        =   223
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   56
            Left            =   120
            TabIndex        =   222
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   55
         Left            =   240
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   217
         Top             =   9960
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   55
            Left            =   600
            TabIndex        =   296
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   55
            Left            =   120
            TabIndex        =   220
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   55
            Left            =   0
            TabIndex        =   219
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   55
            Left            =   0
            TabIndex        =   218
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   54
         Left            =   5640
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   213
         Top             =   8880
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   54
            Left            =   600
            TabIndex        =   295
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   54
            Left            =   120
            TabIndex        =   216
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   54
            Left            =   0
            TabIndex        =   215
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   54
            Left            =   0
            TabIndex        =   214
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   53
         Left            =   4560
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   209
         Top             =   8880
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   53
            Left            =   600
            TabIndex        =   294
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   53
            Left            =   0
            TabIndex        =   212
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   53
            Left            =   0
            TabIndex        =   211
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   53
            Left            =   120
            TabIndex        =   210
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   52
         Left            =   3480
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   205
         Top             =   8880
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   52
            Left            =   600
            TabIndex        =   293
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   52
            Left            =   0
            TabIndex        =   208
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   52
            Left            =   0
            TabIndex        =   207
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   52
            Left            =   120
            TabIndex        =   206
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   51
         Left            =   2400
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   201
         Top             =   8880
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   51
            Left            =   600
            TabIndex        =   292
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   51
            Left            =   0
            TabIndex        =   204
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   51
            Left            =   0
            TabIndex        =   203
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   51
            Left            =   120
            TabIndex        =   202
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   50
         Left            =   1320
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   197
         Top             =   8880
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   50
            Left            =   600
            TabIndex        =   291
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   50
            Left            =   0
            TabIndex        =   200
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   50
            Left            =   0
            TabIndex        =   199
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   50
            Left            =   120
            TabIndex        =   198
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   49
         Left            =   240
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   193
         Top             =   8880
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   49
            Left            =   600
            TabIndex        =   290
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   49
            Left            =   120
            TabIndex        =   196
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   49
            Left            =   0
            TabIndex        =   195
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   49
            Left            =   0
            TabIndex        =   194
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   48
         Left            =   5640
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   189
         Top             =   7800
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   48
            Left            =   600
            TabIndex        =   289
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   48
            Left            =   120
            TabIndex        =   192
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   48
            Left            =   0
            TabIndex        =   191
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   48
            Left            =   0
            TabIndex        =   190
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   47
         Left            =   4560
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   185
         Top             =   7800
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   47
            Left            =   600
            TabIndex        =   288
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   47
            Left            =   0
            TabIndex        =   188
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   47
            Left            =   0
            TabIndex        =   187
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   47
            Left            =   120
            TabIndex        =   186
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   46
         Left            =   3480
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   181
         Top             =   7800
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   46
            Left            =   600
            TabIndex        =   287
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   46
            Left            =   0
            TabIndex        =   184
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   46
            Left            =   0
            TabIndex        =   183
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   46
            Left            =   120
            TabIndex        =   182
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   45
         Left            =   2400
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   177
         Top             =   7800
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   45
            Left            =   600
            TabIndex        =   286
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   45
            Left            =   0
            TabIndex        =   180
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   45
            Left            =   0
            TabIndex        =   179
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   45
            Left            =   120
            TabIndex        =   178
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   44
         Left            =   1320
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   173
         Top             =   7800
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   44
            Left            =   600
            TabIndex        =   285
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   44
            Left            =   0
            TabIndex        =   176
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   44
            Left            =   0
            TabIndex        =   175
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   44
            Left            =   120
            TabIndex        =   174
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   43
         Left            =   240
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   169
         Top             =   7800
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   43
            Left            =   600
            TabIndex        =   284
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   43
            Left            =   120
            TabIndex        =   172
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   43
            Left            =   0
            TabIndex        =   171
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   43
            Left            =   0
            TabIndex        =   170
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   42
         Left            =   5640
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   165
         Top             =   6720
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   42
            Left            =   600
            TabIndex        =   283
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   42
            Left            =   120
            TabIndex        =   168
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   42
            Left            =   0
            TabIndex        =   167
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   42
            Left            =   0
            TabIndex        =   166
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   41
         Left            =   4560
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   161
         Top             =   6720
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   41
            Left            =   600
            TabIndex        =   282
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   41
            Left            =   0
            TabIndex        =   164
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   41
            Left            =   0
            TabIndex        =   163
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   41
            Left            =   120
            TabIndex        =   162
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   40
         Left            =   3480
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   157
         Top             =   6720
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   40
            Left            =   600
            TabIndex        =   281
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   40
            Left            =   0
            TabIndex        =   160
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   40
            Left            =   0
            TabIndex        =   159
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   40
            Left            =   120
            TabIndex        =   158
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   39
         Left            =   2400
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   153
         Top             =   6720
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   39
            Left            =   600
            TabIndex        =   280
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   39
            Left            =   0
            TabIndex        =   156
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   39
            Left            =   0
            TabIndex        =   155
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   39
            Left            =   120
            TabIndex        =   154
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   38
         Left            =   1320
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   149
         Top             =   6720
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   38
            Left            =   600
            TabIndex        =   279
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   38
            Left            =   0
            TabIndex        =   152
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   38
            Left            =   0
            TabIndex        =   151
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   38
            Left            =   120
            TabIndex        =   150
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   37
         Left            =   240
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   145
         Top             =   6720
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   37
            Left            =   600
            TabIndex        =   278
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   37
            Left            =   120
            TabIndex        =   148
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   37
            Left            =   0
            TabIndex        =   147
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   37
            Left            =   0
            TabIndex        =   146
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   36
         Left            =   5640
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   141
         Top             =   5640
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   36
            Left            =   600
            TabIndex        =   277
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   36
            Left            =   120
            TabIndex        =   144
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   36
            Left            =   0
            TabIndex        =   143
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   36
            Left            =   0
            TabIndex        =   142
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   35
         Left            =   4560
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   137
         Top             =   5640
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   35
            Left            =   600
            TabIndex        =   276
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   35
            Left            =   0
            TabIndex        =   140
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   35
            Left            =   0
            TabIndex        =   139
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   35
            Left            =   120
            TabIndex        =   138
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   34
         Left            =   3480
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   133
         Top             =   5640
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   34
            Left            =   600
            TabIndex        =   275
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   34
            Left            =   0
            TabIndex        =   136
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   34
            Left            =   0
            TabIndex        =   135
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   34
            Left            =   120
            TabIndex        =   134
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   33
         Left            =   2400
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   129
         Top             =   5640
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   33
            Left            =   600
            TabIndex        =   274
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   33
            Left            =   0
            TabIndex        =   132
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   33
            Left            =   0
            TabIndex        =   131
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   33
            Left            =   120
            TabIndex        =   130
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   32
         Left            =   1320
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   125
         Top             =   5640
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   32
            Left            =   600
            TabIndex        =   273
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   32
            Left            =   0
            TabIndex        =   128
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   32
            Left            =   0
            TabIndex        =   127
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   32
            Left            =   120
            TabIndex        =   126
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   31
         Left            =   240
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   121
         Top             =   5640
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   31
            Left            =   600
            TabIndex        =   272
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   31
            Left            =   120
            TabIndex        =   124
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   31
            Left            =   0
            TabIndex        =   123
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   31
            Left            =   0
            TabIndex        =   122
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   30
         Left            =   5640
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   117
         Top             =   4560
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   30
            Left            =   600
            TabIndex        =   271
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   30
            Left            =   120
            TabIndex        =   120
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   30
            Left            =   0
            TabIndex        =   119
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   30
            Left            =   0
            TabIndex        =   118
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   29
         Left            =   4560
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   113
         Top             =   4560
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   29
            Left            =   600
            TabIndex        =   270
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   29
            Left            =   0
            TabIndex        =   116
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   29
            Left            =   0
            TabIndex        =   115
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   29
            Left            =   120
            TabIndex        =   114
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   28
         Left            =   3480
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   109
         Top             =   4560
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   28
            Left            =   600
            TabIndex        =   269
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   28
            Left            =   0
            TabIndex        =   112
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   28
            Left            =   0
            TabIndex        =   111
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   28
            Left            =   120
            TabIndex        =   110
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   27
         Left            =   2400
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   105
         Top             =   4560
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   27
            Left            =   600
            TabIndex        =   268
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   27
            Left            =   0
            TabIndex        =   108
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   27
            Left            =   0
            TabIndex        =   107
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   27
            Left            =   120
            TabIndex        =   106
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   26
         Left            =   1320
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   101
         Top             =   4560
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   26
            Left            =   600
            TabIndex        =   267
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   26
            Left            =   0
            TabIndex        =   104
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   26
            Left            =   0
            TabIndex        =   103
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   26
            Left            =   120
            TabIndex        =   102
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   25
         Left            =   240
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   97
         Top             =   4560
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   25
            Left            =   600
            TabIndex        =   266
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   25
            Left            =   120
            TabIndex        =   100
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   25
            Left            =   0
            TabIndex        =   99
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   25
            Left            =   0
            TabIndex        =   98
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   24
         Left            =   5640
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   93
         Top             =   3480
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   24
            Left            =   600
            TabIndex        =   265
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   24
            Left            =   120
            TabIndex        =   96
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   24
            Left            =   0
            TabIndex        =   95
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   24
            Left            =   0
            TabIndex        =   94
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   23
         Left            =   4560
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   89
         Top             =   3480
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   23
            Left            =   480
            TabIndex        =   264
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   23
            Left            =   0
            TabIndex        =   92
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   23
            Left            =   0
            TabIndex        =   91
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   23
            Left            =   120
            TabIndex        =   90
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   22
         Left            =   3480
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   85
         Top             =   3480
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   22
            Left            =   600
            TabIndex        =   263
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   22
            Left            =   0
            TabIndex        =   88
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   22
            Left            =   0
            TabIndex        =   87
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   22
            Left            =   120
            TabIndex        =   86
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   21
         Left            =   2400
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   81
         Top             =   3480
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   21
            Left            =   600
            TabIndex        =   262
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   21
            Left            =   0
            TabIndex        =   84
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   21
            Left            =   0
            TabIndex        =   83
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   21
            Left            =   120
            TabIndex        =   82
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   20
         Left            =   1320
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   77
         Top             =   3480
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   20
            Left            =   600
            TabIndex        =   261
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   20
            Left            =   0
            TabIndex        =   80
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   20
            Left            =   0
            TabIndex        =   79
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   20
            Left            =   120
            TabIndex        =   78
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   19
         Left            =   240
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   73
         Top             =   3480
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   19
            Left            =   600
            TabIndex        =   260
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   19
            Left            =   120
            TabIndex        =   76
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   19
            Left            =   0
            TabIndex        =   75
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   19
            Left            =   0
            TabIndex        =   74
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   18
         Left            =   5640
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   69
         Top             =   2400
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   18
            Left            =   600
            TabIndex        =   259
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   18
            Left            =   120
            TabIndex        =   72
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   18
            Left            =   0
            TabIndex        =   71
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   18
            Left            =   0
            TabIndex        =   70
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   17
         Left            =   4560
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   65
         Top             =   2400
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   17
            Left            =   600
            TabIndex        =   258
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   17
            Left            =   0
            TabIndex        =   68
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   17
            Left            =   0
            TabIndex        =   67
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   17
            Left            =   120
            TabIndex        =   66
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   16
         Left            =   3480
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   61
         Top             =   2400
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   16
            Left            =   600
            TabIndex        =   257
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   16
            Left            =   0
            TabIndex        =   64
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   16
            Left            =   0
            TabIndex        =   63
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   16
            Left            =   120
            TabIndex        =   62
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   15
         Left            =   2400
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   57
         Top             =   2400
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   15
            Left            =   600
            TabIndex        =   256
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   15
            Left            =   0
            TabIndex        =   60
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   15
            Left            =   0
            TabIndex        =   59
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   15
            Left            =   120
            TabIndex        =   58
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   14
         Left            =   1320
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   53
         Top             =   2400
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   14
            Left            =   600
            TabIndex        =   255
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   14
            Left            =   0
            TabIndex        =   56
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   14
            Left            =   0
            TabIndex        =   55
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   14
            Left            =   120
            TabIndex        =   54
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   13
         Left            =   240
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   49
         Top             =   2400
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   13
            Left            =   600
            TabIndex        =   254
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   13
            Left            =   120
            TabIndex        =   52
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   13
            Left            =   0
            TabIndex        =   51
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   13
            Left            =   0
            TabIndex        =   50
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   12
         Left            =   5640
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   45
         Top             =   1320
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   12
            Left            =   600
            TabIndex        =   253
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   12
            Left            =   120
            TabIndex        =   48
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   12
            Left            =   0
            TabIndex        =   47
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   12
            Left            =   0
            TabIndex        =   46
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   11
         Left            =   4560
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   41
         Top             =   1320
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   11
            Left            =   600
            TabIndex        =   252
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   11
            Left            =   0
            TabIndex        =   44
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   11
            Left            =   0
            TabIndex        =   43
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   11
            Left            =   120
            TabIndex        =   42
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   10
         Left            =   3480
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   37
         Top             =   1320
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   10
            Left            =   600
            TabIndex        =   251
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   10
            Left            =   120
            TabIndex        =   40
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   10
            Left            =   0
            TabIndex        =   39
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   10
            Left            =   120
            TabIndex        =   38
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   9
         Left            =   2400
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   33
         Top             =   1320
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   9
            Left            =   600
            TabIndex        =   250
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   9
            Left            =   0
            TabIndex        =   36
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   9
            Left            =   0
            TabIndex        =   35
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   9
            Left            =   120
            TabIndex        =   34
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   8
         Left            =   1320
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   29
         Top             =   1320
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   8
            Left            =   600
            TabIndex        =   249
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   8
            Left            =   0
            TabIndex        =   32
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   8
            Left            =   0
            TabIndex        =   31
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   8
            Left            =   120
            TabIndex        =   30
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   7
         Left            =   240
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   25
         Top             =   1320
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   7
            Left            =   600
            TabIndex        =   248
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   7
            Left            =   120
            TabIndex        =   28
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   7
            Left            =   0
            TabIndex        =   27
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   7
            Left            =   0
            TabIndex        =   26
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   6
         Left            =   5640
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   21
         Top             =   240
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   6
            Left            =   600
            TabIndex        =   247
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   6
            Left            =   0
            TabIndex        =   24
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   6
            Left            =   0
            TabIndex        =   23
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   6
            Left            =   120
            TabIndex        =   22
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   5
         Left            =   4560
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   17
         Top             =   240
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   5
            Left            =   600
            TabIndex        =   246
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   5
            Left            =   120
            TabIndex        =   20
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   5
            Left            =   0
            TabIndex        =   19
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   5
            Left            =   0
            TabIndex        =   18
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   4
         Left            =   3480
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   13
         Top             =   240
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   4
            Left            =   600
            TabIndex        =   245
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   4
            Left            =   120
            TabIndex        =   16
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   4
            Left            =   0
            TabIndex        =   15
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   4
            Left            =   0
            TabIndex        =   14
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   3
         Left            =   2400
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   9
         Top             =   240
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   3
            Left            =   600
            TabIndex        =   244
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   3
            Left            =   120
            TabIndex        =   12
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   3
            Left            =   0
            TabIndex        =   11
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   3
            Left            =   0
            TabIndex        =   10
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   2
         Left            =   1320
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   5
         Top             =   240
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   2
            Left            =   600
            TabIndex        =   243
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   2
            Left            =   120
            TabIndex        =   8
            Top             =   40
            Width           =   735
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   2
            Left            =   0
            TabIndex        =   7
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   2
            Left            =   0
            TabIndex        =   6
            Top             =   720
            Width           =   975
         End
      End
      Begin VB.PictureBox PictTable 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H80000008&
         Height          =   975
         Index           =   1
         Left            =   240
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   1
         Top             =   240
         Width           =   975
         Begin VB.Label lblSitCapacity 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Index           =   1
            Left            =   600
            TabIndex        =   241
            Top             =   720
            Width           =   255
         End
         Begin VB.Label lblKotNo 
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   1
            Left            =   0
            TabIndex        =   4
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblKotTime 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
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
            Index           =   1
            Left            =   0
            TabIndex        =   3
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblTable 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   1
            Left            =   120
            TabIndex        =   2
            Top             =   40
            Width           =   735
         End
      End
      Begin VB.Label lblSitCapacity 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   242
         Top             =   0
         Width           =   255
      End
      Begin VB.Line Line4 
         X1              =   120
         X2              =   120
         Y1              =   0
         Y2              =   15000
      End
      Begin VB.Line Line5 
         X1              =   120
         X2              =   12360
         Y1              =   120
         Y2              =   120
      End
   End
End
Attribute VB_Name = "PictureTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
    Public mTable As String
    Public Event Click()

Private Sub lblKotNo_Click(Index As Integer)
    PictTable_Click Index
End Sub

Private Sub lblKotTime_Click(Index As Integer)
    PictTable_Click Index
End Sub

Private Sub lblTable_Click(Index As Integer)
    PictTable_Click Index
End Sub

Private Sub PictTable_Click(Index As Integer)
    If PictTable(Index).Tag <> "" Then
        mTable = ""
    ElseIf PictTable(Index).Tag = "" Then
        mTable = lblTable(Index).Caption
    End If
    RaiseEvent Click
End Sub

Public Sub FetchTable(mDate As String)
    Dim mStore As String
    Dim i As Integer
    For i = 1 To 60
        PictTable(i).Visible = False
    Next
    
    Dim rsTable As New ADODB.Recordset
    OpenRsView rsTable, "TableMaster", , " Top 60 Code,Location,Capacity", , " Cast(Code as Money)"
    If rsTable.RecordCount > 0 Then
        Dim mPos As Integer
        rsTable.MoveFirst
        i = 1
        Do While rsTable.EOF = False
            PictTable(i).Visible = True
            lblTable(i).Caption = rsTable!Code
            lblTable(i).Tag = "V"
            lblSitCapacity(i).Caption = rsTable!Capacity
            
            If FindData("openTables", "TableCode", "TableCode='" + rsTable!Code + "' And DocDate='" + mDate + "' And Store='" + rsTable!Location + "'") = rsTable!Code Then
                PictTable(i).BackColor = vbYellow
                lblKotTime(i).Caption = FindData("openTables", "DocTime+'   '+Ltrim(Rtrim(Str(Px)))", "TableCode='" + rsTable!Code + "' And DocDate='" + mDate + "' And Store='" + rsTable!Location + "'")
                lblKotNo(i).Caption = FindData("Kot", "Srl", "TableCode='" + rsTable!Code + "' And DocDate='" + mDate + "' And Store='" + rsTable!Location + "' order by TouchValue")
            ElseIf FindData("rSales", "TableCode", "TableCode='" + rsTable!Code + "' And DocDate='" + mDate + "' And Store='" + rsTable!Location + "' And Status<>'S'") = rsTable!Code Then
                PictTable(i).BackColor = &HFFFFC0
                lblKotTime(i).Caption = FindData("rSales", "BillAmount", "TableCode='" + rsTable!Code + "' And DocDate='" + mDate + "' And Store='" + rsTable!Location + "' And Status<>'S'", "N")
                lblKotNo(i).Visible = False
            Else
                PictTable(i).BackColor = vbWhite
                If mPos = 0 Then mPos = Round((PictTable(i).Height - lblTable(i).Height) / 2, 0)
                lblTable(i).Top = mPos
                lblKotNo(i).Visible = False
                lblTable(i).Tag = ""
                lblSitCapacity(i).Caption = rsTable!Capacity
            End If
            
            i = i + 1
            rsTable.MoveNext
        Loop
    End If
    rsTable.Close
End Sub
