VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRepOpt 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8085
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9285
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
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8085
   ScaleWidth      =   9285
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDiscard 
      Caption         =   "&Discard"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   7560
      TabIndex        =   189
      Top             =   7320
      Width           =   1455
   End
   Begin VB.CommandButton cmdAccept 
      Caption         =   "&Accept"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   5880
      TabIndex        =   188
      Top             =   7320
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6615
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   8295
      Begin VB.Frame FrameRep 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   30120
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   8055
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   0
            Left            =   1320
            Sorted          =   -1  'True
            TabIndex        =   99
            Top             =   2760
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   1
            Left            =   1320
            Sorted          =   -1  'True
            TabIndex        =   98
            Top             =   2400
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   2
            Left            =   1080
            Sorted          =   -1  'True
            TabIndex        =   97
            Top             =   3720
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   3
            Left            =   1320
            Sorted          =   -1  'True
            TabIndex        =   96
            Top             =   3120
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   4
            Left            =   2400
            Sorted          =   -1  'True
            TabIndex        =   95
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   5
            Left            =   2040
            Sorted          =   -1  'True
            TabIndex        =   94
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   6
            Left            =   2520
            Sorted          =   -1  'True
            TabIndex        =   93
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   7
            Left            =   1920
            Sorted          =   -1  'True
            TabIndex        =   92
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   8
            Left            =   2280
            Sorted          =   -1  'True
            TabIndex        =   91
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   9
            Left            =   2040
            Sorted          =   -1  'True
            TabIndex        =   90
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   10
            Left            =   1920
            Sorted          =   -1  'True
            TabIndex        =   89
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   11
            Left            =   2040
            Sorted          =   -1  'True
            TabIndex        =   88
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   12
            Left            =   2160
            Sorted          =   -1  'True
            TabIndex        =   87
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   13
            Left            =   1920
            Sorted          =   -1  'True
            TabIndex        =   86
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   14
            Left            =   3360
            Sorted          =   -1  'True
            TabIndex        =   85
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   15
            Left            =   1920
            Sorted          =   -1  'True
            TabIndex        =   84
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   16
            Left            =   1920
            Sorted          =   -1  'True
            TabIndex        =   83
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   17
            Left            =   1920
            Sorted          =   -1  'True
            TabIndex        =   82
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   18
            Left            =   1680
            Sorted          =   -1  'True
            TabIndex        =   81
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   19
            Left            =   1920
            Sorted          =   -1  'True
            TabIndex        =   80
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   20
            Left            =   2400
            Sorted          =   -1  'True
            TabIndex        =   79
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   21
            Left            =   2400
            Sorted          =   -1  'True
            TabIndex        =   78
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   22
            Left            =   1680
            Sorted          =   -1  'True
            TabIndex        =   77
            Top             =   0
            Visible         =   0   'False
            Width           =   5000
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   23
            Left            =   2400
            Sorted          =   -1  'True
            TabIndex        =   76
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   24
            Left            =   2400
            Sorted          =   -1  'True
            TabIndex        =   75
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   25
            Left            =   1920
            Sorted          =   -1  'True
            TabIndex        =   74
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   26
            Left            =   2640
            Sorted          =   -1  'True
            TabIndex        =   73
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   27
            Left            =   1800
            Sorted          =   -1  'True
            TabIndex        =   72
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   28
            Left            =   1680
            Sorted          =   -1  'True
            TabIndex        =   71
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   29
            Left            =   2280
            Sorted          =   -1  'True
            TabIndex        =   70
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   30
            Left            =   2280
            Sorted          =   -1  'True
            TabIndex        =   69
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   31
            Left            =   2040
            Sorted          =   -1  'True
            TabIndex        =   68
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   32
            Left            =   2160
            Sorted          =   -1  'True
            TabIndex        =   67
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   33
            Left            =   2160
            Sorted          =   -1  'True
            TabIndex        =   66
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   34
            Left            =   2520
            Sorted          =   -1  'True
            TabIndex        =   65
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   35
            Left            =   3480
            Sorted          =   -1  'True
            TabIndex        =   64
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   36
            Left            =   2040
            Sorted          =   -1  'True
            TabIndex        =   63
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   37
            Left            =   2280
            Sorted          =   -1  'True
            TabIndex        =   62
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   38
            Left            =   2280
            Sorted          =   -1  'True
            TabIndex        =   61
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   39
            Left            =   2640
            Sorted          =   -1  'True
            TabIndex        =   60
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   40
            Left            =   3360
            Sorted          =   -1  'True
            TabIndex        =   59
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   41
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   58
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   42
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   57
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   43
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   56
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   44
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   55
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   45
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   54
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   46
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   53
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   47
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   52
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   48
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   51
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   49
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   50
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ComboBox cmbData 
            Height          =   360
            Index           =   50
            Left            =   0
            Sorted          =   -1  'True
            TabIndex        =   49
            Top             =   0
            Visible         =   0   'False
            Width           =   6015
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            DataMember      =   " "
            Height          =   1380
            Index           =   0
            Left            =   2280
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   48
            Top             =   1200
            Visible         =   0   'False
            Width           =   4935
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   1
            Left            =   3720
            Style           =   1  'Checkbox
            TabIndex        =   47
            Top             =   1080
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   2
            Left            =   4200
            Style           =   1  'Checkbox
            TabIndex        =   46
            Top             =   1320
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   3
            Left            =   4560
            Style           =   1  'Checkbox
            TabIndex        =   45
            Top             =   1320
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   4
            Left            =   4560
            Style           =   1  'Checkbox
            TabIndex        =   44
            Top             =   1080
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   5
            Left            =   6240
            Style           =   1  'Checkbox
            TabIndex        =   43
            Top             =   1680
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   6
            Left            =   5880
            Style           =   1  'Checkbox
            TabIndex        =   42
            Top             =   2040
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   7
            Left            =   4800
            Style           =   1  'Checkbox
            TabIndex        =   41
            Top             =   1320
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   8
            Left            =   5040
            Style           =   1  'Checkbox
            TabIndex        =   40
            Top             =   2040
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   9
            Left            =   3840
            Style           =   1  'Checkbox
            TabIndex        =   39
            Top             =   1440
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   10
            Left            =   6120
            Style           =   1  'Checkbox
            TabIndex        =   38
            Top             =   2160
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   11
            Left            =   4440
            Style           =   1  'Checkbox
            TabIndex        =   37
            Top             =   1560
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   12
            Left            =   4440
            Style           =   1  'Checkbox
            TabIndex        =   36
            Top             =   1560
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   13
            Left            =   3960
            Style           =   1  'Checkbox
            TabIndex        =   35
            Top             =   1680
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   14
            Left            =   4560
            Style           =   1  'Checkbox
            TabIndex        =   34
            Top             =   2160
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   15
            Left            =   3480
            Style           =   1  'Checkbox
            TabIndex        =   33
            Top             =   1440
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   16
            Left            =   3000
            Style           =   1  'Checkbox
            TabIndex        =   32
            Top             =   1200
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   17
            Left            =   4800
            Style           =   1  'Checkbox
            TabIndex        =   31
            Top             =   1800
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   18
            Left            =   4200
            Style           =   1  'Checkbox
            TabIndex        =   30
            Top             =   1440
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   19
            Left            =   3240
            Style           =   1  'Checkbox
            TabIndex        =   29
            Top             =   1440
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   20
            Left            =   3720
            Style           =   1  'Checkbox
            TabIndex        =   28
            Top             =   1680
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   21
            Left            =   3120
            Style           =   1  'Checkbox
            TabIndex        =   27
            Top             =   1560
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   22
            Left            =   3480
            Style           =   1  'Checkbox
            TabIndex        =   26
            Top             =   1920
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   23
            Left            =   3840
            Style           =   1  'Checkbox
            TabIndex        =   25
            Top             =   1440
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   24
            Left            =   3480
            Style           =   1  'Checkbox
            TabIndex        =   24
            Top             =   840
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   25
            Left            =   2640
            Style           =   1  'Checkbox
            TabIndex        =   23
            Top             =   960
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   26
            Left            =   2760
            Style           =   1  'Checkbox
            TabIndex        =   22
            Top             =   1440
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   27
            Left            =   2880
            Style           =   1  'Checkbox
            TabIndex        =   21
            Top             =   1440
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   28
            Left            =   3000
            Style           =   1  'Checkbox
            TabIndex        =   20
            Top             =   960
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   29
            Left            =   3240
            Style           =   1  'Checkbox
            TabIndex        =   19
            Top             =   1560
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   30
            Left            =   3000
            Style           =   1  'Checkbox
            TabIndex        =   18
            Top             =   1320
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   31
            Left            =   4200
            Style           =   1  'Checkbox
            TabIndex        =   17
            Top             =   1680
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   32
            Left            =   3600
            Style           =   1  'Checkbox
            TabIndex        =   16
            Top             =   1560
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   33
            Left            =   3480
            Style           =   1  'Checkbox
            TabIndex        =   15
            Top             =   1200
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   34
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   14
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   35
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   13
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   36
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   12
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   37
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   11
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   38
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   10
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   39
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   9
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   40
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   8
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   41
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   7
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   42
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   6
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   43
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   5
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin VB.ListBox ListData 
            Appearance      =   0  'Flat
            Height          =   1380
            Index           =   44
            Left            =   0
            Style           =   1  'Checkbox
            TabIndex        =   4
            Top             =   0
            Visible         =   0   'False
            Width           =   4335
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   0
            Left            =   240
            TabIndex        =   3
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   1
            Left            =   0
            TabIndex        =   100
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   2
            Left            =   0
            TabIndex        =   101
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   3
            Left            =   0
            TabIndex        =   102
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   4
            Left            =   0
            TabIndex        =   103
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   5
            Left            =   0
            TabIndex        =   104
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   6
            Left            =   0
            TabIndex        =   105
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   7
            Left            =   0
            TabIndex        =   106
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   8
            Left            =   0
            TabIndex        =   107
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   9
            Left            =   0
            TabIndex        =   108
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   10
            Left            =   0
            TabIndex        =   109
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   11
            Left            =   0
            TabIndex        =   110
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   12
            Left            =   0
            TabIndex        =   111
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   13
            Left            =   0
            TabIndex        =   112
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   14
            Left            =   0
            TabIndex        =   113
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   15
            Left            =   0
            TabIndex        =   114
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   16
            Left            =   0
            TabIndex        =   115
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   17
            Left            =   0
            TabIndex        =   116
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   18
            Left            =   0
            TabIndex        =   117
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   19
            Left            =   0
            TabIndex        =   118
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   20
            Left            =   0
            TabIndex        =   119
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   21
            Left            =   0
            TabIndex        =   120
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   22
            Left            =   0
            TabIndex        =   121
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   23
            Left            =   0
            TabIndex        =   122
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   24
            Left            =   0
            TabIndex        =   123
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   25
            Left            =   0
            TabIndex        =   124
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   26
            Left            =   0
            TabIndex        =   125
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   27
            Left            =   0
            TabIndex        =   126
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   28
            Left            =   0
            TabIndex        =   127
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   29
            Left            =   0
            TabIndex        =   128
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   30
            Left            =   0
            TabIndex        =   129
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   31
            Left            =   0
            TabIndex        =   130
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   32
            Left            =   0
            TabIndex        =   131
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   33
            Left            =   0
            TabIndex        =   132
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   34
            Left            =   0
            TabIndex        =   133
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   35
            Left            =   0
            TabIndex        =   134
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   36
            Left            =   0
            TabIndex        =   135
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin MSComCtl2.DTPicker txtDate 
            Height          =   495
            Index           =   37
            Left            =   0
            TabIndex        =   136
            Top             =   0
            Visible         =   0   'False
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   873
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   11.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   138608641
            CurrentDate     =   40278
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   186
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   185
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   184
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   183
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   182
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   5
            Left            =   0
            TabIndex        =   181
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   180
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   179
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   178
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   177
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   176
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   175
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   174
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   13
            Left            =   0
            TabIndex        =   173
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   172
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   171
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   170
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   169
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   168
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   167
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   166
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   165
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   164
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   163
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   162
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   161
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   160
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   159
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   158
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Left            =   0
            TabIndex        =   157
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   156
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   31
            Left            =   0
            TabIndex        =   155
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   32
            Left            =   0
            TabIndex        =   154
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   33
            Left            =   0
            TabIndex        =   153
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   152
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            TabIndex        =   151
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   36
            Left            =   0
            TabIndex        =   150
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   37
            Left            =   0
            TabIndex        =   149
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   38
            Left            =   0
            TabIndex        =   148
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   39
            Left            =   0
            TabIndex        =   147
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   40
            Left            =   0
            TabIndex        =   146
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   41
            Left            =   0
            TabIndex        =   145
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   42
            Left            =   0
            TabIndex        =   144
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   43
            Left            =   0
            TabIndex        =   143
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   44
            Left            =   0
            TabIndex        =   142
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   45
            Left            =   0
            TabIndex        =   141
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   46
            Left            =   0
            TabIndex        =   140
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   47
            Left            =   0
            TabIndex        =   139
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   48
            Left            =   0
            TabIndex        =   138
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
         Begin VB.Label lblHeading 
            BackStyle       =   0  'Transparent
            Caption         =   "Heading"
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
            Index           =   49
            Left            =   0
            TabIndex        =   137
            Top             =   0
            Visible         =   0   'False
            Width           =   2175
         End
      End
   End
   Begin VB.VScrollBar VScroll 
      Height          =   6855
      Left            =   8520
      Max             =   30000
      TabIndex        =   0
      Top             =   240
      Value           =   100
      Width           =   495
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Click on Heading To Select All Data of List"
      Height          =   615
      Left            =   240
      TabIndex        =   187
      Top             =   7320
      Width           =   2895
   End
   Begin VB.Shape Shape1 
      Height          =   7005
      Left            =   105
      Top             =   105
      Width           =   8925
   End
End
Attribute VB_Name = "FrmRepOpt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mFormopen As Boolean
    Public mLen As Integer

Private Sub cmbData_KeyPress(Index As Integer, KeyAscii As Integer)
    If Left(lblHeading(Index).DataField, 3) = "Num" Then ComboNumericText KeyAscii, cmbData(Index)
End Sub

Private Sub cmdAccept_Click()
    Me.Tag = ""
    If UpdateParameter() = False Then
        Exit Sub
    End If
    Me.Hide
End Sub

Private Sub cmdDiscard_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub Form_Activate()
On Error Resume Next
    If mFormopen = False Then
        mFormopen = True
        SetInputPara
    End If
End Sub

Private Sub Form_Load()
    On Error Resume Next
    FormSetup Me, False
    mFormopen = False
    Me.Top = FrmRep.Top + FrmRep.Grid.Top
    Me.Left = FrmRep.Left + FrmRep.Grid.Left
    mFormopen = False
    mLen = 0
    
     
End Sub

Private Sub SetInputPara()
    '{Para StDt#D#10 % EdDt#D#10 % ABC#L#1 %
    'MasterName#SQX40#Select name as string#MasterName %
    'ItemName#
    On Error Resume Next
    Dim mArr() As String, mArrCheck() As String, i As Integer, n As Integer, mStr As String, mQuery As String
    Dim mName As String, mType As String, mlength As Integer
    Dim rsData As New ADODB.Recordset
    
    Dim mCmb As Integer, mList As Integer, mDate As Integer
    Dim mtop As Currency
    
    mtop = 50
    
    mCmb = 0: mList = 0: mDate = 0
    mArr() = Split(Me.Tag, "%")
    mLen = UBound(mArr())
    For i = 0 To UBound(mArr)
        mArrCheck = Split(mArr(i), "#")
        For n = 0 To UBound(mArrCheck)
            If n = 0 Then
                mName = Trim(mArrCheck(n))
            ElseIf n = 1 Then
                mType = Trim(mArrCheck(n))
            ElseIf n = 2 Then
                mQuery = Trim(mArrCheck(n))
            End If
        Next
        lblHeading(i).Visible = True
        lblHeading(i).Top = mtop
        lblHeading(i).Caption = mName
        lblHeading(i).Height = 500
        lblHeading(i).FontBold = False
        lblHeading(i).ToolTipText = ""
        If UCase(mType) = "D" Then
            'Date Format --> txtDate(n)
            txtDate(mDate).Visible = True
            txtDate(mDate).Top = mtop
            If mOAtype <> "" Then
                If mDate = 0 Then
                    If mOAtype = "ALLPLANT" Then
                        txtDate(mDate).Value = "01/06/2014"
                    ElseIf mOAtype = "PendingOA" Then
                        txtDate(mDate).Value = "01/04/2014"
                    ElseIf InStr(1, mOAtype, "RMS") <> 0 Or InStr(1, mOAtype, "STS") <> 0 Then
                        txtDate(mDate).Value = "01/06/2014"
                    ElseIf IsDate(mOAtype) = True Then
                        Dim myear As String, md As String
                        myear = GetYearCode(mOAtype)
                        myear = Right(myear, 4)
                        md = "01-Apr-" + CStr(myear)
                        txtDate(mDate).Value = Format(md, "DD/MM/YYYY")
                    ElseIf mOAtype = "Pending PO Reports" Then
                        txtDate(mDate).Value = FindValue("Select getdate()")
                    ElseIf mOAtype = "Indent" Then
                        txtDate(mDate).Value = "01/04/2008"
                    Else
                        txtDate(mDate).Value = "01/04/2010"
                    End If
                Else
                    txtDate(mDate).Value = FindValue("Select getdate()")
                End If
            Else
                txtDate(mDate).Value = FindValue("Select getdate()")
            End If
            txtDate(mDate).Tag = i
            txtDate(mDate).Left = 2300
            mtop = mtop + 100 + txtDate(mDate).Height
            lblHeading(i).DataField = "date" + Trim(CStr(mDate))
            txtDate(mDate).TabIndex = i
            mDate = mDate + 1
        ElseIf UCase(mType) = "L" Then
            'Logical Data --> cmbData(n)
            cmbData(mCmb).Visible = True
            cmbData(mCmb).Top = mtop
            cmbData(mCmb).AddItem "Yes"
            cmbData(mCmb).AddItem "No"
            cmbData(mCmb).Tag = i
            cmbData(mCmb).Left = 2300
            mtop = mtop + cmbData(mCmb).Height + 100
            lblHeading(i).DataField = "logical" + Trim(CStr(mCmb))
            cmbData(mCmb).TabIndex = i
            mCmb = mCmb + 1
        ElseIf UCase(mType) = "N" Then
            'Logical Data --> cmbData(n)
            cmbData(mCmb).Visible = True
            cmbData(mCmb).Top = mtop
            cmbData(mCmb).Tag = i
            cmbData(mCmb).Left = 2300
            cmbData(mCmb).Width = 1500
            mtop = mtop + cmbData(mCmb).Height + 100
            lblHeading(i).DataField = "Numeric" + Trim(CStr(mCmb))
            cmbData(mCmb).TabIndex = i
            mCmb = mCmb + 1
        ElseIf Left(UCase(mType), 3) = "SQS" Then
            'Logical Data --> cmbData(n)
            cmbData(mCmb).Visible = True
            cmbData(mCmb).Top = mtop
            ComboAdd cmbData(mCmb), mQuery
            cmbData(mCmb).Tag = i
            cmbData(mCmb).Left = 2300
            mtop = mtop + cmbData(mCmb).Height + 100
            lblHeading(i).DataField = "combo" + Trim(CStr(mCmb))
            cmbData(mCmb).TabIndex = i
            mCmb = mCmb + 1
        ElseIf Left(UCase(mType), 3) = "SQX" Then
            'Logical Data --> cmbData(n)
            
            ListData(mList).Visible = True
            ListData(mList).Top = mtop
            ListAdd ListData(mList), mQuery
            ListData(mList).Tag = i
            ListData(mList).Left = 2300
            mtop = mtop + ListData(mList).Height + 100
            lblHeading(i).DataField = "list" + Trim(CStr(mList))
            lblHeading(i).TabIndex = i
            mList = mList + 1
        End If
    Next
 If InStr(1, UCase(FrmRep.lblHeading.Caption), "EMPLOYEE HISTORY REPORT") = 0 And mOAtype <> "" Then
    cmdAccept_Click
 End If
End Sub

Private Function UpdateParameter() As Boolean
    On Error Resume Next
    UpdateParameter = False
    Dim i As Integer, n As Integer, mno As Integer, mType As String
    gRepHeading2 = ""
    For i = 0 To mLen
        If lblHeading(i).Visible = True Then
            If lblHeading(i).DataField <> "" Then
                mType = Mid(lblHeading(i).DataField, 1, Len(lblHeading(i).DataField) - 1)
            End If
            mno = Val(Right(lblHeading(i).DataField, 1))
            If mType = "date" Then
                lblHeading(i).Tag = MMddYY(txtDate(mno).Value)
            ElseIf mType = "logical" Then
                lblHeading(i).Tag = cmbData(mno).Text
            ElseIf mType = "Numeric" Then
                lblHeading(i).Tag = Val(cmbData(mno).Text)
            ElseIf mType = "combo" Then
                lblHeading(i).Tag = cmbData(mno).Text
            ElseIf mType = "list" Then
                lblHeading(i).Tag = ""
                For n = 0 To ListData(mno).ListCount - 1
                    ListData(mno).ListIndex = n
                    If ListData(mno).Selected(n) = True Then
                        lblHeading(i).Tag = lblHeading(i).Tag + "'" + ListData(mno).Text + "',"
                    End If
                Next
                If lblHeading(i).Tag <> "" Then
                    lblHeading(i).Tag = Mid(lblHeading(i).Tag, 1, Len(lblHeading(i).Tag) - 1)
                End If
            End If
            If lblHeading(i).Tag = "" Then
                MsgBox gSal + "Values not select in " + lblHeading(i).Caption, vbOKOnly + vbInformation
                UpdateParameter = False
                Exit Function
            Else
                If lblHeading(i).ToolTipText = "" Then
                    gRepHeading2 = gRepHeading2 + lblHeading(i).Caption + " : " + lblHeading(i).Tag + "     "
                End If
            End If
        End If
    Next
    
    UpdateParameter = True
    Me.Tag = "S"
End Function

Private Sub lblHeading_Click(Index As Integer)
On Error Resume Next
    If InStr(lblHeading(Index).DataField, "list") <> 0 Then
        Dim mno As Integer
        mno = Val(Trim(Mid(lblHeading(Index).DataField, 5)))
        If ListData(mno).ListCount > 0 Then
            Dim n As Integer
            If ListData(mno).Selected(0) = True Then
                For n = 0 To ListData(mno).ListCount - 1
                    ListData(mno).Selected(n) = False
                Next
                lblHeading(Index).ToolTipText = ""
            Else
                For n = 0 To ListData(mno).ListCount - 1
                    ListData(mno).Selected(n) = True
                Next
                lblHeading(Index).ToolTipText = "All"
            End If
            ListData(mno).ListIndex = 0
        End If
    End If
End Sub

Private Sub VScroll_Change()
On Error Resume Next
    FrameRep.Top = Val(VScroll.Value * -1)
End Sub


