VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Begin VB.Form FrmKeyBoard 
   BackColor       =   &H00FFFFC0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6720
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13365
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6720
   ScaleWidth      =   13365
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FrameCharacter 
      BackColor       =   &H00FFFFC0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   3615
      Left            =   120
      TabIndex        =   16
      Top             =   960
      Width           =   10575
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   24
         Left            =   240
         TabIndex        =   66
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "A"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   23
         Left            =   960
         TabIndex        =   65
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "S"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   22
         Left            =   1680
         TabIndex        =   64
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "D"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   21
         Left            =   2400
         TabIndex        =   63
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "F"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   20
         Left            =   3120
         TabIndex        =   62
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "G"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   19
         Left            =   3840
         TabIndex        =   61
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "H"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   18
         Left            =   4560
         TabIndex        =   60
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "J"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   17
         Left            =   5280
         TabIndex        =   59
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "K"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   16
         Left            =   6000
         TabIndex        =   58
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "L"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   15
         Left            =   6720
         TabIndex        =   57
         Tag             =   "2"
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   ":  ;"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   14
         Left            =   7440
         TabIndex        =   56
         Tag             =   "2"
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "'  """
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   405
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   13
         Left            =   8160
         TabIndex        =   55
         Top             =   1440
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "A"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   25
         Left            =   480
         TabIndex        =   54
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "Z"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   26
         Left            =   1200
         TabIndex        =   53
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "X"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   27
         Left            =   1920
         TabIndex        =   52
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "C"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   28
         Left            =   2640
         TabIndex        =   51
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "V"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   29
         Left            =   3360
         TabIndex        =   50
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "B"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   30
         Left            =   4080
         TabIndex        =   49
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "N"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   31
         Left            =   4800
         TabIndex        =   48
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "M"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   32
         Left            =   5520
         TabIndex        =   47
         Tag             =   "2"
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "< ,"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   360
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   33
         Left            =   6240
         TabIndex        =   46
         Tag             =   "2"
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "> ."
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   360
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   34
         Left            =   6960
         TabIndex        =   45
         Tag             =   "2"
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "? /"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   360
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   35
         Left            =   7680
         TabIndex        =   44
         Top             =   2160
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "'"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   0
         Left            =   0
         TabIndex        =   43
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "Q"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   1
         Left            =   720
         TabIndex        =   42
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "W"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   2
         Left            =   1440
         TabIndex        =   41
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "E"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   3
         Left            =   2160
         TabIndex        =   40
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "R"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   4
         Left            =   2880
         TabIndex        =   39
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "T"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   5
         Left            =   3600
         TabIndex        =   38
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "Y"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   6
         Left            =   4320
         TabIndex        =   37
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "U"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   7
         Left            =   5040
         TabIndex        =   36
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "I"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   8
         Left            =   5760
         TabIndex        =   35
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "O"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   9
         Left            =   6480
         TabIndex        =   34
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "P"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   10
         Left            =   7200
         TabIndex        =   33
         Tag             =   "2"
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "{  ["
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   360
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   12
         Left            =   8640
         TabIndex        =   32
         Tag             =   "2"
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "|\"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   11
         Left            =   7920
         TabIndex        =   31
         Tag             =   "2"
         Top             =   720
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "} ]"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   405
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdSapce 
         Height          =   735
         Left            =   2520
         TabIndex        =   30
         Top             =   2880
         Width           =   3975
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "Space Bar"
         Size            =   "7011;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton CommandButton50 
         Height          =   735
         Left            =   7680
         TabIndex        =   29
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "-"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   405
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   36
         Left            =   8400
         TabIndex        =   28
         Tag             =   "2"
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "+ ="
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   315
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   37
         Left            =   6960
         TabIndex        =   27
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   ")"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   360
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   38
         Left            =   6240
         TabIndex        =   26
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "("
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   39
         Left            =   5520
         TabIndex        =   25
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "*"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   40
         Left            =   4800
         TabIndex        =   24
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "&"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   41
         Left            =   4080
         TabIndex        =   23
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "^"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   42
         Left            =   3360
         TabIndex        =   22
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "%"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   43
         Left            =   2640
         TabIndex        =   21
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "$"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   44
         Left            =   1920
         TabIndex        =   20
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "#"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   45
         Left            =   1200
         TabIndex        =   19
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "@"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdBut 
         Height          =   735
         Index           =   46
         Left            =   480
         TabIndex        =   18
         Top             =   0
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "!"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdCaps 
         Height          =   2175
         Left            =   9480
         TabIndex        =   17
         Top             =   0
         Width           =   1095
         ForeColor       =   16777215
         BackColor       =   4210752
         VariousPropertyBits=   8388635
         Caption         =   "Caps Lock on"
         Size            =   "1931;3836"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   315
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
   End
   Begin VB.Frame FrameNumeric 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   4215
      Left            =   10920
      TabIndex        =   4
      Top             =   720
      Width           =   2175
      Begin VB.TextBox txtString 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   0
         TabIndex        =   70
         Tag             =   "NN"
         Top             =   0
         Width           =   2175
      End
      Begin MSForms.CommandButton cmdNumSelect 
         Height          =   735
         Left            =   0
         TabIndex        =   69
         Top             =   3480
         Width           =   2175
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "Select"
         Size            =   "3836;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNumBackSpace 
         Height          =   735
         Left            =   1440
         TabIndex        =   68
         Top             =   600
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "<"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   50
         Left            =   0
         TabIndex        =   15
         Top             =   2760
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "1"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   51
         Left            =   720
         TabIndex        =   14
         Top             =   2760
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "2"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   57
         Left            =   1440
         TabIndex        =   13
         Top             =   2760
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "3"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   49
         Left            =   0
         TabIndex        =   12
         Top             =   2040
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "4"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   52
         Left            =   720
         TabIndex        =   11
         Top             =   2040
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "5"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   56
         Left            =   1440
         TabIndex        =   10
         Top             =   2040
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "6"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   48
         Left            =   0
         TabIndex        =   9
         Top             =   1320
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "7"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   53
         Left            =   720
         TabIndex        =   8
         Top             =   1320
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "8"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   55
         Left            =   1440
         TabIndex        =   7
         Top             =   1320
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "9"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   47
         Left            =   0
         TabIndex        =   6
         Top             =   600
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "0"
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
      Begin MSForms.CommandButton cmdNum 
         Height          =   735
         Index           =   54
         Left            =   720
         TabIndex        =   5
         Top             =   600
         Width           =   735
         ForeColor       =   16777215
         BackColor       =   4210752
         Caption         =   "."
         Size            =   "1296;1296"
         FontName        =   "Tahoma"
         FontEffects     =   1073741825
         FontHeight      =   480
         FontCharSet     =   0
         FontPitchAndFamily=   2
         ParagraphAlign  =   3
         FontWeight      =   700
      End
   End
   Begin VB.TextBox txtKey 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   360
      Locked          =   -1  'True
      TabIndex        =   2
      Tag             =   "NN"
      Top             =   6000
      Width           =   3495
   End
   Begin MSForms.CommandButton cmdBackSapce 
      Height          =   975
      Left            =   8400
      TabIndex        =   67
      Top             =   5520
      Width           =   2295
      ForeColor       =   16777215
      BackColor       =   4210752
      Caption         =   "Back Space"
      Size            =   "4048;1720"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   360
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
      FontWeight      =   700
   End
   Begin MSForms.CommandButton cmdEnter 
      Height          =   975
      Left            =   4440
      TabIndex        =   3
      Top             =   5520
      Width           =   3615
      ForeColor       =   16777215
      BackColor       =   4210752
      Caption         =   "<- Enter / Tab"
      Size            =   "6376;1720"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   480
      FontCharSet     =   0
      FontPitchAndFamily=   2
      ParagraphAlign  =   3
      FontWeight      =   700
   End
   Begin VB.Line Line2 
      X1              =   -240
      X2              =   13680
      Y1              =   5160
      Y2              =   5160
   End
   Begin VB.Label lblTyping 
      BackStyle       =   0  'Transparent
      Caption         =   "Typing Text"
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
      TabIndex        =   1
      Tag             =   "NN"
      Top             =   5640
      Width           =   1455
   End
   Begin VB.Line Line1 
      X1              =   10800
      X2              =   10800
      Y1              =   480
      Y2              =   5160
   End
   Begin VB.Label lblHeading 
      BackStyle       =   0  'Transparent
      Caption         =   "Key Board"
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
      Height          =   375
      Left            =   4560
      TabIndex        =   0
      Tag             =   "NN"
      Top             =   120
      Width           =   2535
   End
   Begin VB.Image ImageBar 
      Height          =   495
      Left            =   -120
      Picture         =   "FrmKeyBoard.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   18975
   End
End
Attribute VB_Name = "FrmKeyBoard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdBackSapce_Click()
    If Len(txtKey.Text) > 0 Then txtKey.Text = Mid(txtKey.Text, 1, Len(txtKey.Text) - 1)
End Sub

Private Sub cmdBut_Click(Index As Integer)
    If Me.Tag = "N" Then
        MsgBox gSal + "You have to select numeric key only", vbOKOnly + vbInformation
        Exit Sub
    End If
    If cmdBut(Index).Tag = "" Then
        txtKey.Text = txtKey.Text + cmdBut(Index).Caption
    Else
        If cmdCaps.Tag <> "" Then
            txtKey.Text = txtKey.Text + Left(cmdBut(Index).Caption, 1)
        Else
            txtKey.Text = txtKey.Text + Right(cmdBut(Index).Caption, 1)
        End If
    End If
End Sub

Private Sub cmdCaps_Click()
    If InStr(cmdCaps.Caption, "on") <> 0 Then
        cmdCaps.Caption = "Caps Lock off"
        cmdCaps.Tag = ""
    Else
        cmdCaps.Caption = "Caps Lock on"
        cmdCaps.Tag = "C"
    End If
End Sub

Private Sub cmdEnter_Click()
    Me.Hide
End Sub

Private Sub cmdNum_Click(Index As Integer)
    If Me.Tag = "N" Then
        txtString.Text = txtString.Text + cmdNum(Index).Caption
    Else
        txtKey.Text = txtKey.Text + cmdNum(Index).Caption
    End If
End Sub

Private Sub cmdNumBackSpace_Click()
    If Len(txtString.Text) > 0 Then txtString.Text = Mid(txtString.Text, 1, Len(txtString.Text) - 1)
End Sub

Private Sub cmdNumSelect_Click()
    Me.Hide
End Sub

Private Sub cmdSapce_Click()
    txtKey.Text = txtKey.Text + " "
End Sub

Private Sub Form_Activate()
    If Me.Tag = "N" Then
        cmdBackSapce.Visible = False
        cmdEnter.Visible = False
        lblTyping.Visible = False
        txtKey.Visible = False
        FrameCharacter.Visible = False
        FrameNumeric.Left = 100
        Me.Height = ImageBar.Top + ImageBar.Height + 200 + FrameNumeric.Height
        Me.Width = FrameNumeric.Width + 200
        FrameNumeric.Top = ImageBar.Top + ImageBar.Height + 50
        lblHeading.Left = 100
        FormSetup Me
    End If
End Sub

Private Sub Form_Load()
    'FormSetup Me
End Sub

