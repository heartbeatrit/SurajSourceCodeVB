VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmExcise 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6195
   ClientLeft      =   3765
   ClientTop       =   1260
   ClientWidth     =   11190
   DrawMode        =   2  'Blackness
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmExcise.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmExcise.frx":0442
   ScaleHeight     =   6195
   ScaleWidth      =   11190
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSelectAll 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "A"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5660
      Style           =   1  'Graphical
      TabIndex        =   60
      ToolTipText     =   "Select All Product"
      Top             =   5250
      Visible         =   0   'False
      Width           =   300
   End
   Begin VB.ComboBox CmbCode 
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
      TabIndex        =   3
      Text            =   "NA"
      Top             =   3600
      Width           =   3975
   End
   Begin VB.ListBox LstGroup 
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
      Height          =   1470
      Left            =   1680
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   4080
      Visible         =   0   'False
      Width           =   3975
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   240
      Picture         =   "frmExcise.frx":11FD7
      ScaleHeight     =   945
      ScaleWidth      =   2295
      TabIndex        =   1
      Top             =   120
      Width           =   2325
   End
   Begin VB.CommandButton CmdExecute 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Generate"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7320
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   5280
      Width           =   2895
   End
   Begin MSComCtl2.DTPicker DTPSDate 
      Height          =   330
      Left            =   1680
      TabIndex        =   5
      Top             =   3120
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   119406593
      CurrentDate     =   39840
   End
   Begin MSComCtl2.DTPicker DTPEDate 
      Height          =   330
      Left            =   4200
      TabIndex        =   6
      Top             =   3120
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   119406593
      CurrentDate     =   39840
   End
   Begin VB.ListBox LstAllocation 
      Appearance      =   0  'Flat
      Height          =   705
      Index           =   0
      Left            =   8880
      Style           =   1  'Checkbox
      TabIndex        =   4
      Top             =   4800
      Visible         =   0   'False
      Width           =   1935
   End
   Begin MSForms.Label LblProductName 
      Height          =   255
      Left            =   240
      TabIndex        =   59
      Top             =   4080
      Visible         =   0   'False
      Width           =   1335
      VariousPropertyBits=   8388627
      Caption         =   "Product Name:"
      Size            =   "2355;450"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label LblDate 
      Height          =   255
      Left            =   240
      TabIndex        =   58
      Top             =   5925
      Width           =   7815
      VariousPropertyBits=   8388625
      Caption         =   "Last Update on 18-Feb-2016 "
      Size            =   "13785;450"
      FontName        =   "Tahoma"
      FontEffects     =   1073750016
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.CheckBox OBProduct 
      Height          =   375
      Left            =   9000
      TabIndex        =   57
      Top             =   4440
      Visible         =   0   'False
      Width           =   1575
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "2778;661"
      Value           =   "0"
      Caption         =   "By  Product"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Shape Shape3 
      BorderColor     =   &H00808080&
      Height          =   1455
      Left            =   6480
      Top             =   3600
      Width           =   4455
   End
   Begin MSForms.OptionButton obrg23c2 
      Height          =   375
      Left            =   9000
      TabIndex        =   56
      Top             =   2520
      Width           =   2055
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3625;661"
      Value           =   "0"
      Caption         =   "RG-23-C Part -II"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton OBPLA 
      Height          =   375
      Left            =   9000
      TabIndex        =   55
      Top             =   3120
      Visible         =   0   'False
      Width           =   2055
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3625;661"
      Value           =   "0"
      Caption         =   "PLA Register"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton obrt12er1 
      Height          =   375
      Left            =   6600
      TabIndex        =   54
      Top             =   3360
      Visible         =   0   'False
      Width           =   2175
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3836;661"
      Value           =   "0"
      Caption         =   "RT - 12 (ER-1)"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton OBRG23A2 
      Height          =   375
      Left            =   6600
      TabIndex        =   53
      Top             =   2520
      Width           =   2175
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3836;661"
      Value           =   "0"
      Caption         =   "RG-23-A Part -II"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton OBRG23A1 
      Height          =   375
      Left            =   6600
      TabIndex        =   52
      Top             =   2160
      Width           =   2175
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3836;661"
      Value           =   "0"
      Caption         =   "RG-23-A Part -I"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton OBRT12SUP 
      Height          =   375
      Left            =   8520
      TabIndex        =   51
      Top             =   6600
      Visible         =   0   'False
      Width           =   2055
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3625;661"
      Value           =   "0"
      Caption         =   "RT - 12 Suppliment"
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblheading1 
      Height          =   255
      Left            =   7440
      TabIndex        =   50
      Top             =   1440
      Width           =   2775
      VariousPropertyBits=   8388627
      Caption         =   "Excise Register Selection"
      Size            =   "4895;450"
      FontName        =   "Century Gothic"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.CheckBox ChkBlank 
      Height          =   375
      Left            =   6600
      TabIndex        =   49
      Top             =   4320
      Visible         =   0   'False
      Width           =   2175
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "3836;661"
      Value           =   "0"
      Caption         =   "With 0 Records"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.CheckBox ChkAllocation 
      Height          =   270
      Left            =   4800
      TabIndex        =   48
      Top             =   5160
      Visible         =   0   'False
      Width           =   1815
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "3201;476"
      Value           =   "0"
      Caption         =   "With Allocations"
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblStore 
      Height          =   255
      Left            =   240
      TabIndex        =   47
      Top             =   2520
      Width           =   1335
      VariousPropertyBits=   8388625
      Caption         =   "Store"
      Size            =   "2355;450"
      FontName        =   "Tahoma"
      FontEffects     =   1073750016
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblBranch 
      Height          =   270
      Left            =   240
      TabIndex        =   46
      Top             =   2040
      Width           =   1335
      VariousPropertyBits=   8388627
      Caption         =   "Branch"
      Size            =   "2355;476"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblComp 
      Height          =   255
      Left            =   240
      TabIndex        =   45
      Top             =   1560
      Width           =   1335
      VariousPropertyBits=   8388627
      Caption         =   "Company Name"
      Size            =   "2355;450"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.ComboBox CmbComp 
      Height          =   330
      Left            =   1680
      TabIndex        =   44
      Top             =   1560
      Width           =   3975
      VariousPropertyBits=   746604571
      BorderStyle     =   1
      DisplayStyle    =   3
      Size            =   "7011;582"
      MatchEntry      =   1
      ShowDropButtonWhen=   2
      SpecialEffect   =   0
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.ComboBox CmbBranch 
      Height          =   330
      Left            =   1680
      TabIndex        =   43
      Top             =   2040
      Width           =   2775
      VariousPropertyBits=   746604571
      BorderStyle     =   1
      DisplayStyle    =   3
      Size            =   "4895;582"
      MatchEntry      =   1
      ShowDropButtonWhen=   2
      SpecialEffect   =   0
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.ComboBox CmbStore 
      Height          =   330
      Left            =   1680
      TabIndex        =   42
      Top             =   2520
      Width           =   3975
      VariousPropertyBits=   746604569
      BorderStyle     =   1
      DisplayStyle    =   3
      Size            =   "7011;582"
      MatchEntry      =   1
      ShowDropButtonWhen=   2
      SpecialEffect   =   0
      FontName        =   "Tahoma"
      FontEffects     =   1073750016
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblFrom 
      Height          =   375
      Left            =   240
      TabIndex        =   41
      Top             =   3120
      Width           =   1095
      VariousPropertyBits=   8388627
      Caption         =   "From "
      Size            =   "1931;661"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblTo 
      Height          =   255
      Left            =   3720
      TabIndex        =   40
      Top             =   3120
      Width           =   375
      VariousPropertyBits=   8388627
      Caption         =   "To"
      Size            =   "661;450"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblCode 
      Height          =   255
      Left            =   240
      TabIndex        =   39
      Top             =   3600
      Visible         =   0   'False
      Width           =   1215
      VariousPropertyBits=   8388627
      Caption         =   "Product Code"
      Size            =   "2143;450"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblname 
      Height          =   375
      Left            =   240
      TabIndex        =   38
      Top             =   3600
      Visible         =   0   'False
      Width           =   1215
      VariousPropertyBits=   8388627
      Caption         =   "Product Name"
      Size            =   "2143;661"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblTariff 
      Height          =   255
      Left            =   240
      TabIndex        =   37
      Top             =   3600
      Visible         =   0   'False
      Width           =   1215
      VariousPropertyBits=   8388627
      Caption         =   "Product Tariff"
      Size            =   "2143;450"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblGroup 
      Height          =   255
      Left            =   240
      TabIndex        =   36
      Top             =   3600
      Visible         =   0   'False
      Width           =   1335
      VariousPropertyBits=   8388627
      Caption         =   "Product Group"
      Size            =   "2355;450"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label LblRG1 
      Height          =   375
      Left            =   6840
      TabIndex        =   35
      Top             =   120
      Visible         =   0   'False
      Width           =   3855
      VariousPropertyBits=   8388627
      Caption         =   "RG1 Daily Stock Register"
      Size            =   "6800;661"
      FontName        =   "Tahoma"
      FontHeight      =   240
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label LblRT12SUP 
      Height          =   375
      Left            =   6840
      TabIndex        =   34
      Top             =   120
      Visible         =   0   'False
      Width           =   3735
      VariousPropertyBits=   8388627
      Caption         =   "RT - 12 Suppliment Register"
      Size            =   "6588;661"
      FontName        =   "Tahoma"
      FontHeight      =   240
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label Lblpla 
      Height          =   375
      Left            =   6840
      TabIndex        =   33
      Top             =   120
      Visible         =   0   'False
      Width           =   2655
      VariousPropertyBits=   8388627
      Caption         =   "PLA Register"
      Size            =   "4683;661"
      FontName        =   "Century Gothic"
      FontHeight      =   240
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblRG23AI 
      Height          =   375
      Left            =   6840
      TabIndex        =   32
      Top             =   120
      Visible         =   0   'False
      Width           =   3615
      VariousPropertyBits=   8388627
      Caption         =   "RG-23-A Part - I Register"
      Size            =   "6376;661"
      FontName        =   "Tahoma"
      FontHeight      =   240
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblRG23AII 
      Height          =   375
      Left            =   6840
      TabIndex        =   31
      Top             =   120
      Visible         =   0   'False
      Width           =   4095
      VariousPropertyBits=   8388627
      Caption         =   "RG-23-A Part - II Register"
      Size            =   "7223;661"
      FontName        =   "Tahoma"
      FontHeight      =   240
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label LblRG23CI 
      Height          =   375
      Left            =   6840
      TabIndex        =   30
      Top             =   120
      Visible         =   0   'False
      Width           =   4335
      VariousPropertyBits=   8388627
      Caption         =   "RG-23-C Part - I Register"
      Size            =   "7646;661"
      FontName        =   "Tahoma"
      FontHeight      =   240
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label LBLRT12ER1 
      Height          =   375
      Left            =   6840
      TabIndex        =   29
      Top             =   120
      Visible         =   0   'False
      Width           =   3975
      VariousPropertyBits=   8388627
      Caption         =   "RT - 12 (ER - 1) Register"
      Size            =   "7011;661"
      FontName        =   "Tahoma"
      FontHeight      =   240
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label LblRG23CII 
      Height          =   375
      Left            =   6840
      TabIndex        =   28
      Top             =   120
      Visible         =   0   'False
      Width           =   3255
      VariousPropertyBits=   8388627
      Caption         =   "RG-23-C Part - II Register"
      Size            =   "5741;661"
      FontName        =   "Tahoma"
      FontHeight      =   240
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton OBRG1 
      Height          =   390
      Left            =   6600
      TabIndex        =   27
      Top             =   1800
      Width           =   2055
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3625;688"
      Value           =   "0"
      Caption         =   "RG-1 Daily Register"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00808080&
      Height          =   2295
      Left            =   6480
      Top             =   1320
      Width           =   4455
   End
   Begin MSForms.OptionButton OBRG23C1 
      Height          =   375
      Left            =   9000
      TabIndex        =   26
      Top             =   2160
      Width           =   2055
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3625;661"
      Value           =   "0"
      Caption         =   "RG-23-C Part -I"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.CheckBox OBCode 
      Height          =   495
      Left            =   6600
      TabIndex        =   25
      Top             =   3600
      Visible         =   0   'False
      Width           =   1575
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "2778;873"
      Value           =   "0"
      Caption         =   "By Code"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.CheckBox OBTariff 
      Height          =   375
      Left            =   9000
      TabIndex        =   24
      Top             =   3720
      Visible         =   0   'False
      Width           =   1215
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "2143;661"
      Value           =   "0"
      Caption         =   "By Tariff"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.CheckBox OBName 
      Height          =   375
      Left            =   6600
      TabIndex        =   23
      Top             =   3960
      Visible         =   0   'False
      Width           =   1335
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "2355;661"
      Value           =   "0"
      Caption         =   "By  Name"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.CheckBox OBGroup 
      Height          =   375
      Left            =   9000
      TabIndex        =   22
      Top             =   4080
      Visible         =   0   'False
      Width           =   1575
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "2778;661"
      Value           =   "0"
      Caption         =   "By Group "
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label LblAlloName 
      BackStyle       =   0  'Transparent
      Caption         =   "Allocation Name"
      Height          =   255
      Index           =   0
      Left            =   7920
      TabIndex        =   21
      Top             =   5280
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Shape Shape2 
      Height          =   735
      Left            =   6240
      Top             =   4800
      Visible         =   0   'False
      Width           =   4695
   End
   Begin MSForms.Label lblexciseP 
      Height          =   255
      Left            =   6360
      TabIndex        =   20
      Top             =   4800
      Visible         =   0   'False
      Width           =   1455
      BackColor       =   -2147483643
      VariousPropertyBits=   8388627
      Caption         =   "Excise Percentage"
      Size            =   "2566;450"
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox TxtExcise 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      Height          =   375
      Left            =   6960
      TabIndex        =   19
      Top             =   5040
      Visible         =   0   'False
      Width           =   615
      VariousPropertyBits=   746604571
      BorderStyle     =   1
      Size            =   "1085;661"
      SpecialEffect   =   0
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox TxtCess 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      Height          =   375
      Left            =   8400
      TabIndex        =   18
      Top             =   5040
      Visible         =   0   'False
      Width           =   615
      VariousPropertyBits=   746604571
      BorderStyle     =   1
      Size            =   "1085;661"
      SpecialEffect   =   0
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.TextBox TxtSheCess 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      Height          =   375
      Left            =   10920
      TabIndex        =   17
      Top             =   5040
      Visible         =   0   'False
      Width           =   615
      VariousPropertyBits=   746604571
      BorderStyle     =   1
      Size            =   "1085;661"
      SpecialEffect   =   0
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label LblExcise 
      Height          =   375
      Left            =   6360
      TabIndex        =   16
      Top             =   5130
      Visible         =   0   'False
      Width           =   615
      BackColor       =   -2147483643
      VariousPropertyBits=   8388627
      Caption         =   "Excise"
      Size            =   "1085;661"
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label lblcess 
      Height          =   255
      Left            =   7680
      TabIndex        =   15
      Top             =   5130
      Visible         =   0   'False
      Width           =   615
      BackColor       =   -2147483643
      VariousPropertyBits=   8388627
      Caption         =   "Cess"
      Size            =   "1085;450"
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label Lblshecess 
      Height          =   375
      Left            =   10080
      TabIndex        =   14
      Top             =   5130
      Visible         =   0   'False
      Width           =   735
      BackColor       =   -2147483643
      VariousPropertyBits=   8388627
      Caption         =   "She.Cess"
      Size            =   "1296;661"
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton OBGFormIV 
      Height          =   390
      Left            =   6600
      TabIndex        =   13
      Top             =   3120
      Visible         =   0   'False
      Width           =   2055
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3625;688"
      Value           =   "0"
      Caption         =   "FORM IV"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.CheckBox ChkTfat 
      Height          =   375
      Left            =   5160
      TabIndex        =   12
      Top             =   1440
      Visible         =   0   'False
      Width           =   1815
      VariousPropertyBits=   746588179
      BackColor       =   -2147483633
      ForeColor       =   -2147483630
      DisplayStyle    =   4
      Size            =   "3201;661"
      Value           =   "0"
      Caption         =   "FOR T-FAT"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label LblSubPGroup 
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   4080
      Visible         =   0   'False
      Width           =   7095
      VariousPropertyBits=   8388627
      Caption         =   "Tariff Description :- "
      Size            =   "12515;450"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Label Label10 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Excise Registers"
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   495
      Left            =   2640
      TabIndex        =   10
      Top             =   720
      Width           =   2415
   End
   Begin MSForms.OptionButton OBAnnexureIV 
      Height          =   375
      Left            =   9000
      TabIndex        =   9
      Top             =   1800
      Width           =   1575
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "2778;661"
      Value           =   "0"
      Caption         =   "Annexure IV"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton OBAnnexureV 
      Height          =   375
      Left            =   9000
      TabIndex        =   8
      Top             =   2880
      Visible         =   0   'False
      Width           =   1575
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "2778;661"
      Value           =   "0"
      Caption         =   "Annexure V"
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton OBAnnexureVIII 
      Height          =   375
      Left            =   6600
      TabIndex        =   7
      Top             =   2880
      Visible         =   0   'False
      Width           =   1575
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "2778;661"
      Value           =   "0"
      Caption         =   "Annexure VIII"
      FontName        =   "Tahoma"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
End
Attribute VB_Name = "frmExcise"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ICode As String, gKnack As String, gArt As String
Public PGroup As String, mRec As New ADODB.Recordset
Public Cnn As New ADODB.Connection
Public mnTfatSet As String
Public mServer As String, mNature As String
Public gBranch As String
Public Lcount1 As Integer

'Public mConn As New ADODB.Connection
Public Sub RS2WS(rs As ADODB.Recordset, TargetCell As range)
    Dim f As Integer, R As Long, C As Integer, w As Long, Currentcell As range, r1 As Long, sfield As Currency, hfield As Currency, efield As Currency, Lfield As Currency, ctemp As String
    Dim rv1  As range, rv2 As range
    Dim mGBedTotal As Double, mGADCTotal As Double, mGCess As Double, mGSheCess As Double
    Dim mSheCessTotal As Double, mCessTotal As Double, mADCTotal As Double, mBedTotal As Double
    Dim CShecessTotal As Double, CCessTotal As Double, CADCTotal As Double, CBedTotal As Double
    Dim OShecesstotal As Double, OCessTotal As Double, OADCtotal As Double, OBedTotal As Double
    If rs Is Nothing Then Exit Sub
    If rs.State <> adStateOpen Then Exit Sub
    If TargetCell Is Nothing Then Exit Sub
    
    With Application
        .ScreenUpdating = False
        .StatusBar = "Writing data from recordset..."
    End With
    
    With TargetCell.Cells(1, 1)
        R = .Row
        C = .Column
    End With

With TargetCell.Parent
        .range(.Cells(R, C), .Cells(.Rows.Count, C + rs.Fields.Count - 1)).UnMerge
        .range(.Cells(R, C), .Cells(.Rows.Count, C + rs.Fields.Count - 1)).Clear
        On Error Resume Next
        rs.MoveFirst
        On Error GoTo 0
If OBRG23A1.Value = True Then
        Dim Efield1 As Double
        Dim mGRP As String
        If OBTariff.Value = True Or OBGroup.Value = True Then
            If ChkTfat.Value = True Then
                mRs1.Open " Select Isnull((Select Sum(opQty) From ItOpen Where Code in (Select Code from itemmaster where Tariff = '" + frmExcise.CmbCode.Text + "')),0) + isnull(Sum(Qty),0) as Qty from Stock where Code in (Select Code from itemmaster where GRP = '" & tcode & "' or Tariff = '" & CmbCode.Text & "') And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0 And Stock.Store<>'100044' ", cnt, adOpenStatic, adLockReadOnly
            ElseIf gKnack = True Then
                If OBTariff.Value = True Then
                    sqlstring = "Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And " _
                        & " Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE " _
                        & " Where DocDate <'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And " _
                        & " NotInStock = 0 And Stores.AssociateCode = '' And ItemMaster.Tariff = '" & CmbCode.Text & "' and " _
                        & " Stock.SubType not in ('OC','GT') and Stock.SubType not in ('MP') And " _
                        & " Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end)"
                
                ElseIf OBGroup.Value = True Then
'                    sqlstring = "Select isnull(Round(Sum(Qty),2),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And " _
'                        & " Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE " _
'                        & " Where DocDate <'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And " _
'                        & " NotInStock = 0 And Stores.AssociateCode = '' And ItemMaster.GRP in (" & PGroup & ") and Stock.SubType not in ('OC','GT','MP') and Stock.SubType in ('IC') And Stock.NotInStock = 0 and Stock.store='100009'"
'
                    sqlstring = "Select isnull(Round(Sum(Qty),2),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And  Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE " _
                        & " Where DocDate <'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And  NotInStock = 0 And Stores.AssociateCode = '' And ItemMaster.Name in (" & PGroup & ") And Stock.store='100009'"

                ElseIf OBProduct.Value = True Then
                    
                    'mGrp = FindValue("select code from itemmaster where flag='L' and name ='" & CmbCode.Text & "'")
                    sqlstring = "Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And " _
                        & " Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE " _
                        & " Where DocDate <'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And " _
                        & " NotInStock = 0 And Stores.AssociateCode = '' And ItemMaster.Name = '" & CmbCode.Text & "' and Stock.ExciseAs='2' and Stock.SubType in ('IC') And Stock.NotInStock = 0 and Stock.store='100009'"
                        
                End If
                mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
          Else
                mRs1.Open " Select isnull(Sum(Qty),0) as Qty from Stock iNNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE where ITEMMASTER.GRP = '" & tcode & "' or ITEMMASTER.Tariff = '" & CmbCode.Text & "') And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0 And Stock.Store<>'100044' ", cnt, adOpenStatic, adLockReadOnly
          End If
                oSheet.range(temp).Select
                oSheet.Rows.Cells(ActiveCell.Row - 1, 2).Formula = Format(DTPSDate.Value, "dd-mmm-yyyy")
                oSheet.Rows.Cells(ActiveCell.Row - 1, 3).Formula = "Opening Balance"
                oSheet.Cells(ActiveCell.Row - 1, 5).Formula = Val(Round(mRs1!Qty, 3))
                oSheet.Cells(ActiveCell.Row - 1, 17).Formula = Val(Round(mRs1!Qty, 3))
                sfield = Round(mRs1!Qty, 3)
                mop = Round(mRs1!Qty, 3)
                clstock = Round(mRs1!Qty, 3)
                mRs1.Close
                
                Dim Rit As String, mJI As Double, MProd As Double, sfield1 As Double
                Rit = 1
                
                Do While Not rs.EOF
                    For f = 0 To rs.Fields.Count - 1
                       If C + f = 2 Then
                            .Cells(R, C + f).Formula = Format(rs.Fields(f).Value, "DD-MMM-YYYY")
                       ElseIf C + f = 5 Then
                            If Val(rs.Fields(f).Value) <> 0 Then
                                .Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                            Else
                               .Cells(R, C + f).Formula = ""
                            End If
                       ElseIf C + f = 3 Or C + f = 4 Then
                            .Cells(R, C + f).Formula = ""
                            Dim mcon As Double
                            Dim mConsumeTotal As Double
                        
                       ElseIf C + f = 11 Then
                            If OBGroup.Value = True Then
'                                sqlstring = "Select Isnull(Sum(abs(Qty)),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code Where ItemMaster.Code in (" & PGroup & ") and Type in ('GGM','GGP','GGS','GGW','GG8') and Stock.Store='100009' And Stock.Qty<0 and notinstock ='0' And stock.srl = '" + Rst.Fields(f - 1) + "' and Stock.Docdate =  '" + Format(rs.Fields(1).Value, "DD-MMM-YYYY") + "' and stock.Branch='" + gBranch + "'"
'                                    mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
'                                    mConsumeTotal = mConsumeTotal + Val(mRs1.Fields(0))
'                                    .Cells(R, 11).Formula = Val(mRs1.Fields(0))
'                                    mcon = Val(mRs1.Fields(0))
'                                    mRs1.Close
                           
                                .Cells(R, 11).Formula = Val(rs.Fields(f).Value)
                                mConsumeTotal = mConsumeTotal + Val(rs.Fields(f).Value)
                                
                            ElseIf OBTariff.Value = True And rs.Fields(0) = "MP" Then
'                               sqlstring = "Select Isnull(Sum(Case When (Itemmaster.Unit ='Kgs') or (Itemmaster.Unit ='Liter') And Stock.Qty <0 then abs(Qty) else (Case When Itemmaster.Unit <> 'Kgs' And Stock.Qty <0 Then abs(Qty2) Else 0 end)End),0) " _
'                                         & " From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
'                                         & " Where Subtype in ('MP','RS') And Stock.Qty<0 And Itemmaster.Tariff ='" + CmbCode.Text + "' and notinstock ='0' And stock.srl = '" + Rst.Fields(f - 1) + "' And Stock.Store<>'100044'" _
'                                         & " and Stock.Docdate =  '" + Format(rs.Fields(1).Value, "DD-MMM-YYYY") + "' and stock.Branch='" + gBranch +
                                sqlstring = ""
                                sqlstring = "Select Isnull(Sum(Qty),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code Where Subtype in ('MP','RS') And Stock.Qty<0 and notinstock ='0' And stock.srl = '" + Rst.Fields(f - 1) + "' and Stock.Docdate =  '" + Format(rs.Fields(1).Value, "DD-MMM-YYYY") + "' and stock.Branch='" + gBranch + "'"
                                mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
                                mConsumeTotal = mConsumeTotal + Val(mRs1.Fields(0))
                                .Cells(R, 11).Formula = Val(mRs1.Fields(0))
                                mcon = Val(mRs1.Fields(0))
                                mRs1.Close
                            End If
                       ElseIf C + f = 10 Then
                            If OBGroup.Value = True Then
                                .Cells(R, 10).Formula = rs.Fields(f).Value
                            ElseIf OBTariff.Value = True Then
                                If (rs.Fields(0) = "MP" Or rs.Fields(0) = "RS") Then
                                    .Cells(R, 10).Formula = rs.Fields(f).Value
                                End If
                            End If
                       ElseIf C + f = 16 And rs.Fields(0) = "IS" Then 'jobwork issue
                            .Cells(R, 16).Formula = Val(rs.Fields(10).Value)
                            mJI = Val(mJI) + Val(rs.Fields(10).Value)
                       ElseIf C + f = 15 And rs.Fields(0) = "IS" Then
                            .Cells(R, 15).Formula = "JOB" + rs.Fields(9).Value
                       ElseIf C + f <> "16" And C + f <> "11" And C + f <> "10" And C + f <> "15" Then
                            .Cells(R, C + f).Formula = rs.Fields(f).Value
                       ElseIf f = 15 Then
                            oSheet.Cells(R, 4 + f).Borders(xlOutline).LineStyle = xlContinuous
                            oSheet.Cells(R, 4 + f).Borders(xlBottom).LineStyle = xlContinuous
                            oSheet.Cells(R, 4 + f).Borders(xlRight).LineStyle = xlContinuous
                            oSheet.Cells(R, 4 + f).Borders(xlTop).LineStyle = xlContinuous
                       End If
                       If C + f = 1 Then
                        oSheet.Rows.Cells(R, 1).Formula = R - 18
                       End If
                       If C + f = 5 Then
                           sfield1 = Val(sfield1 + Val(rs.Fields(f).Value))
                       ElseIf C + f = 11 Then
                            efield = Val(efield + Val(rs.Fields(f).Value))
                       ElseIf C + f = 16 Then
                            Efield1 = Val(Efield1 + Val(rs.Fields(10).Value))
                       ElseIf C + f = 17 Then
                            clstock = Val((clstock + rs.Fields(4).Value) - (Val(oSheet.Rows.Cells(R, 11).Value) + Val(oSheet.Rows.Cells(R, 16).Value)))
                            oSheet.Rows.Cells(R, 17).Formula = Val(clstock)
                       End If
                       If C + f = 19 Then
                            oSheet.Cells(R, C + f).Borders(xlOutline).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlBottom).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlRight).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlTop).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f + C).Borders.LineStyle = xlContinuous
                       Else
                            oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                       End If
                    Next f
                    rs.MoveNext
                    R = R + 1
                Loop
                'Purchase Receive total
               Dim mPTotal As Double
               sqlstring = "Select Isnull(Sum(Qty),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='IC' and notinstock ='0' and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "' "
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mPTotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Jobwork receive Total
               Dim mJRTotal As Double
               sqlstring = "Select Isnull(Sum(Qty),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='FS' And Stock.Qty>0 and notinstock ='0' and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' And stock.Branch='" + gBranch + "'"
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mJRTotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Jobwork Issue Total
               Dim mJITotal As Double
               sqlstring = "Select Isnull(Sum(Abs(Qty)),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='IS' And Stock.Qty<0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "'"
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mJITotal = Val(mRs1.Fields(0))
               mRs1.Close
               Dim mMfgTotal As Double
               sqlstring = "Select Isnull(Sum(abs(Qty)),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='MP' And Stock.Qty>0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "'"
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mMfgTotal = Val(mRs1.Fields(0))
               mRs1.Close
               oSheet.Rows.Cells(R, 2).Value = "Total"
               oSheet.Rows.Cells(R, 5).Value = Round(Val(sfield1), 2)
               oSheet.Rows.Cells(R, 11).Value = Round(Val(mConsumeTotal), 2)
               'oSheet.Rows.Cells(R, 16).Value = Val(mJI)
               oSheet.Rows.Cells(R, 17).Value = Round(Val(clstock), 2)

               oSheet.Rows.Cells(R + 2, 2).Value = "Absract"
               oSheet.Rows.Cells(R + 2, 2).Font.Bold = True
               oSheet.Rows.Cells(R + 3, 2).Value = "Opening"
               oSheet.Rows.Cells(R + 3, 2).Font.Bold = True
               oSheet.Rows.Cells(R + 3, 3).Value = Round(Val(mop), 2)
               oSheet.Rows.Cells(R + 3, 3).Font.Bold = True
               oSheet.Rows.Cells(R + 4, 1).Value = "(+)"
               oSheet.Rows.Cells(R + 4, 2).Value = "Purchase"
               oSheet.Rows.Cells(R + 4, 3).Value = Round(Val(sfield1), 2)
               oSheet.Rows.Cells(R + 5, 2).Value = "Total"
               oSheet.Rows.Cells(R + 5, 2).Font.Bold = True
               oSheet.Rows.Cells(R + 5, 3).Value = Round(Val(mop + sfield1), 2)
               oSheet.Rows.Cells(R + 5, 3).Font.Bold = True
               oSheet.Rows.Cells(R + 6, 1).Value = "(-)"
               oSheet.Rows.Cells(R + 6, 2).Value = "Issue"
               oSheet.Rows.Cells(R + 6, 3).Value = Round(Val(mConsumeTotal), 2)
               oSheet.Rows.Cells(R + 7, 2).Value = "Closing"
               oSheet.Rows.Cells(R + 7, 2).Font.Bold = True
               oSheet.Rows.Cells(R + 7, 3).Value = Round(Val(mop + sfield1) - Val(mConsumeTotal), 2)
               oSheet.Rows.Cells(R + 7, 3).Font.Bold = True
               
               
      ElseIf OBName.Value = True Or OBCode.Value = True Then
      ElseIf OBGroup.Value = True Then
          If ChkTfat.Value = True Then
                mRs1.Open " Select Isnull((Select Sum(opQty) From ItOpen Where Code in (Select Code from itemmaster where Tariff = '" + frmExcise.CmbCode.Text + "')),0) + isnull(Sum(Qty),0) as Qty from Stock where Code in (Select Code from itemmaster where GRP = '" & tcode & "' or Tariff = '" & CmbCode.Text & "') And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0 And Stock.Store<>'100044' ", cnt, adOpenStatic, adLockReadOnly
          ElseIf gKnack = True Then
                If CmbCode.Text = "32081090" Then
                    sqlstring = " Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE Where ITEMMASTER.Tariff = '" & CmbCode.Text & "' And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock = 0 And Stores.AssociateCode = '' And Stock.Store<>'100044'"
                Else
                    'sqlstring = "Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE Where DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock = 0 And Stores.AssociateCode = '' And ItemMaster.Tariff = '" & CmbCode.Text & "' and Stock.SubType not in ('OC','GT') and Stock.Type not in ('MPL','MP8','MP9') And Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end)"
                    Dim mcode As String
                    mcode = FindValue("Select Code from itemmaster where name = '" + CmbCode.Text + "'")
                    
                    sqlstring = "Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And " _
                        & " Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE " _
                        & " Where DocDate <'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And " _
                        & " NotInStock = 0 And Stores.AssociateCode = '' And ItemMaster.GRP = '" & mcode & "' and " _
                        & " Stock.SubType not in ('OC','GT') and Stock.SubType not in ('MP') And " _
                        & " Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end)"
                
                End If
                mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
          Else
                mRs1.Open " Select isnull(Sum(Qty),0) as Qty from Stock iNNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE where ITEMMASTER.GRP = '" & tcode & "' or ITEMMASTER.Tariff = '" & CmbCode.Text & "') And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0 And Stock.Store<>'100044' ", cnt, adOpenStatic, adLockReadOnly
          End If
                oSheet.range(temp).Select
                oSheet.Rows.Cells(ActiveCell.Row - 1, 2).Formula = Format(DTPSDate.Value, "dd-mmm-yyyy")
                oSheet.Rows.Cells(ActiveCell.Row - 1, 3).Formula = "Opening Balance"
                oSheet.Cells(ActiveCell.Row - 1, 5).Formula = Val(Round(mRs1!Qty, 3))
                oSheet.Cells(ActiveCell.Row - 1, 17).Formula = Val(Round(mRs1!Qty, 3))
                sfield = Round(mRs1!Qty, 3)
                mop = Round(mRs1!Qty, 3)
                clstock = Round(mRs1!Qty, 3)
                mRs1.Close
                
                'Dim Rit As String, mJI As Double, MProd As Double, sfield1 As Double
                Rit = 1
                
                Do While Not rs.EOF
                    For f = 0 To rs.Fields.Count - 1
                        If rs.Fields(0) <> "IC" Then
                            clstock = clstock
                        End If
                       If C + f = 2 Then
                            .Cells(R, C + f).Formula = Format(rs.Fields(f).Value, "DD-MMM-YYYY")
                       ElseIf C + f = 5 Then
                            If Val(rs.Fields(f).Value) <> 0 Then
                                .Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                            Else
                               .Cells(R, C + f).Formula = ""
                            End If
                       ElseIf C + f = 3 Or C + f = 4 Then
                            .Cells(R, C + f).Formula = ""
                       ElseIf C + f = 11 And (rs.Fields(0) = "MP" Or rs.Fields(0) = "IA") Then
                            'Dim mConsumeTotal As Double
'                            sqlstring = "Select Isnull(Sum(Case When (Itemmaster.Unit ='Kgs') or (Itemmaster.Unit ='Liter') And Stock.Qty <0 then abs(Qty) else (Case When Itemmaster.Unit <> 'Kgs' And Stock.Qty <0 Then abs(Qty2) Else 0 end)End),0) " _
'                                         & " From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
'                                         & " Where Subtype in ('MP','RS') And Stock.Qty<0 And Itemmaster.Tariff ='" + CmbCode.Text + "' and notinstock ='0' And stock.srl = '" + Rst.Fields(f - 1) + "' And Stock.Store<>'100044'" _
'                                         & " and Stock.Docdate =  '" + Format(rs.Fields(1).Value, "DD-MMM-YYYY") + "' and stock.Branch='" + gBranch +
'                            sqlstring = ""
'                            sqlstring = "Select Isnull(Sum(Qty),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code Where Itemmaster.GRP = '" + mcode + "' And Subtype in ('MP','RS') And Stock.Qty<0 and notinstock ='0' And stock.srl = '" + Rst.Fields(f - 1) + "' and Stock.Docdate =  '" + Format(rs.Fields(1).Value, "DD-MMM-YYYY") + "' and stock.Branch='" + gBranch + "'"
'                            mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
                            'rs.Fields(0) = "MP"
                            mConsumeTotal = mConsumeTotal + Val(rs.Fields(f))
                            .Cells(R, 11).Formula = Val(rs.Fields(f))
                            'Dim mcon As Double
                            mcon = Val(rs.Fields(f))
                           ' mRs1.Close
                       ElseIf C + f = 10 And (rs.Fields(0) = "MP" Or rs.Fields(0) = "IA") Then
                            .Cells(R, 10).Formula = Abs(rs.Fields(f).Value)
                       ElseIf C + f = 16 And rs.Fields(0) = "IS" Then 'jobwork issue
                            .Cells(R, 16).Formula = Val(rs.Fields(10).Value)
                            mJI = Val(mJI) + Val(rs.Fields(10).Value)
                       ElseIf C + f = 15 And rs.Fields(0) = "IS" Then
                            .Cells(R, 15).Formula = "JOB" + rs.Fields(9).Value
                       ElseIf C + f <> "16" And C + f <> "11" And C + f <> "10" And C + f <> "15" Then
                            .Cells(R, C + f).Formula = rs.Fields(f).Value
                       ElseIf f = 15 Then
                            oSheet.Cells(R, 4 + f).Borders(xlOutline).LineStyle = xlContinuous
                            oSheet.Cells(R, 4 + f).Borders(xlBottom).LineStyle = xlContinuous
                            oSheet.Cells(R, 4 + f).Borders(xlRight).LineStyle = xlContinuous
                            oSheet.Cells(R, 4 + f).Borders(xlTop).LineStyle = xlContinuous
                       End If
                       If C + f = 1 Then
                        oSheet.Rows.Cells(R, 1).Formula = R - 18
                       End If
                       If C + f = 5 Then
                           sfield1 = Val(sfield1 + Val(rs.Fields(f).Value))
                       ElseIf C + f = 11 Then
                            efield = Val(efield + Val(rs.Fields(f).Value))
                       ElseIf C + f = 16 Then
                            Efield1 = Val(Efield1 + Val(rs.Fields(10).Value))
                       ElseIf C + f = 17 Then
                            clstock = Val((clstock + rs.Fields(4).Value) - (Val(oSheet.Rows.Cells(R, 11).Value) + Val(oSheet.Rows.Cells(R, 16).Value)))
                            oSheet.Rows.Cells(R, 17).Formula = Val(clstock)
                       End If
                       If C + f = 19 Then
                            oSheet.Cells(R, C + f).Borders(xlOutline).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlBottom).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlRight).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlTop).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f + C).Borders.LineStyle = xlContinuous
                       Else
                            oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                       End If
                    Next f
                    rs.MoveNext
                    R = R + 1
                Loop
                'Purchase Receive total
               'Dim mPTotal As Double
               sqlstring = "Select Isnull(Sum(Qty),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='IC' And Itemmaster.Grp = '" + mcode + "' and notinstock ='0' and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "' "
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mPTotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Jobwork receive Total
               'Dim mJRTotal As Double
               sqlstring = "Select Isnull(Sum(Qty),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='FS' And Itemmaster.Grp = '" + mcode + "' And Stock.Qty>0 and notinstock ='0' and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' And stock.Branch='" + gBranch + "'"
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mJRTotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Jobwork Issue Total
               'Dim mJITotal As Double
               sqlstring = "Select Isnull(Sum(Abs(Qty)),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='IS' And Itemmaster.Grp = '" + mcode + "' And Stock.Qty<0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "'"
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mJITotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Dim mMfgTotal As Double
               sqlstring = "Select Isnull(Sum(abs(Qty)),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='MP'  And Itemmaster.Grp = '" + mcode + "' And Stock.Qty>0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "'"
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mMfgTotal = Val(mRs1.Fields(0))
               mRs1.Close
               oSheet.Rows.Cells(R + 1, 2).Value = "Total"
               oSheet.Rows.Cells(R + 1, 5).Value = Val(sfield1)
               'oSheet.Rows.Cells(R + 1, 11).Value = Val(mConsumeTotal)
               'oSheet.Rows.Cells(R + 1, 16).Value = Val(mJI)
               oSheet.Rows.Cells(R + 1, 17).Value = Val(clstock)

      End If
   ElseIf OBRG23C1.Value = True Then
        If OBTariff.Value = True Then
                oSheet.Rows.Cells(mline, 1).Select
                     If oSheet.Rows.Cells(mline, 1) = oSheet.Rows.Cells(1, 1) Then
                oSheet.Cells(mline, 1).Select
                    End If
                'sqlstring = " Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And Stores.Branch = Stock.Branch and DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock = 0 And Stores.AssociateCode = ''"
                
                sqlstring = "Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And " _
                        & " Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE " _
                        & " Where DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And " _
                        & " NotInStock = 0 And Stores.AssociateCode = '' And ItemMaster.Tariff = '" & CmbCode.Text & "' and " _
                        & " Stock.SubType not in ('OC','GT') and Stock.SubType not in ('MP') And " _
                        & " Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end)"
                
                
                mRs.Open sqlstring, cnt, adOpenDynamic, adLockReadOnly
                oSheet.range(temp).Select
                oSheet.Rows.Cells(ActiveCell.Row, 2) = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                oSheet.Rows.Cells(ActiveCell.Row, 3) = "Opening Balance"
                oSheet.Cells(ActiveCell.Row, 5) = Val(Round(mRs!Qty, 4))
                'oSheet.Cells(ActiveCell.Row, 20) = Val(Round(mRs!qty, 4))
                sfield = Val(Round(mRs!Qty, 4))
                clstock = Val(Round(mRs!Qty, 4))
                mop = Val(Round(mRs!Qty, 4))
                mRs.Close
                R = 19
                Rit = 1
                Do While Not rs.EOF
                    For f = 0 To rs.Fields.Count - 1
                       If C + f = 2 Then
                            .Cells(R, C + f).Formula = Format(rs.Fields(f).Value, "DD-MMM-YYYY")
                       ElseIf C + f = 5 Then
                            If Val(rs.Fields(f).Value) <> 0 Then
                                .Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                            Else
                               .Cells(R, C + f).Formula = ""
                            End If
                       ElseIf C + f = 3 Or C + f = 4 Then
                            .Cells(R, C + f).Formula = ""
                       ElseIf C + f = 11 And rs.Fields(0).Value <> "MP" Then
                            .Cells(R, 11).Formula = Val(rs.Fields(f).Value)
                       ElseIf C + f = 10 And rs.Fields(0).Value = "MP" Then
                            .Cells(R, 10).Formula = rs.Fields(f).Value
                       ElseIf C + f = 16 And rs.Fields(0).Value = "MP" Then
                            .Cells(R, 16).Formula = Val(rs.Fields(10).Value)
                       ElseIf C + f = 15 And rs.Fields(0).Value <> "MP" Then
                            .Cells(R, 15).Formula = rs.Fields(9).Value
                       ElseIf C + f <> "16" And C + f <> "11" And C + f <> "10" And C + f <> "15" Then
                            .Cells(R, C + f).Formula = rs.Fields(f).Value
                       End If
                       If C + f = 1 Then
                        oSheet.Rows.Cells(R, 1).Formula = R - 18
                       End If
                       If C + f = 5 Then
                            'If Val(mPTotal) = 0 Then
                            '    mPTotal = Val(mPTotal + sfield + Val(rs.Fields(f).Value))
                            'Else
                                mPTotal = Val(mPTotal + Val(rs.Fields(f).Value))
                            'End If
                       ElseIf C + f = 11 Then
                            efield = Val(efield + Val(rs.Fields(f).Value))
                       ElseIf C + f = 16 Then
                            Efield1 = Val(Efield1 + Val(rs.Fields(10).Value))
                       ElseIf C + f = 17 Then
                                If R = 19 Then
                                    oSheet.Rows.Cells(R, 17).Formula = Val(rs.Fields(4).Value)
                                    clstock = Val(clstock + rs.Fields(4).Value)
                                Else
                                    clstock = Val((clstock + rs.Fields(4).Value) - (rs.Fields(10).Value))
                                    oSheet.Rows.Cells(R, 17).Formula = Val(clstock)
                                End If
                       End If
                       If C + f = 18 Then
                            oSheet.Cells(R, C + f).Borders(xlOutline).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlBottom).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlRight).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlTop).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f + C).Borders.LineStyle = xlContinuous
                       Else
                            oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                     
                       End If
                    Next f
                    rs.MoveNext
                    R = R + 1
                Loop
               'Jobwork receive Total
               sqlstring = "Select Isnull(Sum(Qty),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='FS' And Stock.Qty>0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "'"
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mJRTotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Jobwork Issue Total
               sqlstring = "Select Isnull(Sum(Qty),0) as Qty From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='IS' And Stock.Qty<0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "' "
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mJITotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Home consumtion total
               sqlstring = "Select Isnull(Sum(Qty),0) as Qty From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='MP' And Stock.Qty<0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "' "
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mConsumeTotal = Val(mRs1.Fields(0))
               mRs1.Close
               oSheet.Rows.Cells(R + 1, 2).Value = "Total"
               oSheet.Rows.Cells(R + 1, 5).Value = Val(mop + mPTotal + mJRTotal)
               oSheet.Rows.Cells(R + 1, 11).Value = Val(efield)
               oSheet.Rows.Cells(R + 1, 16).Value = Val(Efield1)
               oSheet.Rows.Cells(R + 1, 17).Value = Val(clstock)
'               oSheet.Rows.Cells(R + 2, 2).Value = "Absract"
'               oSheet.Rows.Cells(R + 2, 2).Font.Bold = True
'               oSheet.Rows.Cells(R + 3, 2).Value = "Opening"
'               oSheet.Rows.Cells(R + 3, 3).Value = Val(mop)
'               oSheet.Rows.Cells(R + 4, 1).Value = "(+)"
'               oSheet.Rows.Cells(R + 4, 2).Value = "Purchase"
'               oSheet.Rows.Cells(R + 4, 3).Value = Val(mPTotal)
'               oSheet.Rows.Cells(R + 5, 3).Value = Val(mop + mPTotal)
'               oSheet.Rows.Cells(R + 6, 1).Value = "(+)"
'               oSheet.Rows.Cells(R + 6, 2).Value = "Jobwork Receive"
'               oSheet.Rows.Cells(R + 6, 3).Value = Val(mJRTotal)
'               oSheet.Rows.Cells(R + 7, 3).Value = Val(mop + mPTotal + mJRTotal)
'               oSheet.Rows.Cells(R + 8, 1).Value = "(-)"
'               oSheet.Rows.Cells(R + 8, 2).Value = "Home Consumption"
'               oSheet.Rows.Cells(R + 8, 3).Value = Val(mConsumeTotal)
'               oSheet.Rows.Cells(R + 9, 3).Value = Val(mop + mPTotal + mJRTotal) - Val(mJRTotal)
'               oSheet.Rows.Cells(R + 10, 1).Value = "(-)"
'               oSheet.Rows.Cells(R + 10, 2).Value = "Jobwork Issue"
'               oSheet.Rows.Cells(R + 10, 3).Value = Val(mJITotal)
'               oSheet.Rows.Cells(R + 11, 2).Value = "Closing"
'               oSheet.Rows.Cells(R + 11, 3).Value = Val(ClStock)
            
 'for C part 1 Group wise
        ElseIf OBGroup.Value = True Then
                oSheet.Rows.Cells(mline, 1).Select
                     If oSheet.Rows.Cells(mline, 1) = oSheet.Rows.Cells(1, 1) Then
                oSheet.Cells(mline, 1).Select
                    End If
                'sqlstring = " Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And Stores.Branch = Stock.Branch and DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock = 0 And Stores.AssociateCode = ''"
                mcode = FindValue("Select code from itemmaster where name = '" + CmbCode.Text + "'")
                sqlstring = "Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And " _
                        & " Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE " _
                        & " Where DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And " _
                        & " NotInStock = 0 And Stores.AssociateCode = '' And ItemMaster.GRP = '" & mcode & "' and " _
                        & " Stock.SubType not in ('OC','GT') and Stock.SubType not in ('MP') And " _
                        & " Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end)"
                
                
                mRs.Open sqlstring, cnt, adOpenDynamic, adLockReadOnly
                oSheet.range(temp).Select
                oSheet.Rows.Cells(ActiveCell.Row, 2) = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                oSheet.Rows.Cells(ActiveCell.Row, 3) = "Opening Balance"
                oSheet.Cells(ActiveCell.Row, 5) = Val(Round(mRs!Qty, 4))
                'oSheet.Cells(ActiveCell.Row, 20) = Val(Round(mRs!qty, 4))
                sfield = Val(Round(mRs!Qty, 4))
                clstock = Val(Round(mRs!Qty, 4))
                mop = Val(Round(mRs!Qty, 4))
                mRs.Close
                R = 19
                Rit = 1
                Do While Not rs.EOF
                    For f = 0 To rs.Fields.Count - 1
                       If C + f = 2 Then
                            .Cells(R, C + f).Formula = Format(rs.Fields(f).Value, "DD-MMM-YYYY")
                       ElseIf C + f = 5 Then
                            If Val(rs.Fields(f).Value) <> 0 Then
                                .Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                            Else
                               .Cells(R, C + f).Formula = ""
                            End If
                       ElseIf C + f = 3 Or C + f = 4 Then
                            .Cells(R, C + f).Formula = ""
                       ElseIf C + f = 11 And rs.Fields(0).Value <> "MP" Then
                            .Cells(R, 11).Formula = Val(rs.Fields(f).Value)
                       ElseIf C + f = 10 And rs.Fields(0).Value <> "MP" Then
                            .Cells(R, 10).Formula = rs.Fields(f).Value
                       ElseIf C + f = 16 And rs.Fields(0).Value = "MP" Then
                            .Cells(R, 16).Formula = Val(rs.Fields(10).Value)
                       ElseIf C + f = 15 And rs.Fields(0).Value = "MP" Then
                            .Cells(R, 15).Formula = rs.Fields(9).Value
                       ElseIf C + f <> "16" And C + f <> "11" And C + f <> "10" And C + f <> "15" Then
                            .Cells(R, C + f).Formula = rs.Fields(f).Value
                       End If
                       If C + f = 1 Then
                        oSheet.Rows.Cells(R, 1).Formula = R - 18
                       End If
                       If C + f = 5 Then
                            'If Val(mPTotal) = 0 Then
                            '    mPTotal = Val(mPTotal + sfield + Val(rs.Fields(f).Value))
                            'Else
                                mPTotal = Val(mPTotal + Val(rs.Fields(f).Value))
                            'End If
                       ElseIf C + f = 11 Then
                            efield = Val(efield + Val(rs.Fields(f).Value))
                       ElseIf C + f = 16 Then
                            Efield1 = Val(Efield1 + Val(rs.Fields(10).Value))
                       ElseIf C + f = 17 Then
                                If R = 19 Then
                                    oSheet.Rows.Cells(R, 17).Formula = Val(rs.Fields(4).Value)
                                    clstock = Val(clstock + rs.Fields(4).Value)
                                Else
                                    clstock = Val((clstock + rs.Fields(4).Value) - (rs.Fields(10).Value))
                                    oSheet.Rows.Cells(R, 17).Formula = Val(clstock)
                                End If
                       End If
                       If C + f = 18 Then
                            oSheet.Cells(R, C + f).Borders(xlOutline).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlBottom).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlRight).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlTop).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f + C).Borders.LineStyle = xlContinuous
                       Else
                            oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                     
                       End If
                    Next f
                    rs.MoveNext
                    R = R + 1
                Loop
               'Jobwork receive Total
               sqlstring = "Select Isnull(Sum(Qty),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='FS' And ItemMaster.GRP = '" & mcode & "' And Stock.Qty>0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "'"
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mJRTotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Jobwork Issue Total
               sqlstring = "Select Isnull(Sum(Qty),0) as Qty From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='IS' And ItemMaster.GRP = '" & mcode & "' And Stock.Qty<0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "' "
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mJITotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Home consumtion total
               sqlstring = "Select Isnull(Sum(Qty),0) as Qty From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='MP' And ItemMaster.GRP = '" & mcode & "' And Stock.Qty<0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "' "
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mConsumeTotal = Val(mRs1.Fields(0))
               mRs1.Close
               oSheet.Rows.Cells(R + 1, 2).Value = "Total"
               oSheet.Rows.Cells(R + 1, 5).Value = Val(mPTotal + mJRTotal)
               oSheet.Rows.Cells(R + 1, 11).Value = Val(efield)
               oSheet.Rows.Cells(R + 1, 16).Value = Val(Efield1)
               oSheet.Rows.Cells(R + 1, 17).Value = Val(clstock)
               
            
            ElseIf OBProduct.Value = True Then
                oSheet.Rows.Cells(mline, 1).Select
                     If oSheet.Rows.Cells(mline, 1) = oSheet.Rows.Cells(1, 1) Then
                oSheet.Cells(mline, 1).Select
                    End If
                'sqlstring = " Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And Stores.Branch = Stock.Branch and DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock = 0 And Stores.AssociateCode = ''"
                mcode = FindValue("Select code from itemmaster where name = '" + CmbCode.Text + "'")
                sqlstring = "Select isnull(Sum(Qty),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And " _
                        & " Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE " _
                        & " Where DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And " _
                        & " NotInStock = 0 And Stores.AssociateCode = '' And ItemMaster.Name = '" & mcode & "' and " _
                        & " Stock.SubType not in ('OC','GT') and Stock.SubType not in ('MP') And " _
                        & " Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end)"
                
                
                mRs.Open sqlstring, cnt, adOpenDynamic, adLockReadOnly
                oSheet.range(temp).Select
                oSheet.Rows.Cells(ActiveCell.Row, 2) = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                oSheet.Rows.Cells(ActiveCell.Row, 3) = "Opening Balance"
                oSheet.Cells(ActiveCell.Row, 5) = Val(Round(mRs!Qty, 4))
                'oSheet.Cells(ActiveCell.Row, 20) = Val(Round(mRs!qty, 4))
                sfield = Val(Round(mRs!Qty, 4))
                clstock = Val(Round(mRs!Qty, 4))
                mop = Val(Round(mRs!Qty, 4))
                mRs.Close
                R = 19
                Rit = 1
                Do While Not rs.EOF
                    For f = 0 To rs.Fields.Count - 1
                       If C + f = 2 Then
                            .Cells(R, C + f).Formula = Format(rs.Fields(f).Value, "DD-MMM-YYYY")
                       ElseIf C + f = 5 Then
                            If Val(rs.Fields(f).Value) <> 0 Then
                                .Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                            Else
                               .Cells(R, C + f).Formula = ""
                            End If
                       ElseIf C + f = 3 Or C + f = 4 Then
                            .Cells(R, C + f).Formula = ""
                       ElseIf C + f = 11 And rs.Fields(0).Value <> "MP" Then
                            .Cells(R, 11).Formula = Val(rs.Fields(f).Value)
                       ElseIf C + f = 10 And rs.Fields(0).Value <> "MP" Then
                            .Cells(R, 10).Formula = rs.Fields(f).Value
                       ElseIf C + f = 16 And rs.Fields(0).Value = "MP" Then
                            .Cells(R, 16).Formula = Val(rs.Fields(10).Value)
                       ElseIf C + f = 15 And rs.Fields(0).Value = "MP" Then
                            .Cells(R, 15).Formula = rs.Fields(9).Value
                       ElseIf C + f <> "16" And C + f <> "11" And C + f <> "10" And C + f <> "15" Then
                            .Cells(R, C + f).Formula = rs.Fields(f).Value
                       End If
                       If C + f = 1 Then
                        oSheet.Rows.Cells(R, 1).Formula = R - 18
                       End If
                       If C + f = 5 Then
                            'If Val(mPTotal) = 0 Then
                            '    mPTotal = Val(mPTotal + sfield + Val(rs.Fields(f).Value))
                            'Else
                                mPTotal = Val(mPTotal + Val(rs.Fields(f).Value))
                            'End If
                       ElseIf C + f = 11 Then
                            efield = Val(efield + Val(rs.Fields(f).Value))
                       ElseIf C + f = 16 Then
                            Efield1 = Val(Efield1 + Val(rs.Fields(10).Value))
                       ElseIf C + f = 17 Then
                                If R = 19 Then
                                    oSheet.Rows.Cells(R, 17).Formula = Val(rs.Fields(4).Value)
                                    clstock = Val(clstock + rs.Fields(4).Value)
                                Else
                                    clstock = Val((clstock + rs.Fields(4).Value) - (rs.Fields(10).Value))
                                    oSheet.Rows.Cells(R, 17).Formula = Val(clstock)
                                End If
                       End If
                       If C + f = 18 Then
                            oSheet.Cells(R, C + f).Borders(xlOutline).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlBottom).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlRight).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f).Borders(xlTop).LineStyle = xlContinuous
                            oSheet.Cells(R, C + f + C).Borders.LineStyle = xlContinuous
                       Else
                            oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                     
                       End If
                    Next f
                    rs.MoveNext
                    R = R + 1
                Loop
               'Jobwork receive Total
               sqlstring = "Select Isnull(Sum(Qty),0) From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='FS' And ItemMaster.GRP = '" & mcode & "' And Stock.Qty>0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "'"
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mJRTotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Jobwork Issue Total
               sqlstring = "Select Isnull(Sum(Qty),0) as Qty From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='IS' And ItemMaster.GRP = '" & mcode & "' And Stock.Qty<0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "' "
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mJITotal = Val(mRs1.Fields(0))
               mRs1.Close
               'Home consumtion total
               sqlstring = "Select Isnull(Sum(Qty),0) as Qty From Stock Inner Join Itemmaster On Stock.code = itemmaster.code " _
                            & " Where Subtype ='MP' And ItemMaster.GRP = '" & mcode & "' And Stock.Qty<0 and notinstock ='0' " _
                            & " and Stock.Docdate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' and stock.Branch='" + gBranch + "' "
               mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
               mConsumeTotal = Val(mRs1.Fields(0))
               mRs1.Close
               oSheet.Rows.Cells(R + 1, 2).Value = "Total"
               oSheet.Rows.Cells(R + 1, 5).Value = Val(mPTotal + mJRTotal)
               oSheet.Rows.Cells(R + 1, 11).Value = Val(efield)
               oSheet.Rows.Cells(R + 1, 16).Value = Val(Efield1)
               oSheet.Rows.Cells(R + 1, 17).Value = Val(clstock)
               
            End If
            
            
ElseIf OBRG23A2.Value = True Then
    R = 19
   Dim mOp1 As String, mOp2 As String, mOp3 As String, mOp4 As String
            oSheet.Rows.Cells(R, 2) = "Opening Balance"
       If ChkTfat.Value = True Then
            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000009987'),0) + isnull(sum(debit-credit),0) as Opening from ledger where Branch = '" + gBranch + "' And code='000009987' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 3).Formula = CStr(Val(mRs!Opening))
            OBedTotal = Val(mRs!Opening)
            mRs.Close
       Else
            mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where  Yearcode = '00100000000' And Code='000009998')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000009998' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 3).Formula = CStr(Val(mRs!Opening))
            OBedTotal = OBedTotal + Val(mRs!Opening)
            mRs.Close
       End If
       If ChkTfat.Value = True Then
            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000100014'),0) + isnull(sum(debit-credit),0) as Opening from ledger where  branch = '" + gBranch + "' And code='000100014'and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 4).Formula = CStr(Val(mRs!Opening))
            OADCtotal = OADCtotal + Val(mRs!Opening)
            mRs.Close
       Else
            mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where Yearcode = '00100000000' And Code='000100014')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000100014' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 4).Formula = CStr(Val(mRs!Opening))
            OADCtotal = OADCtotal + Val(mRs!Opening)
            mRs.Close
       End If
       If ChkTfat.Value = True Then
            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code= '000009979'),0)+ isnull(sum(debit-credit),0) as Opening from ledger where Branch = '" + gBranch + "' And code='000009979' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' "
            oSheet.Rows.Cells(R, 5).Formula = Val(mRs!Opening)
            OCessTotal = OCessTotal + Val(mRs!Opening)
            mRs.Close
       Else
            mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where Yearcode = '00100000000' And Code='000100013')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000100013' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 5).Formula = CStr(Val(mRs!Opening))
            OCessTotal = OCessTotal + Val(mRs!Opening)
            mRs.Close
       End If
       If ChkTfat.Value = True Then
            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000009978'),0)+isnull(sum(debit-credit),0) as Opening from ledger where Branch = '" + gBranch + "' And code='000009978' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 6).Formula = Val(mRs!Opening)
            OShecesstotal = OShecesstotal + Val(mRs!Opening)
            mRs.Close
       Else
            mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where Yearcode = '00100000000' And Code='000100012')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000100012' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 6).Formula = CStr(Val(mRs!Opening))
            OShecesstotal = OShecesstotal + Val(mRs!Opening)
            mRs.Close
       End If
            oSheet.Rows.Cells(R, 26) = (Val(oSheet.Rows.Cells(R, 3).Value) + Val(oSheet.Rows.Cells(R, 15).Value)) - Val(oSheet.Rows.Cells(R, 22).Value)
            oSheet.Rows.Cells(R, 27) = CStr((Val(oSheet.Rows.Cells(R, 4).Value) + Val(oSheet.Rows.Cells(R, 16).Value)) - Val((oSheet.Rows.Cells(R, 23).Value)))
            oSheet.Rows.Cells(R, 28) = (Val(oSheet.Rows.Cells(R, 5).Value) + Val(oSheet.Rows.Cells(R, 17).Value)) - Val(oSheet.Rows.Cells(R, 24).Value)
            oSheet.Rows.Cells(R, 29) = (Val(oSheet.Rows.Cells(R, 6).Value) + Val(oSheet.Rows.Cells(R, 18).Value)) - Val(oSheet.Rows.Cells(R, 25).Value)
         R = R + 1
         C = 1
        Dim ECCNo As String
        Dim range As String
        Dim Div As String
Do While rs.EOF <> True
    For f = 0 To rs.Fields.Count - 1
        'Dim mcode As String
        If rs.Fields(3) <> "" Then
            mcode = FindValue("Select Code From Master Where Name = '" + rs.Fields(3) + "'")
        ElseIf rs.Fields(16) <> "" Then
             mcode = FindValue("Select Code From Master Where Name = '" + rs.Fields(16) + "'")
        End If
        If C + f = 1 Then
             oSheet.Rows.Cells(R, C + f) = R - 19 'rs.Fields(0).Value
        ElseIf C + f = 2 Then
             oSheet.Rows.Cells(R, C + f) = Format(rs.Fields(f).Value, "DD-mmm-yyyy")
        ElseIf C + f = 3 Or C + f = 4 Or C + f = 5 Or C + f = 6 Then
              If ChkTfat.Value <> True Then
                  If R = 20 Then
                        If C + f = 3 Then
                              'mRs.Open "Select isnull(sum(debit-credit),0) as Opening from ledger where code='000009998' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
                              mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where  Branch = Ledger.Branch And Yearcode = '00100000000' And Code='000009998')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000009998' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' group BY Ledger.Branch"
                              If mRs.EOF <> True Then oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                              mRs.Close
                        ElseIf C + f = 4 Then
                              'mRs.Open " select Isnull(sum(debit-credit),0) as Opening from ledger where code='000100014' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Branch = '" + gBranch + "' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
                              mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where  Branch = Ledger.Branch And Yearcode = '00100000000' And Code='000100014')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000100014' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' Group By Ledger.Branch "
                              If mRs.EOF <> True Then oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                              mRs.Close
                        ElseIf C + f = 5 Then
                              'mRs.Open " select Isnull(sum(debit-credit),0) as Opening from ledger where code='000100013' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Branch = '" + gBranch + "' And Left(Authorise,1)= 'A'"
                              mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where  Branch = Ledger.Branch And Yearcode = '00100000000' And Code='000100013')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000100013' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' Group By Ledger.Branch "
                              If mRs.EOF <> True Then oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                              mRs.Close
                        ElseIf C + f = 6 Then
                              'mRs.Open " select isnull(sum(debit-credit),0) as Opening from ledger where code='000100012' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Branch = '" + gBranch + "' And Left(Authorise,1)= 'A'"
                              mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where  Branch = Ledger.Branch And Yearcode = '00100000000' And Code='000100012')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000100012' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' Group By Ledger.Branch "
                              If mRs.EOF <> True Then oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                              mRs.Close
                        End If
                   Else
                      If C + f = 3 Then
                            oSheet.Rows.Cells(R, C + f).Formula = CStr(Val(Val(oSheet.Rows.Cells(R - 1, 3).Value) + Val(oSheet.Rows.Cells(R - 1, 15).Value)) - Val(oSheet.Rows.Cells(R - 1, 22).Value))
                      ElseIf C + f = 4 Then
                            oSheet.Rows.Cells(R, C + f).Formula = Val((Val(oSheet.Rows.Cells(R - 1, 4).Value) + Val(oSheet.Rows.Cells(R - 1, 16).Value)) - Val((oSheet.Rows.Cells(R - 1, 23).Value)))
                      ElseIf C + f = 5 Then
                            oSheet.Rows.Cells(R, C + f).Formula = (Val(oSheet.Rows.Cells(R - 1, 5).Value) + Val(oSheet.Rows.Cells(R - 1, 17).Value)) - Val(oSheet.Rows.Cells(R - 1, 24).Value)
                      ElseIf C + f = 6 Then
                            oSheet.Rows.Cells(R, C + f).Formula = (Val(oSheet.Rows.Cells(R - 1, 6).Value) + Val(oSheet.Rows.Cells(R - 1, 18).Value)) - Val(oSheet.Rows.Cells(R - 1, 25).Value)
                      End If
                  End If
              Else
                If R = 20 Then
                  If C + f = 3 Then
                        
                        mRs.Open "Select isnull(sum(debit-credit),0) as Opening from ledger where code='000009987' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
                        oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                        mRs.Close
                  ElseIf C + f = 4 Then
                        mRs.Open " select Isnull(sum(debit-credit),0) as Opening from ledger where code='000100014' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Branch = '" + gBranch + "' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
                        oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                        mRs.Close
                  ElseIf C + f = 5 Then
                        mRs.Open " select Isnull(sum(debit-credit),0) as Opening from ledger where code='000009979' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Branch = '" + gBranch + "' And Left(Authorise,1)= 'A'"
                        oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                        mRs.Close
                  ElseIf C + f = 6 Then
                        mRs.Open " select isnull(sum(debit-credit),0) as Opening from ledger where code='000009978' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Branch = '" + gBranch + "' And Left(Authorise,1)= 'A'"
                        oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                        mRs.Close
                  End If
                Else
                  If C + f = 3 Then
                        oSheet.Rows.Cells(R, C + f).Formula = oSheet.Rows.Cells(R - 1, 26).Value
                  ElseIf C + f = 4 Then
                        oSheet.Rows.Cells(R, C + f).Formula = oSheet.Rows.Cells(R - 1, 27).Value
                  ElseIf C + f = 5 Then
                        oSheet.Rows.Cells(R, C + f).Formula = oSheet.Rows.Cells(R - 1, 28).Value
                  ElseIf C + f = 6 Then
                        oSheet.Rows.Cells(R, C + f).Formula = oSheet.Rows.Cells(R - 1, 29).Value
                  End If
                End If
              End If
        ElseIf C + f = 10 Then
             'If rs.Fields(3) <> "" Then
                ECCNo = FindValue("Select Top 1 ECCNo from ExciseDetails where code = '" + mcode + "' And EccNO<>''")
                oSheet.Rows.Cells(R, C + f) = ECCNo
             'Else
             '   oSheet.Rows.Cells(R, C + f) = ""
             'End If
        ElseIf C + f = 19 Then
             oSheet.Rows.Cells(R, C + f) = rs.Fields(f).Value
        ElseIf C + f = 7 Then
            If rs.Fields(3).Value = "" Then
                oSheet.Rows.Cells(R, C + f) = rs.Fields(16).Value
            Else
                oSheet.Rows.Cells(R, C + f) = rs.Fields(3).Value
            End If
        ElseIf C + f = 8 Then
            
        ElseIf C + f = 9 Then
             oSheet.Rows.Cells(R, C + f) = rs.Fields(4).Value
        ElseIf C + f = 11 Then
          'If rs.Fields(3) <> "" Then
            range = FindValue("Select Top 1 range   From ExciseDetails Where Code = '" + mcode + "' And Range<>''")
            Div = FindValue("Select Top 1 Div   From ExciseDetails Where Code = '" + mcode + "' And Div<>''")
            oSheet.Rows.Cells(R, C + f) = range + "-" + Div
          'Else
          '  oSheet.Rows.Cells(R, C + f) = ""
          'End If
        ElseIf C + f = 12 Then
            oSheet.Rows.Cells(R, C + f) = ""
        ElseIf C + f = 13 Then
            If IsNull(rs.Fields(9).Value) = True Then
                rs.Fields(9).Value = 0
            Else
                oSheet.Rows.Cells(R, C + f) = IIf(IsNull(rs.Fields(9).Value) = True, 0, Val(rs.Fields(9).Value))
            End If
        ElseIf C + f = 14 Then
                If IsNull(rs.Fields(10).Value) = True Then
                    oSheet.Rows.Cells(R, C + f) = 0
                Else
                    oSheet.Rows.Cells(R, C + f) = IIf(IsNull((rs.Fields(10).Value)) = True, 0, Val(rs.Fields(10).Value))
                End If
        ElseIf C + f = 15 Then
            oSheet.Rows.Cells(R, C + f) = IIf(IsNull((rs.Fields(11).Value)) = True, 0, Val(rs.Fields(11).Value))
            CBedTotal = CBedTotal + Val(rs.Fields(11).Value)
        ElseIf C + f = 16 Then
            oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(26))
            CADCTotal = CADCTotal + Val(rs.Fields(26))
            'mRs.Close
        ElseIf C + f = 17 Then
                oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(12).Value)
            CCessTotal = CCessTotal + Val(rs.Fields(12).Value)
        ElseIf C + f = 18 Then
            oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(13).Value)
            CShecessTotal = CShecessTotal + Val(rs.Fields(13).Value)
        ElseIf C + f = 19 Then
            oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(17).Value)
        ElseIf C + f = 20 Then
            oSheet.Rows.Cells(R, C + f) = ""
        ElseIf C + f = 21 Then
            If rs.Fields(16) <> "" Then
                'ECCNo = FindValue("Select ECCno From ExciseDetails Where Code = '" + mCode + "'")
                'oSheet.Rows.Cells(R, C + f) = ECCNo
                oSheet.Rows.Cells(R, C + f) = ""
            Else
                oSheet.Rows.Cells(R, C + f) = ""
            End If
        ElseIf C + f = 22 Then 'BED Amt
            oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(22).Value)
            mBedTotal = mBedTotal + Val(rs.Fields(22).Value)
        ElseIf C + f = 23 Then 'ADC Amt
            oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(23).Value)
            mADCTotal = mADCTotal + Val(rs.Fields(23).Value)
        ElseIf C + f = 24 Then 'Cess Amt
            oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(24).Value)
            mCessTotal = mCessTotal + Val(rs.Fields(24).Value)
        ElseIf C + f = 25 Then 'Shecess
            oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(25).Value)
            mSheCessTotal = mSheCessTotal + Val(rs.Fields(25).Value)
        ElseIf C + f = 26 Then
            oSheet.Rows.Cells(R, C + f) = 0
        ElseIf C + f = 28 Then
            oSheet.Rows.Cells(R, C + f) = 0
        ElseIf C + f = 29 Then
            oSheet.Rows.Cells(R, C + f) = 0
        ElseIf C + f = 30 Then
            oSheet.Rows.Cells(R, C + f) = ""
        Else
            oSheet.Rows.Cells(R, C + f) = rs.Fields(f).Value
            oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
        End If
        oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
     Next f
     mGBedTotal = (Val(oSheet.Rows.Cells(R, 3).Value) + Val(oSheet.Rows.Cells(R, 15).Value)) - Val(oSheet.Rows.Cells(R, 22).Value)
     oSheet.Rows.Cells(R, 26) = CStr(mGBedTotal)
     oSheet.Cells(R, 26).Borders.LineStyle = xlContinuous
     mGADCTotal = (Val(oSheet.Rows.Cells(R, 4).Value) + Val(oSheet.Rows.Cells(R, 16).Value)) - Val((oSheet.Rows.Cells(R, 23).Value))
     oSheet.Rows.Cells(R, 27) = CStr(mGADCTotal)
     oSheet.Cells(R, 27).Borders.LineStyle = xlContinuous
     mGCessTotal = (Val(oSheet.Rows.Cells(R, 5).Value) + Val(oSheet.Rows.Cells(R, 17).Value)) - Val(oSheet.Rows.Cells(R, 24).Value)
     oSheet.Rows.Cells(R, 28) = CStr(mGCessTotal)
     oSheet.Cells(R, 28).Borders.LineStyle = xlContinuous
     mGSheCesstotal = (Val(oSheet.Rows.Cells(R, 6).Value) + Val(oSheet.Rows.Cells(R, 18).Value)) - Val(oSheet.Rows.Cells(R, 25).Value)
     oSheet.Rows.Cells(R, 29) = CStr(mGSheCesstotal)
     oSheet.Cells(R, 29).Borders.LineStyle = xlContinuous
     oSheet.Rows.Cells(R, 30) = ""
     oSheet.Cells(R, 30).Borders.LineStyle = xlContinuous
     
     rs.MoveNext
     R = R + 1
   Loop
   oSheet.Rows.Cells(R, 1) = "TOTAL"
   oSheet.Rows.Cells(R, 1).Font.Bold = True
   oSheet.Rows.Cells(R, 15) = Val(CBedTotal)
   oSheet.Rows.Cells(R, 16) = Val(CADCTotal)
   oSheet.Rows.Cells(R, 17) = Val(CCessTotal)
   oSheet.Rows.Cells(R, 18) = Val(CShecessTotal)
   oSheet.Rows.Cells(R, 15).Font.Bold = True
   oSheet.Rows.Cells(R, 16).Font.Bold = True
   oSheet.Rows.Cells(R, 17).Font.Bold = True
   oSheet.Rows.Cells(R, 18).Font.Bold = True
   R = R + 2
'   oSheet.Rows.Cells(R, 1) = "Abstract"
'   oSheet.Rows.Cells(R, 1).Font.Bold = True
'   oSheet.Rows.Cells(R, 3) = "Excise"
'   oSheet.Rows.Cells(R, 3).Font.Bold = True
'   oSheet.Rows.Cells(R, 4) = "Ed.Cess"
'   oSheet.Rows.Cells(R, 4).Font.Bold = True
'   oSheet.Rows.Cells(R, 5) = "S.H.E.Cess"
'   oSheet.Rows.Cells(R, 5).Font.Bold = True
'   oSheet.Rows.Cells(R, 6) = "ADC"
'   oSheet.Rows.Cells(R, 6).Font.Bold = True
'
'   'For Opening Total
'   oSheet.Rows.Cells(R + 1, 1) = "Opening Balance"
'   oSheet.Rows.Cells(R + 1, 3) = Val(OBedTotal)
'   oSheet.Rows.Cells(R + 1, 4) = Val(OCessTotal)
'   oSheet.Rows.Cells(R + 1, 5) = Val(OShecesstotal)
'   oSheet.Rows.Cells(R + 1, 6) = Val(OADCtotal)
'
'   'For Input credit total print
'   oSheet.Rows.Cells(R + 2, 1) = "Input Credit Excise"
'   oSheet.Rows.Cells(R + 2, 3) = Val(CBedTotal)
'   oSheet.Rows.Cells(R + 2, 4) = Val(CCessTotal)
'   oSheet.Rows.Cells(R + 2, 5) = Val(CShecessTotal)
'   oSheet.Rows.Cells(R + 2, 6) = Val(CADCTotal)
'   'For input Ser tax
'   oSheet.Rows.Cells(R + 3, 1) = "Input Credit S.tax"
'   oSheet.Rows.Cells(R + 3, 3) = 0
'   oSheet.Rows.Cells(R + 3, 4) = 0
'   oSheet.Rows.Cells(R + 3, 5) = 0
'   oSheet.Rows.Cells(R + 3, 6) = 0
'   'total Input Credit
'   oSheet.Rows.Cells(R + 4, 1) = "Total Input Credit"
'   oSheet.Rows.Cells(R + 4, 3) = Val(OBedTotal) + Val(CBedTotal)
'   oSheet.Rows.Cells(R + 4, 4) = Val(OCessTotal) + Val(CCessTotal)
'   oSheet.Rows.Cells(R + 4, 5) = Val(OShecesstotal) + Val(CShecessTotal)
'   oSheet.Rows.Cells(R + 4, 6) = Val(OADCtotal) + Val(CADCTotal)
'   'Total Debit
'   oSheet.Rows.Cells(R + 5, 1) = "Debit Duty"
'   oSheet.Rows.Cells(R + 5, 3) = Val(mBedTotal)
'   oSheet.Rows.Cells(R + 5, 4) = Val(mCessTotal)
'   oSheet.Rows.Cells(R + 5, 5) = Val(mSheCessTotal)
'   oSheet.Rows.Cells(R + 5, 6) = Val(mADCTotal)
'   'Debit Duty export
'   oSheet.Rows.Cells(R + 6, 1) = "Debit Duty (Export)"
'   oSheet.Rows.Cells(R + 6, 3) = 0
'   oSheet.Rows.Cells(R + 6, 4) = 0
'   oSheet.Rows.Cells(R + 6, 5) = 0
'   oSheet.Rows.Cells(R + 6, 6) = 0
'   'Closing Balance
'   oSheet.Rows.Cells(R + 7, 1) = "Closing Balance"
'   oSheet.Rows.Cells(R + 7, 3) = CStr(Val(OBedTotal) + Val(CBedTotal) - Val(mBedTotal))
'   oSheet.Rows.Cells(R + 7, 4) = CStr(Val(OCessTotal) + Val(CCessTotal) - Val(mCessTotal))
'   oSheet.Rows.Cells(R + 7, 5) = CStr(Val(OShecesstotal) + Val(CShecessTotal) - Val(mSheCessTotal))
'   oSheet.Rows.Cells(R + 7, 6) = CStr(Val(OADCtotal) + Val(CADCTotal) - Val(mADCTotal))
'   'oSheet.range("A1:Q1").HorizontalAlignment = xlCenter
'   'oSheet.range("A1:Q1").VerticalAlignment = xlCenter
'
End If
      With Application
        .StatusBar = False
        .ScreenUpdating = True
      End With
End With
End Sub
Private Sub C1_Change()
C2.Value = False
End Sub
Private Sub C2_Change()
C1.Value = False
End Sub
Private Sub ChkAllocation_Click()
Dim i As Integer

If ChkAllocation.Value = True Then
        
    mRs.Open " select distinct name from allocations order by name ", cnt, adOpenStatic, adLockReadOnly
    
    Me.MousePointer = vbHourglass
    txty = 1
    TDist = 240
    mACount = mRs.RecordCount
    For i = 0 To CInt(mRs.RecordCount) - 1
    mAllocations(i) = mRs!Name
    For j = 0 To CInt(txty) - 1
        
        SrNo = i * CInt(txty) + j
        If SrNo > LstAllocation.Count - 1 Then
            Load LstAllocation(LstAllocation.Count)
            Load LblAlloName(LblAlloName.Count)
        End If
                
        If SrNo < 4 Then
            LstAllocation(SrNo).Left = TDist
            LstAllocation(SrNo).Top = 6000
            LblAlloName(SrNo).Left = TDist
            LblAlloName(SrNo).Top = 5640
        Else
            If LstAllocation(SrNo - 1).Top = 6000 Then TDist = 240
            LstAllocation(SrNo).Left = TDist
            LstAllocation(SrNo).Top = (LstAllocation(SrNo).Height + 100) + (LblAlloName(SrNo).Height + 100) + 6000
            LblAlloName(SrNo).Left = TDist
            LblAlloName(SrNo).Top = (LstAllocation(SrNo).Height + 100) + (LblAlloName(SrNo).Height + 100) + 5640
        End If
        'LstAllocation(srno).Text = srno + 1
        LstAllocation(SrNo).Visible = True
        LblAlloName(SrNo).Visible = True
        LblAlloName(SrNo).Caption = mRs!Name
        LstAllocation(SrNo).TabStop = False
        TDist = (LstAllocation(SrNo).Left) + 2000
        mRs1.Open " select dft from allocations where name ='" & mRs!Name & "' order by dft", cnt, adOpenStatic, adLockReadOnly
        LstAllocation(SrNo).Clear
        Do While mRs1.EOF <> True
            LstAllocation(SrNo).AddItem mRs1!dft
            mRs1.MoveNext
        Loop
        mRs1.Close
        
    Next j
LstAllocation(SrNo).Font.Size = 7
mRs.MoveNext
Next i
For i = SrNo + 1 To LstAllocation.UBound
LstAllocation(i).Visible = False
Next i
mRs.Close
Me.MousePointer = vbDefault
Else

For i = SrNo To LstAllocation.UBound
    LstAllocation(i).Visible = False
    LblAlloName(i).Visible = False
Next i
End If

End Sub

Private Sub CmbCode_Change()
    If OBTariff.Value = True Then
        LblSubPGroup.Visible = True
        LblSubPGroup.Caption = "Tariff Description :- " + FindValue("Select ChapterHead From tariffMaster Where Tariff ='" + CmbCode.Text + "'")
    ElseIf OBGroup.Value = True Then
        Dim mPGrp As String
        LstGroup.Clear
        mPGrp = Right(CmbCode.Text, 6)
        mRs.Open "Select Name From itemmaster where flag='L' and grp = '" + mPGrp + "' order by name ", cnt, adOpenStatic, adLockReadOnly
        While mRs.EOF <> True
            LstGroup.AddItem mRs.Fields(0)
            mRs.MoveNext
        Wend
        mRs.Close
    End If
    If CmbCode.Text = "" Then LblSubPGroup.Visible = False
End Sub

Private Sub CmbCode_Click()
    If OBTariff.Value = True Then
        LblSubPGroup.Visible = True
        LblSubPGroup.Caption = "Tariff Description :- " + FindValue("Select ChapterHead From tariffMaster Where Tariff ='" + CmbCode.Text + "'")
    ElseIf OBGroup.Value = True Then
        Dim mPGrp As String
        LstGroup.Clear
        mPGrp = Right(CmbCode.Text, 6)
        mRs.Open " select Name From itemmaster where flag='L' and grp = '" + mPGrp + "' order by name ", cnt, adOpenStatic, adLockReadOnly
        While mRs.EOF <> True
            LstGroup.AddItem mRs.Fields(0)
            mRs.MoveNext
        Wend
        mRs.Close
    End If
    If CmbCode.Text = "" Then LblSubPGroup.Visible = False
End Sub

Private Sub CmbCode_KeyDown(KeyCode As Integer, Shift As Integer)
    If OBTariff.Value = True Then
        LblSubPGroup.Visible = True
        LblSubPGroup.Caption = "Tariff Description :- " + FindValue("Select ChapterHead From tariffMaster Where Tariff ='" + CmbCode.Text + "'")
    Else
        LblSubPGroup.Visible = False
    End If
    If CmbCode.Text = "" Then LblSubPGroup.Visible = False
End Sub

Private Sub CmbCode_KeyPress(KeyAscii As Integer)
    If OBTariff.Value = True Then
        LblSubPGroup.Visible = True
        LblSubPGroup.Caption = "Tariff Description :- " + FindValue("Select ChapterHead From tariffMaster Where Tariff ='" + CmbCode.Text + "'")
    Else
        LblSubPGroup.Visible = False
    End If
    If CmbCode.Text = "" Then LblSubPGroup.Visible = False
End Sub

Private Sub CmbCode_KeyUp(KeyCode As Integer, Shift As Integer)
    If OBTariff.Value = True Then
        LblSubPGroup.Visible = True
        LblSubPGroup.Caption = "Tariff Description :- " + FindValue("Select ChapterHead From tariffMaster Where Tariff ='" + CmbCode.Text + "'")
    Else
        LblSubPGroup.Visible = False
    End If
    If CmbCode.Text = "" Then LblSubPGroup.Visible = False
End Sub

Private Sub CmbCode_LostFocus()
    If OBGroup.Value = True And OBGFormIV.Value = True Then
        Dim ICode As String
        ICode = FindValue("Select Code From Itemmaster Where Name ='" + CmbCode.Text + "'")
        mRs.Open "Select Name From itemmaster where CharIndex(Grp,'" + ICode + "') <> 0  And Name <> '" + CmbCode.Text + "' order by name ", cnt, adOpenStatic, adLockReadOnly
        LstGroup.Clear
        While mRs.EOF <> True
            LstGroup.AddItem mRs.Fields(0)
            mRs.MoveNext
        Wend
        mRs.Close
        LblSubPGroup.Visible = True
        LstGroup.Visible = True
    ElseIf OBTariff.Value = True Then
        LblSubPGroup.Visible = True
        LblSubPGroup.Caption = "Tariff Description :- " + FindValue("Select ChapterHead From tariffMaster Where Tariff ='" + CmbCode.Text + "'")
        If CmbCode.Text = "" Then LblSubPGroup.Visible = False
    Else
        LblSubPGroup.Visible = False
    End If
End Sub

Private Sub CmdConnect_Click()

End Sub

Private Sub CmdExecute_Click()
    CmdExecute.Caption = "Please Wait..."
    CmdExecute.FontItalic = True
    CmdExecute.Enabled = False
    If Dir(App.Path + "\TfatExcise.inf") <> "" Then
        ChkTfat.Value = True
    Else
        ChkTfat.Value = False
    End If
    'TfatExciseArtoPrint.inf for ART O PRINT
    
    If Dir(App.Path + "\TfatExciseArtoPrint.inf") <> "" Then
        gArt = True
    Else
        gArt = False
    End If
    If Dir(App.Path + "\TfatSuraj.inf") <> "" Then
        gKnack = True
    Else
        gKnack = False
    End If
    Dim sqlstr As String
    
    Dim R As Long
    If OBRG23A2.Value = False And obrg23c2.Value = False And OBPLA.Value = False And OBAnnexureIV.Value = False And OBAnnexureV.Value = False And OBAnnexureVIII.Value = False Then
            If CmbComp.Value = "" Or CmbBranch.Value = "" Or CmbStore.Value = "" Or CmbCode.Text = "" Then
                MsgBox "Dear Friend, Please Select Tariff!"
                CmdExecute.Enabled = True
                CmdExecute.FontItalic = False
                CmdExecute.Caption = "Generate"
                Exit Sub
                frmExcise.Show
                
            End If
    End If
   
   gBranch = Mid(CmbBranch.Text, 1, InStr(1, CmbBranch.Text, "-") - 1)
    
   Call Allo
   Set oExcel = CreateObject("Excel.Application")
   'oExcel.Visible = True
   Set oBook = oExcel.Workbooks.Add
        
   If OBGFormIV.Value = False Then
            Set oSheet = oBook.Worksheets(1)
            temp = "A11"
            rowno = 1
            oSheet.ResetAllPageBreaks
   End If
   If OBGFormIV.Value = True Then
        If OBGroup.Value = False Then
            Set oSheet = oBook.Worksheets(1)
            temp = "A11"
            rowno = 1
            oSheet.ResetAllPageBreaks
        End If
   End If
   
'-----------------------------------------  'FormIV Register'  ------------------------------------------------
If OBGFormIV.Value = True Then
            temp = "A16"
            minv = temp
            Dim Sdate As String, EDate As String
            Sdate = Format(DTPSDate.Value, "dd-MMM-yyyy")
            'SDate = FormatDateTime(DTPSDate.Value, vbGeneralDate)
            EDate = Format(DTPEDate.Value, "dd-MMM-yyyy")
            'EDate = FormatDateTime(DTPEDate.Value, vbGeneralDate)
            
            
            Dim rStock As New ADODB.Recordset
            Dim mSqlStr As String
            
        If OBName.Value = True Then
                Call FormIV
                'tcode = FindValue("Select Code From Itemmaster Where Name = '" + CmbCode.Text + "' ")
                ICode = FindValue("Select Code From Itemmaster Where Name = '" + CmbCode.Text + "' ")
                
                mSqlStr = "Select Convert(varchar(11),a.Docdate,103) as date ,Sum(Case When a.SubType In ('IC','RP','IM','CP')"
                mSqlStr = mSqlStr + " And a.NotInStock = 0  And Left(a.AuthoRise,1) ='A'"
                mSqlStr = mSqlStr + " And a.DocDate Between '" + Sdate + "' And '" + EDate + "' Then a.Qty Else 0 End) as Received,"
                mSqlStr = mSqlStr + " Sum(Case When a.SubType in ('MP','MB') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'"
                mSqlStr = mSqlStr + "  Then a.Qty Else 0 End) as OtherGoods,"
                mSqlStr = mSqlStr + " Sum(Case When a.Qty <0 And a.SubType IN ('IA','NP') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'"
                mSqlStr = mSqlStr + "   Then a.Qty Else 0 End) as Desposal,"
                mSqlStr = mSqlStr + " (Case When a.SubType IN ('IC','RP','IM','CP') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'"
                mSqlStr = mSqlStr + "   Then b.name Else '' End) as Partyname,"
                mSqlStr = mSqlStr + " (Case When a.SubType IN ('IC','RP','IM','CP') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'"
                mSqlStr = mSqlStr + "   Then a.billnumber Else '' End) as Billnumber,"
                mSqlStr = mSqlStr + " (Case When a.SubType IN ('MP','MB') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'"
                mSqlStr = mSqlStr + "    Then A.SRL else '' End) as SRL"
                mSqlStr = mSqlStr + " From Stock a left join master b on b.code=a.party Where a.Docdate Between '" + Sdate + "' And '" + EDate + "' And a.Code in (Select Code From Itemmaster Where GRP =  '" + ICode + "') and a.Branch='" + gBranch + "'"
                mSqlStr = mSqlStr + " Group By A.Subtype,A.Docdate,A.Srl,A.BillNumber,A.Party,B.Name Having Sum(Qty)>0 ORDER BY A.Docdate"

            rStock.Open mSqlStr, cnt, adOpenDynamic, adLockReadOnly
            
                If rStock.EOF <> True Then
                    RS2WS rStock, range(temp)
                End If
                'rStock.Close
                oSheet.Columns.Font.Size = 8
                oSheet.PageSetup.PaperSize = xlPaperA4
                oSheet.PageSetup.Zoom = 70
        
        ElseIf OBGroup.Value = True Then
            
            For i = 0 To LstGroup.ListCount - 1
                If LstGroup.Selected(i) = True Then
                        LstGroup.ListIndex = i
                        PGroup = PGroup + LstGroup.List(i) + "~"
                End If
            Next
            
            mSqlStr = "Select Code,Name From Itemmaster Where CharIndex(Name,'" + PGroup + "')<>0"
            mRec.Open mSqlStr, cnt, adOpenDynamic, adLockReadOnly
            Dim n As Integer
            n = 0
            If mRec.EOF <> True Then
                n = 0
                mRec.MoveFirst
                Do While mRec.EOF <> True
                    ICode = mRec!Code
                    IName = mRec!Name
                    mSqlStr = "Select Convert(varchar(11),a.Docdate,103) ,(Case When a.SubType In ('IC','RP','IM','CP')" _
                            & " And a.NotInStock = 0 And a.Code = '" + ICode + "' And Left(a.AuthoRise,1) ='A'" _
                            & " And a.DocDate Between '" + Sdate + "' And '" + EDate + "' Then a.Qty Else 0 End) as Received," _
                            & " (Case When a.SubType in ('MP','MB') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'" _
                            & " And a.Code = '" + ICode + "' Then a.Qty Else 0 End) as OtherGoods," _
                            & " (Case When a.Qty <0 And a.SubType IN ('IA','NP') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'" _
                            & " And a.Code = '" + ICode + "' Then a.Qty Else 0 End) as Desposal," _
                            & " (Case When a.SubType IN ('IC','RP','IM','CP') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'" _
                            & " And a.Code = '" + ICode + "' Then b.name Else '' End) as Partyname," _
                            & " (Case When a.SubType IN ('IC','RP','IM','CP') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'" _
                            & " And a.Code = '" + ICode + "' Then a.billnumber Else '' End) as Billnumber," _
                            & " (Case When a.SubType IN ('MP','MB') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'" _
                            & " And a.Code = '" + ICode + "' Then A.SRL else '' End) as SRL" _
                            & " From Stock a left join master b on b.code=a.party Where a.Docdate Between '" + Sdate + "' And '" + EDate + "' And a.Code = '" + ICode + "' and a.Branch='" + gBranch + "'" _
                            & " ORDER BY A.Docdate"
                                                                       
                    rStock.Open mSqlStr, cnt, adOpenDynamic, adLockReadOnly
                    If rStock.EOF <> True Then
                        n = n + 1
                        If oBook.Worksheets.Count < n Then
                            oBook.Worksheets.Add , oBook.Worksheets(n - 1)
                        End If
                       
                        Set oSheet = oBook.Worksheets(n)
                        Call FormIV
                        
                        temp = "A15"
                        minv = temp
                        rowno = 1
                        oSheet.ResetAllPageBreaks
                        RS2WS rStock, range(temp)
                    End If
                     rStock.Close
                     mRec.MoveNext
                Loop
            End If
            mRec.Close
        
        ElseIf OBCode.Value = True Then
                Call FormIV
                ICode = CmbCode.Text
                mSqlStr = "Select Convert(varchar(11),a.Docdate,103) ,(Case When a.SubType In ('IC','RP','IM','CP')"
                mSqlStr = mSqlStr + " And a.NotInStock = 0 And a.Code = '" + ICode + "' And Left(a.AuthoRise,1) ='A'"
                mSqlStr = mSqlStr + " And a.DocDate Between '" + Sdate + "' And '" + EDate + "' Then a.Qty Else 0 End) as Received,"
                mSqlStr = mSqlStr + " (Case When a.SubType in ('MP','MB') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'"
                mSqlStr = mSqlStr + " And a.Code = '" + ICode + "' Then a.Qty Else 0 End) as OtherGoods,"
                mSqlStr = mSqlStr + " (Case When a.Qty <0 And a.SubType IN ('IA','NP') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'"
                mSqlStr = mSqlStr + " And a.Code = '" + ICode + "' Then a.Qty Else 0 End) as Desposal,"
                mSqlStr = mSqlStr + " (Case When a.SubType IN ('IC','RP','IM','CP') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'"
                mSqlStr = mSqlStr + " And a.Code = '" + ICode + "' Then b.name Else '' End) as Partyname,"
                mSqlStr = mSqlStr + " (Case When a.SubType IN ('IC','RP','IM','CP') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'"
                mSqlStr = mSqlStr + " And a.Code = '" + ICode + "' Then a.billnumber Else '' End) as Billnumber,"
                mSqlStr = mSqlStr + " (Case When a.SubType IN ('MP','MB') And a.DocDate Between '" + Sdate + "' And '" + EDate + "'"
                mSqlStr = mSqlStr + " And a.Code = '" + ICode + "' Then A.SRL else '' End) as SRL"
                mSqlStr = mSqlStr + " From Stock a left join master b on b.code=a.party Where a.Docdate Between '" + Sdate + "' And '" + EDate + "' And a.Code = '" + ICode + "' and a.Branch='" + gBranch + "'"
                mSqlStr = mSqlStr + " ORDER BY A.Docdate"
            
            rStock.Open mSqlStr, cnt, adOpenDynamic, adLockReadOnly
            
            If rStock.EOF <> True Then
                RS2WS rStock, range(temp)
            End If
           'rStock.Close
                oSheet.Columns.Font.Size = 8
                oSheet.PageSetup.PaperSize = xlPaperA4
                oSheet.PageSetup.Zoom = 70
        End If

ElseIf OBAnnexureIV.Value = True Then
            Call AnnxIVHeading
           ' Dim Sdate As String, EDate As String
            Sdate = Format(DTPSDate.Value, "DD-MMM-YYYY")
            EDate = Format(DTPEDate.Value, "DD-MMM-YYYY")
            
            'Check Temp table
            Dim mTableCheck As New ADODB.Recordset
    
            mTableCheck.Open "Select Count(*) From Sysobjects Where Name = 'TmpAnnexure'", cnt, adOpenDynamic, adLockReadOnly
        
            If mTableCheck.Fields(0) = 1 Then
                cnt.Execute "Drop table TmpAnnexure"
            End If
            sqlstring = "select * into TmpAnnexure from(Select  Stock.Docdate as DocDate, Isnull(TariffMaster.ChapterHead,'') as Descr,Itemmaster.Tariff as TariffName,"
            sqlstring = sqlstring + " Isnull((Select Isnull(Sum(abs(Qty)),0) From Stock a Where Branch=Stock.BRanch And Type=Stock.Type And Prefix = Stock.Prefix And Srl=Stock.Srl And Qty<0 and Docdate Between '" + Sdate + "' And '" + EDate + "' ),0) as Qty,"
            sqlstring = sqlstring + " Master.Name as Partyname,Isnull(Stock.Type+'-'+Stock.Srl,'')+' '+Isnull(Convert(varchar,Stock.Docdate,103),'') as Chlnno,cast(stock.Narr as varchar) as MakingFor,Isnull(Convert(Varchar,A.Docdate,103),'') as CDate,"
            sqlstring = sqlstring + " Isnull(Sum(ABS(A.Qty)),0) as ConsumeQty, 0 as Diff,  0 as WasteBack,' ' as RInvno,isnull(A.IssueNo,'') as issueno,' ' as IntofMFG From Stock Inner join Itemmaster on Stock.Code = Itemmaster.code"
            sqlstring = sqlstring + " LEFT outer join tariffmaster on Itemmaster.Tariff = Tariffmaster.tariff Left outer join master on Stock.party = Master.code"
            sqlstring = sqlstring + " Left outer Join stock a on Stock.branch = A.Branch And stock.Yearcode+Stock.Type+Stock.Prefix+stock.Srl=a.IssueNo And A.Subtype ='FS' and a.Docdate Between '" + Sdate + "' And '" + EDate + "'"
            sqlstring = sqlstring + " Where Stock.SubType ='IS' And Stock.Docdate Between '" + Sdate + "' And '" + EDate + "' And  stock.Branch='" + gBranch + "' Group By stock.yearcode,Stock.Branch,Stock.Type,Stock.Prefix,Stock.Srl,Stock.Docdate,"
            sqlstring = sqlstring + " Itemmaster.Tariff,TariffMaster.ChapterHead,Master.Name,a.IssueNo,Stock.Chlndate,a.Docdate,a.Chlnnumber,cast(stock.Narr as varchar)) as a"

            cnt.Execute sqlstring
            
            sqlstring = "select ' ',docdate as docDate,Descr,TariffName,Round(Qty,2) as Qty,PartyName,Chlnno,case when makingfor='' then '' else 'For,'+Makingfor end as makingfor,cdate,Round(sum(consumeqty),2) as ConsumeQty,Round(isnull(Qty-(select sum(consumeqty) from TmpAnnexure a where a.chlnno=tmpannexure.chlnno group by chlnno),0),2) as Diff,wasteback,Rinvno,'' as Chlnnumber,Intofmfg from tmpannexure Group by Docdate,descr,tariffname,partyname,qty,chlnno,makingfor,cdate,wasteback,rinvno,issueno,intofmfg Order by Docdate,Chlnno,Cdate,MakingFor "
            Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
            
            If Rst.EOF <> True Then
                 temp = "A20"
                 Annexure Rst, range(temp)
                 Rst.Close
            End If
            
            oSheet.Columns.Font.Size = 11
            oSheet.PageSetup.Zoom = 70
            oSheet.PageSetup.Orientation = xlLandscape
            oSheet.PageSetup.PaperSize = xlPaperLegal
            
            oSheet.range("A12:A1000").ColumnWidth = 10.57
            oSheet.range("B12:B1000").ColumnWidth = 25.14
            oSheet.range("C12:C1000").ColumnWidth = 11.71
            oSheet.range("D12:D1000").ColumnWidth = 14.14
            oSheet.range("E12:E1000").ColumnWidth = 9.43
            oSheet.range("F12:F1000").ColumnWidth = 31.71
            oSheet.range("G12:G1000").ColumnWidth = 12.57
            oSheet.range("H12:H1000").ColumnWidth = 14.57
            oSheet.range("I12:I1000").ColumnWidth = 9.71
            oSheet.range("J12:J1000").ColumnWidth = 20.43
            oSheet.range("K12:K1000").ColumnWidth = 11.57
            oSheet.range("L12:L1000").ColumnWidth = 10
            oSheet.range("M12:M1000").ColumnWidth = 9
            oSheet.range("N12:N1000").ColumnWidth = 14.86
            oSheet.range("O12:O1000").ColumnWidth = 7.29
            oSheet.range("P12:P1000").ColumnWidth = 0.08
            
            oSheet.range("A12:P12").RowHeight = 48.75
            
            oSheet.range("B16:B1000").WrapText = True
            oSheet.range("F16:F1000").WrapText = True
            oSheet.range("G16:I1000").WrapText = True
            oSheet.range("H16:I1000").WrapText = True
            
            oSheet.range("A1:O1").Font.Size = 16
            oSheet.range("A1:O1").Font.Italic = True
            oSheet.range("A1:O1").Font.Bold = True
            oSheet.range("A2:O2").Font.Bold = True
            oSheet.range("A3:O3").Font.Bold = True
        
            oSheet.PageSetup.PrintTitleRows = "$1:$15"
'------------------------------------------------- ANNEXURE V -------------------------------------------------------

ElseIf OBAnnexureV.Value = True Then
            Call AnnxVHeading
           ' Dim Sdate As String, EDate As String
            Sdate = Format(DTPSDate.Value, "DD-MMM-YYYY")
            EDate = Format(DTPEDate.Value, "DD-MMM-YYYY")
            mTableCheck.Open "Select Count(*) From Sysobjects Where Name = 'TmpAnnexureV'", cnt, adOpenDynamic, adLockReadOnly
        
            If mTableCheck.Fields(0) = 1 Then
                cnt.Execute "Drop table TmpAnnexureV"
            End If

            ' add by pankaj 1-3-13
            sqlstring = "Select * into TmpAnnexureV from" _
                & " (select r.Docdate,r.Chlnnumber,isnull((select ChapterHead from tariffmaster where Tariff=isnull((select tariff from itemmaster where code=r.code),'')),'') as Desrr," _
                & " isnull((select tariff from itemmaster where code=r.code),'') as Tariff,r.qty as qty," _
                & " isnull((select top 1 F003 from AddonFS where branch=r.branch and yearcode=r.yearcode and type=r.type and prefix=r.prefix and srl=r.srl),'') as MakingFor," _
                & " 0 as QtyInput,0 as Waste,isnull(sum(abs(L.Qty)),0) as Loose,isnull(sum(abs(case when isnull(a.Srl,'')='' then 0 else a.qty end)),0) as IsuQty," _
                & " isnull(sum(abs(W.qty)),0) as WasteReturn, isnull(s.Chlnnumber,'') +' ' + (case when isnull(s.Srl,'')='' then '' else Isnull(Convert(varchar,s.Chlndate,103),'') end) as invno," _
                & " Abs(Isnull(c.Qty,0)) as Consume from stock s" _
                & " Left outer join stock a on s.batch=a.batch and a.type='MAJ' and a.qty>0" _
                & " Left outer join stock c on a.branch=c.branch and a.yearcode=c.yearcode and a.type=c.type and a.prefix=c.prefix and a.srl=c.srl and c.qty<0" _
                & " Left outer join stock r on c.branch=r.branch and c.yearcode=r.yearcode and c.prefix=r.prefix and c.batch=r.batch and r.type='RFS' and r.qty>0" _
                & " Left outer Join stock L on a.branch = L.Branch And a.Yearcode=l.YearCode And a.Type = l.Type And a.Prefix =l.Prefix And a.Srl=l.srl And L.Subtype ='MP' and L.Qty<0 and L.WasteFlag='L'" _
                & " Left outer Join stock w on a.branch = w.Branch And a.Yearcode = w.Yearcode And a.Type = w.Type And a.Prefix = w.Prefix And a.srl = w.srl And (a.Code like 'WST%' or a.Code like 'REJ%')" _
                & " And W.Subtype ='MP' and w.Qty>0 and (w.Code like 'WST%' or W.Code like 'REJ%')" _
                & " where r.docdate between '" + Sdate + "' and '" + EDate + "' and r.party = Right('" + CmbCode.Text + "',9) and s.qty<0 and s.subtype='IS' and s.Branch='" + gBranch + "'" _
                & " group by r.docdate,r.chlnnumber,r.code,r.qty,r.branch,r.yearcode,r.type,r.prefix,r.srl,s.chlnnumber,s.srl,s.chlndate,c.qty) as a"
 
            cnt.Execute sqlstring
                     
            sqlstring = "select '' as srl,docdate,chlnnumber,desrr,tariff,qty,'' as identification,makingfor,qtyinput,waste,loose,isuqty,wastereturn,invno,'' as Initial,Consume from TmpAnnexureV order by docdate,chlnnumber"
            Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
            
            If Rst.EOF <> True Then
                 temp = "A20"
                 Annexure Rst, range(temp)
                 Rst.Close
            End If
            
            oSheet.Columns.Font.Size = 11
            oSheet.PageSetup.Zoom = 91
            oSheet.PageSetup.Orientation = xlLandscape
            oSheet.PageSetup.PaperSize = xlPaperLegal
            
            oSheet.range("A13:P13").RowHeight = 45
            oSheet.range("A14:P14").RowHeight = 45
            
            oSheet.range("A13:A1000").ColumnWidth = 4.14
            oSheet.range("B13:B1000").ColumnWidth = 10.71
            oSheet.range("C13:C1000").ColumnWidth = 6.86
            oSheet.range("D13:D1000").ColumnWidth = 28.29
            oSheet.range("E13:E1000").ColumnWidth = 9.86
            oSheet.range("F13:F1000").ColumnWidth = 12.43
            oSheet.range("G13:G1000").ColumnWidth = 6.43
            oSheet.range("H13:H1000").ColumnWidth = 14.14
            oSheet.range("I13:I1000").ColumnWidth = 8
            oSheet.range("J13:J1000").ColumnWidth = 6.57
            oSheet.range("K13:K1000").ColumnWidth = 6.86
            oSheet.range("L13:L1000").ColumnWidth = 19.86
            oSheet.range("M13:M1000").ColumnWidth = 6.57
            oSheet.range("N13:N1000").ColumnWidth = 16.86
            oSheet.range("O13:O1000").ColumnWidth = 7.71
            oSheet.range("P13:P1000").ColumnWidth = 0.17
            
            oSheet.range("D16:D1000").WrapText = True
            oSheet.range("H16:H1000").WrapText = True
            oSheet.range("N16:N1000").WrapText = True
            
            oSheet.PageSetup.PrintTitleRows = "$1:$15"

'-----------------------------------------> Annexure VIII <--------------------------------------------------------
ElseIf OBAnnexureVIII.Value = True Then
            Call AnnxVIIIHeading
           ' Dim Sdate As String, EDate As String
            Sdate = Format(DTPSDate.Value, "DD-MMM-YYYY")
            EDate = Format(DTPEDate.Value, "DD-MMM-YYYY")
            
            'Check Temp table
            Dim mAnnVIIChk As New ADODB.Recordset
    
            mAnnVIIChk.Open "Select Count(*) From Sysobjects Where Name = 'TmpAnnVIII'", cnt, adOpenDynamic, adLockReadOnly
        
            If mAnnVIIChk.Fields(0) = 1 Then
                cnt.Execute "Drop table TmpAnnVIII"
            End If
            
'            sqlstring = "select * into TmpAnnVIII from"
'            sqlstring = sqlstring + "(select S.Srl,S.DocDate as RDate,(select name from master m where code=s.party) as Party,(select name from itemmaster where code=s.Code) as Product,"
'            sqlstring = sqlstring + "(Case when S.Unit='Kgs' then Sum(S.Qty) else Sum(S.Qty2) end) as RQty,(Case when S.Unit<>'Kgs' then Sum(S.Qty) else Sum(S.Qty2) end) as RQty2,"
'            sqlstring = sqlstring + "X.TotBedAmt as RExc,X.TotCessAmt as RCess,X.TotSHECessAmt as RSHE,E.Docdate as IsuDate,E.Type+'-'+E.Srl as IsuNo,"
'            sqlstring = sqlstring + "(case when E.Unit='Kgs' then sum(ABS(E.Qty)) else sum(Abs(E.Qty2)) end) as IsuQty,(case when E.Unit<>'Kgs' then Sum(ABS(E.Qty)) else SUM(ABS(E.Qty2)) end)  as IsuQty2,"
'            sqlstring = sqlstring + "Z.TotBedAmt as IExc,Z.TotCessAmt as ICess,Z.TotSHECessAmt as ISHE from Stock S "
'            sqlstring = sqlstring + "Left outer join StockExcise X on S.Branch=X.Branch and S.YearCode=x.YearCode and S.Type=X.Type and s.Prefix = x.Prefix and S.Sno = x.Sno And S.srl = x.srl "
'            sqlstring = sqlstring + "left outer join AddressDetails A on A.Code=S.code and A.Flag='A' "
'            sqlstring = sqlstring + "left outer join Stock W on S.Branch=W.Branch and S.Batch=W.Batch and W.subType in ('GT','MP') and W.Qty<0 "
'            sqlstring = sqlstring + "left outer join WorkOrder O on S.Branch=O.Branch and W.WONumber=O.YearCode+O.Type+O.Prefix+O.Srl "
'            sqlstring = sqlstring + "left outer join Stock D on O.Branch=D.Branch and O.WOParent=D.OrdNumber and D.SubType ='OC' "
'            sqlstring = sqlstring + "left outer join Stock E on D.Branch=E.Branch and E.ChlnNumber=D.YearCode+D.Type+D.Prefix+D.Sno+D.Srl and E.SubType in ('RS','XS') "
'            sqlstring = sqlstring + "Left outer join StockExcise Z on E.Branch=Z.Branch and E.YearCode=Z.YearCode and Z.SubType in ('RS','XS') and E.Prefix = Z.Prefix and E.Sno = Z.Sno And E.srl = Z.srl "
'            sqlstring = sqlstring + "where S.Branch='" + gBranch + "' and S.DocDate Between '" + Sdate + "' And '" + EDate + "' and S.type='SRN' and S.Store='100041' "
'            sqlstring = sqlstring + "group by S.Srl,S.DocDate,S.party,S.code,S.Unit,x.TotBEDAmt,x.TotCessAmt,x.TotSHECessAmt,E.DocDate,D.docdate,E.Type,E.srl,D.Type,D.Srl,E.Unit,Z.TotBEDAmt,Z.TotCessAmt,Z.TotSHECessAmt) as a"
               
            sqlstring = "select * into TmpAnnVIII from "
            sqlstring = sqlstring + "(select S.Docdate as EntryDate,M.Name as Party,I.Name as Itemname,(Case when S.Unit='Kgs' then Sum(S.Qty) else Sum(S.Qty2) end) as Qty,(Case when S.Unit<>'Kgs' then Sum(S.Qty) else Sum(S.Qty2) end) as Qty2,X.TotBedAmt as RNBED,X.TotCessAmt as RNCess,X.TotShecessAmt as RNShe,Rs.Docdate as RSDate,RS.Type+'-'+Rs.Srl as RSLBill,"
            sqlstring = sqlstring + "(Case when RS.Unit='Kgs' then ABS(Sum(RS.Qty)) else ABs(Sum(RS.Qty2)) end) as RSQty,(Case when RS.Unit<>'Kgs' then ABS(Sum(RS.Qty)) else ABs(Sum(RS.Qty2)) end) as RSQty2,RX.TotBedAmt as RSBED,RX.TotCessAmt as RSCess,RX.TotShecessAmt as RSShe from stock S "
            sqlstring = sqlstring + "Inner join Master M on M.code=S.Party Inner join itemmaster i on i.code=s.code "
            sqlstring = sqlstring + "Left Outer JOin StockExcise X on S.Branch=X.Branch and S.Yearcode=X.Yearcode and S.Type=X.Type and S.Prefix=X.Prefix and S.Srl=X.Srl and X.sno='00001' "
            sqlstring = sqlstring + "Left Outer Join Stock C On S.Branch=C.Branch and S.Batch=C.Batch and C.Subtype='MP' and C.QTy<0 "
            sqlstring = sqlstring + "Left Outer Join Stock Mp On C.Branch=Mp.Branch and C.Yearcode=Mp.Yearcode and C.Type=Mp.Type and C.Srl=Mp.Srl and Mp.Qty>0 and MP.Subtype='MP' "
            sqlstring = sqlstring + "Left outer join Stock OC on Mp.Branch=Oc.Branch and Mp.Yearcode=Oc.Yearcode and Mp.Batch = Oc.Batch and Oc.Subtype='OC' "
            sqlstring = sqlstring + "Left Outer join Stock Rs On OC.Branch=RS.Branch and Oc.Yearcode+Oc.Type+Oc.Prefix+Oc.Sno+Oc.Srl=Rs.ChlnNumber and Rs.Subtype in ('RS','XS') "
            sqlstring = sqlstring + "Left Outer JOin StockExcise RX on RS.Branch=RX.Branch and RS.Yearcode=RX.Yearcode and RS.Type=RX.Type and RS.Prefix=RX.Prefix and RS.Srl=RX.Srl and RX.Sno='00001' "
            sqlstring = sqlstring + "where S.Branch='" + gBranch + "' and S.store='100041' and S.type='SRN' and S.Docdate between '" + Sdate + "' And '" + EDate + "' "
            sqlstring = sqlstring + "Group by S.Docdate,M.Name,I.Name,S.Unit,RS.Unit,X.TotBedAmt,X.TotCessamt,X.TotSheCessAmt,RS.Docdate,RS.Type,Rs.Srl,RX.TotBedAmt,RX.TotCessamt,RX.TotSheCessAmt) as a"

               
            cnt.Execute sqlstring
            
            sqlstring = "select EntryDate,Isnull(Party,'') as Party,Isnull(Itemname,'') as ItemName,'' as Brand,Isnull(Qty,0) as Qty,Isnull(Qty2,0) as Qty2,'' as Sign,'' as QtyRep,'' as DescExc,Isnull(RNBED,0) as RNBED,Isnull(RNCess,0) as RNCess,Isnull(RNShe,0) as RNShe,Isnull(RSDate,'') as RSDate,Isnull(RSLBill,'') as RSBillNo,Isnull(RsQty,0) as RSQty,Isnull(RSQty2,0) as RSQty2,'' as Remark,'' as Sign1,Isnull(RSBED,0) as RSDEB,Isnull(RSCess,0) as RScess,Isnull(RSShe,0) as RSShe from TmpAnnVIII Order by EntryDate,Party,ItemName,RSDate,RSLBill "
            Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
            
            If Rst.EOF <> True Then
                 temp = "A22"
                 PrintAnnVIII Rst, range(temp)
                 Rst.Close
            End If
            
            oSheet.Columns.Font.Size = 11
            oSheet.PageSetup.Zoom = 85
            oSheet.PageSetup.Orientation = xlLandscape
            oSheet.PageSetup.PaperSize = xlPaperLegal

            oSheet.range("A12:A1000").ColumnWidth = 9.71
            oSheet.range("B12:B1000").ColumnWidth = 19.14
            oSheet.range("C12:C1000").ColumnWidth = 21.71
            oSheet.range("D12:D1000").ColumnWidth = 8.43
            oSheet.range("E12:E1000").ColumnWidth = 7.86
            oSheet.range("F12:F1000").ColumnWidth = 6.86
            oSheet.range("G12:G1000").ColumnWidth = 7.86
            oSheet.range("H12:H1000").ColumnWidth = 7
            oSheet.range("I12:I1000").ColumnWidth = 9
            oSheet.range("J12:J1000").ColumnWidth = 7.43
            oSheet.range("K12:K1000").ColumnWidth = 5.71
            oSheet.range("L12:L1000").ColumnWidth = 5.29
            oSheet.range("M12:M1000").ColumnWidth = 9.71
            oSheet.range("N12:N1000").ColumnWidth = 7.14
            oSheet.range("O12:O1000").ColumnWidth = 6.86
            oSheet.range("P12:P1000").ColumnWidth = 6.71
            oSheet.range("Q12:Q1000").ColumnWidth = 2.43
            oSheet.range("R12:R1000").ColumnWidth = 7.71
            oSheet.range("S12:S1000").ColumnWidth = 7.43
            oSheet.range("T12:T1000").ColumnWidth = 6.71
            oSheet.range("U12:U1000").ColumnWidth = 6
            oSheet.range("V12:V1000").ColumnWidth = 0.17
            
            oSheet.range("B22:B1000").WrapText = True
            oSheet.range("C22:C1000").WrapText = True
            oSheet.range("N22:N1000").WrapText = True
            
            oSheet.PageSetup.PrintTitleRows = "$1:$21"


'------------------------------------------------- RG A PART - I ----------------------------------------------------------------
ElseIf OBRG1.Value = True Then
            Call Rg1Header
            Rsl.CursorLocation = adUseClient
            Rst.CursorLocation = adUseClient
            temp = "A20"
            If OBGroup.Value = True Then
                Rsl.Open "Select code from itemmaster where Name ='" & CmbCode.Text & "' order by code", cnt, adOpenDynamic, adLockOptimistic
                tcode = Rsl!Code
                'MsgBox rsl.RecordCount
            ElseIf OBTariff.Value = True Then
               'Rsl.Open "Select code from itemmaster where tariff ='" & CmbCode.Text & "' order by code", cnt, adOpenStatic, adLockReadOnly
                tcode = CmbCode.Text
            ElseIf OBName.Value = True Then
                sqlstr = "Select code from itemmaster where name='" & CmbCode.Text & "'"
                Rsl.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
                'MsgBox rst.RecordCount
                tcode = Rsl!Code
            End If
            mline = 1
            
            'Do While Not Rsl.EOF
                'For R = 0 To Rsl.RecordCount - 1
                '    temp1 = Rsl!code
                    'On Error Resume Next
        If OBGroup.Value = True Then
                     ''' Query Changed Excise Rate Taken From Form '''
                    'Dim sqlstring As String
                    If ChkTfat.Value = True Then
                        sqlstring = "SELECT Stock.DocDate,(Select Isnull((Select Sum(opQty) From ItOpen " _
                                & " Where Code in (Select Code from Itemmaster where Grp = '" + tcode + "')),0) + Isnull(SUM(qty),0) as Opening FROM Stock WHERE Code in " _
                                & " (Select Code From Itemmaster Where Grp = '" + tcode + "') And Docdate < Stock.docdate And Branch = Stock.branch And notinstock ='0' And Left(Authorise,1) = 'A') AS opening," _
                                & " 0 as Packed," _
                                & " SUM(CASE WHEN Stock.subtype = 'MP' And Stock.qty > 0 THEN Stock.qty ELSE 0 END) AS [Manufacturing Qty]," _
                                & " 0 as mpacked," _
                                & "  0 as Total,0 as Total2, " _
                                & " SUM(CASE WHEN Stock.subtype in  ('RS')  THEN Abs(Stock.qty)  ELSE 0 END) AS [For Home Comsumption], " _
                                & " SUM(CASE WHEN Stock.subtype in ('RS')  THEN Abs(Stock.amt)  ELSE 0 END) as TValue, " _
                                & " SUM(CASE WHEN Stock.subtype in ('XS') Then ABs(Stock.Qty) Else 0  END) AS [For Export Under Claim or Rebate], " _
                                & " SUM(CASE WHEN Stock.subtype = 'XS' THEN Abs(Stock.amt)  ELSE 0 END) as evalue, " _
                                & " '' as Extrareason,'' as Otherreason, 0 as pTotal,0 as QTotal, " _
                                & " isnull((Select Top 1 Isnull(ExcRate,0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where GRP ='" & tcode & "')),0) as excRate," _
                                & " isnull((Select Isnull(Sum(ExcAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where GRP ='" & tcode & "')),0) as excamt," _
                                & " isnull((Select Isnull(Sum(CessAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where GRP ='" & tcode & "')),0) as edcess," _
                                & " isnull((Select Isnull(Sum(SheCessAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where GRP='" & tcode & "')),0) as shecess," _
                                & "  (Select Isnull(Sum(Qty),0) From Stock a Where Docdate < = Stock.Docdate And Code in (Select Code From ItemMaster a Where GRP = '" + tcode + "') And Branch = '" + gBranch + "')  AS [Closing Balance] , 0 as BPacked, " _
                                & " '' as Homeinvoiceno,'' as Exportinvoiceno,' ' as Remark,' ' as sign FROM Stock " _
                                & " WHERE Branch='" + gBranch + "' and Notinstock = '0' And (DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'" _
                                & " AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) and Stock.Code IN (Select code from itemmaster where GRP = '" & tcode & "') " _
                                & " GROUP BY DocDate ORDER BY DocDate "
                    Else
                        sqlstring = "SELECT Stock.DocDate,(Select Isnull(SUM(qty),0) as Opening FROM Stock WHERE Code in " _
                                & " (Select Code From Itemmaster Where GRP = '" + tcode + "') And Docdate < Stock.docdate And Branch = Stock.branch And notinstock ='0' And Left(Authorise,1) = 'A') AS opening," _
                                & " 0 as Packed," _
                                & " SUM(CASE WHEN Stock.subtype = 'MP' And Stock.qty > 0 THEN Stock.qty ELSE 0 END) AS [Manufacturing Qty]," _
                                & " 0 as mpacked," _
                                & "  0 as Total,0 as Total2, " _
                                & " SUM(CASE WHEN Stock.subtype in  ('RS')  THEN Abs(Stock.qty)  ELSE 0 END) AS [For Home Comsumption], " _
                                & " SUM(CASE WHEN Stock.subtype in ('RS')  THEN Abs(Stock.amt)  ELSE 0 END) as TValue, " _
                                & " SUM(CASE WHEN Stock.subtype in ('XS') Then ABs(Stock.Qty) Else 0  END) AS [For Export Under Claim or Rebate], " _
                                & " SUM(CASE WHEN Stock.subtype = 'XS' THEN Abs(Stock.amt)  ELSE 0 END) as evalue, " _
                                & " '' as Extrareason,'' as Otherreason, 0 as pTotal,0 as QTotal, " _
                                & " isnull((Select Top 1 Isnull(ExcRate,0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where GRP ='" & tcode & "')),0) as excRate," _
                                & " isnull((Select Isnull(Sum(ToTBedAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where GRP ='" & tcode & "')),0) as excamt," _
                                & " isnull((Select Isnull(Sum(ToTCessAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where GRP ='" & tcode & "')),0) as edcess," _
                                & " isnull((Select Isnull(Sum(ToTSheCessAmt),0) frsom stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where GRP ='" & CmbCode.Text & "')),0) as shecess," _
                                & "  (Select Isnull(Sum(Qty),0) From Stock a Where Docdate < = Stock.Docdate And Code in (Select Code From ItemMaster a Where GRP = '" + tcode + "') And Branch = '" + gBranch + "')  AS [Closing Balance] , 0 as BPacked, " _
                                & " '' as Homeinvoiceno,'' as Exportinvoiceno,' ' as Remark,' ' as sign FROM Stock " _
                                & " WHERE Branch='" + gBranch + "' and Notinstock = '0' And (DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'" _
                                & " AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) and Stock.Code IN (Select code from itemmaster where GRP ='" & tcode & "') " _
                                & " GROUP BY DocDate ORDER BY DocDate "
                   End If
                     Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                    
        ElseIf OBTariff.Value = True Then
                  
                  If ChkTfat.Value = True Then
                         sqlstring = "SELECT Stock.DocDate,(Select Isnull((Select Sum(opQty) From ItOpen " _
                                & " Where Code in (Select Code from Itemmaster where Tariff = '" + CmbCode.Text + "')),0) + Isnull(SUM(Stock.qty),0) as Opening FROM Stock Inner Join Itemmaster on Stock.Code = Itemmaster.Code WHERE Itemmaster.Tariff = '" + CmbCode.Text + "' " _
                                & "  And Docdate < Stock.docdate And Branch = Stock.branch And notinstock ='0' And Left(Stock.Authorise,1) = 'A') AS opening," _
                                & " 0 as Packed," _
                                & " SUM(Case When Stock.subtype = 'MP' And Stock.qty > 0 THEN Stock.qty ELSE  0 END) AS [Manufacturing Qty]," _
                                & " 0 as mpacked," _
                                & "  0 as Total,0 as Total2, " _
                                & " SUM(CASE WHEN Stock.subtype in  ('RS')  THEN Abs(Stock.qty) ELSE 0 END) AS [For Home Comsumption], " _
                                & " SUM(CASE WHEN Stock.subtype in ('RS')  THEN Abs(Stock.amt)  ELSE 0 END) as TValue, " _
                                & " SUM(CASE WHEN Stock.subtype in ('XS')  Then ABs(Stock.Qty) Else 0 END) AS [For Export Under Claim or Rebate], " _
                                & " SUM(CASE WHEN Stock.subtype = 'XS' THEN Abs(Stock.amt)  ELSE 0 END) as evalue, " _
                                & " '' as Extrareason,'' as Otherreason, 0 as pTotal,0 as QTotal, " _
                                & " isnull((Select Top 1 Isnull(ExcRate,0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where tariff='" & CmbCode.Text & "')),0) as excRate," _
                                & " isnull((Select Isnull(Sum(ToTBedAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where tariff='" & CmbCode.Text & "')),0) as excamt," _
                                & " isnull((Select Isnull(Sum(ToTCessAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where tariff='" & CmbCode.Text & "')),0) as edcess," _
                                & " isnull((Select Isnull(Sum(ToTSheCessAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where tariff='" & CmbCode.Text & "')),0) as shecess," _
                                & "  (Select Isnull(Sum(qty),0) From Stock a Inner Join Itemmaster i1 on a.Code = i1.Code Where Docdate < = Stock.Docdate And i1.Tariff = '" + CmbCode.Text + "' And Branch = '" + gBranch + "')  AS [Closing Balance] , 0 as BPacked, " _
                                & " '' as Homeinvoiceno,'' as Exportinvoiceno,' ' as Remark,' ' as sign FROM Stock Inner JOin Itemmaster i on stock.Code = i.code " _
                                & " WHERE Branch='" + gBranch + "' and Notinstock = '0' And (DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'" _
                                & " AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) and Stock.Code IN (Select code from itemmaster where tariff='" & CmbCode.Text & "') " _
                                & " GROUP BY DocDate ORDER BY DocDate "
                           
                   ElseIf gKnack = True Then
                        If CmbCode.Text = "7304 19 10" Or CmbCode.Text = "7204 21 90" Then
                            sqlstring = "Select Stock.Docdate ,0 as op,0 as Mop2,Isnull(round(Sum(Case When stock.type IN ('GP4','DCS','PT3') And Itemmaster.Unit ='Kgs' and Stock.Store IN ('100047','100069','100027') And Stock.Qty>0 Then Isnull(Stock.Qty,0) Else 0 end),0),0) as Mfg,0 as Mfg2,0 as mTotal,0 as mtotal2, " _
                                & " Isnull(round(Sum(Case When Stock.Subtype IN ('RS') And Itemmaster.Unit = 'Kgs' Then isnull(Abs(stock.QtyExc),0) End),0),0) as SalesLocalQty,0 as SalesLocalQty2,Isnull((Case When Stock.Subtype IN ('RS') Then Abs(StockExcise.totAssAmt) Else 0 End),0) as SalesLocalAmt," _
                                & " Isnull(Round(Sum(Case When Stock.Subtype IN ('XS') And Itemmaster.Unit = 'Kgs' and addonxs.f114 = 'EXPORT UNDER CLAIM FOR REBATE DUTY' Then isnull(Abs(stock.QtyExc),0) End),0),0) as SalesExportQty,0 as SalesExportQty2,Isnull((Case When Stock.Subtype IN ('XS')  and addonxs.f114 = 'EXPORT UNDER CLAIM FOR REBATE DUTY'  Then Abs(Sales.Amt1) Else 0 End),0) as SalesExportAmt," _
                                & " Isnull(Round(Sum(Case When Stock.Subtype IN ('XS') And Itemmaster.Unit = 'Kgs' and addonxs.f114 <> 'EXPORT UNDER CLAIM FOR REBATE DUTY' Then isnull(Abs(stock.QtyExc),0) End),0),0) as OthersaleQty, " _
                                & " Isnull((Case When Stock.Subtype IN ('XS')  and addonxs.f114 <> 'EXPORT UNDER CLAIM FOR REBATE DUTY'  Then Abs(Sales.Amt1) Else 0 End),0) as OthrSaleAmt, Isnull(round(Sum(Case When Stock.Subtype IN ('RS')  and sales.ExcAmt = 0 And Itemmaster.Unit = 'Kgs' Then isnull(Abs(stock.QtyExc),0) End),0),0)  as OthersaleQty2,Isnull((Case When Stock.Subtype IN ('RS') and sales.excamt = 0 Then Abs(sales.Amt1) Else 0 End),0) as OthersalesAmt2,Avg(Isnull(StockExcise.ExcRate,0)) as ExcRate, Isnull((Case When Stock.Subtype IN ('RS','XS') Then Abs(StockExcise.totExcAmt) Else 0 End),0) as ExcAmt," _
                                & " Isnull((Case When Stock.Subtype IN ('RS','XS') Then Abs(StockExcise.totCessAmt) Else 0 End),0) as Cess, Isnull((Case When Stock.Subtype IN ('RS','XS') Then Abs(StockExcise.totShecessAmt) Else 0 End),0) as Shecess,0 as Closing,0 as Closing2," _
                                & " Case When Stock.Subtype = 'Rs' then Sales.Srl  Else '' End as LocalInvNo,Case When Stock.Subtype = 'XS' then Sales.Srl  Else '' End as ExpInvNo, Stock.Subtype as remark,'' signs  From Stock inner join ItemMaster on stock.code = itemmaster.code" _
                                & " Left Outer Join sales on Stock.Branch =sales.branch And Stock.YearCode = Sales.YearCode And Stock.Type=Sales.Type And Stock.Prefix=Sales.Prefix And Stock.Srl=Sales.Srl" _
                                & " Left Outer Join AddonXS on Stock.Branch =AddonXS.branch And Stock.YearCode = AddonXS.YearCode And Stock.Type=AddonXS.Type And Stock.Prefix=AddonXS.Prefix And Stock.Srl=AddonXS.Srl" _
                                & " Left outer join Stockexcise on Stock.Branch=Stockexcise.branch And Stock.YearCode = StockExcise.YearCode And Stock.Type = StockExcise.Type And Stock.Prefix = StockExcise.Prefix And Stock.Srl = StockExcise.Srl" _
                                & " Where Stock.Branch='" + gBranch + "' And Stock.SubType In('RS','XS','GT') And Stock.Code=ItemMaster.Code And ItemMaster.Tariff = '" + CmbCode.Text + "'  And" _
                                & " (Stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "') And Left(Stock.Authorise,1)='A' And Stock.Exciseas=(Case When Stock.Subtype in ('FS','IS','GT') Then 0 Else 2 End) And Notinstock='0'" _
                                & " Group By Stock.Docdate,Stock.Subtype,Sales.Amt1,Sales.ExcAmt,AddonXS.F114,Sales.Srl,Itemmaster.Tariff,Stock.Branch,StockExcise.TotAssAmt,StockExcise.TotExcAmt,StockExcise.TotCessAmt,StockExcise.TotShecessAmt Order By Stock.DocDate,Stock.SubType,Sales.Srl"
                        Else
                        
                            sqlstring = "Select Stock.Docdate ,0 as op,0 as Mop2,Isnull(Sum(Case When stock.Subtype IN ('IC') And Itemmaster.Unit ='Kgs' And Stock.Qty>0 Then Isnull(Stock.Qty,0) Else 0 end),0) as Mfg,0 as Mfg2,0 as mTotal,0 as mtotal2, " _
                                & " Isnull(round(Sum(Case When Stock.Subtype IN ('RS') And Itemmaster.Unit = 'Kgs' Then isnull(Abs(stock.QtyExc),0) End),0),0) as SalesLocalQty,0 as SalesLocalQty2,Isnull((Case When Stock.Subtype IN ('RS') Then Abs(StockExcise.totAssAmt) Else 0 End),0) as SalesLocalAmt," _
                                & " Isnull(Round(Sum(Case When Stock.Subtype IN ('XS') And Itemmaster.Unit = 'Kgs' Then isnull(Abs(stock.QtyExc),0) End),0),0) as SalesExportQty,0 as SalesExportQty2,Isnull((Case When Stock.Subtype IN ('XS') Then Abs(Sales.Amt1) Else 0 End),0) as SalesExportAmt,0 as OthersaleQty, " _
                                & " 0 as OthrSaleAmt, 0 as OthersaleQty2,0 as OthersalesAmt2,Avg(Isnull(StockExcise.ExcRate,0)) as ExcRate, Isnull((Case When Stock.Subtype IN ('RS','XS') Then Abs(StockExcise.totExcAmt) Else 0 End),0) as ExcAmt," _
                                & " Isnull((Case When Stock.Subtype IN ('RS','XS') Then Abs(StockExcise.totCessAmt) Else 0 End),0) as Cess, Isnull((Case When Stock.Subtype IN ('RS','XS') Then Abs(StockExcise.totShecessAmt) Else 0 End),0) as Shecess,0 as Closing,0 as Closing2," _
                                & " Case When Stock.Subtype = 'Rs' then Sales.Srl  Else '' End as LocalInvNo,Case When Stock.Subtype = 'XS' then Sales.Srl  Else '' End as ExpInvNo, Stock.Subtype as remark,'' signs  From Stock inner join ItemMaster on stock.code = itemmaster.code" _
                                & " Left Outer Join sales on Stock.Branch =sales.branch And Stock.YearCode = Sales.YearCode And Stock.Type=Sales.Type And Stock.Prefix=Sales.Prefix And Stock.Srl=Sales.Srl" _
                                & " Left outer join Stockexcise on Stock.Branch=Stockexcise.branch And Stock.YearCode = StockExcise.YearCode And Stock.Type = StockExcise.Type And Stock.Prefix = StockExcise.Prefix And Stock.Srl = StockExcise.Srl" _
                                & " Where Stock.Branch='" + gBranch + "' And Stock.SubType In('FS','MB','RS','CS','XS','IS','RP') And Stock.Code=ItemMaster.Code And ItemMaster.Tariff = '" + CmbCode.Text + "'  And" _
                                & " (Stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "') And Left(Stock.Authorise,1)='A' And Stock.Exciseas=(Case When Stock.Subtype in ('FS','IS') Then 0 Else 2 End) And Notinstock='0'" _
                                & " Group By Stock.Docdate,Stock.Subtype,Sales.Amt1,Sales.Srl,Itemmaster.Tariff,Stock.Branch,StockExcise.TotAssAmt,StockExcise.TotExcAmt,StockExcise.TotCessAmt,StockExcise.TotShecessAmt Order By Stock.DocDate,Stock.SubType,Sales.Srl"
                        End If
                   Else
                            sqlstring = "SELECT Stock.DocDate,(Select Isnull(SUM(qty),0) as Opening FROM Stock WHERE Code in " _
                                & " (Select Code From Itemmaster Where Tariff = '" + CmbCode.Text + "') And Docdate < Stock.docdate And Branch = Stock.branch And notinstock ='0' And Left(Authorise,1) = 'A') AS opening," _
                                & " 0 as Packed," _
                                & " SUM(CASE WHEN Stock.subtype = 'MP' And Stock.qty > 0 THEN Stock.qty ELSE 0 END) AS [Manufacturing Qty]," _
                                & " 0 as mpacked," _
                                & "  0 as Total,0 as Total2, " _
                                & " SUM(CASE WHEN Stock.subtype in  ('RS')  THEN Abs(Stock.qty)  ELSE 0 END) AS [For Home Comsumption], " _
                                & " SUM(CASE WHEN Stock.subtype in ('RS')  THEN Abs(Stock.amt)  ELSE 0 END) as TValue, " _
                                & " SUM(CASE WHEN Stock.subtype in ('XS') Then ABs(Stock.Qty) Else 0  END) AS [For Export Under Claim or Rebate], " _
                                & " SUM(CASE WHEN Stock.subtype = 'XS' THEN Abs(Stock.amt)  ELSE 0 END) as evalue, " _
                                & " '' as Extrareason,'' as Otherreason, 0 as pTotal,0 as QTotal, " _
                                & " isnull((Select Top 1 Isnull(ExcRate,0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where tariff='" & CmbCode.Text & "')),0) as excRate," _
                                & " isnull((Select Isnull(Sum(ToTBedAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where tariff='" & CmbCode.Text & "')),0) as excamt," _
                                & " isnull((Select Isnull(Sum(ToTCessAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where tariff='" & CmbCode.Text & "')),0) as edcess," _
                                & " isnull((Select Isnull(Sum(ToTSheCessAmt),0) from stockexcise where subtype in ('RS','XS') and docdate=Stock.docdate and code in (select code from itemmaster where tariff='" & CmbCode.Text & "')),0) as shecess," _
                                & "  (Select Isnull(Sum(Qty),0) From Stock a Where Docdate < = Stock.Docdate And Code in (Select Code From ItemMaster a Where Tariff = '" + CmbCode.Text + "' ) And Branch = '" + gBranch + "')  AS [Closing Balance] , 0 as BPacked, " _
                                & " '' as Homeinvoiceno,'' as Exportinvoiceno,' ' as Remark,' ' as sign FROM Stock " _
                                & " WHERE Notinstock = '0' And (DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'" _
                                & " AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) and Stock.Code IN (Select code from itemmaster where tariff='" & CmbCode.Text & "') and stock.Branch='" + gBranch + "' " _
                                & " GROUP BY Stock.DocDate,Itemmaster.Tariff,Stock.Branch ORDER BY Stock.DocDate "
                   End If
                   
                Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
             End If
                    minv = temp
                If ChkBlank.Value = True Then
                    Annexure Rst, range(temp)
                    'Call RG1
                    Rst.Close
                    Rsl.MoveNext
                ElseIf Rst.EOF <> True Then
                        Annexure Rst, range(temp)
                        Rst.Close
                        'Rsl.MoveNext
                Else
                        Rst.Close
                    If CmbCode.Text = "39232990" Then
                       mSqlStr = "Select isnull(Sum(Case When i.Unit ='Kgs' Then Qty Else Qty2 End),0) as Qty From Stock inner join stores on stock.store = stores.code and stock.branch = stores.branch Inner Join Itemmaster i on Stock.Code = i.code Where I.Tariff = '" & CmbCode.Text & "' And DocDate<'" + Format(CDate(DTPSDate.Value), "DD-mmm-YYYY") + "' And Notinstock = 0 and Stores.AssociateCode='' And Stock.Store<>'100044' and Stock.Branch='" + gBranch + "' and Stock.Type<>'MWP'"
                    Else
                       mSqlStr = "Select isnull(Sum(Case When i.Unit ='Kgs' Then Qty Else Qty2 End),0) as Qty From Stock Inner Join Itemmaster i on Stock.Code = i.code Where I.Tariff = '" & CmbCode.Text & "' And DocDate<'" + Format(CDate(DTPSDate.Value), "DD-mmm-YYYY") + "' And Notinstock = 0 And Stock.Store<>'100044' and stock.Branch='" + gBranch + "' and stock.Type<>'MWP'"
                    End If
                mRs1.Open mSqlStr, cnt, adOpenDynamic, adLockReadOnly
                    If mRs1.EOF <> True Then
                        oSheet.Rows.Cells(ActiveCell.Row + 1, 1).Formula = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                        oSheet.Cells(ActiveCell.Row + 1, 2).Formula = Val(Round(mRs1!Qty, 3))
                    Else
                           oSheet.Rows.Cells(ActiveCell.Row + 1, 1).Formula = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                           oSheet.Cells(ActiveCell.Row + 1, 2).Formula = 0
                    End If
                End If
            oSheet.Columns.Font.Size = 11
            'oSheet.PageSetup.PaperSize = xlPaperA4
            oSheet.PageSetup.Zoom = 65
            oSheet.PageSetup.Orientation = xlLandscape
            oSheet.PageSetup.PaperSize = xlPaperLegal
            'oSheet.range("F19:F1000").ColumnWidth = 17.14
            'oSheet.range("H19:H1000").ColumnWidth = 37.57
            oSheet.range("A19:A5000").ColumnWidth = 10.43
            oSheet.range("B19:B5000").ColumnWidth = 8.29
            oSheet.range("C19:C5000").ColumnWidth = 0
            oSheet.range("D19:D5000").ColumnWidth = 8.29
            oSheet.range("E19:E5000").ColumnWidth = 0
            oSheet.range("F19:F5000").ColumnWidth = 8.29
            oSheet.range("G19:G5000").ColumnWidth = 0
            oSheet.range("H19:H5000").ColumnWidth = 8.29
            oSheet.range("I19:I5000").ColumnWidth = 0
            oSheet.range("J19:J5000").ColumnWidth = 10
            oSheet.range("R19:R5000").ColumnWidth = 4.71
            oSheet.range("K19:K5000").ColumnWidth = 8.29
            oSheet.range("L19:L5000").ColumnWidth = 0
            oSheet.range("N19:N5000").ColumnWidth = 6.45
            oSheet.range("O19:O5000").ColumnWidth = 5.43
            oSheet.range("P19:P5000").ColumnWidth = 7.29
            oSheet.range("Q19:Q5000").ColumnWidth = 7.29
            oSheet.range("W19:W5000").ColumnWidth = 0
            
            oSheet.PageSetup.PrintTitleRows = "$1:$17"
            
            ''' RG - 23 - A PART 1  Register ''''
ElseIf OBRG23A1.Value = True Then
            Call RG23AIHeader
            'If Soup.Value = True Then
                temp = "A19"
                'Clear Page Breaks
                 oSheet.ResetAllPageBreaks
                 Rsl.CursorLocation = adUseClient
                 Rst.CursorLocation = adUseClient
                   
                 If OBCode.Value = True Then
                    tcode = CmbCode.Text        '
                    Rsl.Open "select code from itemmaster where code ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
                 ElseIf OBGroup.Value = True Then
                    Dim mCount As Integer
                    Do While mCount <> LstGroup.ListCount
                    If LstGroup.Selected(mCount) = True Then
                        PGroup = PGroup + "'" + LstGroup.List(mCount) + "',"
                    End If
                        mCount = mCount + 1
                    Loop
                    If PGroup <> "" Then PGroup = Mid(PGroup, 1, Len(PGroup) - 1)
                   'tcode = CmbCode.Text
                    'Rsl.Open "select Code from itemmaster where Flag='G' and name in (" & PGroup & ") order by code", cnt, adOpenDynamic, adLockOptimistic
                    'If Rsl.EOF <> True Then tcode = Rsl!Code

                 ElseIf OBName.Value = True Then
                    sqlstr = "select code from itemmaster where name='" & CmbCode.Text & "'"
                    Rst.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
                   'MsgBox rst.RecordCount
                    tcode = Rst!Code
                    Rst.Close
                 Else
                     tcode = CmbCode.Text
                 End If
                 mlines = 1
                 If OBGroup.Value = True Then
                    
'                    sqlstring = "Select Stock.Subtype as Code,Convert(varchar(10),stock.docdate,103) as Date,'' as name,'' as Tariff,isnull(Sum(Case when Stock.Qty>0 then Stock.Qty else 0 End),0) as qtyreceived," _
'                        & "Case When Sum(Stock.Qty)<0 Then '' Else (Case When isnull(Stock.BillNumber,'')='' Then Isnull(Stock.Chlnnumber,'') + '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) Else " _
'                        & "IsNull(Stock.BillNUmber,'')+ '   Dtd.'+  Convert(Varchar,Stock.BillDate,103) End) End as billno, isnull((select F003 from Addon@A where code = Case when Isnull(PURCHASE.CODE,'')='' Then stock.Party Else Purchase.Code End),'') as asscodeno, " _
'                        & "Case When Stock.Subtype<>'IS' Then isnull((select Top 1 name from master where code = Case when Isnull(PURCHASE.DELYCODE,'')='' Then stock.Party Else Purchase.DelyCode End),'') Else '' End as Party, " _
'                        & "isnull((select Top 1 Div+' '+Range from excisedetails where code = Case when Isnull(PURCHASE.DELYCODE,'')='' Then stock.Party Else Purchase.DelyCode End),'')  as range, " _
'                        & "stock.Srl as noteno, Isnull(round(Sum(case when stock.qty<0 then abs(stock.qty) else 0 End),3),0) as qtyissue,' ' as a,0 as b,' '  as c,0 as d, " _
'                        & "(Select Isnull(Sum(C.Qty),0) From Stock c Inner join itemmaster i2 on c.code = i2.code where Docdate<= Stock.Docdate) AS [Closing Balance],  ' ' as e,' ' as f  From Stock " _
'                        & "inner join ItemMaster i on stock.code = i.code inner join stores on stock.store = stores.code And Stores.Branch = Stock.Branch " _
'                        & "Left Outer Join Purchase on Stock.Branch = Purchase.Branch And Stock.Yearcode = Purchase.Yearcode And Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl And Stock.Type = Purchase.Type " _
'                        & "Where stock.store = stores.code and stores.associatecode = '' and Stock.Branch = '" + gBranch + "' And I.Code in (" + PGroup + ") And Stock.SubType in ('IC') And Stock.Code = I.Code And " _
'                        & "(stock.DocDate BetWeen  '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And  Left(Stock.Authorise,1) = 'A' And Stock.NotInStock = 0 " _
'                        & "Group By Stock.Subtype,Stock.Docdate,stock.billnumber,Stock.Chlnnumber,stock.party,Purchase.code, purchase.delycode,stock.BillDate,stock.Srl " _
'                        & "Order By Stock.DocDate,isnull(Sum(Case when I.Secondunit=0 And Stock.Qty>0 then Stock.Qty else  (case when stock.qty>0 Then stock.qty else (Case When stock.qty>0 Then Stock.Qty2 end) End)End),0) desc "

' group wise product wise
                        sqlstring = "Select Stock.Subtype as Code,Convert(varchar(10),stock.docdate,103) as Date,'' as name,'' as Tariff,"
                            sqlstring = sqlstring + " isnull(Round(Sum(Case when stock.subtype='IC' and Stock.Qty>0 then Stock.Qty else 0 End),2),0) as qtyreceived,"
                            sqlstring = sqlstring + " Case When stock.subtype='IC' and Sum(Stock.Qty)>0 then IsNull(Stock.BillNUmber,'')+ '   Dtd.'+  Convert(Varchar,Stock.BillDate,103) else '' End as billno,"
                            sqlstring = sqlstring + " isnull((select F003 from Addon@A where code = PURCHASE.CODE),'') as asscodeno, "
                            sqlstring = sqlstring + " Case When Stock.Subtype='IC' Then isnull((select Top 1 name from master where code = Purchase.code),'') Else '' End as Party, "
                            sqlstring = sqlstring + " Case When Stock.Subtype='IC' Then isnull((select Top 1 Div+' '+Range from excisedetails where code =purchase.code),'') else '' end  as range, "
                            sqlstring = sqlstring + " case when stock.subtype='GT' then stock.type+'-'+stock.Srl else '' end as noteno, Isnull(round(Sum(case when stock.qty<0 then abs(stock.qty) else 0 End),3),0) as qtyissue,' ' as a,0 as b,' '  as c,0 as d, "
                            sqlstring = sqlstring + " (Select Isnull(Sum(C.Qty),0) From Stock c Inner join itemmaster i2 on c.code = i2.code where Docdate<= Stock.Docdate) AS [Closing Balance],  ' ' as e,' ' as f  From Stock "
                            sqlstring = sqlstring + " inner join ItemMaster i on stock.code = i.code inner join stores on stock.store = stores.code And Stores.Branch = Stock.Branch "
                            sqlstring = sqlstring + " Left Outer Join Purchase on Stock.Branch = Purchase.Branch And Stock.Yearcode = Purchase.Yearcode And Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl And Stock.Type = Purchase.Type "
                            sqlstring = sqlstring + " Where stock.store = stores.code and stores.associatecode = '' and Stock.Branch = '" + gBranch + "' And I.Name in (" + PGroup + ") And Stock.SubType in ('IC','GT') And Stock.Code = I.Code And "
                            sqlstring = sqlstring + " (stock.DocDate BetWeen  '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock = 0 "
                            sqlstring = sqlstring + " Group By Stock.type,Stock.Subtype,Stock.Docdate,stock.billnumber,Purchase.code,stock.BillDate,stock.Srl Order By Stock.DocDate,stock.subtype desc"

                    Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                 
                 ElseIf OBProduct.Value = True Then
                     
                    sqlstring = "Select Stock.Subtype as Code,Convert(varchar(10),stock.docdate,103) as Date,'' as name,'' as Tariff,isnull(Sum(Case when Stock.Qty>0 then Stock.Qty else 0 End),0) as qtyreceived," _
                        & "Case When Sum(Stock.Qty)<0 Then '' Else (Case When isnull(Stock.BillNumber,'')='' Then Isnull(Stock.Chlnnumber,'') + '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) Else " _
                        & "IsNull(Stock.BillNUmber,'')+ '   Dtd.'+  Convert(Varchar,Stock.BillDate,103) End) End as billno, isnull((select F003 from Addon@A where code = Case when Isnull(PURCHASE.CODE,'')='' Then stock.Party Else Purchase.Code End),'') as asscodeno, " _
                        & "Case When Stock.Subtype<>'IS' Then isnull((select Top 1 name from master where code = Case when Isnull(PURCHASE.DELYCODE,'')='' Then stock.Party Else Purchase.DelyCode End),'') Else '' End as Party, " _
                        & "isnull((select Top 1 Div+' '+Range from excisedetails where code = Case when Isnull(PURCHASE.DELYCODE,'')='' Then stock.Party Else Purchase.DelyCode End),'')  as range, " _
                        & "stock.Srl as noteno, Isnull(round(Sum(case when stock.qty<0 then abs(stock.qty) else 0 End),3),0) as qtyissue,' ' as a,0 as b,' '  as c,0 as d, " _
                        & "(Select Isnull(Sum(C.Qty),0) From Stock c Inner join itemmaster i2 on c.code = i2.code where Docdate<= Stock.Docdate) AS [Closing Balance],  ' ' as e,' ' as f  From Stock " _
                        & "inner join ItemMaster i on stock.code = i.code inner join stores on stock.store = stores.code And Stores.Branch = Stock.Branch " _
                        & "Left Outer Join Purchase on Stock.Branch = Purchase.Branch And Stock.Yearcode = Purchase.Yearcode And Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl And Stock.Type = Purchase.Type " _
                        & "Where stock.store = stores.code and stores.associatecode = '' and Stock.Branch = '" + gBranch + "' And I.Name = '" + tcode + "' And Stock.SubType not in ('OC','GT','IA') and Stock.SubType in ('IC','IS') And Stock.Code = I.Code And " _
                        & "(stock.DocDate BetWeen  '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And  Left(Stock.Authorise,1) = 'A' And Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end) " _
                        & "Group By Stock.Subtype,Stock.Docdate,stock.billnumber,Stock.Chlnnumber,stock.party,Purchase.code, purchase.delycode,stock.BillDate,stock.Srl " _
                        & "Order By Stock.DocDate,isnull(Sum(Case when I.Secondunit=0 And Stock.Qty>0 then Stock.Qty else  (case when stock.qty>0 Then stock.qty else (Case When stock.qty>0 Then Stock.Qty2 end) End)End),0) desc "
                        
                    Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                 
                 ElseIf OBName.Value = True Then
                    
                    sqlstring = "Select ' ' as code,stock.docdate,(select Top 1 name from itemmaster where code=stock.code) name ,(select Top 1 Tariff from itemmaster where code=stock.code) as Tariff ,"
                    sqlstring = sqlstring + " Sum(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived,isnull(Stock.BillNumber,'') as billno,"
                    sqlstring = sqlstring + " isnull((select Top 1 eccno from excisedetails where code=stock.party),'') as asscodeno,"
                    sqlstring = sqlstring + " isnull((select Top 1 name from master where code=stock.party),'') as Party, "
                    sqlstring = sqlstring + " isnull((select Top 1 Div+' '+Range from excisedetails where code=stock.party),'') as range,"
                    sqlstring = sqlstring + " Case When  Sum(case when stock.qty<0 then abs(stock.qty) else 0 end)<0 Then Stock.Billnumber Else '' End as noteno,"
                    sqlstring = sqlstring + " round(Sum(case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,"
                    sqlstring = sqlstring + " round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], "
                    sqlstring = sqlstring + " ' ' as e,' ' as f From Stock "
                    sqlstring = sqlstring + " Where  Stock.Branch = '" & gBranch & "'  And Stock.ExciseAs > 0  And Stock.SubType In "
                    sqlstring = sqlstring + " ('IC','OC','FS' ,'IS','MB','MP','PR','RP','CP','IM','CS','US','XS','RS','GT','NS','NP') and stock.Code In (select code from itemmaster where GRP = '" & tcode & "') And "
                    sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Group BY Stock.Docdate,Stock.Code,Stock.Srl,Stock.PArty,Stock.Type,Stock.Billnumber,Stock.Subtype Order By Stock.DocDate"
                    sqlstring = sqlstring + " ,Stock.SubType,Stock.Type,Stock.Srl"
                    
                    Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                 
                 ElseIf OBTariff.Value = True Then
                    
                    If ChkTfat.Value = True Then
                       sqlstring = "Select Stock.Subtype as code,Convert(varchar(10),stock.docdate,103) as Date," _
                                    & " (select Top 1 name from itemmaster where code=stock.code) name ," _
                                    & "(select Top 1 Tariff from itemmaster where code=stock.code) as Tariff ," _
                                    & " Sum(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived, " _
                                    & " isnull(Stock.BillNumber,'') as billno, " _
                                    & "isnull((select Top 1 eccno from excisedetails where code = iSNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') as asscodeno, " _
                                    & " isnull((select name from master where Branch = '" + gBranch + "' and code = (Case When Isnull(Purchase.Code,'') = '' Then Stock.Party Else (Case When Purchase.Code<>Purchase.DelyCode then Purchase.DelyCode Else Purchase.Code End) End)),'') as Party, " _
                                    & "  isnull((select Top 1 Div+' '+Range from excisedetails where code =iSNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') as range," _
                                    & "Case When Sum(case when stock.qty<0 then abs(stock.qty) else 0 end)<0 Then Stock.Billnumber Else '' End as noteno, " _
                                    & " round(Sum(case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 " _
                                    & "as b,' ' as c,0 as d, round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) " _
                                    & " AS [Closing Balance],  ' ' as e,' ' as f,'' as G From Stock " _
                                    & "Left Outer Join Purchase on Stock.Branch = Purchase.Branch And " _
                                    & "Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl And Stock.Type = Purchase.Type " _
                                    & "Where  Stock.Branch = '" + gBranch + "'  And Stock.ExciseAs > 0  And Stock.SubType In " _
                                    & "('IC','OC','FS' ,'IS','MB','MP','PR','RP','CP','IM','CS','US','XS','RS','GT','NS','NP')" _
                                    & " and stock.Code In (select code from itemmaster where Tariff = '" + CmbCode.Text + "') And" _
                                    & "(stock.DocDate BetWeen '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A'" _
                                    & "And Stock.NotInStock=0 Group BY pURCHASE.DELYCODE,Purchase.Code,Stock.Docdate,Stock.Code,Stock.Srl,Stock.PArty," _
                                    & "Stock.Type,Stock.Billnumber,Stock.Subtype Order By Stock.DocDate ,Stock.SubType,Stock.Type,Stock.Srl"
                                    
                                   Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                    ElseIf gKnack = True Then
    '>> tariff wise A part 1
                               sqlstring = "Select Stock.Subtype as Code,Convert(varchar(10),stock.docdate,103) as Date,'' as name,'' as Tariff,isnull(Sum(Case when Stock.Qty>0 then Stock.Qty else 0 End),0) as qtyreceived," _
                                    & "Case When Sum(Stock.Qty)<0 Then '' Else (Case When isnull(Stock.BillNumber,'')='' Then Isnull(Stock.Chlnnumber,'') + '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) Else " _
                                    & "IsNull(Stock.BillNUmber,'')+ '   Dtd.'+  Convert(Varchar,Stock.BillDate,103) End) End as billno, isnull((select F003 from Addon@A where code = Case when Isnull(PURCHASE.CODE,'')='' Then stock.Party Else Purchase.Code End),'') as asscodeno, " _
                                    & "Case When Stock.Subtype<>'IS' Then isnull((select Top 1 name from master where code = Case when Isnull(PURCHASE.DELYCODE,'')='' Then stock.Party Else Purchase.DelyCode End),'') Else '' End as Party, " _
                                    & "isnull((select Top 1 Div+' '+Range from excisedetails where code = Case when Isnull(PURCHASE.DELYCODE,'')='' Then stock.Party Else Purchase.DelyCode End),'')  as range, " _
                                    & "stock.Srl as noteno, Isnull(round(Sum(case when stock.qty<0 then abs(stock.qty) else 0 End),3),0) as qtyissue,' ' as a,0 as b,' '  as c,0 as d, " _
                                    & "(Select Isnull(Sum(C.Qty),0) From Stock c Inner join itemmaster i2 on c.code = i2.code where Docdate<= Stock.Docdate) AS [Closing Balance],  ' ' as e,' ' as f  From Stock " _
                                    & "inner join ItemMaster i on stock.code = i.code inner join stores on stock.store = stores.code And Stores.Branch = Stock.Branch " _
                                    & "Left Outer Join Purchase on Stock.Branch = Purchase.Branch And Stock.Yearcode = Purchase.Yearcode And Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl And Stock.Type = Purchase.Type " _
                                    & "Where stock.store = stores.code and stores.associatecode = '' and Stock.Branch = '" + gBranch + "' And I.Tariff = '" + CmbCode.Text + "' And Stock.SubType not in ('OC','GT','IA') and Stock.SubType in ('IC') And Stock.Code = I.Code And " _
                                    & "(stock.DocDate BetWeen  '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And  Left(Stock.Authorise,1) = 'A' And Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end) " _
                                    & "Group By Stock.Subtype,Stock.Docdate,stock.billnumber,Stock.Chlnnumber,stock.party,Purchase.code, purchase.delycode,stock.BillDate,stock.Srl " _
                                    & "Order By Stock.DocDate,isnull(Sum(Case when I.Secondunit=0 And Stock.Qty>0 then Stock.Qty else  (case when stock.qty>0 Then stock.qty else (Case When stock.qty>0 Then Stock.Qty2 end) End)End),0) desc "
                                Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                    ElseIf gKnack = True And CmbCode.Text = "32081090" Then
                                
                                sqlstring = "Select Stock.Subtype  as Code ,Convert(varchar(10),stock.docdate,103) as Date,  ' ' as  name ," _
                                    & " Isnull(i.Tariff,'') as Tariff ,isnull(Sum(Case when I.Secondunit=0  And Stock.Qty>0 then Stock.Qty else " _
                                    & "(case when stock.qty>0 And I.Unit ='Kgs' Then stock.qty else (Case When stock.qty>0 And I.Unit<>'Kgs' Then Stock.Qty2 end) End)End),0) as qtyreceived " _
                                    & " , Case When Sum(Stock.Qty)<0 Then '' Else (Case When isnull(Stock.BillNumber,'') = '' Then " _
                                    & " Isnull(Stock.Chlnnumber,'') + '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) Else IsNull(Stock.BillNUmber,'')+ '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) End) End as billno, " _
                                    & "  isnull((select Top 1 eccno from excisedetails where code = Case when Isnull(PURCHASE.DELYCODE,'')='' Then stock.Party Else Purchase.DelyCode End),'')  as asscodeno," _
                                    & " Case When Stock.Subtype<>'IS' Then isnull((select Top 1 name from master where code = Case when Isnull(PURCHASE.DELYCODE,'')='' Then stock.Party Else Purchase.DelyCode End),'') Else '' End as Party," _
                                    & " isnull((select Top 1 Div+' '+Range from excisedetails where code = Case when Isnull(PURCHASE.DELYCODE,'')='' Then stock.Party Else Purchase.DelyCode End),'')  as range, " _
                                    & " Stock.Srl  as noteno, " _
                                    & " Isnull(round(Sum(case when i.unit ='Liter' And stock.qty<0 then abs(stock.qty) else " _
                                    & " (Case When I.Unit <>'Kgs' And stock.qty<0 Then Abs(Stock.Qty2) end) End),3),0) as qtyissue,' ' as a,0 as b,' '  as c,0 as d," _
                                    & " (Select Isnull(Sum(Case When I2.Unit ='Kgs' Then C.Qty else " _
                                    & " (Case When I2.Unit <> 'Kgs' then Qty Else 0 End) End),0) From Stock c " _
                                    & " Inner join itemmaster i2 on c.code = i2.code where i2.Tariff = '" + CmbCode.Text + "' And Docdate<= Stock.Docdate)" _
                                    & "   AS [Closing Balance],  ' ' as e,' ' as f  From Stock inner join ItemMaster i on stock.code = i.code " _
                                    & " inner join stores on stock.store = stores.code And Stores.Branch = Stock.Branch " _
                                    & " Left Outer Join Purchase on Stock.Branch = Purchase.Branch And Stock.Yearcode = Purchase.Yearcode " _
                                    & " And  Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl And Stock.Type = Purchase.Type " _
                                    & " Where stock.store = stores.code and stores.associatecode = '' and Stock.Branch = '" + gBranch + "' " _
                                    & " And Stock.SubType  not in ('OC','GT')  And Stock.Code = I.Code And I.Tariff In ('" + CmbCode.Text + "') And i.Tariff not in ('39232990','39269099','39151000','39206919','39219099','39239090','39269080.') And " _
                                    & "  (stock.DocDate BetWeen  '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And " _
                                    & " Left(Stock.Authorise,1) = 'A' And Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end)  and Stock.Store<>'100044'" _
                                    & " Group By Stock.Subtype,I.Tariff,Stock.Docdate,stock.billnumber,Stock.Chlnnumber, " _
                                    & " stock.party,Purchase.code,purchase.delycode,stock.BillDate,stock.Srl Order By Stock.DocDate,Stock.Chlnnumber,Stock.Srl"
                                
                                Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                    Else
                       sqlstring = "Select Stock.Subtype as code,Convert(varchar(10),stock.docdate,103) as Date," _
                                    & " (select Top 1 name from itemmaster where code=stock.code) name ," _
                                    & " (select Top 1 Tariff from itemmaster where code=stock.code) as Tariff ," _
                                    & " Sum(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived, " _
                                    & " isnull(Stock.BillNumber,'') as billno, " _
                                    & " isnull((select Top 1 eccno from excisedetails where code = iSNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') as asscodeno, " _
                                    & " isnull((select Top 1 name from master where code = iSNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') as Party, " _
                                    & " isnull((select Top 1 Div+' '+Range from excisedetails where code =iSNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') as range," _
                                    & " Case When Sum(case when stock.qty<0 then abs(stock.qty) else 0 end)<0 Then Stock.Billnumber Else '' End as noteno, " _
                                    & " round(Sum(case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 " _
                                    & " as b,' '  as c,0 as d, round((SELECT SUM(qty) FROM stock AS a WHERE code = stock.code AND docdate <= stock.docdate ),3) " _
                                    & " AS [Closing Balance],  ' ' as e,' ' as f From Stock " _
                                    & " Left Outer Join Purchase on Stock.Branch = Purchase.Branch And Stock.Yearcode = Purchase.Yearcode And " _
                                    & " Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl And Stock.Type = Purchase.Type " _
                                    & " Where  Stock.Branch = '" + gBranch + "'  And Stock.ExciseAs > 0  And Stock.SubType In " _
                                    & " ('IC','OC','FS' ,'IS','MB','MP','PR','RP','CP','IM','CS','US','XS','RS','GT','NS','NP')" _
                                    & " and stock.Code In (select code from itemmaster Where Tariff = '" + CmbCode.Text + "') And" _
                                    & " (stock.DocDate BetWeen '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A'" _
                                    & " And Stock.NotInStock=0 Group BY pURCHASE.DELYCODE,Purchase.Code,Stock.Docdate,Stock.Code,Stock.Srl,Stock.PArty," _
                                    & " Stock.Type,Stock.Billnumber,Stock.BillDate,Stock.Subtype Order By Stock.DocDate ,Stock.SubType,Stock.Type,Stock.Srl"
                    
                        Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                    
                    End If
              End If
              
              
                minv = temp
                If ChkBlank.Value = True Then
                    RS2WS Rst, range(temp)
                    'Rst.Close
                    Rsl.MoveNext
                ElseIf Rst.EOF <> True Then
                    RS2WS Rst, range(temp)
                    Rst.Close
                    'Rsl.MoveNext
                Else
                    Rst.Close
                
                    sqlstring = " Select isnull(Sum(CASE WHEN ITEMMASTER.UNIT = 'KGS' then Qty else (Case When ITEMMASTER.UNIT <> 'KGS' Then qty2  Else 0 end)End),0) as Qty from Stock INNER JOIN STORES on stock.store = Stores.Code And Stores.Branch = Stock.Branch INNER JOIN ITEMMASTER ON STOCK.CODE = ITEMMASTER.CODE Where ITEMMASTER.Tariff = '" & CmbCode.Text & "' And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock = 0 And Stores.AssociateCode = '' and Stock.Store<>'100044'"
                    mRs1.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
    
                    oSheet.Rows.Cells(19, 2).Formula = Format(DTPSDate.Value, "dd-mmm-yyyy")
                    oSheet.Rows.Cells(19, 3).Formula = "Opening Balance"
                    'oSheet.Cells(19, 5).Formula = Val(Round(mRs1!Qty, 3))
                    oSheet.Cells(19, 17).Formula = Val(Round(mRs1!Qty, 3))
                    
                    mRs1.Close
                        'Rsl.MoveNext
                End If
                oSheet.Columns.Font.Size = 11
                'oSheet.PageSetup.PaperSize = xlPaperA4
                oSheet.PageSetup.Zoom = 70
                oSheet.PageSetup.Orientation = xlLandscape
                oSheet.PageSetup.PaperSize = xlPaperLegal
                
                
                
                oSheet.range("A19:A1000").ColumnWidth = 4.3
                oSheet.range("B19:B1000").ColumnWidth = 10
                oSheet.range("C12:C16").ColumnWidth = 8.15
                oSheet.range("D12:D16").ColumnWidth = 4
                oSheet.range("E12:E16").ColumnWidth = 8.86
                oSheet.range("F19:F1000").ColumnWidth = 17.86
                oSheet.range("F19:F1000").WrapText = True
                oSheet.range("G19:G1000").ColumnWidth = 14.86
                oSheet.range("H19:H1000").ColumnWidth = 35
                oSheet.range("H19:H1000").WrapText = True
                oSheet.range("I19:I1000").ColumnWidth = 19.57
                oSheet.range("I19:I1000").WrapText = True
                oSheet.range("J15:J16").ColumnWidth = 11.43
                oSheet.range("L15:L16").ColumnWidth = 11.29
                
                oSheet.range("N15:N16").ColumnWidth = 5.29
                oSheet.range("O15:O16").ColumnWidth = 9.71
                oSheet.range("R12:R16").ColumnWidth = 6.46
                oSheet.range("S12:S16").ColumnWidth = 6.86
                
                'With oSheet.PageSetup
                 oSheet.PageSetup.PrintTitleRows = "$1:$17"
                 'PrintTitleRows = "ABC"
                'End With
'''''''''''''''''''''''''''''''''''' RG - 23 - C PART - I '''''
ElseIf OBRG23C1.Value = True Then
            Call RG23CIHeader
            'If OBGroup.Value = True Then
                temp = "A18"
                'Clear Page Breaks
                oSheet.ResetAllPageBreaks
                Rsl.CursorLocation = adUseClient
                Rst.CursorLocation = adUseClient
                If OBCode.Value = True Then
                    tcode = CmbCode.Text        '
                    Rsl.Open "select code from itemmaster where code ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
                   'MsgBox rsl.RecordCount
                ElseIf OBGroup.Value = True Then
                    tcode = Right(CmbCode.Text, 6)
                    tcode = ""
                    mCount = 0
                    Do While mCount <> LstGroup.ListCount
                    If LstGroup.Selected(mCount) = True Then
                        tcode = tcode + "'" + LstGroup.List(mCount) + "',"
                    End If
                        mCount = mCount + 1
                    Loop
                    If tcode <> "" Then tcode = Mid(tcode, 1, Len(tcode) - 1)
                   
                ElseIf OBName.Value = True Then
                    sqlstr = "select code from itemmaster where name='" & CmbCode.Text & "'"
                    Rst.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
                    tcode = Rst!Code
                    Rst.Close
                End If
                mline = 1
                If OBGroup.Value = True Then
                    If ChkTfat.Value = True Then
                        sqlstring = "Select ' ' as sr ,stock.docdate,(select name from itemmaster where code=stock.code)  as IName,' ' as idmark,stock.qty as qtyreceived,(select billnumber from purchase where Prefix = stock.Prefix and type=stock.type and srl=stock.srl) as Invno,"
                        sqlstring = sqlstring + " isnull((select eccno from excisedetails where code=stock.party),' ') as eccno,(select name from master where code=stock.party) as PName,"
                        sqlstring = sqlstring + " isnull((select Range from excisedetails where code=stock.party),' ') as Prange   from stock  inner join ledger on ledger.Prefix = stock.Prefix "
                        sqlstring = sqlstring + " and ledger.type=stock.type  and ledger.srl=stock.srl and ledger.code='000009995' where stock.Branch='" + gBranch + "' and "
                        sqlstring = sqlstring + " exciseas >0 And Stock.Code in (Select Code From Itemmaster b Where GRP in (Select Code From Itemmaster a where Name = '" + CmbCode.Text + "')) and stock.docdate between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "'  order by stock.docdate"
                        Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                    Else
                       sqlstring = "Select Stock.Subtype as Code ,Convert(varchar(10),stock.docdate,103) as Date,'' as name,'' as Tariff,Isnull(Sum(case when stock.qty>0 Then stock.qty else 0 End),0) as qtyreceived," _
                            & "Case When Sum(Stock.Qty)<0 Then '' Else (Case When isnull(Stock.BillNumber,'') = '' Then Isnull(Stock.Chlnnumber,'') + '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) Else " _
                            & "IsNull(Stock.BillNumber,'')+ '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) End) End as billno," _
                            & "Isnull((select F003 from Addon@A where code = Case when Isnull(PURCHASE.CODE,'')='' Then stock.Party Else Purchase.Code End),'') as asscodeno, " _
                            & "Case When Stock.Subtype ='IS' Then '' Else isnull((select Top 1 name from master where " _
                            & "code = ISNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') End as Party, " _
                            & "Case When Stock.Subtype ='IS' then '' Else isnull((select Top 1 Div+' '+Range from excisedetails where code = ISNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE " _
                            & "(CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') End as range, Case When Sum(Stock.Qty)<0 And Stock.Subtype ='IS' Then 'JOB' +' '+ Right(Stock.Srl,4) Else " _
                            & "(Case When Sum(Stock.Qty)<0 And Stock.Subtype<>'IS' Then Stock.Srl Else '' End) End as noteno,  Isnull(round(Sum(case when stock.qty<0 then abs(stock.qty) else 0 End),3),0) as qtyissue,' ' as a,0 as b,'' as c,0 as d, " _
                            & "(Select Isnull(Sum(Qty),0) From Stock c Inner join itemmaster i2 on c.code = i2.code where Docdate<= Stock.Docdate)  AS [Closing Balance],  ' ' as e,' ' as f  From Stock " _
                            & " inner join ItemMaster i on stock.code = i.code inner join stores on Stock.Branch=Stores.Branch and stock.store = stores.code Left Outer Join Purchase on Stock.Branch = Purchase.Branch And " _
                            & " Stock.Yearcode = Purchase.Yearcode And  Stock.Type = Purchase.Type and Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl Where stock.store = stores.code and stores.associatecode = '' and " _
                            & "Stock.Branch = '" + gBranch + "' and I.Name in (" + tcode + ") And Stock.SubType  not in ('OC','GT','IA') and Stock.SubType not in ('MP') And Stock.Code = I.Code And (stock.DocDate BetWeen  '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And " _
                            & "Left(Stock.Authorise,1) = 'A' And Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end) Group By Stock.Docdate,stock.billnumber,Stock.Chlnnumber,stock.party,Purchase.code,purchase.delycode," _
                            & "stock.BillDate,stock.Srl,Stock.Subtype  Order By Stock.DocDate" _

                        Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                        
                    End If
                    
                ElseIf OBProduct.Value = True Then
                    If ChkTfat.Value = True Then
                        sqlstring = "Select ' ' as sr ,stock.docdate,(select name from itemmaster where code=stock.code)  as IName,' ' as idmark,stock.qty as qtyreceived,(select billnumber from purchase where Prefix = stock.Prefix and type=stock.type and srl=stock.srl) as Invno,"
                        sqlstring = sqlstring + " isnull((select eccno from excisedetails where code=stock.party),' ') as eccno,(select name from master where code=stock.party) as PName,"
                        sqlstring = sqlstring + " isnull((select Range from excisedetails where code=stock.party),' ') as Prange   from stock  inner join ledger on ledger.Prefix = stock.Prefix "
                        sqlstring = sqlstring + " and ledger.type=stock.type  and ledger.srl=stock.srl and ledger.code='000009995' where stock.Branch='" + gBranch + "' and "
                        sqlstring = sqlstring + " exciseas >0 And Stock.Code in (Select Code From Itemmaster b Where GRP in (Select Code From Itemmaster a where Name = '" + CmbCode.Text + "')) and stock.docdate between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "'  order by stock.docdate"
                        Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                    Else
                       
                       sqlstring = "Select Stock.Subtype as Code ,Convert(varchar(10),stock.docdate,103) as Date,'' as name,'' as Tariff,Isnull(Sum(case when stock.qty>0 Then stock.qty else 0 End),0) as qtyreceived," _
                            & "Case When Sum(Stock.Qty)<0 Then '' Else (Case When isnull(Stock.BillNumber,'') = '' Then Isnull(Stock.Chlnnumber,'') + '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) Else " _
                            & "IsNull(Stock.BillNUmber,'')+ '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) End) End as billno," _
                            & "isnull((select F003 from Addon@A where code = Case when Isnull(PURCHASE.CODE,'')='' Then stock.Party Else Purchase.Code End),'') as asscodeno, " _
                            & "Case When Stock.Subtype ='IS' Then '' Else isnull((select Top 1 name from master where " _
                            & "code = ISNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') End as Party, " _
                            & "Case When Stock.Subtype ='IS' then '' Else isnull((select Top 1 Div+' '+Range from excisedetails where code = ISNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE " _
                            & "(CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') End as range, Case When Sum(Stock.Qty)<0 And Stock.Subtype ='IS' Then 'JOB' +' '+ Right(Stock.Srl,4) Else " _
                            & "(Case When Sum(Stock.Qty)<0 And Stock.Subtype<>'IS' Then Stock.Srl Else '' End) End as noteno,  Isnull(round(Sum(case when stock.qty<0 then abs(stock.qty) else 0 End),3),0) as qtyissue,' ' as a,0 as b,'' as c,0 as d, " _
                            & "(Select Isnull(Sum(Qty),0) From Stock c Inner join itemmaster i2 on c.code = i2.code where Docdate<= Stock.Docdate)  AS [Closing Balance],  ' ' as e,' ' as f  From Stock " _
                            & "inner join ItemMaster i on stock.code = i.code inner join stores on Stock.Branch=Stores.Branch and stock.store = stores.code Left Outer Join Purchase on Stock.Branch = Purchase.Branch And " _
                            & "Stock.Yearcode = Purchase.Yearcode And Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl And Stock.Type = Purchase.Type Where stock.store = stores.code and stores.associatecode = '' and " _
                            & "Stock.Branch = '" + gBranch + "' and I.Name='" + CmbCode.Text + "' And Stock.SubType  not in ('OC','GT','IA') and Stock.SubType not in ('MP') And Stock.Code = I.Code And (stock.DocDate BetWeen  '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And " _
                            & "Left(Stock.Authorise,1) = 'A' And Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end) Group By Stock.Docdate,stock.billnumber,Stock.Chlnnumber,stock.party,Purchase.code,purchase.delycode," _
                            & "stock.BillDate,stock.Srl,Stock.Subtype  Order By Stock.DocDate" _

                        Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                    End If
                    
                ElseIf OBTariff.Value = True Then
                    If ChkTfat.Value = True Then
                        sqlstring = "Select ' ' as sr ,stock.docdate,(select name from itemmaster where code=stock.code)  as IName,' ' as idmark,stock.qty as qtyreceived,(select billnumber from purchase where Prefix = stock.Prefix and type=stock.type and srl=stock.srl) as Invno," _
                                & " isnull((select eccno from excisedetails where code=stock.party),' ') as eccno,(select name from master where code=stock.party) as PName," _
                                & " isnull((select Range from excisedetails where code=stock.party),' ') as Prange   from stock  inner join ledger on ledger.Prefix = stock.Prefix " _
                                & " and ledger.type=stock.type  and ledger.srl=stock.srl and ledger.code='000009995' where  stock.Branch='" + gBranch + "' and  " _
                                & " exciseas >0 And Stock.Code in (Select Code From Itemmaster a where Tariff = '" + CmbCode.Text + "')  and stock.docdate between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "'  order by stock.docdate"
                        Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                    Else
'                        sqlstring = "Select Stock.Subtype as Code ,Convert(varchar(10),stock.docdate,103) as Date, '' as name,Isnull(Sum(case when stock.qty>0 Then stock.qty else 0 End),0) as qtyreceived, " _
'                            & "Case When Sum(Stock.Qty)<0 Then '' Else (Case When isnull(Stock.BillNumber,'') = '' Then Isnull(Stock.Chlnnumber,'') + '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) Else IsNull(Stock.BillNUmber,'')+ '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) End) End as billno," _
'                            & "Case When Stock.Subtype='IS' Then '' Else isnull((select Top 1 eccno from excisedetails where code = ISNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') End as asscodeno, " _
'                            & "Case When Stock.Subtype ='IS' Then '' Else isnull((select Top 1 name from master where code = ISNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') End as Party, " _
'                            & "Case When Stock.Subtype ='IS' then '' Else isnull((select Top 1 Div+' '+Range from excisedetails where code = ISNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') End as range, " _
'                            & "Case When Sum(Stock.Qty)<0 And Stock.Subtype ='IS' Then 'JOB' +' '+ Right(Stock.Srl,4) Else (Case When Sum(Stock.Qty)<0 And Stock.Subtype<>'IS' Then Stock.Srl Else '' End) End as noteno,  Isnull(round(Sum(case when stock.qty<0 then abs(stock.qty) else (Case When stock.qty<0 Then Abs(Stock.Qty2) end)End),3),0) as qtyissue, " _
'                            & "'' as a,0 as b,'' as c,0 as d,(Select Isnull(Sum(Qty),0) From Stock c Inner join itemmaster i2 on c.code = i2.code where Docdate<= Stock.Docdate)  AS [Closing Balance],  ' ' as e,'' as f  From Stock " _
'                            & "inner join ItemMaster i on stock.code = i.code inner join stores on Stock.Branch=Stores.Branch and stock.store = stores.code " _
'                            & "Left Outer Join Purchase on Stock.Branch = Purchase.Branch And Stock.Yearcode = Purchase.Yearcode And  Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl And Stock.Type = Purchase.Type " _
'                            & "Where stock.store = stores.code and stores.associatecode = '' and Stock.Branch = '" + gBranch + "' And Stock.SubType  not in ('OC','GT')  And Stock.Code = I.Code  And " _
'                            & "(stock.DocDate BetWeen  '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end) " _
'                            & "Group By Stock.Docdate,stock.billnumber,Stock.Chlnnumber,stock.party,Purchase.code,purchase.delycode,stock.BillDate,stock.Srl,Stock.Subtype   Order By Stock.DocDate " _

                        sqlstring = "Select Stock.Subtype as Code ,Convert(varchar(10),stock.docdate,103) as Date,'' as name,'' as Tariff,Isnull(Sum(case when stock.qty>0 Then stock.qty else 0 End),0) as qtyreceived," _
                            & "Case When Sum(Stock.Qty)<0 Then '' Else (Case When isnull(Stock.BillNumber,'') = '' Then Isnull(Stock.Chlnnumber,'') + '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) Else " _
                            & "IsNull(Stock.BillNUmber,'')+ '   Dtd.'+ Convert(Varchar,Stock.BillDate,103) End) End as billno,Case When Stock.Subtype='IS' Then '' Else " _
                            & "isnull((select Top 1 eccno from excisedetails where code = ISNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE " _
                            & "THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') End as asscodeno,  Case When Stock.Subtype ='IS' Then '' Else isnull((select Top 1 name from master where " _
                            & "code = ISNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE (CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') End as Party, " _
                            & "Case When Stock.Subtype ='IS' then '' Else isnull((select Top 1 Div+' '+Range from excisedetails where code = ISNULL(CASE WHEN ISNULL(PURCHASE.CODE,'') = '' THEN STOCK.PARTY ELSE " _
                            & "(CASE WHEN PURCHASE.CODE = PURCHASE.DELYCODE THEN PURCHASE.CODE ELSE PURCHASE.DELYCODE END) END ,'')),'') End as range, Case When Sum(Stock.Qty)<0 And Stock.Subtype ='IS' Then 'JOB' +' '+ Right(Stock.Srl,4) Else " _
                            & "(Case When Sum(Stock.Qty)<0 And Stock.Subtype<>'IS' Then Stock.Srl Else '' End) End as noteno,  Isnull(round(Sum(case when stock.qty<0 then abs(stock.qty) else 0 End),3),0) as qtyissue,' ' as a,0 as b,'' as c,0 as d, " _
                            & "(Select Isnull(Sum(Qty),0) From Stock c Inner join itemmaster i2 on c.code = i2.code where Docdate<= Stock.Docdate)  AS [Closing Balance],  ' ' as e,' ' as f  From Stock " _
                            & "inner join ItemMaster i on stock.code = i.code inner join stores on Stock.Branch=Stores.Branch and stock.store = stores.code Left Outer Join Purchase on Stock.Branch = Purchase.Branch And " _
                            & "Stock.Yearcode = Purchase.Yearcode And Stock.Prefix = Purchase.Prefix And Stock.Srl = Purchase.Srl And Stock.Type = Purchase.Type Where stock.store = stores.code and stores.associatecode = '' and " _
                            & "Stock.Branch = '" + gBranch + "' and I.Tariff='" + CmbCode.Text + "' And Stock.SubType  not in ('OC','GT') and Stock.SubType not in ('MP') And Stock.Code = I.Code And (stock.DocDate BetWeen  '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And " _
                            & "Left(Stock.Authorise,1) = 'A' And Stock.NotInStock = (Case When Stock.Subtype in ('RS','XS') Then 1 else 0 end) Group By Stock.Docdate,stock.billnumber,Stock.Chlnnumber,stock.party,Purchase.code,purchase.delycode," _
                            & "stock.BillDate,stock.Srl,Stock.Subtype  Order By Stock.DocDate" _

                        Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                    End If
                End If
                minv = temp
                If ChkBlank.Value = True Then
                    RS2WS Rst, range(temp)
                    Rst.Close
                    Rsl.MoveNext
                Else
                    If Rst.EOF <> True Then
                        RS2WS Rst, range(temp)
                        Rst.Close
                        'Rsl.MoveNext
                    Else
                        Rst.Close
                       ' Rsl.MoveNext
                    End If
                End If
               ' Rsl.Close
                oSheet.Columns.Font.Size = 11
                'oSheet.PageSetup.PaperSize = xlPaperA4
                oSheet.PageSetup.Zoom = 70
                oSheet.PageSetup.Orientation = xlLandscape
                oSheet.PageSetup.PaperSize = xlPaperLegal
                
                oSheet.range("F19:F1000").ColumnWidth = 17.86
                oSheet.range("F19:F1000").WrapText = True
                oSheet.range("H19:H1000").ColumnWidth = 37.57
                oSheet.range("H19:H1000").WrapText = True
                oSheet.range("A19:A1000").ColumnWidth = 4.3
                oSheet.range("B19:B1000").ColumnWidth = 14.29
                oSheet.range("I19:I1000").ColumnWidth = 19.57
                
                oSheet.range("O15:O16").ColumnWidth = 9.71
                oSheet.range("N15:N16").ColumnWidth = 5.29
                oSheet.range("L15:L16").ColumnWidth = 11.29
                oSheet.range("R12:R16").ColumnWidth = 6.46
                oSheet.range("S12:S16").ColumnWidth = 6.86
                oSheet.range("C12:C16").ColumnWidth = 8.15
                oSheet.range("D12:D16").ColumnWidth = 4
                oSheet.range("G19:G1000").ColumnWidth = 14.86
                
                oSheet.range("I19:I1000").WrapText = True
                'With oSheet.PageSetup
                 oSheet.PageSetup.PrintTitleRows = "$1:$17"
                
''''''''''''''''''''''''''''''''''''''''''''''''''''  If Product Group wise Print is True '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
ElseIf OBName.Value = True Or OBCode.Value = True Then
                temp = "A18"
               'Clear Page Breaks
                oSheet.ResetAllPageBreaks
                Rsl.CursorLocation = adUseClient
                Rst.CursorLocation = adUseClient
                If OBCode.Value = True Then
                    tcode = CmbCode.Text        '
                    Rsl.Open "select code from itemmaster where code ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
                   'msgBox rsl.RecordCount
                ElseIf OBGroup.Value = True Then
                    tcode = CmbCode.Text
                    Rsl.Open "select code from itemmaster where name ='" & tcode & "' order by code", cnt, adOpenDynamic, adLockOptimistic
                ElseIf OBName.Value = True Then
                    sqlstr = "select code from itemmaster where name='" & CmbCode.Text & "'"
                    Rst.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
                   'MsgBox rst.RecordCount
                    tcode = Rst!Code
                    Rst.Close
                    sqlstr = "select code from itemmaster where grp = '" & tcode & "'  order by code "
                    Rsl.Open sqlstr, cnt, adOpenDynamic, adLockOptimistic
                   'MsgBox rsl.RecordCount
                End If
                mline = 1
                Do While Not Rsl.EOF
                    For R = 0 To Rsl.RecordCount - 1
                        temp1 = Rsl!Code
                        oSheet.Cells(mline + 3, 1) = "Product Code = "
                        string1 = "select code+' - '+Name as Data from itemmaster where code ='" & Rsl!Code & "'"
                        Rs1.Open string1, cnt, adOpenStatic, adLockReadOnly
                        oSheet.Cells(mline + 3, 2) = Val(Rs1!Data)
                        Rs1.Close
                        If OBName.Value = True Or OBCode.Value = True Then
                            sqlstring = "Select ' ' as code,stock.docdate,isnull((select name from itemmaster where code=stock.code),' ') as name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,(select eccno from excisedetails where code=stock.party) as asscodeno,isnull((select name from master where code=stock.party),' ') as Party, (select Div+' '+Range from excisedetails where code=stock.party) as range,"
                            sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE Branch=Stock.Branch and code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & gBranch & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
                            sqlstring = sqlstring + " ,'IS','MB','MP','PR','RP','CP','IM','CS','US','XS','RS','GT','NS','NP') and stock.Code In ('" & Rsl!Code & "') And "
                            sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
                            sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
                            Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                        ElseIf OBGroup.Value = True Then
                            sqlstring = "Select ' 'as code,stock.docdate,isnull((select name from itemmaster where code=stock.code),0) as name ,(case when stock.qty>0 then stock.qty else 0 end) as qtyreceived ,(case when stock.qty>0 then stock.srl else 0 end) as billno,(select eccno from excisedetails where code=stock.party) as asscodeno,isnull((select name from master where code=stock.party),' ') as Party, (select Div+' '+Range from excisedetails where code=stock.party) as range,"
                            sqlstring = sqlstring + " (case when stock.qty<0 then stock.srl else 0 end) as noteno,round((case when stock.qty<0 then abs(stock.qty) else 0 end),3) as qtyissue,' ' as a,0 as b,' '  as c,0 as d,round((SELECT SUM(qty) FROM stock AS a WHERE Branch=Stock.Branch and code = stock.code AND docdate <= stock.docdate ),3) AS [Closing Balance], ' ' as e,' ' as f From Stock Where  Stock.Branch = '" & gBranch & "'  And Stock.ExciseAs > 0  And Stock.SubType In('IC','OC','FS' "
                            sqlstring = sqlstring + " ,'PR','RP','CP','IM','CS','US','NP') and stock.Code In (select code from itemmaster where grp = '" & temp1 & "' and tariff<>' ') And "
                            sqlstring = sqlstring + " (stock.DocDate BETWEEN '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' ) And Left(Stock.Authorise,1) = 'A' And Stock.NotInStock=0 Order By Stock.DocDate,Case When Stock.Qty>0 then 0 Else 1"
                            sqlstring = sqlstring + " End,Stock.SubType,Stock.Type,Stock.Srl"
                            Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
                        End If
                        minv = temp
                        If ChkBlank.Value = True Then
                            RS2WS Rst, range(temp)
                            Rst.Close
                            Rsl.MoveNext
                        Else
                            If Rst.EOF <> True Then
                                RS2WS Rst, range(temp)
                                Rst.Close
                                Rsl.MoveNext
                            Else
                                Rst.Close
                                Rsl.MoveNext
                            End If
                        End If
                    Next
                Loop
                Rsl.Close
                oSheet.PageSetup.PaperSize = xlPaperA4
                oSheet.PageSetup.Zoom = 70
                'frmRegisters.Hide
      'End If
        
        '''''''''''''''''''''''''''''''''''''''''''' RG - 23 - C PART - I  END ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
        
        ''''''''''''''''''''''''''''''''''''''''''''   Personel Acount Ledger  ''''''''''''''''''''''''''''''''''''
ElseIf OBPLA.Value = True Then
            mline = 1
            temp = "A11"
            'Clear Page Breaks
            oSheet.Rows.UnMerge
            oSheet.ResetAllPageBreaks
            oSheet.Rows.Clear
            Rsl.CursorLocation = adUseClient
            Rst.CursorLocation = adUseClient
            
            sqlstring = "Select '' as Srno,l.docdate as Docdate,l.narr as Narr,l.type+'-'+l.srl as EntryNo,l.docdate as EntryDate,L.code as code,l.debit as Debit,l.credit as Credit From Ledger L Where L.Branch = '" + gBranch + "' And L.Type = 'PLA' And L.DocDate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' Order By l.touchvalue,l.docdate,l.type,l.srl"
            
            Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
            'If Rst.EOF = True Then
            'RS2WS Rst, Range(temp)
            'End If
            Call placalc
            Rst.Close
            oSheet.Columns.Font.Size = 9
            oSheet.PageSetup.Orientation = xlLandscape
            oSheet.PageSetup.PaperSize = xlPaperLegal
            oSheet.range("D12:D12").ColumnWidth = 22.71
            oSheet.range("A12:A12").ColumnWidth = 3.86
            oSheet.range("C12:C12").ColumnWidth = 15.14
            oSheet.range("B12:B12").ColumnWidth = 9.57
            oSheet.range("E12:E12").ColumnWidth = 9.57
            oSheet.PageSetup.Zoom = 85
            'frmRegisters.Hide
ElseIf OBRG23A2.Value = True Then
            mline = 1
            temp = "A19"
            
            'Clear Page Breaks
            oSheet.Rows.UnMerge
            oSheet.ResetAllPageBreaks
            oSheet.Rows.Clear
            Rsl.CursorLocation = adUseClient
            Rst.CursorLocation = adUseClient
            If ChkTfat.Value = True Then
                sqlstring = "Select  '' as Srno,l.docdate as Docdate," _
                            & " Case When Subtype in ('RP','IM') Then l.narr Else '' end as Narr,Case When Subtype in ('RP','IM') Then Isnull((Select Top 1 Isnull(Name,'') From Master Where Code=(select Top 1 Code from Purchase " _
                            & " Where Prefix = L.Prefix And Type=L.Type And Branch = L.Branch And Srl=L.Srl)),'') Else '' End as PartyName, " _
                            & " Case When SubType in ('RP','IM') Then Isnull((Select Top 1 BillNumber+' Dtd '+CONVERT(Varchar(10),DocDate,103) From Purchase Where Prefix = L.Prefix " _
                            & " And Type=L.Type And Branch = L.Branch And Srl=L.Srl and Subtype ='RP'),'') Else '' end  as Billnumber, " _
                            & " Case When Subtype in ('RP','IM') Then l.type+'-'+l.srl Else '' End as EntryNo,Case When Subtype = 'RP' Then Convert(Varchar(10),l.docdate,103) Else '' End as EntryDate,L.Code as PCode,Branch+type+prefix+srl as query,Case When SubType in ('RP','IM') Then (select Top 1 totAssAmt from StockExcise  Where Branch = L.Branch " _
                            & " And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype in ('RP','IM')) Else 0 End as AssAmt,Case When Subtype = 'RP' Then (select Top 1 TotExcRate from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype in ('RP','IM')) Else 0 End As ExcRate, Case When Subtype in ('RP','IM') Then (select Top 1 TOTEXCAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix " _
                            & " And Srl=L.Srl And Subtype in ('RP','IM') ) Else 0 End As TOTEXCAMT, Case When Subtype in ('RP','IM')' Then (select Top 1 TOTCESSAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='RP') Else 0 End As TOTCESSAMT,Case When Subtype = 'RP' Then (select Top 1 TOTSHECESSAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl and Subtype in ('RP','IM')) Else 0 End As TOTSHECESSAMT, (Case When Subtype = 'RS' Then  Convert(Varchar(10),l.docdate,103) Else '' End) as Docdate, " _
                            & " Case When Subtype = 'RS' Then l.narr Else '' end as Narr,Case When Subtype = 'RS' Then Isnull((Select Top 1 Isnull(Name,'') From Master Where Code=(select Top 1 Code from SALES Where Prefix = L.Prefix And Type=L.Type And Branch = L.Branch And Srl=L.Srl ANd SUbtype ='RS')),'') Else '' End as PartyName,Case When SubType = 'RS' Then Isnull((Select BillNumber+' Dtd '+CONVERT(Varchar(10),DocDate,103) From SALES " _
                            & " Where Prefix = L.Prefix And Type=L.Type And Branch = L.Branch And Srl=L.Srl And Subtype ='RS'),'') Else '' end  as Billnumber, Case When Subtype ='RS' Then l.type+'-'+l.srl Else '' End as EntryNo,Case When Subtype = 'RS' Then Convert(Varchar(10),l.docdate,103) Else '' End as EntryDate,Case When SubType = 'RS' Then (select Top 1 totAssAmt from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl and Subtype ='RS') Else 0 End as AssAmt, Case When Subtype = 'RS' Then (select Top 1 ExcRate from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix " _
                            & " And Srl=L.Srl And Subtype ='RS') Else 0 End As ExcRate,Case When Subtype = 'RS' Then  (select Top 1 TOTEXCAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='RS') Else 0 End As TOTEXCAMT,Case When Subtype = 'RS' Then (select Top 1 TOTCESSAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix " _
                            & " And Srl=L.Srl And Subtype ='RS') Else 0 End As TOTCESSAMT,Case When Subtype = 'RS' Then (select Top 1 TOTSHECESSAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='RS') Else 0 End As TOTSHECESSAMT  From Ledger L Where L.Branch = '" + gBranch + "' And L.DocDate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' " _
                            & " And L.Code in ('000009978') OR (L.DocDate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "'  aND L.Code in ('000009998') )"
                    
               Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
            Else
                mRs1.Open "Select Count(*) from sysobjects Where Name ='TempLedger1'", cnt, adOpenDynamic, adLockReadOnly
                If mRs1.EOF = False Then
                    If mRs1.Fields(0) <> 0 Then cnt.Execute "Drop Table templedger1"
                End If
                mRs1.Close
                
              '  sqlstring = "Select  ' ' as Srno,l.docdate as Docdate," _
              '              & " Case When Subtype in ('IC','IM') Then l.narr Else '' end as Narr,Case When Subtype  in ('IC','IM') Then Isnull((Select Top 1 Isnull(Name,'') From Master Where Code=(Select Top 1 (Case When Code<>DelyCode Then DelyCode Else Code End) from Purchase " _
              '              & " Where Branch = L.Branch  And Yearcode = L.Yearcode And Type=L.Type And Prefix = L.Prefix And Srl=L.Srl)),'') Else '' End as PartyName, " _
              '              & " Case When SubType  in ('IC','IM') Then Isnull((Select Top 1 BillNumber+' Dtd '+CONVERT(Varchar(10),BillDate,103) From Purchase Where Yearcode = L.Yearcode And Prefix = L.Prefix " _
              '              & " And Type=L.Type And Branch = L.Branch And Srl=L.Srl and Subtype  in ('IC','IM')),'') Else '' end  as Billnumber, " _
              '              & " Case When Subtype  in ('IC','IM') Then l.type+'-'+l.srl Else '' End as EntryNo,Case When Subtype  in ('IC','IM') Then Convert(Varchar(10),l.docdate,103) Else '' End as EntryDate,L.Code as PCode,Branch+Yearcode+type+prefix+srl as query,Case When SubType in ('IC','IM') Then (select Top 1 totAssAmt from StockExcise  Where Branch = L.Branch ANd " _
              '              & " Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype  in ('IC','IM')) Else 0 End as AssAmt,Case When Subtype  in ('IC','IM') Then (select Top 1 TotExcRate from StockExcise  Where Branch = L.Branch And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype  in ('IC','IM')) Else 0 End As ExcRate, Case When Subtype  in ('IC','IM') Then (select Top 1 TOTEXCAMT from StockExcise  Where Branch = L.Branch  And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix " _
              '              & " And Srl=L.Srl And Subtype  in ('IC','IM') ) Else 0 End As TOTEXCAMT, Case When Subtype  in ('IC','IM') Then (select Top 1 TOTCESSAMT from StockExcise  Where Branch = L.Branch  And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype  in ('IC','IM')) Else 0 End As TOTCESSAMT,Case When Subtype in ('IC','IM') Then (select Top 1 TOTSHECESSAMT from StockExcise  Where Branch = L.Branch  And Yearcode = L.Yearcode  And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl and Subtype  in ('IC','IM')) Else 0 End As TOTSHECESSAMT, ' ' as Docdate1, " _
              '              & "  ' ' as Narr1,' ' as PartyName1,' '  as Billnumber1,' ' as EntryNo1,' ' as EntryDate1," _
              '              & " 0 as AssAmt1, 0 As ExcRate1," _
              '              & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger " _
              '              & " Where Subtype = 'GJ' And DocDate =L.Docdate" _
              '              & " And Code in ('000009998') And Branch = L.Branch),0) as TotExcAmt1 ," _
              '              & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger " _
              '              & " Where Subtype = 'GJ' And DocDate =L.Docdate" _
              '              & " And Code in ('000100014') And Branch = L.Branch),0)  as TotADCAmt1, " _
              '              & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger " _
              '              & " Where Subtype = 'GJ' And DocDate =L.Docdate" _
              '              & " And Code in ('000100013') And Branch = L.Branch),0)  as Totcessamt1," _
              '              & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger" _
              '              & " Where Subtype = 'GJ' And DocDate =L.Docdate" _
              '              & " And Code in ('000100012') And Branch = L.Branch),0) as TotShecessAmt1," _
              '              & " Isnull((Select Top 1 Debit from Ledger  Where Branch = L.Branch And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Docdate=L.DOCdate And Code ='000100014'),0)  as ADCAmt Into TempLedger1 From Ledger L Where L.Branch = '" + gBranch + "' And (L.DocDate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' " _
              '              & " And L.Code in ('000009998'))  "
                
               sqlstring = " Select  ' ' as Srno,l.docdate as Docdate, Case When Subtype in ('IC','IM','GJ') Then l.narr Else '' end as Narr,Case When Subtype in ('IC','IM','GJ') Then Isnull((Select Top 1 Isnull(Name,'') From Master Where Code=(Select Top 1 (Case When DelyCode='' Then code Else delyCode End) from Purchase Where Branch = L.Branch  And Yearcode = L.Yearcode And Type=L.Type And Prefix = L.Prefix And Srl=L.Srl)),'') Else '' End as PartyName," _
                            & " (select top 1 Billnumber+' Dtd '+CONVERT(Varchar(10),BillDate,103) from Purchase s where branch=L.branch and yearcode+type+prefix+srl=l.yearcode+l.type+l.prefix+l.srl) as Billnumber,  Case When Subtype  in ('IC','IM','GJ') Then  l.type+'-'+l.srl else '' end as EntryNo,Convert(Varchar(10),l.docdate,103) as EntryDate,L.Code as PCode,Branch+Yearcode+type+prefix+srl as query," _
                            & " Case When SubType in ('IC','IM','GJ') Then (select Top 1 totAssAmt from StockExcise Where Branch = L.Branch ANd   Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype  in ('IC','IM','GJ')) Else 0 End as AssAmt,Case When Subtype  in ('IC','IM','GJ') Then (select Top 1 TotExcRate from StockExcise  Where Branch = L.Branch And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype  in ('IC','IM','GJ')) Else 0 End As ExcRate," _
                            & " Isnull((Select Sum(Debit) As TOTEXCAMT From Ledger Where Branch=L.Branch And DocDate=L.Docdate And Code in ('000009998') And Type = L.Type And Srl = L.Srl),0) as TotExcAmt,0 as TotAdcAmt,  Isnull((Select Sum(Debit) As TOTEXCAMT From Ledger Where Branch=L.Branch And DocDate =L.Docdate And Code in ('000100013') And Type = L.Type And Srl = L.Srl),0) as Totcessamt," _
                            & " Isnull((Select Sum(Debit) As TOTEXCAMT From Ledger Where Branch=L.Branch And DocDate =L.Docdate And Code in ('000100012') And Type = L.Type And Srl = L.Srl),0) as TotShecessAmt,  Isnull((Select Top 1 Credit from Ledger Where Branch = L.Branch And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl =L.Srl And Docdate=L.DOCdate And Code ='000100014'),0)  as ADCAmt1,' ' as Docdate1, ' ' as Narr1," _
                            & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger  Where type = l.Type And DocDate =L.Docdate And Code in ('000009998') And Branch = L.Branch  And Srl = l.srl),0) as TotExcAmt1 ,0  as TotADCAmt1,  Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger  Where type = l.type And DocDate =L.Docdate And Code in ('000100013') And Branch = L.Branch  And Srl = l.srl),0)  as Totcessamt1," _
                            & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger Where type = l.type And DocDate=L.Docdate And Code in ('000100012') And Branch = L.Branch And Srl = l.srl),0) as TotShecessAmt1,0 as ADCAmt into TempLedger1 From Ledger L" _
                            & " Where L.Branch = '" + gBranch + "' And (L.DocDate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' And L.Code in ('000009998')) Order By Docdate,TouchValue "

            cnt.Execute sqlstring
            
            'sqlstring = "Select SrNo,Docdate,Narr,PartyName,Billnumber,EntryNo,EntryDate,PCode,Query,AssAmt,ExcRate,TotExcAmt,TotCessAmt,TotSheCessAmt,docDate1,Narr1,PartyName1,Billnumber1,EntryNo1,EntryDate1,AssAmt1,ExcRate1,Case When EntryNo ='' then TotExcAmt1 else 0 End,Case When EntryNo ='' then TotADCAmt1 else 0 End,Case When EntryNo ='' then TotCessAmt1 else 0 End,Case When EntryNo ='' then TotSheCessAmt1 else 0 End,AdcAmt from TempLedger1 Order By DocDate,Case When EntryNo ='' then TotExcAmt1 else 0 End "
            sqlstring = "Select SrNo,Docdate,Narr,PartyName,Billnumber,EntryNo,EntryDate,PCode,Query,AssAmt,ExcRate,TotExcAmt,TotCessAmt,TotSheCessAmt,docDate1,Narr1,'' as PartyName1,'' as Billnumber1,'' as EntryNo1,'' as EntryDate1,0 as AssAmt1,0 as ExcRate1,TotExcAmt1,TotADCAmt1,TotCessAmt1,TotSheCessAmt1,AdcAmt from TempLedger1 Order By DocDate,TotExcAmt1"
            
            Rst.Open sqlstring, cnt, adOpenDynamic, adLockOptimistic
        End If
            'Call RG23AII
            R = 19
            Call RG32AIIHeader
            If Rst.EOF <> True Then
                RS2WS Rst, range(temp)
            End If
            Rst.Close
            
            oSheet.Columns.Font.Size = 11
            oSheet.range("AA20:AA345").Select
            With Selection
                .NumberFormat = "##0.00"
            End With

            oSheet.PageSetup.Orientation = xlLandscape
            oSheet.PageSetup.PaperSize = xlPaperLegal
            oSheet.PageSetup.Zoom = 53
            oSheet.Columns.Font.Name = Tahoma
            
            oSheet.range("A17:AD17").RowHeight = 60
            
            oSheet.range("A19:A1000").ColumnWidth = 4.86
            oSheet.range("B19:B1000").ColumnWidth = 10.84
            oSheet.range("C19:C1000").ColumnWidth = 8
            oSheet.range("D19:D1000").ColumnWidth = 8
            oSheet.range("E19:E1000").ColumnWidth = 6.86
            oSheet.range("F19:F1000").ColumnWidth = 8.86
            oSheet.range("G19:G1000").ColumnWidth = 30
            oSheet.range("G19:G1000").WrapText = True
            oSheet.range("H19:H1000").ColumnWidth = 7.71
            oSheet.range("I19:I1000").ColumnWidth = 14.43
            oSheet.range("I19:I1000").WrapText = True
            oSheet.range("J19:J1000").ColumnWidth = 13.71
            oSheet.range("J19:J1000").WrapText = True
            oSheet.range("K19:K1000").ColumnWidth = 13.29
            oSheet.range("K19:K1000").WrapText = True
            oSheet.range("L19:L1000").ColumnWidth = 8.29
            oSheet.range("Z19:Z1000").ColumnWidth = 8.43
            oSheet.range("AA19:AA1000").ColumnWidth = 8.29
            oSheet.range("AC19:AC1000").ColumnWidth = 6
            oSheet.range("AD19:AD1000").ColumnWidth = 5
            
            oSheet.PageSetup.PrintTitleRows = "$1:$18"
                
ElseIf obrg23c2.Value = True Then
            Dim Rit As New ADODB.Recordset
            mline = 1
            temp = "A19"
            oSheet.Rows.UnMerge
            oSheet.ResetAllPageBreaks
            oSheet.Rows.Clear
'            If ChkTfat.Value = True Then
'                 sqlstring = "Select  '' as Srno,l.docdate as Docdate," _
'                            & " Case When Subtype = 'RP' Then l.narr Else '' end as Narr,Case When Subtype = 'RP' Then Isnull((Select Top 1 Isnull(Name,'') From Master Where Code=(select Top 1 Code from Purchase " _
'                            & " Where Prefix = L.Prefix And Type=L.Type And Branch = L.Branch And Srl=L.Srl)),'') Else '' End as PartyName, " _
'                            & " Case When SubType = 'RP' Then Isnull((Select Top 1 BillNumber+' Dtd '+CONVERT(Varchar(10),DocDate,103) From Purchase Where Prefix = L.Prefix " _
'                            & " And Type=L.Type And Branch = L.Branch And Srl=L.Srl and Subtype ='RP'),'') Else '' end  as Billnumber, " _
'                            & " Case When Subtype ='RP' Then l.type+'-'+l.srl Else '' End as EntryNo,Case When Subtype = 'RP' Then Convert(Varchar(10),l.docdate,103) Else '' End as EntryDate,L.Code as PCode,Branch+type+prefix+srl as query,Case When SubType = 'RP' Then (select Top 1 totAssAmt from StockExcise  Where Branch = L.Branch " _
'                            & " And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='RP') Else 0 End as AssAmt,Case When Subtype = 'RP' Then (select Top 1 TotExcRate from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='RP') Else 0 End As ExcRate, Case When Subtype = 'RP' Then (select Top 1 TOTEXCAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix " _
'                            & " And Srl=L.Srl And Subtype ='RP' ) Else 0 End As TOTEXCAMT, Case When Subtype = 'RP' Then (select Top 1 TOTCESSAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='RP') Else 0 End As TOTCESSAMT,Case When Subtype = 'RP' Then (select Top 1 TOTSHECESSAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl and Subtype ='RP') Else 0 End As TOTSHECESSAMT, (Case When Subtype = 'RS' Then  Convert(Varchar(10),l.docdate,103) Else '' End) as Docdate, " _
'                            & " Case When Subtype = 'RS' Then l.narr Else '' end as Narr,Case When Subtype = 'RS' Then Isnull((Select Top 1 Isnull(Name,'') From Master Where Code=(select Top 1 Code from SALES Where Prefix = L.Prefix And Type=L.Type And Branch = L.Branch And Srl=L.Srl ANd SUbtype ='RS')),'') Else '' End as PartyName,Case When SubType = 'RS' Then Isnull((Select BillNumber+' Dtd '+CONVERT(Varchar(10),DocDate,103) From SALES " _
'                            & " Where Prefix = L.Prefix And Type=L.Type And Branch = L.Branch And Srl=L.Srl And Subtype ='RS'),'') Else '' end  as Billnumber, Case When Subtype ='RS' Then l.type+'-'+l.srl Else '' End as EntryNo,Case When Subtype = 'RS' Then Convert(Varchar(10),l.docdate,103) Else '' End as EntryDate,Case When SubType = 'RS' Then (select Top 1 totAssAmt from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl and Subtype ='RS') Else 0 End as AssAmt, Case When Subtype = 'RS' Then (select Top 1 ExcRate from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix " _
'                            & " And Srl=L.Srl And Subtype ='RS') Else 0 End As ExcRate,Case When Subtype = 'RS' Then  (select Top 1 TOTEXCAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='RS') Else 0 End As TOTEXCAMT,Case When Subtype = 'RS' Then (select Top 1 TOTCESSAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix " _
'                            & " And Srl=L.Srl And Subtype ='RS') Else 0 End As TOTCESSAMT,Case When Subtype = 'RS' Then (select Top 1 TOTSHECESSAMT from StockExcise  Where Branch = L.Branch And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='RS') Else 0 End As TOTSHECESSAMT  From Ledger L Where L.Branch = '" + gBranch + "' And L.DocDate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' " _
'                            & " And L.Code in ('000009995') "
'            Else
''
            Call RG32CIIHeader
           ' Dim Mrs1 As New ADODB.Recordset
                mRs1.Open "Select Count(*) from sysobjects Where Name ='TempLedger'", cnt, adOpenDynamic, adLockReadOnly
                If mRs1.EOF = False Then
                    If mRs1.Fields(0) <> 0 Then
                       cnt.Execute "Drop Table TempLedger"
                    End If
                End If
                mRs1.Close
'            sqlstring = "Select  ' ' as Srno,l.docdate as Docdate," _
'                            & " Case When Subtype = 'IC' Then l.narr Else '' end as Narr,Case When Subtype = 'IC' Then Isnull((Select Top 1 Isnull(Name,'') From Master Where Code=(Select Top 1 DelyCode from Purchase " _
'                            & " Where Branch = L.Branch  And Yearcode = L.Yearcode And Type=L.Type And Prefix = L.Prefix And Srl=L.Srl)),'') Else '' End as PartyName, " _
'                            & " Case When SubType = 'IC' Then Isnull((Select Top 1 BillNumber+' Dtd '+CONVERT(Varchar(10),DocDate,103) From Purchase Where Yearcode = L.Yearcode And Prefix = L.Prefix " _
'                            & " And Type=L.Type And Branch = L.Branch And Srl=L.Srl and Subtype ='IC'),'') Else '' end  as Billnumber, " _
'                            & " Case When Subtype ='IC' Then l.type+'-'+l.srl Else '' End as EntryNo,Case When Subtype = 'IC' Then Convert(Varchar(10),l.docdate,103) Else '' End as EntryDate,L.Code as PCode,Branch+Yearcode+type+prefix+srl as query,Case When SubType = 'IC' Then (select Top 1 totAssAmt from StockExcise  Where Branch = L.Branch ANd " _
'                            & " Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='IC') Else 0 End as AssAmt,Case When Subtype = 'IC' Then (select Top 1 TotExcRate from StockExcise  Where Branch = L.Branch And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='IC') Else 0 End As ExcRate, Case When Subtype = 'IC' Then (select Top 1 TOTEXCAMT from StockExcise  Where Branch = L.Branch  And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix " _
'                            & " And Srl=L.Srl And Subtype ='IC' ) Else 0 End As TOTEXCAMT, Case When Subtype = 'IC' Then (select Top 1 TOTCESSAMT from StockExcise  Where Branch = L.Branch  And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype ='IC') Else 0 End As TOTCESSAMT,Case When Subtype = 'IC' Then (select Top 1 TOTSHECESSAMT from StockExcise  Where Branch = L.Branch  And Yearcode = L.Yearcode  And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl and Subtype ='IC') Else 0 End As TOTSHECESSAMT," _
'                            & "  ' ' as Date1,' ' as Narr1,' ' as PartyName1,' '  as Billnumber1,' ' as EntryNo1,' ' as EntryDate1," _
'                            & " 0 as AssAmt1, 0 As ExcRate1," _
'                            & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger " _
'                            & " Where Subtype = 'GJ' And DocDate =L.Docdate" _
'                            & " And Code in ('000009995') And Branch = L.Branch),0) as TotExcAmt1 ," _
'                            & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger " _
'                            & " Where Subtype = 'GJ' And DocDate =L.Docdate" _
'                            & " And Code in ('000009988') And Branch = L.Branch),0)  as TotADCAmt1, " _
'                            & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger " _
'                            & " Where Subtype = 'GJ' And DocDate =L.Docdate" _
'                            & " And Code in ('000009971') And Branch = L.Branch),0)  as Totcessamt1," _
'                            & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger" _
'                            & " Where Subtype = 'GJ' And DocDate =L.Docdate" _
'                            & " And Code in ('000009972') And Branch = L.Branch),0) as TotShecessAmt1, " _
'                            & "  Case When L.Subtype = 'IC' Then Isnull((Select Top 1 Debit from Ledger  Where Branch = L.Branch And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Docdate=L.DOCdate And Code ='000009988'),0)  Else 0 End as ADCAmt into TempLedger From Ledger L Where L.Branch = '" + gBranch + "' And (L.DocDate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' " _
'                            & " And L.Code in ('000009995')) And Left(L.Authorise,1)='A' "
            
                        sqlstring = "Select  ' ' as Srno,l.docdate as Docdate, Case When Subtype in ('IC','IM','GJ') Then l.narr Else '' end as Narr,Case When Subtype in ('IC','IM','GJ') Then Isnull((Select Top 1 Isnull(Name,'') From Master Where Code=(Select Top 1 Code from Purchase " _
                            & " Where Branch = L.Branch  And Yearcode = L.Yearcode And Type=L.Type And Prefix = L.Prefix And Srl=L.Srl)),'') Else '' End as PartyName, " _
                            & " Case When SubType in ('IC','IM','GJ')  Then Isnull((Select Top 1 BillNumber+' Dtd '+CONVERT(Varchar(10),DocDate,103) From Purchase Where Yearcode = L.Yearcode And Prefix = L.Prefix " _
                            & " And Type=L.Type And Branch = L.Branch And Srl=L.Srl and Subtype in ('IC','IM','GJ')),'') Else '' end  as Billnumber, " _
                            & " Case When Subtype in ('IC','IM','GJ') Then l.type+'-'+l.srl Else '' End as EntryNo,Case When Subtype in ('IC','IM','GJ') Then Convert(Varchar(10),l.docdate,103) Else '' End as EntryDate,L.Code as PCode,Branch+Yearcode+type+prefix+srl as query,Case When Subtype in ('IC','IM','GJ') Then (select Top 1 totAssAmt from StockExcise  Where Branch = L.Branch ANd " _
                            & " Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype in ('IC','IM','GJ')) Else 0 End as AssAmt," _
                            & " Case When Subtype in ('IC','IM','GJ') Then (select Top 1 TotExcRate from StockExcise  Where Branch = L.Branch And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Subtype in ('IC','IM','GJ')) Else 0 End As ExcRate," _
                            & " Isnull((Select Sum(Debit) As TOTEXCAMT From Ledger  Where Subtype in ('IC','IM','GJ') And DocDate =L.Docdate" _
                            & " And Code in ('000009995') And Branch = L.Branch And YearCode=L.YearCode And Type=L.Type And Srl = L.Srl ),0) as TOTEXCAMT ," _
                            & " Isnull((Select Sum(Debit) As TOTEXCAMT From Ledger  Where Subtype in ('IC','IM','GJ') And DocDate =L.Docdate" _
                            & " And Code in ('000009971') And Branch = L.Branch And YearCode=L.YearCode And Type=L.Type And Srl = L.Srl ),0) as TOTCESSAMT," _
                            & " Isnull((Select Sum(Debit) As TOTEXCAMT From Ledger  Where Subtype in ('IC','IM','GJ') And DocDate =L.Docdate" _
                            & " And Code in ('000009972') And Branch = L.Branch And YearCode=L.YearCode And Type=L.Type And Srl = L.Srl ),0) as TOTSheCESSAMT," _
                            & "  ' ' as Date1,' ' as Narr1,' ' as PartyName1,' ' as Billnumber1,' ' as EntryNo1,' ' as EntryDate1 , 0 as AssAmt1, 0 As ExcRate1," _
                            & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger Where Subtype = 'GJ' And DocDate =L.Docdate And Code in ('000009995') And Branch = L.Branch And Srl = L.srl ),0) as TotExcAmt1 ," _
                            & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger Where Subtype = 'GJ' And DocDate =L.Docdate And Code in ('000009988') And Branch = L.Branch And Srl = L.srl),0)  as TotADCAmt1, " _
                            & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger Where Subtype = 'GJ' And DocDate =L.Docdate And Code in ('000009971') And Branch = L.Branch And Srl = L.srl),0)  as Totcessamt1," _
                            & " Isnull((Select Sum(Credit) As TOTEXCAMT From Ledger Where Subtype = 'GJ' And DocDate =L.Docdate And Code in ('000009972') And Branch = L.Branch And Srl = L.srl),0) as TotShecessAmt1, " _
                            & "  Case When L.Subtype in ('IC','IM','GJ') Then Isnull((Select Top 1 Debit from Ledger  Where Branch = L.Branch And Yearcode = L.Yearcode And Type=L.Type And Prefix=L.Prefix And Srl=L.Srl And Docdate=L.DOCdate And Code ='000009988'),0)  Else 0 End as ADCAmt into TempLedger From Ledger L Where L.Branch = '" + gBranch + "' And (L.DocDate Between '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "'  AND '" & Format(CDate(DTPEDate.Value), "dd-mmm-yyyy") & "' " _
                            & " And L.Code in ('000009995')) And Left(L.Authorise,1)='A' "
           cnt.Execute sqlstring
            
            sqlstring = "Select SrNo,Docdate,Narr,PartyName,Billnumber,EntryNo,EntryDate,PCode,Query,AssAmt,ExcRate,TotExcAmt,TotCessAmt,TotSheCessAmt,Date1,Narr1,PartyName1,Billnumber1,EntryNo1,EntryDate1,AssAmt1,ExcRate1,TotExcAmt1,TotADCAmt1,TotCessAmt1,TotSheCessAmt1,AdcAmt from TempLedger Order By DocDate,TotExcAmt1 "
            Rit.CursorLocation = adUseClient
            Rit.Open sqlstring, cnt, adOpenDynamic, adLockReadOnly
            
            If Rit.EOF <> True Then
                Annexure Rit, range(temp)
            End If
             'Call RG23CII
            Rit.Close
            oSheet.Columns.Font.Size = 11
            oSheet.range("AA20:AA345").Select
            With Selection
                .NumberFormat = "##0.00"
            End With

            'oSheet.PageSetup.PaperSize = xlPaperA4
            oSheet.PageSetup.Orientation = xlLandscape
            oSheet.PageSetup.PaperSize = xlPaperLegal
            oSheet.PageSetup.Zoom = 53
            oSheet.Columns.Font.Name = Tahoma
            
            oSheet.range("A17:AD17").RowHeight = 60
            
            oSheet.range("A19:A1000").ColumnWidth = 4.86
            oSheet.range("B19:B1000").ColumnWidth = 10.86
            oSheet.range("C19:C1000").ColumnWidth = 8
            oSheet.range("D19:D1000").ColumnWidth = 8
            oSheet.range("E19:E1000").ColumnWidth = 9
            oSheet.range("F19:F1000").ColumnWidth = 8.86
            oSheet.range("G19:G1000").ColumnWidth = 22
            oSheet.range("G19:G1000").WrapText = Trues
            oSheet.range("H19:H1000").ColumnWidth = 7.71
            oSheet.range("I19:I1000").ColumnWidth = 12.29
            oSheet.range("I19:I1000").WrapText = True
            oSheet.range("J19:J1000").ColumnWidth = 13.71
            oSheet.range("J19:J1000").WrapText = True
            oSheet.range("K19:K1000").ColumnWidth = 13.29
            oSheet.range("K19:K1000").WrapText = True
            oSheet.range("L19:L1000").ColumnWidth = 8.29
            'oSheet.range("Z19:Z1000").ColumnWidth = 8.43
            'oSheet.range("AA19:AA1000").ColumnWidth = 10
            'oSheet.range("AB19:AA1000").ColumnWidth = 6.71
            'oSheet.range("AC19:AC1000").ColumnWidth = 6
            'oSheet.range("AD19:AD1000").ColumnWidth = 5
            
            oSheet.PageSetup.PrintTitleRows = "$1:$18"
            
        End If
        'oSheet.range("A18:A1000").Locked = True
        oBook.Protect
        oSheet.Protect
    
        oExcel.Visible = True
        Set oBook = Nothing
        Set oSheet = Nothing
        Set oExcel = Nothing
        'oExcel.Quit
        'lblwait.Caption = "Report Generated Succesfully"
        
        'MsgBox "Report Generated Succesfully"
        Unload Me
End Sub

Private Sub CmdSelectAll_Click()

    If LstGroup.ListCount <> Lcount1 Then
        Lcount1 = 0
        Do While LstGroup.ListCount <> Lcount1
            LstGroup.Selected(Lcount1) = True
            Lcount1 = Lcount1 + 1
        Loop
    ElseIf LstGroup.ListCount = Lcount1 Then
        Lcount1 = Lcount1 - 1
        Do While Lcount1 <> -1
            If Lcount1 <> -1 Then
                LstGroup.Selected(Lcount1) = False
                Lcount1 = Lcount1 - 1
            End If
        Loop
    End If
End Sub

Private Sub OBAnnexureIV_Click()
    CmbCode.Enabled = False
    CmbStore.Enabled = False
    OBTariff.Visible = False
    If OBTariff.Value = True Then LblSubPGroup.Visible = True
    LblSubPGroup.Visible = False
    OBName.Visible = False
    OBTariff.Visible = False
    OBGroup.Visible = False
    OBProduct.Visible = False
    CmdSelectAll.Value = False
End Sub

Private Sub OBAnnexureV_Click()
    'CmbCode.Enabled = False
    CmbStore.Enabled = False
    OBTariff.Visible = False
    'If OBTariff.Value = True Then LblSubPGroup.Visible = True
    LblSubPGroup.Visible = False
    OBCode.Visible = False
    OBGroup.Visible = False
    'DTPSDate.Visible = False
    'DTPEDate.Visible = False
    'lblFrom.Visible = False
    'lblTo.Visible = False
    OBName.Visible = True
End Sub

Private Sub OBAnnexureVIII_Click()
    CmbCode.Enabled = False
    CmbStore.Enabled = False
    OBTariff.Visible = False
    If OBTariff.Value = True Then LblSubPGroup.Visible = True
    LblSubPGroup.Visible = False
    OBName.Visible = False
    OBTariff.Visible = False
End Sub

Private Sub obcode_Click()
OBName.Value = False
OBGroup.Value = False
OBTariff.Value = False
'Call connection
If OBRG1.Value = True Then
    ChkBlank.Visible = False
    lblGroup.Visible = False
    lblTariff.Visible = False
    lblCode.Visible = True
    lblname.Visible = False
       Rst.Open ("select code+' '+name from itemmaster where grp in(select code From itemmaster where grp='000002')and flag<>'G' order by code "), cnt, adOpenDynamic, adLockOptimistic
       CmbCode.Clear
    While Rst.EOF <> True
        CmbCode.AddItem Rst.Fields(0)
        Rst.MoveNext
    Wend
    Rst.Close
ElseIf OBRG23A1.Value = True Then
    ChkBlank.Visible = False
    lblGroup.Visible = False
    lblTariff.Visible = False
    lblCode.Visible = True
    lblname.Visible = False
    Rst.Open ("SELECT code FROM ItemMaster WHERE Grp IN (SELECT Code FROM ItemMaster  WHERE  Grp = '000003' ) AND Flag <> 'G' and tariff <>' ' ORDER BY Code"), cnt, adOpenDynamic, adLockOptimistic
    CmbCode.Clear
    While Rst.EOF <> True
        CmbCode.AddItem Rst.Fields(0)
        Rst.MoveNext
    Wend
    Rst.Close
ElseIf OBGFormIV.Value = True Then
    ChkBlank.Visible = False
    lblGroup.Visible = False
    lblTariff.Visible = False
    lblCode.Visible = True
    lblname.Visible = False
    Rst.Open ("SELECT Code FROM ItemMaster WHERE Code in (select Code From Itemmaster Where GRp ='000001') And  Flag ='L' ORDER BY Code"), cnt, adOpenDynamic, adLockOptimistic
    CmbCode.Clear
    While Rst.EOF <> True
        CmbCode.AddItem Rst.Fields(0)
        Rst.MoveNext
    Wend
    Rst.Close
End If
End Sub
Private Sub OBGFormIV_Click()
    OBCode.Visible = True
    OBName.Visible = True
    OBGroup.Visible = True
    CmbStore.Enabled = False
End Sub

Private Sub obgroup_Click()
    OBName.Value = False
    OBCode.Value = False
    OBTariff.Value = False
    OBProduct.Value = False
    If OBRG23A1.Value = True Then
        'ChkBlank.Visible = True
        lblGroup.Visible = True
        lblTariff.Visible = False
        lblCode.Visible = False
        lblname.Visible = False
        LblProductName.Visible = True
        CmbCode.Visible = True
        LstGroup.Visible = True
        CmdSelectAll.Visible = True
        mRs.Open "Select name+'-'+Code From itemmaster where Code in ('100456','100177','100177','100567','100566') and flag <>'L' Union All  Select name+'-'+Code From itemmaster where grp in ('100257','100039','100567','100566','100258','100509','100523','100497','100496','100177','100456','100507','100508','100032') and flag <>'L'  Order By 1  ", cnt, adOpenStatic, adLockReadOnly
        CmbCode.Clear
        While mRs.EOF <> True
            CmbCode.AddItem mRs.Fields(0)
            mRs.MoveNext
        Wend
        mRs.Close
    ElseIf OBRG23C1.Value = True Then
        lblGroup.Visible = True
        lblTariff.Visible = False
        lblCode.Visible = False
        lblname.Visible = False
        LblProductName.Visible = True
        CmbCode.Visible = True
        LstGroup.Visible = True
        CmdSelectAll.Visible = True
        mRs.Open "Select name+'-'+Code From itemmaster where code in ('100438','100425','100461','100286','100561','100562','100568','100001','100016','100451','100278','100289','100438','100016','100001') and flag <>'L' order by name ", cnt, adOpenStatic, adLockReadOnly
        CmbCode.Clear
        While mRs.EOF <> True
            CmbCode.AddItem mRs.Fields(0)
            mRs.MoveNext
        Wend
        mRs.Close
'        mRs.Open " select name From itemmaster where flag='G' And code in ('100438','100425','100461','100286','100561','100562','100568','100001','100016','100451','100278') order by name ", cnt, adOpenStatic, adLockReadOnly
'        LstGroup.Clear
'        While mRs.EOF <> True
'            LstGroup.AddItem mRs.Fields(0)
'            mRs.MoveNext
'        Wend
'        mRs.Close
    ElseIf OBGFormIV.Value = True Then
        lblGroup.Visible = True
        lblTariff.Visible = False
        lblCode.Visible = False
        lblname.Visible = False
        mRs.Open "Select Name From itemmaster where flag = 'G' order by name ", cnt, adOpenStatic, adLockReadOnly
        CmbCode.Clear
        While mRs.EOF <> True
            CmbCode.AddItem mRs.Fields(0)
            mRs.MoveNext
        Wend
        mRs.Close
    ElseIf OBRG1.Value = True Then
        lblGroup.Visible = True
        lblTariff.Visible = False
        lblCode.Visible = False
        lblname.Visible = False
        mRs.Open "Select Name From itemmaster where flag = 'G' order by name ", cnt, adOpenStatic, adLockReadOnly
        CmbCode.Clear
        While mRs.EOF <> True
            CmbCode.AddItem mRs.Fields(0)
            mRs.MoveNext
        Wend
        mRs.Close
    End If
End Sub

Private Sub OBGroup1_Click()

End Sub

Private Sub obname_Click()
    OBCode.Value = False
    OBGroup.Value = False
    OBTariff.Value = False
    'Call connection
    ChkBlank.Visible = True
    If OBRG1.Value = True Then
        OBGroup.Enabled = False
    End If
    lblGroup.Visible = False
    lblTariff.Visible = False
    lblCode.Visible = False
    lblname.Visible = True
    If OBName.Value = True Then
        CmbCode.Enabled = True
    Else
        CmbCode.Enabled = False
    End If
        
If OBRG1.Value = True Then
        Rst.Open ("select name From itemmaster where flag='L' order by name"), cnt, adOpenDynamic, adLockOptimistic
            CmbCode.Clear
        While Rst.EOF <> True
            CmbCode.AddItem Rst.Fields(0)
            Rst.MoveNext
        Wend
        'CmbCode.Text = CmbCode.List(0)
        'Rst.Close
        'Rst.Open ("select dft from allocations where name='Quality' order by dft"), cnt, adOpenDynamic, adLockOptimistic
            
            'cmbquality.Clear
        'While Rst.EOF <> True
            'cmbquality.AddItem rst.Fields(0)
        '    Rst.MoveNext
        'Wend
        Rst.Close
        
        'Rst.Open ("select dft from allocations where name='Colours'order by dft"), cnt, adOpenDynamic, adLockOptimistic
            
            'cmbcolour.Clear
        'While Rst.EOF <> True
            'cmbcolour.AddItem rst.Fields(0)
         '   Rst.MoveNext
        'Wend
        'Rst.Close
             
             'Here we add the Recordset to the sheet from A1
            'rnStart.CopyFromRecordset rst
             
             'Cleaning up.
            'rst.Close
            
            Set Rst = Nothing
  ElseIf OBRG23A1.Value = True Then
  
    Rst.Open ("select name From itemmaster where grp='000001' and flag <>'l'order by name"), cnt, adOpenDynamic, adLockOptimistic
        CmbCode.Clear
        While Rst.EOF <> True
            CmbCode.AddItem Rst.Fields(0)
            Rst.MoveNext
        Wend
        Rst.Close
    CmbCode.Text = CmbCode.List(0)
  
  ElseIf OBRG23C1.Value = True Then
  Rst.Open ("select name From itemmaster where  flag <>'l'order by name"), cnt, adOpenDynamic, adLockOptimistic
        CmbCode.Clear
        While Rst.EOF <> True
            CmbCode.AddItem Rst.Fields(0)
            Rst.MoveNext
        Wend
        CmbCode.Text = CmbCode.List(0)
        Rst.Close
  ElseIf OBGFormIV.Value = True Then
        ChkBlank.Visible = False
        lblGroup.Visible = False
        lblTariff.Visible = False
        lblCode.Visible = False
        lblname.Visible = True
        Rst.Open ("SELECT Name FROM ItemMaster WHERE Flag = 'G' ORDER BY Name"), cnt, adOpenDynamic, adLockOptimistic
        CmbCode.Clear
        While Rst.EOF <> True
            CmbCode.AddItem Rst.Fields(0)
            Rst.MoveNext
        Wend
        Rst.Close
 ElseIf OBAnnexureV.Value = True Then
        ChkBlank.Visible = False
        lblGroup.Visible = False
        lblTariff.Visible = False
        lblCode.Visible = False
        lblname.Visible = True
        lblname.Caption = "Party Name :- "
        'Rst.Open ("SELECT Name FROM Master WHERE Flag = 'L' And Code in (Select Party From Stock Where Subtype = 'FS') ORDER BY Name"), cnt, adOpenDynamic, adLockOptimistic
        Rst.Open ("Select name+'-'+Code from master where flag='L' and BaseGr in ('D','U') order by name"), cnt, adOpenDynamic, adLockOptimistic
        
        CmbCode.Clear
        While Rst.EOF <> True
            CmbCode.AddItem Rst.Fields(0)
            Rst.MoveNext
        Wend
        Rst.Close
 End If
End Sub

Private Sub OBProduct_Click()
    
    OBGroup.Value = False
    OBTariff.Value = False
    lblname.Visible = True
    If OBRG23A1.Value = True Then
        'ChkBlank.Visible = True
        lblGroup.Visible = False
        lblTariff.Visible = False
        lblCode.Visible = False
        lblname.Visible = True
        mRs.Open " select name From itemmaster where flag ='L' and status='1' order by name ", cnt, adOpenStatic, adLockReadOnly
         CmbCode.Clear
         While mRs.EOF <> True
            CmbCode.AddItem mRs.Fields(0)
            mRs.MoveNext
         Wend
         mRs.Close
    ElseIf OBRG23C1.Value = True Then
        'ChkBlank.Visible = True
        lblGroup.Visible = False
        lblTariff.Visible = False
        lblCode.Visible = False
        lblname.Visible = True
        mRs.Open " select name From itemmaster where flag='L' and status='1' order by name ", cnt, adOpenStatic, adLockReadOnly
        CmbCode.Clear
        While mRs.EOF <> True
            CmbCode.AddItem mRs.Fields(0)
            mRs.MoveNext
        Wend
         mRs.Close
    End If
End Sub

Private Sub obtariff_Click()
    OBName.Value = False
    OBGroup.Value = False
    OBProduct.Value = False
    OBCode.Value = False
    If OBRG1.Value = True Then CmbStore.Enabled = False
    ChkBlank.Visible = False
    lblGroup.Visible = False
    lblTariff.Visible = True
    lblCode.Visible = False
    lblname.Visible = False
    LstGroup.Visible = False
    CmdSelectAll.Value = False
    CmbCode.Visible = True
    lblGroup.Visible = False
    If OBRG23A1.Value = True Then
        mRs.Open "Select distinct Isnull(tariff,'') from itemmaster where flag='L' and tariff<>''", cnt, adOpenStatic, adLockReadOnly
    ElseIf OBRG1.Value = True Then
        mRs.Open "Select distinct Isnull(tariff,'') from itemmaster where flag='L' and tariff<>''", cnt, adOpenStatic, adLockReadOnly
    Else
        mRs.Open "Select distinct Isnull(tariff,'') from itemmaster where flag='L' and tariff<>''", cnt, adOpenStatic, adLockReadOnly
    End If
    CmbCode.Clear
    While mRs.EOF <> True
        CmbCode.AddItem mRs.Fields(0)
        mRs.MoveNext
    Wend
    mRs.Close
    LblSubPGroup.Visible = False
    
End Sub
Private Sub Form_Load()
    Cnn.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", Cnn, adOpenStatic, adLockReadOnly, adCmdText
    If rsmain.EOF = False Then
        mServer = rsmain!ServerName
        mnTfatSet = rsmain!nTfatSet
        mNature = rsmain!Nature001
    End If
    rsmain.Close
    Cnn.Close
    
    Set cnt = Nothing
        
    cnt.Open ("Provider=SQLOLEDB.1;uid=SA;connectiontimedout=1200;Initial Catalog='" & mNature & "';Data Source='" & mServer & "'")
    cnt.CommandTimeout = 0
    Set mConn = Nothing
      mConn.Open ("Provider=SQLOLEDB.1;uid=Sa;Initial Catalog='" & mnTfatSet & "';Data Source='" & mServer & "'")
      mRs.Open " Select name from tfatcomp", mConn, adOpenStatic, adLockReadOnly
      CmbComp.Clear
      While mRs.EOF <> True
        CmbComp.AddItem mRs.Fields(0)
      mRs.MoveNext
      Wend
      CmbComp.Text = CmbComp.List(0)
      mRs.Close
      Dim mComp As String
      mComp = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatComp ")
      frmExcise.Caption = "Excise Register - " + mComp
        
      
      mRs.Open " Select Code +'-'+ Name from TFATBRANCH", mConn, adOpenStatic, adLockReadOnly
      CmbBranch.Clear
      While mRs.EOF <> True
        CmbBranch.AddItem mRs.Fields(0)
        mRs.MoveNext
      Wend
      CmbBranch.Text = CmbBranch.List(0)
      'CmbBranch.Text = "HO-Head Office"
      mRs.Close
      mRs.Open " Select code+'-'+Name from stores", cnt, adOpenStatic, adLockReadOnly
     CmbStore.Clear
      While mRs.EOF <> True
        CmbStore.AddItem mRs.Fields(0)
        mRs.MoveNext
      Wend
      CmbStore.Text = CmbStore.List(0)
      mRs.Close
      
      DTPSDate.Value = Now()
      DTPEDate.Value = Now()
      OBName.Value = False
End Sub
Sub Add_Results_Of_ADO_Recordset()
'This was set up using Microsoft  ActiveX Data Components version 2.8
Rst.Open ("select dft from allocations where name='Quality' order by dft"), cnt, adOpenDynamic, adLockOptimistic
    cmbquality.Clear
While Rst.EOF <> True
    cmbquality.AddItem Rst.Fields(0)
    Rst.MoveNext
Wend

Rst.Close
Rst.Open ("select dft from allocations where name='Colours' order by dft"), cnt, adOpenDynamic, adLockOptimistic
cmbcolour.Clear

While Rst.EOF <> True
    cmbcolour.AddItem Rst.Fields(0)
    Rst.MoveNext
Wend
Rst.Close
    Set Rst = Nothing
End Sub
Private Sub obRG1_Click()
    CmbStore.Enabled = False
    ChkBlank.Visible = False
    OBTariff.Visible = True
    LblRG23CII.Visible = False
    lblRG23AI.Visible = False
    lblRG23AII.Visible = False
    LBLRT12ER1.Visible = False
    LblRT12SUP.Visible = False
    LblRG1.Visible = True
    LblSubPGroup.Visible = False
    OBTariff.Visible = True
    OBTariff.Value = True
    OBGroup.Visible = False
    OBProduct.Visible = False
    CmdSelectAll.Value = False
    End Sub
Private Sub obrg23a1_Click()
    Call obenable
    CmbStore.Enabled = False
    CmbCode.Enabled = True
    OBGroup.Enabled = True
    lblGroup.Visible = False
    OBGroup.Visible = True
    OBProduct.Visible = False
    OBProduct.Visible = False
    lblRG23AII.Visible = False
    lblRG23AI.Visible = True
    LblRG23CI.Visible = False
    LblRG23CII.Visible = False
    Lblpla.Visible = False
    LBLRT12ER1.Visible = False
    LblRT12SUP.Visible = False
    LblRG1.Visible = False
    OBTariff.Value = False
    OBTariff.Visible = True
    If OBTariff.Value = True Then LblSubPGroup.Visible = True
    LblSubPGroup.Visible = False
    
    OBTariff.Value = False
    OBGroup.Value = False
    OBProduct.Value = False
    If LstGroup.Visible = True Then LstGroup.Clear
End Sub
Private Sub obrg23a2_Click()
    Call obenable
    CmbStore.Enabled = False
    CmbCode.Enabled = False
    OBGroup.Enabled = True
    lblGroup.Visible = False
    lblRG23AII.Visible = False
    lblRG23AI.Visible = True
    LblRG23CI.Visible = False
    LblRG23CII.Visible = False
    Lblpla.Visible = False
    LBLRT12ER1.Visible = False
    LblRT12SUP.Visible = False
    LblRG1.Visible = False
    OBTariff.Value = False
    OBTariff.Visible = False
    If OBTariff.Value = True Then LblSubPGroup.Visible = True
    LblSubPGroup.Visible = False
    OBGroup.Visible = False
    OBProduct.Visible = False
    CmdSelectAll.Value = False
End Sub
Private Sub obrg23c1_Click()
    Call obenable
    CmbStore.Enabled = False
    CmbCode.Enabled = True
    OBGroup.Enabled = True
    lblGroup.Visible = False
    OBGroup.Visible = True
    OBProduct.Visible = False
    OBProduct.Visible = False
    lblRG23AII.Visible = False
    lblRG23AI.Visible = True
    LblRG23CI.Visible = False
    LblRG23CII.Visible = False
    Lblpla.Visible = False
    LBLRT12ER1.Visible = False
    LblRT12SUP.Visible = False
    LblRG1.Visible = False
    OBTariff.Value = False
    'OBTariff.Visible = True
    If OBTariff.Value = True Then LblSubPGroup.Visible = True
    LblSubPGroup.Visible = False
    
    OBTariff.Value = False
    OBGroup.Value = False
    OBProduct.Value = False
    If LstGroup.Visible = True Then LstGroup.Clear
End Sub

Private Sub obrt12er1_Click()
    lblRG23AII.Visible = False
    lblRG23AI.Visible = False
    LblRG23CI.Visible = False
    LblRG23CII.Visible = False
    Lblpla.Visible = False
    LBLRT12ER1.Visible = True
    LblRT12SUP.Visible = False
    LblRG1.Visible = False
    'RT12.Activate
End Sub
Private Sub obrt12sup_Click()
    lblRG23AII.Visible = False
    lblRG23AI.Visible = False
    LblRG23CI.Visible = False
    LblRG23CII.Visible = False
    Lblpla.Visible = False
    LBLRT12ER1.Visible = False
    LblRT12SUP.Visible = True
    LblRG1.Visible = False
    'RT12S.Activate
End Sub
Private Sub obpla_Click()
    OBName.Enabled = False
    OBCode.Enabled = False
    OBGroup.Enabled = False
    OBTariff.Enabled = False
    OBName.Value = False
    CmbCode.Enabled = False
    CmbStore.Enabled = False
    lblRG23AII.Visible = False
    lblRG23AI.Visible = False
    LblRG23CI.Visible = False
    LblRG23CII.Visible = False
    Lblpla.Visible = True
    LBLRT12ER1.Visible = False
    LblRT12SUP.Visible = False
    LblRG1.Visible = False
    'PLA.Activate
    
    If OBTariff.Value = True Then LblSubPGroup.Visible = True
    LblSubPGroup.Visible = False
End Sub
Private Sub obrg23c2_Click()
        CmbStore.Enabled = False
        CmbCode.Enabled = False
        OBGroup.Enabled = False
        OBCode.Enabled = False
        OBName.Enabled = False
        OBTariff.Enabled = False
        Call obenable
        lblRG23AII.Visible = False
        lblRG23AI.Visible = False
        LblRG23CI.Visible = False
        LblRG23CII.Visible = True
        Lblpla.Visible = False
        LBLRT12ER1.Visible = False
        LblRT12SUP.Visible = False
        LblRG1.Visible = False
        OBGroup.Visible = False
        OBProduct.Visible = False
        OBTariff.Visible = False
        CmdSelectAll.Value = False
        'RG23CII.Activate
End Sub
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    If SaveAsUI = False Then
        Cancel = True
        MsgBox "You cannot save this workbook.  Use Save As"
    End If
End Sub
Sub obenable()
    OBCode.Enabled = True
    OBName.Enabled = True
    OBGroup.Enabled = True
    OBTariff.Enabled = True
End Sub

Sub placalc()
        oSheet.range("A1:R1").Select
        Selection.Merge
        oSheet.Rows.Cells(1, 1).Formula = "PERSONAL LEDGER ACCOUNT"
        oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
        oSheet.range("A2:R2").Select
        Selection.Merge
        Dim mFdate As String, mTDate As String
        
        mFdate = Format(frmExcise.DTPSDate.Value, "dd-MMM-yyyy")
        mTDate = Format(frmExcise.DTPEDate.Value, "dd-MMM-yyyy")
        oSheet.Rows.Cells(2, 1).Formula = "For the Period From Date : '" + mFdate + "' To Date : '" + mTDate + "' "
        'oSheet.Range("A5:A9").Select
        'Selection.Merge
        'Party Address
        Dim mParty As String, mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCIty As String, mEccno As String, mRange As String, mDiv As String
        
        mParty = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatBranch Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mAdrl1 = FindValuenTfatSet("Select Addrl1 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl2 = FindValuenTfatSet("Select Addrl2 From " + mnTfatSet + ".Dbo.Tfatbranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mAdrl3 = FindValuenTfatSet("Select Addrl3 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mCIty = FindValuenTfatSet("Select aCity +'-'+ aPin From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mEccno = FindValuenTfatSet("Select ECCno From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mRange = FindValuenTfatSet("Select Range   From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        mDiv = FindValuenTfatSet("Select  Div  From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "'")
        
        oSheet.Rows.Cells(3, 1).Formula = mParty
        'oSheet.Rows.Cells(3, 1).Formula = "Knack Packaging"
        oSheet.Rows.Cells(4, 1).Formula = mAdrl1
        oSheet.Rows.Cells(5, 1).Formula = mAdrl2
        oSheet.Rows.Cells(6, 1).Formula = mAdrl3
        oSheet.Rows.Cells(7, 1).Formula = mCIty
        oSheet.Rows.Cells(8, 1).Formula = "ECC No. : " + mEccno
        oSheet.Rows.Cells(9, 1).Formula = "Range : " + mRange + "   " + "Div : " + mDiv
        oSheet.range("A2:D2").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 1).Formula = "Sr.No"
        oSheet.Rows.Cells(12, 2).Formula = "Date"
        oSheet.range("C11:E11").Select
        Selection.Merge
        oSheet.Rows.Cells(11, 3).Formula = "Particulars Of Credit / Debit Document"
        oSheet.Rows.Cells(12, 3).Formula = "Description Of Documents With Name Of Treasury Where Necessary"
        oSheet.Rows.Cells(12, 4).Formula = "Entry No."
        oSheet.Rows.Cells(12, 5).Formula = "Entry Date"
        oSheet.Rows.Cells(12, 6).Formula = "Central Excise Tariff Sub-Heading"
        oSheet.Rows.Cells(12, 7).Formula = "ECC Code Of The Buyer"
        oSheet.range("H11:J11").Select
        Selection.Merge
        oSheet.Rows.Cells(11, 8).Formula = "Basic Excise Duty"
        oSheet.Rows.Cells(12, 8).Formula = "Credit Rs."
        oSheet.Rows.Cells(12, 9).Formula = "Debit Rs."
        oSheet.Rows.Cells(12, 10).Formula = "Balance Rs."
        
        oSheet.range("K11:M11").Select
        Selection.Merge
        oSheet.Rows.Cells(11, 11).Formula = "Ed. Cess"
        oSheet.Rows.Cells(12, 11).Formula = "Credit Rs."
        oSheet.Rows.Cells(12, 12).Formula = "Debit Rs."
        oSheet.Rows.Cells(12, 13).Formula = "Balance Rs."
        
        oSheet.range("N11:P11").Select
        Selection.Merge
        oSheet.Rows.Cells(11, 14).Formula = "S.H.Edu Cess"
        oSheet.Rows.Cells(12, 14).Formula = "Credit Rs."
        oSheet.Rows.Cells(12, 15).Formula = "Debit Rs."
        oSheet.Rows.Cells(12, 16).Formula = "Balance Rs."
        oSheet.Rows.Cells(12, 17).Formula = "Signature Of The Assessee Or His Agent"

        oSheet.Rows.Cells(13, 2).Formula = "1"
        oSheet.Rows.Cells(13, 3).Formula = "2"
        oSheet.Rows.Cells(13, 4).Formula = "3(i)"
        oSheet.Rows.Cells(13, 5).Formula = "3(ii)"
        oSheet.Rows.Cells(13, 6).Formula = "4"
        oSheet.Rows.Cells(13, 7).Formula = "5"
        oSheet.Rows.Cells(13, 8).Formula = "6(i)"
        oSheet.Rows.Cells(13, 9).Formula = "6(ii)"
        oSheet.Rows.Cells(13, 10).Formula = "6(iii)"
        oSheet.Rows.Cells(13, 11).Formula = "7(i)"
        oSheet.Rows.Cells(13, 12).Formula = "7(ii)"
        oSheet.Rows.Cells(13, 13).Formula = "7(iii)"
        oSheet.Rows.Cells(13, 14).Formula = "8(i)"
        oSheet.Rows.Cells(13, 15).Formula = "8(ii)"
        oSheet.Rows.Cells(13, 16).Formula = "8(iii"
        oSheet.Rows.Cells(13, 17).Formula = "9"
        oSheet.range("A1:Q11").Font.Bold = True
        oSheet.range("A12:Q12").Font.Bold = True
        oSheet.range("A11:Q17").WrapText = True
        oSheet.range("A1:Q1").HorizontalAlignment = xlCenter
        oSheet.range("A1:Q1").VerticalAlignment = xlCenter
        oSheet.range("A11:Q11").HorizontalAlignment = xlCenter
        oSheet.range("A11:Q11").VerticalAlignment = xlCenter
        oSheet.range("A11:Q13").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A11:Q13").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A11:Q13").Borders(xlRight).LineStyle = xlContinuous
        oSheet.range("A11:Q13").Borders(xlTop).LineStyle = xlContinuous
        oSheet.range("C12").ColumnWidth = 18
    R = 15
   ' oSheet.Rows.Cells(mline, 1).Select
   ' If oSheet.Rows.Cells(mline, 1) = oSheet.Rows.Cells(1, 1) Then
   ''' Copy Header '''
        'para.Activate
        'para.Range("A62:W64").Copy
        'PLA.Activate
        'oSheet.Cells(mline + 5, 1).Select
        'oSheet.Paste Destination:=ActiveCell.Cells
    'End If
    If Rst.EOF <> True Then
        mTypeSrl = Rst.Fields(3).Value
    End If
    Do While Rst.EOF <> True
        
        'mRs.Open "Select isnull((select opening from lastyearbal where code='075101975' and branch=ledger.branch),0)+Isnull(Sum(Debit-Credit),0) From Ledger Where Code = '075101975' And Docdate <='" + mDate + "' And Branch ='" + gBranch + "' group by ledger.branch", cnt, adOpenDynamic, adLockReadOnly
        'mRs.Close
        Dim mDate As String
        mDate = Format(Rst.Fields(1).Value, "DD-MMM-YYYY")
        If Rst.Fields(3).Value = mTypeSrl Then
            If Rst.Fields(5).Value = "075101975" Then ''' CENTRAL EXCISE PLA A/C
                oSheet.Rows.Cells(R, 1) = R - 14
                oSheet.Rows.Cells(R, 2) = Rst.Fields(1).Value
                'oSheet.Rows.Cells(R, 3) = Rst.Fields(2).Value
                oSheet.Rows.Cells(R, 4) = UCase(Rst.Fields(2).Value)
                oSheet.Rows.Cells(R, 5) = Rst.Fields(4).Value
                oSheet.Rows.Cells(R, 8) = Val(Rst.Fields(7).Value)
                oSheet.Rows.Cells(R, 16) = Val(oSheet.Rows.Cells(R, 14).Value) - Val(oSheet.Rows.Cells(R, 15).Value)
                oSheet.Rows.Cells(R, 13) = Val(oSheet.Rows.Cells(R, 11).Value) - Val(oSheet.Rows.Cells(R, 12).Value)
                oSheet.Rows.Cells(R, 10) = Val(oSheet.Rows.Cells(R, 8).Value) - Val(oSheet.Rows.Cells(R, 9).Value)
            ElseIf Rst.Fields(5).Value = "075101679" Then 'EXCISE DUTY PAYABLE
                oSheet.Rows.Cells(R + 1, 1) = R - 13
                oSheet.Rows.Cells(R + 1, 2) = Rst.Fields(1).Value
                'oSheet.Rows.Cells(R + 1, 3) = Rst.Fields(2).Value
                oSheet.Rows.Cells(R + 1, 4) = UCase(Rst.Fields(2).Value)
                oSheet.Rows.Cells(R + 1, 5) = Rst.Fields(4).Value
                oSheet.Rows.Cells(R + 1, 9) = Val(Rst.Fields(6).Value)
                'oSheet.Rows.Cells(R + 1, 16) = Val(oSheet.Rows.Cells(R - 1, 14).Value) - Val(oSheet.Rows.Cells(R, 15).Value)
                'oSheet.Rows.Cells(R + 1, 13) = Val(oSheet.Rows.Cells(R - 1, 11).Value) - Val(oSheet.Rows.Cells(R, 12).Value)
                oSheet.Rows.Cells(R + 1, 10) = Val(oSheet.Rows.Cells(R - 1, 8).Value) - Val(oSheet.Rows.Cells(R, 9).Value)
            ElseIf Rst.Fields(5).Value = "075102306" Then ''' PLA Cess A/C.'''
                oSheet.Rows.Cells(R, 2) = Rst.Fields(1).Value
                oSheet.Rows.Cells(R, 5) = Rst.Fields(4).Value
                oSheet.Rows.Cells(R, 11) = Val(Rst.Fields(7).Value)
                'oSheet.Rows.Cells(R, 16) = Val(oSheet.Rows.Cells(R, 14).Value) - Val(oSheet.Rows.Cells(R, 15).Value)
                oSheet.Rows.Cells(R, 13) = Val(oSheet.Rows.Cells(R, 11).Value) - Val(oSheet.Rows.Cells(R, 12).Value)
                'oSheet.Rows.Cells(R, 10) = Val(oSheet.Rows.Cells(R, 8).Value) - Val(oSheet.Rows.Cells(R, 9).Value)
            ElseIf Rst.Fields(5).Value = "075101680" Then 'EXCISE DUTY (ED. CESS) PAYABLE
                oSheet.Rows.Cells(R + 1, 2) = Rst.Fields(1).Value
                oSheet.Rows.Cells(R + 1, 5) = Rst.Fields(4).Value
                oSheet.Rows.Cells(R + 1, 12) = Val(Rst.Fields(6).Value)
                oSheet.Rows.Cells(R + 1, 16) = Val(oSheet.Rows.Cells(R - 1, 14).Value) - Val(oSheet.Rows.Cells(R, 15).Value)
                'oSheet.Rows.Cells(R + 1, 13) = Val(oSheet.Rows.Cells(R - 1, 11).Value) - Val(oSheet.Rows.Cells(R, 12).Value)
                'oSheet.Rows.Cells(R + 1, 10) = Val(oSheet.Rows.Cells(R - 1, 8).Value) - Val(oSheet.Rows.Cells(R, 9).Value)
            ElseIf Rst.Fields(5).Value = "075102307" Then '''
                oSheet.Rows.Cells(R, 2) = Rst.Fields(1).Value
                oSheet.Rows.Cells(R, 5) = Rst.Fields(4).Value
                oSheet.Rows.Cells(R, 14) = Val(Rst.Fields(7).Value)
                oSheet.Rows.Cells(R, 16) = Val(oSheet.Rows.Cells(R, 14).Value) - Val(oSheet.Rows.Cells(R, 15).Value)
                oSheet.Rows.Cells(R, 13) = Val(oSheet.Rows.Cells(R, 11).Value) - Val(oSheet.Rows.Cells(R, 12).Value)
                oSheet.Rows.Cells(R, 10) = Val(oSheet.Rows.Cells(R, 8).Value) - Val(oSheet.Rows.Cells(R, 9).Value)
            ElseIf Rst.Fields(5).Value = "075101681" Then  'EXCISE DUTY  (HI. ED. CESS) PAYABLE
                oSheet.Rows.Cells(R + 1, 2) = Rst.Fields(1).Value
                oSheet.Rows.Cells(R + 1, 5) = Rst.Fields(4).Value
                oSheet.Rows.Cells(R + 1, 15) = Val(Rst.Fields(6).Value)
                oSheet.Rows.Cells(R + 1, 16) = Val(oSheet.Rows.Cells(R - 1, 14).Value) - Val(oSheet.Rows.Cells(R, 15).Value)
                oSheet.Rows.Cells(R + 1, 13) = Val(oSheet.Rows.Cells(R - 1, 11).Value) - Val(oSheet.Rows.Cells(R, 12).Value)
                oSheet.Rows.Cells(R + 1, 10) = Val(oSheet.Rows.Cells(R - 1, 8).Value) - Val(oSheet.Rows.Cells(R, 9).Value)
            End If
            oSheet.Cells(R, 1).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 2).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 3).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 4).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 5).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 6).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 7).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 8).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 9).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 10).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 11).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 12).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 13).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 14).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 15).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 16).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 17).Borders.LineStyle = xlContinuous
            
            oSheet.Cells(R + 1, 1).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 2).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 3).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 4).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 5).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 6).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 7).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 8).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 9).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 10).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 11).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 12).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 13).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 14).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 15).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 16).Borders.LineStyle = xlContinuous
            oSheet.Cells(R + 1, 17).Borders.LineStyle = xlContinuous
        Rst.MoveNext
        End If
        If Rst.EOF <> True Then
            If mTypeSrl <> Rst.Fields(3).Value Then
                R = R + 2
                mTypeSrl = Rst.Fields(3).Value
            End If
        End If
   Loop
End Sub
Private Sub XPButton1_Click()

   'Start a new workbook in Excel
   Set oExcel = CreateObject("Excel.Application")
   Set oBook = oExcel.Workbooks.Add


   'Add data to cells of the first worksheet in the new workbook
   Set oSheet = oBook.Worksheets(1)
   oSheet.range("A1").Value = "Last Name"
   oSheet.range("B1").Value = "First Name"
   oSheet.range("A1:B1").Font.Bold = True
   oSheet.range("A2").Value = "Doe"
   oSheet.range("B2").Value = "John"

   'Save the Workbook and Quit Excel
   oBook.SaveAs "C:\Book1.xls"
   oExcel.Quit
End Sub
Sub Allo()
Dim a(0 To 50)  As String
For i = 0 To mACount - 1
    a(i) = "x" + mAllocations(i)
Next i

'For i = 0 To mACount - 1
'    If i = 0 Then
'    For y = y To LstAllocation(i).SelCount - 1
'      If xTemp0 = Empty Then
'        xTemp0 = "'" + LstAllocation(i).List(y) + "'"
'      Else
'        xTemp0 = "'" + LstAllocation(i).List(y) + "'" + "," + xTemp0
'      End If
'    Next y
'Next i
For i = 0 To mACount - 1
    If i = 0 Then
        icount = 0
        Do While LstAllocation(i).ListCount <> icount
            X = 1
            For icount = 0 To LstAllocation(i).ListCount - 1
                If LstAllocation(i).Selected(icount) = True Then
                                      
                        If xTemp0 = Empty Then
                            xTemp0 = "'" + LstAllocation(i).List(icount) + "'"
                        Else
                            xTemp0 = "'" + LstAllocation(i).List(icount) + "'" + "," + xTemp0
                        End If
                    
                End If
                
            Next
        Loop
    ElseIf i = 1 Then
        icount = 0
        Do While LstAllocation(i).ListCount <> icount
            X = 1
            For icount = 0 To LstAllocation(i).ListCount - 1
                If LstAllocation(i).Selected(icount) = True Then
                                      
                        If xTemp1 = Empty Then
                            xTemp1 = "'" + LstAllocation(i).List(icount) + "'"
                        Else
                            xTemp1 = "'" + LstAllocation(i).List(icount) + "'" + "," + xTemp1
                        End If
                    
                End If
                
            Next
        Loop
    ElseIf i = 2 Then
        icount = 0
        Do While LstAllocation(i).ListCount <> icount
            X = 1
            For icount = 0 To LstAllocation(i).ListCount - 1
                If LstAllocation(i).Selected(icount) = True Then
                                      
                        If xTemp2 = Empty Then
                            xTemp2 = "'" + LstAllocation(i).List(icount) + "'"
                        Else
                            xTemp2 = "'" + LstAllocation(i).List(icount) + "'" + "," + xTemp2
                        End If
                    
                End If
                
            Next
        Loop
    ElseIf i = 3 Then
        icount = 0
        Do While LstAllocation(i).ListCount <> icount
            X = 1
            For icount = 0 To LstAllocation(i).ListCount - 1
                If LstAllocation(i).Selected(icount) = True Then
                                      
                        If xTemp3 = Empty Then
                            xTemp3 = "'" + LstAllocation(i).List(icount) + "'"
                        Else
                            xTemp3 = "'" + LstAllocation(i).List(icount) + "'" + "," + xTemp3
                        End If
                    
                End If
                
            Next
        Loop
    ElseIf i = 4 Then
        icount = 0
        Do While LstAllocation(i).ListCount <> icount
            X = 1
            For icount = 0 To LstAllocation(i).ListCount - 1
                If LstAllocation(i).Selected(icount) = True Then
                                      
                        If xtemp4 = Empty Then
                            xtemp4 = "'" + LstAllocation(i).List(icount) + "'"
                        Else
                            xtemp4 = "'" + LstAllocation(i).List(icount) + "'" + "," + xtemp4
                        End If
                    
                End If
                
            Next
        Loop
        
    ElseIf i = 5 Then
        icount = 0
        Do While LstAllocation(i).ListCount <> icount
            X = 1
            For icount = 0 To LstAllocation(i).ListCount - 1
                If LstAllocation(i).Selected(icount) = True Then
                                      
                        If xTemp5 = Empty Then
                            xTemp5 = "'" + LstAllocation(i).List(icount) + "'"
                        Else
                            xTemp5 = "'" + LstAllocation(i).List(icount) + "'" + "," + xTemp5
                        End If
                    
                End If
                
            Next
        Loop
    ElseIf i = 6 Then
        icount = 0
        Do While LstAllocation(i).ListCount <> icount
            X = 1
            For icount = 0 To LstAllocation(i).ListCount - 1
                If LstAllocation(i).Selected(icount) = True Then
                                      
                        If xTemp6 = Empty Then
                            xTemp6 = "'" + LstAllocation(i).List(icount) + "'"
                        Else
                            xTemp6 = "'" + LstAllocation(i).List(icount) + "'" + "," + xTemp6
                        End If
                    
                End If
                
            Next
        Loop
    ElseIf i = 7 Then
        icount = 0
        Do While LstAllocation(i).ListCount <> icount
            X = 1
            For icount = 0 To LstAllocation(i).ListCount - 1
                If LstAllocation(i).Selected(icount) = True Then
                                      
                        If xTemp7 = Empty Then
                            xTemp7 = "'" + LstAllocation(i).List(icount) + "'"
                        Else
                            xTemp7 = "'" + LstAllocation(i).List(icount) + "'" + "," + xTemp7
                        End If
                End If
            Next
        Loop
    ElseIf i = 8 Then
        icount = 0
        Do While LstAllocation(i).ListCount <> icount
            X = 1
            For icount = 0 To LstAllocation(i).ListCount - 1
                If LstAllocation(i).Selected(icount) = True Then
                                      
                        If xTemp8 = Empty Then
                            xTemp8 = "'" + LstAllocation(i).List(icount) + "'"
                        Else
                            xTemp8 = "'" + LstAllocation(i).List(icount) + "'" + "," + xTemp8
                        End If
                    
                End If
                
            Next
        Loop
    ElseIf i = 9 Then
        icount = 0
        Do While LstAllocation(i).ListCount <> icount
            X = 1
            For icount = 0 To LstAllocation(i).ListCount - 1
                If LstAllocation(i).Selected(icount) = True Then
                                      
                        If xTemp9 = Empty Then
                            xTemp9 = "'" + LstAllocation(i).List(icount) + "'"
                        Else
                            xTemp9 = "'" + LstAllocation(i).List(icount) + "'" + "," + xTemp9
                        End If
                    
                End If
                
            Next
        Loop
    End If
Next i
On Error Resume Next
If a(0) = "" Or LstAllocation(0).SelCount = 0 Then t0 = "" Else t0 = " and " & a(0) & " in (" & xTemp0 & ")"
If a(1) = "" Or LstAllocation(1).SelCount = 0 Then t1 = "" Else t1 = " and " & a(1) & " in (" & xTemp1 & ")"
If a(2) = "" Or LstAllocation(2).SelCount = 0 Then t2 = "" Else t2 = " and " & a(2) & " in (" & xTemp2 & ")"
If a(3) = "" Or LstAllocation(3).SelCount = 0 Then t3 = "" Else t3 = " and " & a(3) & " in (" & xTemp3 & ")"
If a(4) = "" Or LstAllocation(4).SelCount = 0 Then t4 = "" Else t4 = " and " & a(4) & " in (" & xtemp4 & ")"
If a(5) = "" Or LstAllocation(5).SelCount = 0 Then t5 = "" Else t5 = " and " & a(5) & " in (" & xTemp5 & ")"
If a(6) = "" Or LstAllocation(6).SelCount = 0 Then t6 = "" Else t6 = " and " & a(6) & " in (" & xTemp6 & ")"
If a(7) = "" Or LstAllocation(7).SelCount = 0 Then t7 = "" Else t7 = " and " & a(7) & " in (" & xTemp7 & ")"
If a(8) = "" Or LstAllocation(8).SelCount = 0 Then t8 = "" Else t8 = " and " & a(8) & " in (" & xTemp8 & ")"
If a(9) = "" Or LstAllocation(9).SelCount = 0 Then t9 = "" Else t9 = " and " & a(9) & " in (" & xTemp9 & ")"
Allo2 = xTemp2
Allo3 = xTemp3
For X = 0 To 9
    If LstAllocation(X).SelCount = 0 Then
    
    Else
        xGroupQuery = xGroupQuery + "," + a(X)
    End If
Next
xTempQuery = " " & t0 & "" & t1 & "" & t2 & "" & t3 & "" & t4 & "" & t5 & "" & t6 & "" & t7 & "" & t8 & "" & t9 & "  "
End Sub
Public Sub RG23AII()
    R = 19
    Call RG32AIIHeader
    oSheet.Rows.Cells(mline, 1).Select
   If oSheet.Rows.Cells(mline, 1) = oSheet.Rows.Cells(1, 1) Then
        oSheet.Cells(mline + 5, 1).Select
   End If
   
   Do While Rst.EOF <> True
        'mTypeSrl = Rst.Fields(5).Value
        
        oSheet.Rows.Cells(R, 1) = R - 18 'Rst.Fields(0).Value
        oSheet.Rows.Cells(R, 2) = Rst.Fields(1).Value
        ''' Opening Printing '''
        If oSheet.Rows.Cells(R - 1, 2).Value = Rst.Fields(1).Value Then
            oSheet.Rows.Cells(R, 3).Value = Format(oSheet.Rows.Cells(R - 1, 26).Value, "Currency")
            oSheet.Rows.Cells(R, 4).Value = Format(oSheet.Rows.Cells(R - 1, 27).Value, "Currency")
            oSheet.Rows.Cells(R, 5).Value = Format(oSheet.Rows.Cells(R - 1, 28).Value, "Currency")
            oSheet.Rows.Cells(R, 6).Value = Format(oSheet.Rows.Cells(R - 1, 29).Value, "Currency")
        ElseIf ChkTfat.Value <> True Then
            mRs.Open " Select sum(debit-credit)+(Select Opening From Lastyearbal where Code='000009998') as Opening from ledger where branch='" + gBranch + "' and code='000009998' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            'oSheet.Rows.Cells(R, 3).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Number")
            oSheet.Rows.Cells(R, 3).Formula = mRs!Opening
            mRs.Close
            mRs.Open " select sum(debit-credit)+(Select Opening From Lastyearbal where Code='000009988') as Opening from ledger where branch='" + gBranch + "' and code='000009988' And Type<>'PCM' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            'oSheet.Rows.Cells(R, 4).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Number")
            oSheet.Rows.Cells(R, 4).Formula = mRs!Opening
            mRs.Close
            mRs.Open " select sum(debit-credit)+(Select Opening From Lastyearbal where Code='000100013') as Opening from ledger where branch='" + gBranch + "' and  code='000100013' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            'oSheet.Rows.Cells(R, 5).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Number")
            oSheet.Rows.Cells(R, 5).Formula = mRs!Opening
            mRs.Close
            mRs.Open " select sum(debit-credit)+(Select Opening From Lastyearbal where Code='000100012') as Opening from ledger where branch='" + gBranch + "' and  code='000100012' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            'oSheet.Rows.Cells(R, 6).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Number")
            oSheet.Rows.Cells(R, 6).Formula = mRs!Opening
            mRs.Close
       Else
            mRs.Open "Select sum(debit-credit) as Opening from ledger where  branch='" + gBranch + "' and code='000009998' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            oSheet.Rows.Cells(R, 3).Formula = mRs!Opening
            'oSheet.Rows.Cells(R, 3).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Number")
            mRs.Close
            mRs.Open " select sum(debit-credit) as Opening from ledger where branch='" + gBranch + "' and  code='000009988' And Type<>'PCM' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            'oSheet.Rows.Cells(R, 4).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Number")
            oSheet.Rows.Cells(R, 4).Formula = mRs!Opening
            mRs.Close
            mRs.Open " select sum(debit-credit) as Opening from ledger where branch='" + gBranch + "' and  code='000100013' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            'oSheet.Rows.Cells(R, 5).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Number")
            oSheet.Rows.Cells(R, 5).Formula = mRs!Opening
            mRs.Close
            mRs.Open " select sum(debit-credit) as Opening from ledger where branch='" + gBranch + "' and  code='000100012' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            'oSheet.Rows.Cells(R, 6).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Number")
            oSheet.Rows.Cells(R, 6).Formula = mRs!Opening
            mRs.Close
       End If
       oSheet.Rows.Cells(R, 7).Formula = Rst.Fields(3)
       oSheet.Rows.Cells(R, 9).Formula = Rst.Fields(4)
       oSheet.Rows.Cells(R, 13).Formula = Rst.Fields(11)
       oSheet.Rows.Cells(R, 14).Formula = Rst.Fields(12)
       
       If (Rst.Fields(7).Value = "000009998" Or Rst.Fields(7).Value = "000100012" Or Rst.Fields(7).Value = "000100013" Or Rst.Fields(7).Value = "000009988") And Rst.Fields(8).Value <> 0 Then
            'oSheet.Rows.Cells(R, 15) = Rst.Fields(6).Value
            If ChkTfat.Value = True Then
                mRs.Open " Select eccno,div+' '+Range as DivRange from excisedetails where code =(select code from purchase where Branch+type+prefix+srl = '" & Rst!Query & "')", cnt, adOpenStatic, adLockReadOnly
            Else
                mRs.Open " Select eccno,div+' '+Range as DivRange from excisedetails where code =(select code from purchase where yearcode+type+prefix+srl = '" & Rst!Query & "')", cnt, adOpenStatic, adLockReadOnly
            End If
            If mRs.RecordCount <> 0 Then
                oSheet.Rows.Cells(R, 10) = mRs!ECCNo
                oSheet.Rows.Cells(R, 11) = mRs!DivRange
            End If
            mRs.Close
        ElseIf (Rst.Fields(7).Value = "000009998" Or Rst.Fields(7).Value = "000100012" Or Rst.Fields(7).Value = "000100013" Or Rst.Fields(7).Value = "000009988") And Rst.Fields(9).Value <> 0 Then
            oSheet.Rows.Cells(R, 19) = Rst.Fields(5).Value
        End If
        
        'oSheet.Rows.Cells(R, 5) = rst.Fields(4).Value
        If Rst.Fields(5).Value = mTypeSrl Then
            If Rst.Fields(7).Value = "000009998" And Rst.Fields(8).Value <> 0 Then   ''' Excise Modvar Account A/c. '''
                oSheet.Rows.Cells(R, 15) = Rst.Fields(8).Value
                
            ElseIf Rst.Fields(7).Value = "000009988" And Rst.Fields(8).Value <> 0 Then ''' Excise Modvat Cess A/C.'''
                oSheet.Rows.Cells(R, 16) = Rst.Fields(8).Value
                
                'oSheet.Rows.Cells(R, 8) = rst.Fields(7).Value
            
            ElseIf Rst.Fields(7).Value = "000100013" And Rst.Fields(8).Value <> 0 Then ''' Excise Modvat Cess A/C.'''
                oSheet.Rows.Cells(R, 17) = Rst.Fields(8).Value

                
                'oSheet.Rows.Cells(R, 14) = rst.Fields(7).Value
            ElseIf Rst.Fields(7).Value = "000100012" And Rst.Fields(8).Value <> 0 Then '''  Excise Modvat Shecess A/c.'''
                oSheet.Rows.Cells(R, 18) = Rst.Fields(8).Value
            ElseIf Rst.Fields(7).Value = "000009998" And Rst.Fields(9).Value <> 0 Then ''' Excise Modvar Account A/c. '''
                oSheet.Rows.Cells(R, 22) = Rst.Fields(9).Value
            ElseIf Rst.Fields(7).Value = "000009988" And Rst.Fields(9).Value <> 0 Then ''' Excise Modvat Cess A/C.'''
                oSheet.Rows.Cells(R, 23) = Rst.Fields(9).Value
            ElseIf Rst.Fields(7).Value = "000100013" And Rst.Fields(9).Value <> 0 Then ''' Excise Modvat Cess A/C.'''
                oSheet.Rows.Cells(R, 24) = Rst.Fields(9).Value
            ElseIf Rst.Fields(7).Value = "000100012" And Rst.Fields(9).Value <> 0 Then '''  Excise Modvat Shecess A/c.'''
                oSheet.Rows.Cells(R, 25) = Rst.Fields(9).Value
            End If
        Rst.MoveNext
        End If
        If Rst.EOF <> True Then
            If mTypeSrl <> Rst.Fields(5).Value Or Rst.EOF = True Then
                oSheet.Rows.Cells(R, 26).Formula = Format(oSheet.Rows.Cells(R, 3).Value + oSheet.Rows.Cells(R, 15).Value - oSheet.Rows.Cells(R, 22).Value, "Currency")
                oSheet.Rows.Cells(R, 27).Formula = Format(oSheet.Rows.Cells(R, 4).Value + oSheet.Rows.Cells(R, 16).Value - oSheet.Rows.Cells(R, 23).Value, "Currency")
                oSheet.Rows.Cells(R, 28).Formula = Format(oSheet.Rows.Cells(R, 5).Value + oSheet.Rows.Cells(R, 17).Value - oSheet.Rows.Cells(R, 24).Value, "Currency")
                oSheet.Rows.Cells(R, 29).Formula = Format(oSheet.Rows.Cells(R, 6).Value + oSheet.Rows.Cells(R, 18).Value - oSheet.Rows.Cells(R, 25).Value, "Currency")
                
                R = R + 1
                mTypeSrl = Rst.Fields(5).Value
           ElseIf mTypeSrl <> Rst.Fields(5).Value Or Mid(Rst.Fields(5).Value, 1, 3) = "GJV" Or Rst.EOF = True Then
                oSheet.Rows.Cells(R, 26).Formula = Format(oSheet.Rows.Cells(R, 3).Value + oSheet.Rows.Cells(R, 15).Value - oSheet.Rows.Cells(R, 22).Value, "Currency")
                oSheet.Rows.Cells(R, 27).Formula = Format(oSheet.Rows.Cells(R, 4).Value + oSheet.Rows.Cells(R, 16).Value - oSheet.Rows.Cells(R, 23).Value, "Currency")
                oSheet.Rows.Cells(R, 28).Formula = Format(oSheet.Rows.Cells(R, 5).Value + oSheet.Rows.Cells(R, 17).Value - oSheet.Rows.Cells(R, 24).Value, "Currency")
                oSheet.Rows.Cells(R, 29).Formula = Format(oSheet.Rows.Cells(R, 6).Value + oSheet.Rows.Cells(R, 18).Value - oSheet.Rows.Cells(R, 25).Value, "Currency")
                
                R = R + 1
                mTypeSrl = Rst.Fields(5).Value

            End If
        Else
                oSheet.Rows.Cells(R, 26).Formula = Format(oSheet.Rows.Cells(R, 3).Value + oSheet.Rows.Cells(R, 15).Value - oSheet.Rows.Cells(R, 22).Value, "Currency")
                oSheet.Rows.Cells(R, 27).Formula = Format(oSheet.Rows.Cells(R, 4).Value + oSheet.Rows.Cells(R, 16).Value - oSheet.Rows.Cells(R, 23).Value, "Currency")
                oSheet.Rows.Cells(R, 28).Formula = Format(oSheet.Rows.Cells(R, 5).Value + oSheet.Rows.Cells(R, 17).Value - oSheet.Rows.Cells(R, 24).Value, "Currency")
                oSheet.Rows.Cells(R, 29).Formula = Format(oSheet.Rows.Cells(R, 6).Value + oSheet.Rows.Cells(R, 18).Value - oSheet.Rows.Cells(R, 25).Value, "Currency")
        End If
   Loop
End Sub
Public Sub RG23CII()
R = 11
   ''000009995','000009971','000009972','000009988'
   Call RG32CIIHeader
   oSheet.Rows.Cells(mline, 1).Select
   If oSheet.Rows.Cells(mline, 1) = oSheet.Rows.Cells(1, 1) Then
   ''' Copy Header '''
        'para.Activate
        'para.Range("A62:W64").Copy
        'PLA.Activate
        oSheet.Cells(mline + 5, 1).Select
        'oSheet.Paste Destination:=ActiveCell.Cells
   End If
   
   
   Do While Rst.EOF <> True
        'oSheet.Rows.Cells(R, 1) = R - 5
        mTypeSrl = Rst.Fields(5).Value
        oSheet.Rows.Cells(R, 1) = Rst.Fields(0).Value
        oSheet.Rows.Cells(R, 2) = Rst.Fields(1).Value
        ''' Opening Printing '''
        If oSheet.Rows.Cells(R - 1, 2).Value = Rst.Fields(1).Value Then
            oSheet.Rows.Cells(R, 3).Value = Format(oSheet.Rows.Cells(R - 1, 26).Value, "Currency")
            oSheet.Rows.Cells(R, 4).Value = Format(oSheet.Rows.Cells(R - 1, 27).Value, "Currency")
            oSheet.Rows.Cells(R, 5).Value = Format(oSheet.Rows.Cells(R - 1, 28).Value, "Currency")
            oSheet.Rows.Cells(R, 6).Value = Format(oSheet.Rows.Cells(R - 1, 29).Value, "Currency")
           
        Else
            mRs.Open " select sum(debit-credit)+(Select Opening From Lastyearbal where Code='000009995') as Opening from ledger where code='000009995' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            oSheet.Rows.Cells(R, 3).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Currency")
            mRs.Close
            mRs.Open " select sum(debit-credit)+(Select Opening From Lastyearbal where Code='000009988') as Opening from ledger where code='000009988' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            oSheet.Rows.Cells(R, 4).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Currency")
            mRs.Close
            mRs.Open " select sum(debit-credit)+(Select Opening From Lastyearbal where Code='000009971') as Opening from ledger where code='000009971' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            oSheet.Rows.Cells(R, 5).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Currency")
            mRs.Close
            mRs.Open " select sum(debit-credit)+(Select Opening From Lastyearbal where Code='000100072') as Opening from ledger where code='000009972' and docdate < '" & Format(CDate(Rst.Fields(1).Value), "dd-mmm-yyyy") & "'"
            oSheet.Rows.Cells(R, 6).Formula = Format(IIf(IsNull(mRs!Opening), 0#, mRs!Opening), "Currency")
            mRs.Close
            End If
        '''                  '''
        'oSheet.Rows.Cells(R, 3) = rst.Fields(2).Value
        
        oSheet.Rows.Cells(R, 7).Formula = Rst.Fields(3)
        oSheet.Rows.Cells(R, 9).Formula = Rst.Fields(4)
        oSheet.Rows.Cells(R, 13).Formula = Rst.Fields(11)
        oSheet.Rows.Cells(R, 14).Formula = Rst.Fields(12)
        If (Rst.Fields(7).Value = "000009995" Or Rst.Fields(7).Value = "000009988" Or Rst.Fields(7).Value = "000009971" Or Rst.Fields(7).Value = "000009972") And Rst.Fields(8).Value <> 0 Then
            'oSheet.Rows.Cells(R, 15) = Rst.Fields(6).Value
            mRs.Open " Select eccno,div+' '+Range as DivRange from excisedetails where code =(select code from purchase where yearcode+type+prefix+srl = '" & Rst!Query & "')", cnt, adOpenStatic, adLockReadOnly
            If mRs.RecordCount <> 0 Then
                oSheet.Rows.Cells(R, 10) = mRs!ECCNo
                oSheet.Rows.Cells(R, 11) = mRs!DivRange
            End If
            mRs.Close
        ElseIf (Rst.Fields(7).Value = "000009995" Or Rst.Fields(7).Value = "000009988" Or Rst.Fields(7).Value = "000009971" Or Rst.Fields(7).Value = "000009972") And Rst.Fields(9).Value <> 0 Then
            oSheet.Rows.Cells(R, 19) = Rst.Fields(5).Value
            
        End If
        
        'oSheet.Rows.Cells(R, 5) = rst.Fields(4).Value
        If Rst.Fields(5).Value = mTypeSrl Then
            If Rst.Fields(7).Value = "000009995" And Rst.Fields(8).Value <> 0 Then   ''' Excise Modvar Account A/c. '''
                oSheet.Rows.Cells(R, 15) = Rst.Fields(8).Value
                
            ElseIf Rst.Fields(7).Value = "000009988" And Rst.Fields(8).Value <> 0 Then ''' Excise Modvat Cess A/C.'''
                oSheet.Rows.Cells(R, 16) = Rst.Fields(8).Value
                
                'oSheet.Rows.Cells(R, 8) = rst.Fields(7).Value
            
            ElseIf Rst.Fields(7).Value = "000009971" And Rst.Fields(8).Value <> 0 Then ''' Excise Modvat Cess A/C.'''
                oSheet.Rows.Cells(R, 17) = Rst.Fields(8).Value

                
                'oSheet.Rows.Cells(R, 14) = rst.Fields(7).Value
            ElseIf Rst.Fields(7).Value = "000009972" And Rst.Fields(8).Value <> 0 Then '''  Excise Modvat Shecess A/c.'''
                oSheet.Rows.Cells(R, 18) = Rst.Fields(8).Value
                
                'oSheet.Rows.Cells(R, 17) = rst.Fields(7).Value
            ElseIf Rst.Fields(7).Value = "000009995" And Rst.Fields(9).Value <> 0 Then ''' Excise Modvar Account A/c. '''
                oSheet.Rows.Cells(R, 22) = Rst.Fields(9).Value
                'oSheet.Rows.Cells(R, 8) = rst.Fields(7).Value
            ElseIf Rst.Fields(7).Value = "000009988" And Rst.Fields(9).Value <> 0 Then ''' Excise Modvat Cess A/C.'''
                oSheet.Rows.Cells(R, 23) = Rst.Fields(9).Value

            ElseIf Rst.Fields(7).Value = "000009971" And Rst.Fields(9).Value <> 0 Then ''' Excise Modvat Cess A/C.'''
                oSheet.Rows.Cells(R, 24) = Rst.Fields(9).Value
                'oSheet.Rows.Cells(R, 14) = rst.Fields(7).Value
            ElseIf Rst.Fields(7).Value = "000009972" And Rst.Fields(9).Value <> 0 Then '''  Excise Modvat Shecess A/c.'''
                oSheet.Rows.Cells(R, 25) = Rst.Fields(9).Value
                'oSheet.Rows.Cells(R, 17) = rst.Fields(7).Value
            
            
            End If
            
            
        Rst.MoveNext
        
        End If
        If Rst.EOF <> True Then
            If mTypeSrl <> Rst.Fields(5).Value Or Rst.EOF = True Then
                oSheet.Rows.Cells(R, 26).Formula = Format(oSheet.Rows.Cells(R, 3).Value + oSheet.Rows.Cells(R, 15).Value - oSheet.Rows.Cells(R, 22).Value, "Currency")
                oSheet.Rows.Cells(R, 27).Formula = Format(oSheet.Rows.Cells(R, 4).Value + oSheet.Rows.Cells(R, 16).Value - oSheet.Rows.Cells(R, 23).Value, "Currency")
                oSheet.Rows.Cells(R, 28).Formula = Format(oSheet.Rows.Cells(R, 5).Value + oSheet.Rows.Cells(R, 17).Value - oSheet.Rows.Cells(R, 24).Value, "Currency")
                oSheet.Rows.Cells(R, 29).Formula = Format(oSheet.Rows.Cells(R, 6).Value + oSheet.Rows.Cells(R, 18).Value - oSheet.Rows.Cells(R, 25).Value, "Currency")
                
                R = R + 1
                mTypeSrl = Rst.Fields(5).Value
           ElseIf mTypeSrl <> Rst.Fields(5).Value Or Mid(Rst.Fields(5).Value, 1, 3) = "GJV" Or Rst.EOF = True Then
                oSheet.Rows.Cells(R, 26).Formula = Format(oSheet.Rows.Cells(R, 3).Value + oSheet.Rows.Cells(R, 15).Value - oSheet.Rows.Cells(R, 22).Value, "Currency")
                oSheet.Rows.Cells(R, 27).Formula = Format(oSheet.Rows.Cells(R, 4).Value + oSheet.Rows.Cells(R, 16).Value - oSheet.Rows.Cells(R, 23).Value, "Currency")
                oSheet.Rows.Cells(R, 28).Formula = Format(oSheet.Rows.Cells(R, 5).Value + oSheet.Rows.Cells(R, 17).Value - oSheet.Rows.Cells(R, 24).Value, "Currency")
                oSheet.Rows.Cells(R, 29).Formula = Format(oSheet.Rows.Cells(R, 6).Value + oSheet.Rows.Cells(R, 18).Value - oSheet.Rows.Cells(R, 25).Value, "Currency")
                
                R = R + 1
                mTypeSrl = Rst.Fields(5).Value
 
            End If
        Else
                oSheet.Rows.Cells(R, 26).Formula = Format(oSheet.Rows.Cells(R, 3).Value + oSheet.Rows.Cells(R, 15).Value - oSheet.Rows.Cells(R, 22).Value, "Currency")
                oSheet.Rows.Cells(R, 27).Formula = Format(oSheet.Rows.Cells(R, 4).Value + oSheet.Rows.Cells(R, 16).Value - oSheet.Rows.Cells(R, 23).Value, "Currency")
                oSheet.Rows.Cells(R, 28).Formula = Format(oSheet.Rows.Cells(R, 5).Value + oSheet.Rows.Cells(R, 17).Value - oSheet.Rows.Cells(R, 24).Value, "Currency")
                oSheet.Rows.Cells(R, 29).Formula = Format(oSheet.Rows.Cells(R, 6).Value + oSheet.Rows.Cells(R, 18).Value - oSheet.Rows.Cells(R, 25).Value, "Currency")

        
        End If
   Loop
End Sub
Sub RG23AIHeader()
        oSheet.range("A1:S1").Select
        Selection.Merge
        oSheet.Rows.Cells(1, 1).Formula = "FORM R.G.23 A PART - I"
        oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
        oSheet.range("A2:S2").Select
        Selection.Merge
        oSheet.Rows.Cells(2, 1).Formula = "Stock Account of Inputs/Capital goods for Use in or Relation to the Manufacturer of 'Final Products' for CENVAT Credit"
        oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
        'oSheet.Range("A5:A9").Select
        'Selection.Merge
        'Party Address
        Dim mParty As String, mPin As String, mBranch As String, mAdrl1 As String, mAdrl2 As String, mAdrl3 As String, mCIty As String, mEccno As String, mRange As String, mDiv As String
        
        mParty = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatComp  Where Name = '" + frmExcise.CmbComp + "' ")
        mBranch = FindValuenTfatSet("Select Name From " + mnTfatSet + ".Dbo.TfatBranch Where Code+'-'+Name = '" + frmExcise.CmbBranch + "' ")
        mAdrl1 = FindValuenTfatSet("Select Addrl1 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl2 = FindValuenTfatSet("Select Addrl2 From " + mnTfatSet + ".Dbo.Tfatbranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mAdrl3 = FindValuenTfatSet("Select Addrl3 From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mCIty = FindValuenTfatSet("Select aCity From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mPin = FindValuenTfatSet("Select aPin From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mEccno = FindValuenTfatSet("Select ECCno From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mRange = FindValuenTfatSet("Select Range   From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        mDiv = FindValuenTfatSet("Select  Div  From " + mnTfatSet + ".Dbo.TfatBranch  Where Code+'-'+Name = '" + frmExcise.CmbBranch.Text + "' ")
        
        oSheet.Rows.Cells(4, 1).Formula = mParty + " (" + mBranch + ")"
        oSheet.Rows.Cells(5, 1).Formula = mAdrl1
        oSheet.Rows.Cells(6, 1).Formula = mAdrl2 + ", " + mAdrl2
        oSheet.Rows.Cells(7, 1).Formula = FindValuenTfatSet("select Name from tfatcity where code='" + mCIty + "'") + "-" + mPin
        oSheet.Rows.Cells(8, 1).Formula = "ECC No. : " + mEccno
        oSheet.Rows.Cells(9, 1).Formula = "Range : " + mRange + "   " + "Div : " + mDiv
        
        Dim mFdate As String, mTDate As String
        
        mFdate = Format(frmExcise.DTPSDate.Value, "dd-MMM-yyyy")
        mTDate = Format(frmExcise.DTPEDate.Value, "dd-MMM-yyyy")
        oSheet.Rows.Cells(10, 1).Formula = "From Date : " + mFdate + "  " + "To Date : " + mTDate
        Dim mSel As String, mname As String
        If frmExcise.OBTariff.Value = True Then
            mname = FindValue("select ChapterHead from Tariffmaster where tariff='" + frmExcise.CmbCode.Text + "'")
            oSheet.Rows.Cells(11, 1).Formula = "Excise Tariff : " + frmExcise.CmbCode.Text + " - " + mname
        ElseIf OBGroup.Value = True Then
            Dim mPname As String
            Dim mCount1 As Integer
            Dim PGroup1 As String
            
            Do While mCount1 <> LstGroup.ListCount
                If LstGroup.Selected(mCount1) = True Then
                    PGroup1 = PGroup1 + "'" + LstGroup.List(mCount1) + "',"
                End If
                mCount1 = mCount1 + 1
            Loop
            If PGroup1 <> "" Then PGroup1 = Mid(PGroup1, 1, Len(PGroup1) - 1)
            Dim nRs1 As New ADODB.Recordset
            nRs1.Open "select Name from itemmaster where Flag='L' and Code in (" & PGroup1 & ") order by name", cnt, adOpenDynamic, adLockOptimistic
            
            If nRs1.EOF <> True Then
                Do While Not nRs1.EOF
                    mPname = mPname + nRs1.Fields(0) + ", "
                    nRs1.MoveNext
                Loop
            End If
            oSheet.Rows.Cells(11, 1).Formula = "Product Name : " + mPname
        ElseIf OBName.Value = True Then
            oSheet.Rows.Cells(11, 1).Formula = "Product Name : " + frmExcise.CmbCode.Text
        End If
        oSheet.range("A2:D2").Select
        Selection.Merge
        ''pARTY aDDRESS OVER
        oSheet.range("A12:A16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 1).Formula = "Sr. No."
        oSheet.range("B12:B16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 2).Formula = "Date"
        'oSheet.Rows.Cells(8, 2).Select
        'ActiveCell.RowHeight = 45
        oSheet.range("C12:C16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 3).Formula = "Description of Input Received"
        oSheet.range("D12:D16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 4).Formula = "Sub Heading No."
        oSheet.range("E12:E16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 5).Formula = "Quantity Received"
        oSheet.range("F12:F16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 6).Formula = "Particulars of Invoice/AR1/Other approved documents,Bill Of Entry No. and Date"
        oSheet.range("G12:G16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 7).Formula = "Assesse Code No"
        oSheet.range("H12:H16").Select
        Selection.Merge
        
        oSheet.Rows.Cells(12, 8).Formula = "Name and Address of the Manufacturer/Importer/StockYard from Whom the inputs received "
        oSheet.range("I12:I16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 9).Formula = "Range/Division Custom House From Whose Jurisdiction the Inputs  Reveived"
        oSheet.range("J12:K14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 10).Formula = "Issued for use in or in relation to the manufacturer of Final Product"
        oSheet.range("J15:J16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 10).Formula = "Chit No. & Date"
        oSheet.range("K15:K16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 11).Formula = "Quantity"
        oSheet.range("L12:M14").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 12).Formula = "Issued for Clearance as such on Payment of Duty"
        oSheet.range("L15:L16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 12).Formula = "AR/Invoice/No and Date"
        oSheet.range("M15:M16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 13).Formula = "Quantity"
        oSheet.range("N12:P14").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 14).Formula = "OtherWise"
        oSheet.range("N15:N16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 15).Formula = "Document Particulars"
        oSheet.range("O15:O16").Select
        Selection.Merge
        oSheet.Rows.Cells(15, 16).Formula = "Quantity"
        oSheet.range("P15:P16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 17).Formula = "Balance Quantity In Stock"
        oSheet.range("Q12:Q16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 18).Formula = "CentralExcise Offier's Intitial"
        oSheet.range("R12:R16").Select
        Selection.Merge
        oSheet.Rows.Cells(12, 19).Formula = "Remark"
        oSheet.range("S12:S16").Select
        Selection.Merge
        
        oSheet.Rows.Cells(17, 1).Formula = "1"
        oSheet.Rows.Cells(17, 2).Formula = "2"
        oSheet.Rows.Cells(17, 3).Formula = "3(a)"
        oSheet.Rows.Cells(17, 4).Formula = "3(b)"
        oSheet.Rows.Cells(17, 5).Formula = "4"
        oSheet.Rows.Cells(17, 6).Formula = "5"
        oSheet.Rows.Cells(17, 7).Formula = "6"
        oSheet.Rows.Cells(17, 8).Formula = "6(a)"
        oSheet.Rows.Cells(17, 9).Formula = "7"
        oSheet.Rows.Cells(17, 10).Formula = "8"
        oSheet.Rows.Cells(17, 11).Formula = "9"
        oSheet.Rows.Cells(17, 12).Formula = "10"
        oSheet.Rows.Cells(17, 13).Formula = "11"
        oSheet.Rows.Cells(17, 14).Formula = "12"
        oSheet.Rows.Cells(17, 15).Formula = "13"
        oSheet.Rows.Cells(17, 16).Formula = "14"
        oSheet.Rows.Cells(17, 17).Formula = "15"
        oSheet.Rows.Cells(17, 18).Formula = "16"
        oSheet.Rows.Cells(17, 19).Formula = "17"
        oSheet.range("A1:S11").Font.Bold = True
        oSheet.range("A12:S17").WrapText = True
        oSheet.range("A1:S2").HorizontalAlignment = xlCenter
        oSheet.range("A1:S2").VerticalAlignment = xlCenter
        
'        oSheet.range("A12:S12").HorizontalAlignment = xlCenter
'        oSheet.range("A12:S12").VerticalAlignment = xlCenter
        oSheet.range("A17:S17").HorizontalAlignment = xlCenter
        oSheet.range("A17:S17").VerticalAlignment = xlCenter
        
        oSheet.range("A12:S17").Borders(xlOutline).LineStyle = xlContinuous
        oSheet.range("A12:S17").Borders(xlBottom).LineStyle = xlContinuous
        oSheet.range("A12:S17").Borders(xlRight).LineStyle = xlContinuous
        oSheet.range("A12:S17").Borders(xlTop).LineStyle = xlContinuous
End Sub
Public Sub Annexure(rs As ADODB.Recordset, TargetCell As range)
    If rs Is Nothing Then Exit Sub
    If rs.State <> adStateOpen Then Exit Sub
    If TargetCell Is Nothing Then Exit Sub
    With Application
        .ScreenUpdating = False
        .StatusBar = "Writing data from recordset..."
    End With
    With TargetCell.Cells(1, 1)
        R = .Row
        C = .Column
    End With
    
    With TargetCell.Parent
        .range(.Cells(R, C), .Cells(.Rows.Count, C + rs.Fields.Count - 1)).UnMerge
        .range(.Cells(R, C), .Cells(.Rows.Count, C + rs.Fields.Count - 1)).Clear
        On Error Resume Next
        rs.MoveFirst
        On Error GoTo 0
        With Application
            .StatusBar = False
            .ScreenUpdating = True
        End With
    
   If OBAnnexureIV.Value = True Then
             R = 16
             
             Dim mBillNumber1 As String, mPartyName1 As String
             Dim mBillNumber2 As String, mPartyName2 As String
             Dim mBillNumber3 As String, mPartyName3 As String
             Dim mBillNumber4 As String, mPartyName4 As String
             Dim mBillNumber5 As String, mPartyName5 As String
             Dim mBillNumber6 As String, mPartyName6 As String
             Dim mBillNumber7 As String, mPartyName7 As String
             Dim mBillNumber8 As String, mPartyName8 As String
             Dim mBillNumber9 As String, mPartyName9 As String
             Dim mBillNumber10 As String, mPartyName10 As String
             
             Do While Not rs.EOF
                    For f = 0 To rs.Fields.Count - 1
                        If C + f = 1 Then
                            If R = "16" Then
                                oSheet.Rows.Cells(R, 1).Formula = Format(rs.Fields(1).Value, "DD-MMM-YYYY")
                                mPartyName2 = rs.Fields(5)
                                mBillNumber2 = rs.Fields(6)
                            ElseIf R <> "16" And mPartyName3 + mBillNumber3 = rs.Fields(5) + rs.Fields(6) Then
                                oSheet.Rows.Cells(R, 1).Formula = ""
                            Else
                                oSheet.Rows.Cells(R, 1).Formula = Format(rs.Fields(1).Value, "DD-MMM-YYYY")
                                mPartyName2 = rs.Fields(5)
                                mBillNumber2 = rs.Fields(6)
                            End If
                        ElseIf C + f = 9 Then
                            oSheet.Rows.Cells(R, 9).Formula = Format(rs.Fields(8).Value, "DD-MMM-YYYY")
                        ElseIf C + f = 5 Then
                            If R = "16" Then
                                oSheet.Rows.Cells(R, 4).Formula = CStr(rs.Fields(f))
                                mPartyName6 = rs.Fields(5)
                                mBillNumber6 = rs.Fields(6)
                            ElseIf R <> "16" And mPartyName6 + mBillNumber6 = rs.Fields(5) + rs.Fields(6) Then
                                 oSheet.Rows.Cells(R, 4).Formula = ""
                            Else
                                oSheet.Rows.Cells(R, 4).Formula = CStr(rs.Fields(f))
                                mPartyName6 = rs.Fields(5)
                                mBillNumber6 = rs.Fields(6)
                            End If
                        ElseIf C + f = 2 Then
                            If R = "16" Then
                                oSheet.Rows.Cells(R, 2).Formula = CStr(rs.Fields(2))
                                mPartyName3 = rs.Fields(5)
                                mBillNumber3 = rs.Fields(6)
                            ElseIf R <> "16" And mPartyName3 + mBillNumber3 = rs.Fields(5) + rs.Fields(6) Then
                                 oSheet.Rows.Cells(R, 2).Formula = ""
                            Else
                                oSheet.Rows.Cells(R, 2).Formula = CStr(rs.Fields(2))
                                mPartyName3 = rs.Fields(5)
                                mBillNumber3 = rs.Fields(6)
                            End If
                        ElseIf C + f = 3 Then
                            If R = "16" Then
                                oSheet.Rows.Cells(R, 3).Formula = CStr(rs.Fields(f + 1))
                                mPartyName4 = rs.Fields(5)
                                mBillNumber4 = rs.Fields(6)
                            ElseIf R <> "16" And mPartyName4 + mBillNumber4 = rs.Fields(5) + rs.Fields(6) Then
                                 oSheet.Rows.Cells(R, 3).Formula = ""
                            Else
                                oSheet.Rows.Cells(R, 3).Formula = CStr(rs.Fields(f + 1))
                                mPartyName4 = rs.Fields(5)
                                mBillNumber4 = rs.Fields(6)
                            End If
                        ElseIf C + f = 4 Then
                            If R = "16" Then
                                oSheet.Rows.Cells(R, 4).Formula = CStr(rs.Fields(f))
                                mPartyName5 = rs.Fields(5)
                                mBillNumber5 = rs.Fields(6)
                            ElseIf R <> "16" And mPartyName5 + mBillNumber5 = rs.Fields(5) + rs.Fields(6) Then
                                 oSheet.Rows.Cells(R, 4).Formula = ""
                            Else
                                oSheet.Rows.Cells(R, 4).Formula = CStr(rs.Fields(f))
                                mPartyName5 = rs.Fields(5)
                                mBillNumber5 = rs.Fields(6)
                            End If
                        ElseIf C + f = 6 Then
                            If R = "16" Then
                                oSheet.Rows.Cells(R, 6).Formula = CStr(rs.Fields(f))
                                mPartyName7 = rs.Fields(5)
                                mBillNumber7 = rs.Fields(6)
                            ElseIf R <> "16" And mPartyName7 + mBillNumber7 = rs.Fields(5) + rs.Fields(6) Then
                                 oSheet.Rows.Cells(R, 6).Formula = ""
                            Else
                                oSheet.Rows.Cells(R, 6).Formula = CStr(rs.Fields(f))
                                mPartyName7 = rs.Fields(5)
                                mBillNumber7 = rs.Fields(6)
                            End If
                        ElseIf C + f = 7 Then
                            If R = "16" Then
                                oSheet.Rows.Cells(R, 7).Formula = CStr(rs.Fields(f))
                                mPartyName8 = rs.Fields(5)
                                mBillNumber8 = rs.Fields(6)
                            ElseIf R <> "16" And mPartyName8 + mBillNumber8 = rs.Fields(5) + rs.Fields(6) Then
                                 oSheet.Rows.Cells(R, 7).Formula = ""
                            Else
                                oSheet.Rows.Cells(R, 7).Formula = CStr(rs.Fields(f))
                                mPartyName8 = rs.Fields(5)
                                mBillNumber8 = rs.Fields(6)
                            End If
                        ElseIf C + f = 8 Then
                            If R = "16" Then
                                oSheet.Rows.Cells(R, 8).Formula = CStr(rs.Fields(f))
                                mPartyName9 = rs.Fields(5)
                                mBillNumber9 = rs.Fields(6)
                            ElseIf R <> "16" And mPartyName9 + mBillNumber9 = rs.Fields(5) + rs.Fields(6) Then
                                 oSheet.Rows.Cells(R, 8).Formula = ""
                            Else
                                oSheet.Rows.Cells(R, 8).Formula = CStr(rs.Fields(f))
                                mPartyName9 = rs.Fields(5)
                                mBillNumber9 = rs.Fields(6)
                            End If
                        ElseIf C + f = 10 Then
                            oSheet.Rows.Cells(R, 10).Formula = Val(rs.Fields(f))
                            'oSheet.Rows.Cells(R, 10).Formula = 0
                        ElseIf C + f = 11 Then
                            If R = "16" Then
                                oSheet.Rows.Cells(R, 11).Formula = CStr(rs.Fields(f))
                                mPartyName10 = rs.Fields(5)
                                mBillNumber10 = rs.Fields(6)
                            ElseIf R <> "16" And mPartyName10 + mBillNumber10 = rs.Fields(5) + rs.Fields(6) Then
                                 oSheet.Rows.Cells(R, 11).Formula = ""
                            Else
                                oSheet.Rows.Cells(R, 11).Formula = CStr(rs.Fields(f))
                                mPartyName10 = rs.Fields(5)
                                mBillNumber10 = rs.Fields(6)
                            End If
                        Else
                            oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(f).Value
                        End If
                        oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                    Next f
                    rs.MoveNext
                    R = R + 1
             Loop
      'annexure 5
  ElseIf OBAnnexureV.Value = True Then
        'If OBAnnexureIV.Value = True Then
             R = 16
             
'             Dim mBillNumber1 As String, mPartyName1 As String
'             Dim mBillNumber2 As String, mPartyName2 As String
'             Dim mBillNumber3 As String, mPartyName3 As String
'             Dim mBillNumber4 As String, mPartyName4 As String
'             Dim mBillNumber5 As String, mPartyName5 As String
'             Dim mBillNumber6 As String, mPartyName6 As String
'             Dim mBillNumber7 As String, mPartyName7 As String
'             Dim mBillNumber8 As String, mPartyName8 As String
'             Dim mBillNumber9 As String, mPartyName9 As String
'             Dim mBillNumber10 As String, mPartyName10 As String
                Dim a As Integer
                Dim mSrl As String, mSrl1 As String, mSrl2 As String, mSrl3 As String, mSrl4 As String, mSrl5 As String, mSrl6 As String, mSrl7 As String
                Dim mQty As String, mQty1 As String, mQty2 As String, mQty3 As String, mQty4 As String, mQty5 As String, mQty6 As String, mQty7 As String
                
                a = 1
                Do While Not rs.EOF
                    For f = 0 To rs.Fields.Count - 2
                        If C + f = 1 Then
                            If rs.Fields(2) = mSrl And mSrl <> "" Then
                                oSheet.Rows.Cells(R, C + f).Formula = ""
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            Else
                                oSheet.Rows.Cells(R, C + f).Formula = a
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mSrl = rs.Fields(2)
                                mQty = rs.Fields(5)
                            End If
                        ElseIf C + f = 2 Then
                            If rs.Fields(2) = mSrl1 And mSrl1 <> "" Then
                                oSheet.Rows.Cells(R, C + f).Formula = ""
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            Else
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(f).Value
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mSrl1 = rs.Fields(2)
                                mQty1 = rs.Fields(5)
                            End If
                        ElseIf C + f = 3 Then
                            If rs.Fields(2) = mSrl2 And mSrl2 <> "" Then
                                oSheet.Rows.Cells(R, C + f).Formula = ""
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            Else
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(f).Value
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mSrl2 = rs.Fields(2)
                                mQty2 = rs.Fields(5)
                            End If
                        ElseIf C + f = 4 Then
                            If rs.Fields(2) = mSrl3 And mSrl3 <> "" Then
                                oSheet.Rows.Cells(R, C + f).Formula = ""
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            Else
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(f).Value
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mSrl3 = rs.Fields(2)
                                mQty3 = rs.Fields(5)
                            End If
                        ElseIf C + f = 5 Then
                            If rs.Fields(2) = mSrl4 And mSrl4 <> "" Then
                                oSheet.Rows.Cells(R, C + f).Formula = ""
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            Else
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(f).Value
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mSrl4 = rs.Fields(2)
                                mQty4 = rs.Fields(5)
                            End If
                        ElseIf C + f = 6 Then
                            If rs.Fields(2) = mSrl5 And mSrl5 <> "" Then
                                oSheet.Rows.Cells(R, C + f).Formula = ""
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            Else
                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mSrl5 = rs.Fields(2)
                                mQty5 = rs.Fields(5)
                            End If
                        ElseIf C + f = 7 Then
                            If rs.Fields(2) = mSrl6 And mSrl6 <> "" Then
                                oSheet.Rows.Cells(R, C + f).Formula = ""
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            Else
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(f).Value
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mSrl6 = rs.Fields(2)
                                mQty6 = rs.Fields(5)
                            End If
                        ElseIf C + f = 8 Then
                            If rs.Fields(2) = mSrl7 And mSrl7 <> "" Then
                                oSheet.Rows.Cells(R, C + f).Formula = ""
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            Else
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(f).Value
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mSrl7 = rs.Fields(2)
                                mQty7 = rs.Fields(5)
                            End If
                        Else
                            If f = 9 Then
                                If rs.Fields(13).Value = " " Then
                                    oSheet.Rows.Cells(R, C + f).Formula = ""
                                    oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                Else
                                    oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                                    oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                End If
                            ElseIf f = 10 Then
                                If rs.Fields(13).Value = " " Then
                                    oSheet.Rows.Cells(R, C + f).Formula = ""
                                    oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                Else
                                    oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                                    oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                End If
                            ElseIf f = 11 Then
                                If rs.Fields(13).Value = " " Then
                                    oSheet.Rows.Cells(R, C + f).Formula = ""
                                    oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                Else
                                    If Val(rs.Fields(15).Value) = 0 Then
                                        oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                                        oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                    Else
                                        oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(15).Value)
                                        oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                    End If
                                End If
                            ElseIf f = 12 Then
                                If rs.Fields(13).Value = " " Then
                                    oSheet.Rows.Cells(R, C + f).Formula = ""
                                    oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                Else
                                    oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                                    oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                End If
                            ElseIf (f = 13) Or (f = 14) Then
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(f).Value
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            Else
                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            End If
                    End If
                            
                        
'                        If f = 0 Then
'                            oSheet.Rows.Cells(R, C + f).Formula = a
'                            oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
'                        ElseIf f = 11 Then
'                            If Val(rs.Fields(15).Value) = 0 Then
'                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
'                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
'                            Else
'                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(15).Value)
'                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
'                            End If
'                        Else
'                            oSheet.Rows.Cells(R, C + f).Formula = CStr(rs.Fields(f).Value)
'                            oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
'                        End If
                    Next f
                    
                    If oSheet.Rows.Cells(R, 3).Value = "" Then
                        a = a
                    Else
                        a = a + 1
                    End If
                    R = R + 1
                    rs.MoveNext
                Loop
             
             
  ElseIf OBRG1.Value = True Then
        Dim mDate As Date, mEDate As Date
        
        mDate = Now
        EDate = Now
        mDate = Format(DTPSDate.Value, "DD-MMM-YYYY")
        mEDate = Format(DTPEDate.Value, "DD-MMM-YYYY")
                 X = 1
                 C = 1
         If OBTariff.Value = True Then
                If ChkTfat.Value = True Then
                    mRs1.Open "Select Isnull((Select isnull(Sum(opQty),0) From ItOpen Where Code in (Select Code from itemmaster where Tariff = '" + frmExcise.CmbCode.Text + "') And Branch = '" + gBranch + "'),0) + isnull(Sum(Qty),0) as Qty from Stock where Code in (Select Code from itemmaster where  Tariff = '" & CmbCode.Text & "') And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0", cnt, adOpenStatic, adLockReadOnly
                ElseIf gKnack = True Then
                    Dim mSDate As String
                    mSDate = Format(CDate(DTPSDate.Value), "dd-mmm-yyyy")
                    If CmbCode.Text = "7304 19 10" Then
                       'mSqlStr = "Select 142717+isnull(Sum(case when stock.SubType='XS' then stock.QtyExc else stock.Qty end),0) as Qty,0 as Qty2 From Stock inner join stores on stock.store = stores.code and stock.branch = stores.branch Inner Join Itemmaster i on Stock.Code = i.code Where DocDate>'31-Mar-2015' and DocDate<'" & mSDate & "' and I.Tariff = '" & CmbCode.Text & "' And Notinstock = '0' And Stores.AssociateCode='' And stock.Subtype not in ('MP','GT','OC') And stock.branch='" + gBranch + "'"
                       Dim mStr As String
                       mStr = FindValue("Select 142717 ")
                       mStr = Val(mStr) + Val(FindValue("Select Sum(isnull(Qty,0)) From Stock Inner join itemmaster on stock.code = itemmaster.code Where stock.type IN ('GP4','DCS','PT3') And Itemmaster.Unit ='Kgs' and Stock.Store IN ('100047','100069','100027') And Stock.Qty>0 and stock.branch = '" + gBranch + "' and DocDate>'31-Mar-2015' and DocDate<'" & mSDate & "' and Itemmaster.Tariff = '" & CmbCode.Text & "' "))
                       mStr = Val(mStr) - Val(FindValue("Select isnull(Sum(case when stock.SubType='XS' then stock.QtyExc else stock.QtyExc end),0) as Qty  From Stock inner join stores on stock.store = stores.code and stock.branch = stores.branch Inner Join Itemmaster i on Stock.Code = i.code Where DocDate>'31-Mar-2015' and DocDate<'" & mSDate & "' and I.Tariff = '" & CmbCode.Text & "' And Notinstock = '0' And Stores.AssociateCode='' And stock.Subtype in ('RS','XS') And stock.branch='" + gBranch + "'"))
                    ElseIf CmbCode.Text = "7204 21 90" Then
                        mSqlStr = "Select 203694+isnull(Sum(case when stock.SubType='XS' then stock.QtyExc else stock.Qty end),0) as Qty,0 as Qty2 From Stock inner join stores on stock.store = stores.code and stock.branch = stores.branch Inner Join Itemmaster i on Stock.Code = i.code Where DocDate>'31-Mar-2015' and DocDate<'" & mSDate & "' and I.Tariff = '" & CmbCode.Text & "' And Notinstock = '0' And Stores.AssociateCode='' And stock.Subtype not in ('MP','GT','OC') And stock.branch='" + gBranch + "'"
                        mRs1.Open mSqlStr, cnt, adOpenStatic, adLockReadOnly
                    ElseIf CmbCode.Text = "72 2211" Then
                       mSqlStr = "Select 234530+isnull(Sum(case when stock.SubType='XS' then stock.QtyExc else stock.Qty end),0) as Qty,0 as Qty2 From Stock inner join stores on stock.store = stores.code and stock.branch = stores.branch Inner Join Itemmaster i on Stock.Code = i.code Where DocDate>'31-Mar-2015' and DocDate<'" & mSDate & "' and I.Tariff = '" & CmbCode.Text & "' And Notinstock = '0' And Stores.AssociateCode='' And stock.Subtype not in ('MP','GT','OC') And stock.branch='" + gBranch + "'"
                       mRs1.Open mSqlStr, cnt, adOpenStatic, adLockReadOnly
                    ElseIf CmbCode.Text = "7211.90" Or CmbCode.Text = "7219 3320" Or CmbCode.Text = "7220.20.10" Or CmbCode.Text = "7220.90" Then
                       mSqlStr = "Select isnull(Sum(case when stock.SubType='XS' then stock.QtyExc else stock.Qty end),0) as Qty,0 as Qty2 From Stock inner join stores on stock.store = stores.code and stock.branch = stores.branch Inner Join Itemmaster i on Stock.Code = i.code Where DocDate>'31-Mar-2015' and DocDate<'" & mSDate & "' and I.Tariff = '" & CmbCode.Text & "' And Notinstock = '0' And Stores.AssociateCode='' And stock.Subtype not in ('MP','GT','OC') And stock.branch='" + gBranch + "'"
                       mRs1.Open mSqlStr, cnt, adOpenStatic, adLockReadOnly
                    Else
                       mSqlStr = "Select isnull(Sum(case when stock.SubType='XS' then stock.QtyExc else stock.Qty end),0) as Qty,0 as Qty2 From Stock inner join stores on stock.store = stores.code and stock.branch = stores.branch Inner Join Itemmaster i on Stock.Code = i.code Where Docdate>'31-Mar-2015' and DocDate<'" & mSDate & "' and I.Tariff = '" & CmbCode.Text & "' And Notinstock = '0' And Stores.AssociateCode='' And stock.Subtype not in ('MP','GT','OC') And stock.branch='" + gBranch + "'"
                       mRs1.Open mSqlStr, cnt, adOpenStatic, adLockReadOnly
                    End If
                    
                Else
                    mRs1.Open "Select isnull(Sum(Qty),0) as Qty from Stock Inner JOin Itemmaster on stock.code = itemmaster.code where Itemmaster.Tariff = '" & CmbCode.Text & "' And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0", cnt, adOpenStatic, adLockReadOnly
                End If
        Else: OBGroup.Value = True
                If ChkTfat.Value = True Then
                    mRs1.Open "Select Isnull((Select Sum(opQty) From ItOpen Where Code in (Select Code from itemmaster where GRP = '" + tcode + "') And Branch = '" + gBranch + "'),0) + isnull(Sum(Qty),0) as Qty from Stock where Code in (Select Code from itemmaster where GRP = '" & tcode & "') And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & gBranch & "') ", cnt, adOpenStatic, adLockReadOnly
                ElseIf gKnack = True Then
                    mRs1.Open "Select isnull(Sum(Case When Itemmaster.Unit = 'Kgs' Then Qty else Qty2 End),0) as Qty from Stock Inner Join Itemmaster on stock.code itemmaster.code where GRP = '" & tcode & "' And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0 And Store ='100036' ", cnt, adOpenStatic, adLockReadOnly
                Else
                    mRs1.Open "Select isnull(Sum(Qty),0) as Qty from Stock Inner Join Itemmaster on stock.code itemmaster.code where GRP = '" & tcode & "' And DocDate<'" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And NotInStock=0", cnt, adOpenStatic, adLockReadOnly
                End If
        End If
                oSheet.range(temp).Select
                oSheet.Rows.Cells(ActiveCell.Row, 1).Formula = Format(CDate(DTPSDate.Value), "MM/DD/YYYY")
                Dim mOpen As Double, mOpen2 As Double, mJobrec2 As Double, mJobrec As Double, MJobIssue2 As Double, mJobissue As Double, mMfg As Double, mMfg2 As Double, mPurRec As Double, mPurRec2 As Double, mt2 As Double
                If CmbCode.Text = "7304 19 10" Then
                    oSheet.Cells(ActiveCell.Row, 2).Formula = Val(Round(mStr, 3))
                    oSheet.Cells(ActiveCell.Row, 3).Formula = 0
                    mOpen = Round(mStr, 3)
                    mOpen2 = Round(0, 0)
                Else
                    oSheet.Cells(ActiveCell.Row, 2).Formula = Val(Round(mRs1!Qty, 3))
                    oSheet.Cells(ActiveCell.Row, 3).Formula = Val(Round(mRs1!Qty2, 0))
                    mOpen = Round(mRs1!Qty, 3)
                    mOpen2 = Round(mRs1!Qty2, 0)
                End If
                
                
            Do While Not rs.EOF
                For f = 0 To rs.Fields.Count - 1
                   'If mDate = rs.Fields(0).Value Then
                        Dim sfield1 As String, mHSales As String, mHSalesValue As String, mConVal2 As Double
                        Dim mxSales As String, mxSalesValue As String, asondate As String, oasondate As String
                        Dim mxSales2 As Double, mHSales2 As Double, sfield2 As Double, Lfield2 As Double, ClStock2 As Double
                        Dim mrs4 As New ADODB.Recordset, jasondate As String
                             
                              If C + f = 2 Then
                                   If R <> 20 Then
                                         .Cells(R, C + f).Formula = Val(clstock)
                                   End If
                              ElseIf C + f = 3 Then
                                   If R <> 20 Then
                                         .Cells(R, C + f).Formula = Val(ClStock2)
                                   End If
                              ElseIf C + f = 4 Then
                                         If rs.Fields("remark") = "MP" Then
                                            mMfg = mMfg + Val(Rst.Fields(f).Value)
                                         ElseIf rs.Fields("remark") = "FS" Then
                                            mJobrec = Val(mJobrec + rs.Fields(f).Value)
                                         ElseIf rs.Fields("remark") = "IC" Then
                                            mPurRec = Val(mPurRec + rs.Fields(f).Value)
                                         End If
                                         .Cells(R, C + f).Formula = Val(Rst.Fields(f).Value)
                                         sfield = Val(sfield + rs.Fields(f).Value)
                              ElseIf C + f = 5 Then
                                         If rs.Fields("remark") = "MP" Then
                                            mMfg2 = mMfg2 + Val(Rst.Fields(f).Value)
                                         ElseIf rs.Fields("remark") = "FS" Then
                                            mJobrec2 = Val(mJobrec2 + rs.Fields(f).Value)
                                         ElseIf rs.Fields("remark") = "IC" Then
                                            mPurRec2 = Val(mPurRec2 + rs.Fields(f).Value)
                                         End If
                                         .Cells(R, C + f).Formula = Val(Rst.Fields(f).Value)
                                         sfield2 = Val(sfield2 + rs.Fields(f).Value)
                              ElseIf C + f = 6 Then
                                  sfield1 = Val(Val(sfield1) + rs.Fields(f).Value)
                              ElseIf C + f = 8 Then
                                    asondate = Format(Rst.Fields(0).Value, "DD-MMM-YYYY")
                                    sqlstring = "Select isnull(round(sum(Case When Itemmaster.Unit = 'Kgs' Then Abs(QtyExc) else 0 End),0),0) as Qty from Stock Inner Join Itemmaster on stock.code = itemmaster.code "
                                    sqlstring = sqlstring + " Inner join Sales on Sales.branch = stock.Branch and sales.yearcode = stock.yearcode and sales.type = stock.type and sales.prefix = stock.prefix and sales.srl = stock.srl "
                                    sqlstring = sqlstring + " where Tariff = '" & CmbCode.Text & "' And stock.DocDate= '" + asondate + "' And stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And  stock.Srl ='" + Rst.Fields(23) + "' And stock.Subtype ='RS' and sales.ExcAmt<>0"
                                    mrs4.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
                                    .Cells(R, C + f).Formula = Val(mrs4.Fields(0).Value)
                                    mHSales = Val(Val(mHSales) + mrs4.Fields(0).Value)
                                    mrs4.Close
                              ElseIf C + f = 9 Then
'                                    asondate = Format(Rst.Fields(0).Value, "DD-MMM-YYYY")
'                                    sqlstring = "Select isnull(round(sum(Case When Itemmaster.Unit = 'Kgs' Then Abs(QtyExc) else 0 End),0),0) as Qty from Stock Inner Join Itemmaster on stock.code = itemmaster.code "
'                                    sqlstring = sqlstring + " Inner join Sales on Sales.branch = stock.Branch and sales.yearcode = stock.yearcode and sales.type = stock.type and sales.prefix = stock.prefix and sales.srl = stock.srl "
'                                    sqlstring = sqlstring + " where Tariff = '" & CmbCode.Text & "' And stock.DocDate= '" + asondate + "' And stock.Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And  stock.Srl ='" + Rst.Fields(23) + "' And stock.Subtype ='RS' and sales.ExcAmt=0"
'                                    mrs4.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
'                                    .Cells(R, 11).Formula = Val(mrs4.Fields(0).Value)
'                                    mHSales2 = Val(Val(mHSales2) + mrs4.Fields(0).Value)
'                                    mrs4.Close
'
'                                    Dim mHSalesValue2 As String
'                                    mHSalesValue2 = Val(Val(mHSalesValue2) + Rst.Fields(9).Value)
                              ElseIf C + f = 10 Then
                                    mHSalesValue = Val(Val(mHSalesValue) + Rst.Fields(f).Value)
                              'Dim mClm As String
                              'mClm = FindValue("select isnull(code,'') as code from ledger where branch In ('" & gBranch & "') and srl='" + Rst.Fields(24) + "' and code='000100000' and sno='00003' and subtype='XS'")
                              ElseIf C + f = 11 Then
                                'If mClm = "" Or mClm <> "000100000" Then
                                    asondate = Format(Rst.Fields(0).Value, "DD-MMM-YYYY")
                                    sqlstring = "Select isnull(round(sum(Case When Itemmaster.Unit = 'Kgs' Then Abs(QtyExc) else 0 End),0),0) as Qty from Stock Inner Join Itemmaster on stock.code = itemmaster.code "
                                    sqlstring = sqlstring + "where Tariff = '" & CmbCode.Text & "' And DocDate= '" + asondate + "' And Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And  Srl ='" + Rst.Fields(24) + "' And Subtype ='XS'"
                                    mrs4.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
                                    .Cells(R, C + f).Formula = Val(mrs4.Fields(0).Value)
                                    '.Cells(R, C + f) = "ABC"
                                    mxSales = Val(Val(mxSales) + mrs4.Fields(0).Value)
                                    mrs4.Close
                                'Else
                                '    .Cells(R, C + f).Formula = 0
                                'End If
                              ElseIf C + f = 14 Then
                                   ' .Cells(R, C + f).Formula = 0
                                   Dim mExportQty2 As String
                                   .Cells(R, C + f) = Val(rs.Fields(f).Value)
                                   mExportQty2 = Val(mExportQty2) + Val(rs.Fields(f).Value)
                              ElseIf C + f = 15 Then
                                   ' .Cells(R, C + f).Formula = 0
                                   Dim mExportAmt2 As String
                                   .Cells(R, C + f) = Val(rs.Fields(f).Value)
                                   mExportAmt2 = Val(mExportAmt2) + Val(rs.Fields(f).Value)
                              ElseIf C + f = 16 Then
                                   ' .Cells(R, C + f).Formula = 0
                                   Dim mOtherqty As String
                                   .Cells(R, C + f) = Val(rs.Fields(f).Value)
                                   mOtherqty = Val(mOtherqty) + Val(rs.Fields(f).Value)
                              ElseIf C + f = 17 Then
                                   ' .Cells(R, C + f).Formula = 0
                                   Dim mOtherAmt As String
                                   .Cells(R, C + f) = Val(rs.Fields(f).Value)
                                   mOtherAmt = Val(otherAmt) + Val(rs.Fields(f).Value)
                                    
                              ElseIf C + f = 13 Then
                                    'If mClm = "" Or mClm <> "000100000" Then
                                        mxSalesValue = Val(Val(mxSalesValue) + rs.Fields(f).Value)
                                    'Else
                                        'mxSalesValue = Val(Val(mxSalesValue) + 0)
                                    'End If
'                              ElseIf C + f = 14 Then
'                                If mClm = "000100000" Then
'                                    asondate = Format(Rst.Fields(0).Value, "DD-MMM-YYYY")
'                                    sqlstring = "Select isnull(Round(Sum(Case When Itemmaster.Unit = 'Kgs' Then Abs(QtyExc) else 0 End),0),0) as Qty from Stock Inner Join Itemmaster on stock.code = itemmaster.code "
'                                    sqlstring = sqlstring + "where Tariff = '" & CmbCode.Text & "' And DocDate= '" + asondate + "' And Branch In ('" & gBranch & "') And Left(Stock.Authorise,1) = 'A' And  Srl ='" + Rst.Fields(24) + "' And Subtype ='XS'"
'                                    mrs4.Open sqlstring, cnt, adOpenStatic, adLockReadOnly
'                                    .Cells(R, C + f).Formula = Val(mrs4.Fields(0).Value)
'                                    mxSales = Val(Val(mxSales) + mrs4.Fields(0).Value)
'                                    mrs4.Close
'                                Else
'                                    .Cells(R, C + f).Formula = 0
'                                End If
'                              ElseIf C + f = 15 Then
'                                    If mClm = "000100000" Then
'                                        mxSalesValue = Val(Val(mxSalesValue) + rs.Fields(f).Value)
'                                    Else
'                                        mxSalesValue = Val(Val(mxSalesValue) + 0)
'                                    End If
                              ElseIf C + f = 16 Then
                                    If rs.Fields("Remark") = "MP" Then
                                         mConVal = Val(mConVal) + Val(Rst.Fields(f).Value)
                                    ElseIf rs.Fields("Remark") = "IS" Then
                                        mJobissue = Val(mJobissue) + Val(Rst.Fields(f).Value)
                                    End If
                                    .Cells(R, C + f).Formula = Val(Rst.Fields(f).Value)
                              ElseIf C + f = 17 Then
                                    If rs.Fields("Remark") = "MP" Then
                                        mConVal2 = Val(mConVal2) + Val(Rst.Fields(f).Value)
                                    ElseIf rs.Fields("Remark") = "IS" Then
                                        MJobIssue2 = Val(MJobIssue2) + Val(Rst.Fields(f).Value)
                                    End If
                                    .Cells(R, C + f).Formula = Val(Rst.Fields(f).Value)
                              End If
                              Dim mTDate As String
                              If C + f = 1 Then
                                    .Cells(R, C + f).Formula = rs.Fields(f).Value
                              ElseIf C + f = 22 Then
                                        If R = 20 Then
                                            clstock = (mOpen + .Cells(R, 4).Value) - Val(.Cells(R, 8).Value + .Cells(R, 11).Value + .Cells(R, 16).Value)
                                        Else
                                            clstock = Val(.Cells(R, 2).Value + .Cells(R, 4).Value) - Val(.Cells(R, 8).Value + .Cells(R, 11).Value + .Cells(R, 16).Value + .Cells(R, 14).Value)
                                        End If
                                        .Cells(R, C + f).Formula = Val(clstock)
                                        Lfield = Val(Lfield + clstock)
                              ElseIf C + f = 23 Then
                                        If R = 20 Then
                                            ClStock2 = (mOpen2 + .Cells(R, 5).Value) - Val(.Cells(R, 9).Value + .Cells(R, 12).Value + .Cells(R, 17).Value)
                                        Else
                                            ClStock2 = Val(.Cells(R, 3).Value + .Cells(R, 5).Value) - Val(.Cells(R, 9).Value + .Cells(R, 12).Value + .Cells(R, 17).Value)
                                        End If
                                        .Cells(R, C + f).Formula = Val(Round(ClStock2, 0))
                                        Lfield2 = Val(Lfield2 + ClStock2)
                              ElseIf C + f = 18 Then
                                        .Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                              ElseIf C + f = 19 Then
                                    mBedTotal = Val(mBedTotal) + (rs.Fields(f).Value)
                                      .Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                              ElseIf C + f = 20 Then
                                    mCessTotal = Val(mCessTotal) + (rs.Fields(f).Value)
                                      .Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                              ElseIf C + f = 21 Then
                                    mSheCessTotal = Val(mSheCessTotal) + (rs.Fields(f).Value)
                                .Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                              ElseIf C + f = 6 Then
                                        If R = 20 Then
                                            .Cells(R, C + f).Formula = Val(mOpen + (.Cells(R, 4).Value))
                                            mt = Val(mOpen + (rs.Fields(3).Value))
                                        Else
                                            .Cells(R, C + f).Formula = Val(clstock + (.Cells(R, 4).Value))
                                            mt = Val(clstock + (rs.Fields(3).Value))
                                        End If
                              ElseIf C + f = 7 Then
                                        If R = 20 Then
                                            .Cells(R, C + f).Formula = Round(Val(Round(mOpen2, 0) + (rs.Fields(4).Value)), 0)
                                            mt2 = Round(Val(Round(mOpen2, 0) + (rs.Fields(4).Value)), 0)
                                        Else
                                            .Cells(R, C + f).Formula = Round(Val(ClStock2 + (rs.Fields(4).Value)), 0)
                                            mt2 = Round(Val(Round(ClStock2, 0) + (rs.Fields(4).Value)), 0)
                                        End If
                              ElseIf C + f <> 8 And C + f <> 2 And C + f <> 14 And C + f <> 4 And C + f <> 3 And C + f <> 5 Then
                                        .Cells(R, C + f).Formula = Val(rs.Fields(f).Value)
                              End If
                              oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                            'End If
               Next f
               R = R + 1
           rs.MoveNext
         Loop
         
               oSheet.Rows.Cells(R + 1, 2).Value = "Total"
               oSheet.Rows.Cells(R + 1, 4).Formula = "=sum(D20:D" & R & ")"
               oSheet.Rows.Cells(R + 1, 4).Font.Bold = True
               oSheet.Rows.Cells(R + 1, 5).Value = "=sum(E20:E" & R & ")"
               oSheet.Rows.Cells(R + 1, 5).Font.Bold = True
               oSheet.Rows.Cells(R + 1, 8).Value = "=sum(H20:H" & R & ")"
               oSheet.Rows.Cells(R + 1, 8).Font.Bold = True
               oSheet.Rows.Cells(R + 1, 9).Value = "=sum(I20:I" & R & ")"
               oSheet.Rows.Cells(R + 1, 9).Font.Bold = True
               oSheet.Rows.Cells(R + 1, 10).Value = "=sum(J20:J" & R & ")"
               oSheet.Rows.Cells(R + 1, 10).Font.Bold = True
               
               oSheet.Rows.Cells(R + 1, 11).Value = "=sum(K20:K" & R & ")"
               oSheet.Rows.Cells(R + 1, 11).Font.Bold = True
               oSheet.Rows.Cells(R + 1, 12).Value = "=sum(L20:L" & R & ")"
               oSheet.Rows.Cells(R + 1, 12).Font.Bold = True
               
               oSheet.Rows.Cells(R + 1, 13).Value = "=sum(M20:M" & R & ")"
               oSheet.Rows.Cells(R + 1, 13).Font.Bold = True
               
               oSheet.Rows.Cells(R + 1, 14).Value = "=sum(N20:N" & R & ")"
               oSheet.Rows.Cells(R + 1, 14).Font.Bold = True
               
               oSheet.Rows.Cells(R + 1, 15).Value = "=sum(O20:O" & R & ")"
               oSheet.Rows.Cells(R + 1, 15).Font.Bold = True
               
               oSheet.Rows.Cells(R + 1, 16).Value = "=sum(P20:P" & R & ")"
               oSheet.Rows.Cells(R + 1, 16).Font.Bold = True
               oSheet.Rows.Cells(R + 1, 17).Value = "=sum(Q20:Q" & R & ")"
               oSheet.Rows.Cells(R + 1, 17).Font.Bold = True
               
               oSheet.Rows.Cells(R + 1, 19).Value = Val(mBedTotal)
               oSheet.Rows.Cells(R + 1, 19).Font.Bold = True
               oSheet.Rows.Cells(R + 1, 20).Value = Val(mCessTotal)
               oSheet.Rows.Cells(R + 1, 20).Font.Bold = True
               oSheet.Rows.Cells(R + 1, 21).Value = Val(mSheCessTotal)
               oSheet.Rows.Cells(R + 1, 21).Font.Bold = True
               
               oSheet.range("O1:O1000").ColumnWidth = 10.43
            
               
               
               R = R + 2
               
'               oSheet.Rows.Cells(R, 1) = "Abstract"
'               oSheet.Rows.Cells(R, 3) = "Kgs"
'               oSheet.Rows.Cells(R, 4) = "Nos"
'               oSheet.Rows.Cells(R, 1).Font.Bold = True
'               oSheet.Rows.Cells(R + 1, 1) = "Opening Balance"
'               oSheet.Rows.Cells(R + 1, 3) = Val(mOpen)
'               oSheet.Rows.Cells(R + 1, 4) = Val(mOpen2)
'               oSheet.Rows.Cells(R + 2, 1) = "Manufacturing (+)"
'               oSheet.Rows.Cells(R + 2, 3) = Val(mMfg)
'               oSheet.Rows.Cells(R + 2, 4) = Val(mMfg2)
'               oSheet.Rows.Cells(R + 3, 1) = "Jobwork Received (+)"
'               oSheet.Rows.Cells(R + 3, 3) = Val(mJobrec)
'               oSheet.Rows.Cells(R + 3, 4) = Val(mJobrec2)
'               oSheet.Rows.Cells(R + 4, 1) = "Total"
'               oSheet.Rows.Cells(R + 4, 3) = Val(mOpen) + Val(sfield)
'               oSheet.Rows.Cells(R + 4, 4) = Val(mOpen2) + Val(sfield2)
'               oSheet.Rows.Cells(R + 5, 1) = "Sales (-)"
'               oSheet.Rows.Cells(R + 5, 3) = Val(mHSales) + Val(mxSales)
'               oSheet.Rows.Cells(R + 5, 4) = Val(mHSales2) + Val(mxSales2)
'               oSheet.Rows.Cells(R + 6, 1) = "Consumption(-)"
'               oSheet.Rows.Cells(R + 6, 3) = Val(mConVal)
'               oSheet.Rows.Cells(R + 6, 4) = Val(mConVal2)
'               oSheet.Rows.Cells(R + 7, 1) = "Jobwork Issue (-)"
'               oSheet.Rows.Cells(R + 7, 3) = Val(mJobissue)
'               oSheet.Rows.Cells(R + 7, 4) = Val(MJobIssue2)
               oSheet.Rows.Cells(R + 1, 1).Font.Bold = True
               oSheet.Rows.Cells(R + 1, 3).Font.Bold = True
               oSheet.Rows.Cells(R + 1, 4).Font.Bold = True
               oSheet.Rows.Cells(R + 4, 1).Font.Bold = True
               oSheet.Rows.Cells(R + 4, 3).Font.Bold = True
               oSheet.Rows.Cells(R + 4, 4).Font.Bold = True
               
               'oSheet.Rows.Cells(R + 8, 1) = "Closing Balance"
               'oSheet.Rows.Cells(R + 8, 3) = Val(Val(mOpen) + Val(sfield)) - Val(Val(mHSales) + Val(mxSales) + Val(mConVal) + Val(mJobissue))
               'oSheet.Rows.Cells(R + 8, 4) = Val(Val(mOpen2) + Val(sfield2)) - Val(Val(mHSales2) + Val(mxSales2) + Val(mConVal2) + Val(MJobIssue2))
               oSheet.Rows.Cells(R + 8, 1).Font.Bold = True
               oSheet.Rows.Cells(R + 8, 3).Font.Bold = True
               oSheet.Rows.Cells(R + 8, 4).Font.Bold = True
               
ElseIf obrg23c2.Value = True Then
       R = 19
       oSheet.Rows.Cells(R, 1) = " "
       oSheet.Rows.Cells(R, 2) = "Opening Balance"
       If ChkTfat.Value = True Then
            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000009995'),0) + isnull(sum(debit-credit),0) as Opening from ledger where Branch = '" + gBranch + "' And code='000009995' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 3).Formula = Val(mRs!Opening)
            mOBedTotal = Val(mRs!Opening)
            mRs.Close
       Else
            mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where Branch = '" + gBranch + "' And Yearcode = '00100000000' And Code='000009995')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000009995' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 3).Formula = Val(mRs!Opening)
            mOBedTotal = Val(mRs!Opening)
            mRs.Close
       End If
       If ChkTfat.Value = True Then
            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000009988'),0) + isnull(sum(debit-credit),0) as Opening from ledger where  branch = '" + gBranch + "' And code='000009988' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 4).Formula = Val(mRs!Opening)
            mOADCtotal = Val(mRs!Opening)
            mRs.Close
       Else
            mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where  Branch = '" + gBranch + "' And Yearcode = '00100000000' And Code='000009988')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000009988' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 4).Formula = Val(mRs!Opening)
            mOADCtotal = Val(mRs!Opening)
            mRs.Close
       End If
       If ChkTfat.Value = True Then
            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000009971'),0)+ isnull(sum(debit-credit),0) as Opening from ledger where Branch = '" + gBranch + "' And code='000009971' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' "
            oSheet.Rows.Cells(R, 5).Formula = Val(mRs!Opening)
            mOCessTotal = Val(mRs!Opening)
            mRs.Close
       Else
            mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where  Branch = '" + gBranch + "' And Yearcode = '00100000000' And Code='000009971')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000009971' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 5).Formula = Val(mRs!Opening)
            mOCessTotal = Val(mRs!Opening)
            mRs.Close
       End If
       If ChkTfat.Value = True Then
            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000009972'),0)+isnull(sum(debit-credit),0) as Opening from ledger where Branch = '" + gBranch + "' And code='000009972' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 6).Formula = Val(mRs!Opening)
            mOShecesstotal = Val(mRs!Opening)
            mRs.Close
       Else
            mRs.Open "Select (Select Isnull(Sum(Opening),0) From Lastyearbal where  Branch = '" + gBranch + "' And Yearcode = '00100000000' And Code='000009972')+ Isnull(Sum(Debit-Credit),0) as Opening  from ledger where code='000009972' and Branch = '" + gBranch + "' And  docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
            oSheet.Rows.Cells(R, 6).Formula = Val(mRs!Opening)
            mOShecesstotal = Val(mRs!Opening)
            mRs.Close
       End If
            oSheet.Rows.Cells(R, 26) = CStr(Val(Val(oSheet.Rows.Cells(R, 3).Value) + Val(oSheet.Rows.Cells(R, 15).Value)) - Val(oSheet.Rows.Cells(R, 22).Value))
            oSheet.Rows.Cells(R, 27) = CStr(Val(Val(oSheet.Rows.Cells(R, 4).Value) + Val(oSheet.Rows.Cells(R, 16).Value)) - Val((oSheet.Rows.Cells(R, 23).Value)))
            oSheet.Rows.Cells(R, 28) = CStr(Val(Val(oSheet.Rows.Cells(R, 5).Value) + Val(oSheet.Rows.Cells(R, 17).Value)) - Val(oSheet.Rows.Cells(R, 24).Value))
            oSheet.Rows.Cells(R, 29) = CStr(Val(Val(oSheet.Rows.Cells(R, 6).Value) + Val(oSheet.Rows.Cells(R, 18).Value)) - Val(oSheet.Rows.Cells(R, 25).Value))
        
        'Modify By Ritesh for 50% Capital Excise
        
        If Month(DTPSDate.Value) = "4" Then
            R = R + 1
            oSheet.Rows.Cells(R, 1) = " "
            oSheet.Rows.Cells(R, 2) = "Last year's 50% Balance"
                If ChkTfat.Value = True Then
        '            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000009995'),0) + isnull(sum(debit-credit),0) as Opening from ledger where Branch = '" + gBranch + "' And code='000009995' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
        '            oSheet.Rows.Cells(R, 3).Formula = Val(mRs!Opening)
        '            mOBedTotal = Val(mRs!Opening)
        '            mRs.Close
               Else
                    mRs.Open "Select (select isnull(sum(opening),0) from LastYearBal where code=ledger.code and branch=ledger.branch)+isnull(sum(debit-credit),0) as Opening from ledger where code='000009973' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' group by ledger.code,ledger.branch"
                    oSheet.Rows.Cells(R, 3).Formula = Val(mRs!Opening)
                    mOBedTotal = mOBedTotal + Val(mRs!Opening)
                    mRs.Close
               End If
               If ChkTfat.Value = True Then
        '            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000009988'),0) + isnull(sum(debit-credit),0) as Opening from ledger where  branch = '" + gBranch + "' And code='000009988' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
        '            oSheet.Rows.Cells(R, 4).Formula = Val(mRs!Opening)
        '            mOADCtotal = Val(mRs!Opening)
        '            mRs.Close
               Else
                    mRs.Open "Select (select isnull(sum(opening),0) from LastYearBal where code=ledger.code and branch=ledger.branch)+isnull(sum(debit-credit),0) as Opening from ledger where (code='075101956' or Code = '000100011') and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' group by ledger.code,ledger.branch"
                    oSheet.Rows.Cells(R, 4).Formula = Val(mRs!Opening)
                    mOADCtotal = mOADCtotal + Val(mRs!Opening)
                    mRs.Close
               End If
               If ChkTfat.Value = True Then
        '            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000009971'),0)+ isnull(sum(debit-credit),0) as Opening from ledger where Branch = '" + gBranch + "' And code='000009971' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' "
        '            oSheet.Rows.Cells(R, 5).Formula = Val(mRs!Opening)
        '            mOCessTotal = Val(mRs!Opening)
        '            mRs.Close
               Else
                    mRs.Open "Select (select isnull(sum(opening),0) from LastYearBal where code=ledger.code and branch=ledger.branch)+isnull(sum(debit-credit),0) as Opening from ledger where code='000009975'  and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' group by ledger.code,ledger.branch"
                    oSheet.Rows.Cells(R, 5).Formula = Val(mRs!Opening)
                    mOCessTotal = mOCessTotal + Val(mRs!Opening)
                    mRs.Close
               End If
               If ChkTfat.Value = True Then
        '            mRs.Open "Select Isnull((Select Sum(Opening) as mBal from Master where Branch in ('" + gBranch + "') And Code='000009972'),0)+isnull(sum(debit-credit),0) as Opening from ledger where Branch = '" + gBranch + "' And code='000009972' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
        '            oSheet.Rows.Cells(R, 6).Formula = Val(mRs!Opening)
        '            mOShecesstotal = Val(mRs!Opening)
        '            mRs.Close
               Else
                    mRs.Open "Select (select isnull(sum(opening),0) from LastYearBal where code=ledger.code and branch=ledger.branch)+isnull(sum(debit-credit),0) as Opening from ledger where code='000009974'  and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' group by ledger.code,ledger.branch"
                    oSheet.Rows.Cells(R, 6).Formula = Val(mRs!Opening)
                    mOShecesstotal = mOShecesstotal + Val(mRs!Opening)
                    mRs.Close
               End If
               
               oSheet.Rows.Cells(R, 26) = Val(oSheet.Rows.Cells(R - 1, 26).Value) + (Val(Val(oSheet.Rows.Cells(R, 3).Value) + Val(oSheet.Rows.Cells(R, 15).Value)) - Val(oSheet.Rows.Cells(R, 22).Value))
               oSheet.Rows.Cells(R, 27) = Val(oSheet.Rows.Cells(R - 1, 27).Value) + CStr(Val(Val(oSheet.Rows.Cells(R, 4).Value) + Val(oSheet.Rows.Cells(R, 16).Value)) - Val((oSheet.Rows.Cells(R, 23).Value)))
               oSheet.Rows.Cells(R, 28) = Val(oSheet.Rows.Cells(R - 1, 28).Value) + CStr(Val(Val(oSheet.Rows.Cells(R, 5).Value) + Val(oSheet.Rows.Cells(R, 17).Value)) - Val(oSheet.Rows.Cells(R, 24).Value))
               oSheet.Rows.Cells(R, 29) = Val(oSheet.Rows.Cells(R - 1, 29).Value) + CStr(Val(Val(oSheet.Rows.Cells(R, 6).Value) + Val(oSheet.Rows.Cells(R, 18).Value)) - Val(oSheet.Rows.Cells(R, 25).Value))
        End If
        R = R + 1
        C = 1
        'rs.MoveFirst
        'a = rs.RecordCount
    Do While rs.EOF <> True
        For f = 0 To rs.Fields.Count - 1
            If rs.Fields(3) <> "" Then
                mcode = FindValue("Select Code From Master Where Name = '" + rs.Fields(3) + "'")
            ElseIf rs.Fields(16) <> "" Then
                 mcode = FindValue("Select Code From Master Where Name = '" + rs.Fields(16) + "'")
            End If
            If C + f = 1 Then
                 If R <> 19 Then
                    oSheet.Rows.Cells(R, C + f) = R - 20 'rs.Fields(0).Value
                 Else
                    oSheet.Rows.Cells(R, C + f) = " "
                 End If
            ElseIf C + f = 2 Then
                 oSheet.Rows.Cells(R, C + f) = rs.Fields(f).Value
            ElseIf C + f = 3 Or C + f = 4 Or C + f = 5 Or C + f = 6 Then
                  If ChkTfat.Value <> True Then
                   If R = 20 Then
                      If C + f = 3 Then
                            'mRs.Open "Select isnull(sum(debit-credit),0) as Opening from ledger where code='000009995' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
                            mRs.Open "Select (select isnull(sum(opening),0) from LastYearBal where code=ledger.code and branch=ledger.branch)+isnull(sum(debit-credit),0) as Opening from ledger where code='000009995' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' group by ledger.code,ledger.branch"
                            oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                            mRs.Close
                      ElseIf C + f = 4 Then
                            'mRs.Open " select Isnull(sum(debit-credit),0) as Opening from ledger where code='000009988' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Branch = '" + gBranch + "' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
                            mRs.Open "Select (select isnull(sum(opening),0) from LastYearBal where code=ledger.code and branch=ledger.branch)+isnull(sum(debit-credit),0) as Opening from ledger where code='000009988' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' group by ledger.code,ledger.branch"
                            
                            oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                            mRs.Close
                      ElseIf C + f = 5 Then
                            'mRs.Open " select Isnull(sum(debit-credit),0) as Opening from ledger where code='000009971' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Branch = '" + gBranch + "' And Left(Authorise,1)= 'A'"
                            mRs.Open "Select (select isnull(sum(opening),0) from LastYearBal where code=ledger.code and branch=ledger.branch)+isnull(sum(debit-credit),0) as Opening from ledger where code='000009971' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' group by ledger.code,ledger.branch"
                            oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                            mRs.Close
                      ElseIf C + f = 6 Then
                            'mRs.Open " select isnull(sum(debit-credit),0) as Opening from ledger where code='000009972' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Branch = '" + gBranch + "' And Left(Authorise,1)= 'A'"
                            mRs.Open "Select (select isnull(sum(opening),0) from LastYearBal where code=ledger.code and branch=ledger.branch)+isnull(sum(debit-credit),0) as Opening from ledger where code='000009972' and docdate < '" & Format(CDate(DTPSDate.Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A' group by ledger.code,ledger.branch"
                            oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                            mRs.Close
                      End If
                  Else
                      If C + f = 3 Then
                            'oSheet.Rows.Cells(R, C + f).Formula = CStr(Val(Val(oSheet.Rows.Cells(R - 1, 3).Value) + Val(oSheet.Rows.Cells(R - 1, 15).Value)) - Val(oSheet.Rows.Cells(R - 1, 22).Value))
                            oSheet.Rows.Cells(R, C + f).Formula = CStr(Val(Val(oSheet.Rows.Cells(R - 1, 26).Value)))
                      ElseIf C + f = 4 Then
                            'oSheet.Rows.Cells(R, C + f).Formula = Val((Val(oSheet.Rows.Cells(R - 1, 4).Value) + Val(oSheet.Rows.Cells(R - 1, 16).Value)) - Val((oSheet.Rows.Cells(R - 1, 23).Value)))
                            oSheet.Rows.Cells(R, C + f).Formula = CStr(Val(Val(oSheet.Rows.Cells(R - 1, 27).Value)))
                      ElseIf C + f = 5 Then
                            'oSheet.Rows.Cells(R, C + f).Formula = (Val(oSheet.Rows.Cells(R - 1, 5).Value) + Val(oSheet.Rows.Cells(R - 1, 17).Value)) - Val(oSheet.Rows.Cells(R - 1, 24).Value)
                            oSheet.Rows.Cells(R, C + f).Formula = CStr(Val(Val(oSheet.Rows.Cells(R - 1, 28).Value)))
                      ElseIf C + f = 6 Then
                            'oSheet.Rows.Cells(R, C + f).Formula = (Val(oSheet.Rows.Cells(R - 1, 6).Value) + Val(oSheet.Rows.Cells(R - 1, 18).Value)) - Val(oSheet.Rows.Cells(R - 1, 25).Value)
                            oSheet.Rows.Cells(R, C + f).Formula = CStr(Val(Val(oSheet.Rows.Cells(R - 1, 29).Value)))
                      End If
                   End If
                  Else
                  'ERP
                   If R = 20 Then
                      If C + f = 3 Then
                            mRs.Open "Select isnull(sum(debit-credit),0) as Opening from ledger where code='000009995' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Branch = '" + gBranch + "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
                            oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                            mRs.Close
                      ElseIf C + f = 4 Then
                            mRs.Open " select Isnull(sum(debit-credit),0) as Opening from ledger where code='000009988' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Branch = '" + gBranch + "' And Ledger.MainType<>'PV' And Left(Authorise,1)= 'A'"
                            oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                            mRs.Close
                      ElseIf C + f = 5 Then
                            mRs.Open " select Isnull(sum(debit-credit),0) as Opening from ledger where code='000009971' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Branch = '" + gBranch + "' And Left(Authorise,1)= 'A'"
                            oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                            mRs.Close
                      ElseIf C + f = 6 Then
                            mRs.Open " select isnull(sum(debit-credit),0) as Opening from ledger where code='000009972' and docdate < '" & Format(CDate(rs.Fields(1).Value), "dd-mmm-yyyy") & "' And Ledger.MainType<>'MV' And Ledger.MainType<>'PV' And Branch = '" + gBranch + "' And Left(Authorise,1)= 'A'"
                            oSheet.Rows.Cells(R, C + f).Formula = mRs!Opening
                            mRs.Close
                      End If
                   Else
                      If C + f = 3 Then
                            oSheet.Rows.Cells(R, C + f).Formula = mBedTotal
                      ElseIf C + f = 4 Then
                            oSheet.Rows.Cells(R, C + f).Formula = mADCTotal
                      ElseIf C + f = 5 Then
                            oSheet.Rows.Cells(R, C + f).Formula = mCessTotal
                      ElseIf C + f = 6 Then
                            oSheet.Rows.Cells(R, C + f).Formula = mSheCessTotal
                      End If
                   End If
                End If
            ElseIf C + f = 10 Then
                 If rs.Fields(3) <> "" Then
                    ECCNo = FindValue("Select ECCNo from ExciseDetails where code = '" + mcode + "' And Branch = '" + gBranch + "'")
                    oSheet.Rows.Cells(R, C + f) = ECCNo
                 Else
                    oSheet.Rows.Cells(R, C + f) = ""
                 End If
            ElseIf C + f = 19 Then
                 oSheet.Rows.Cells(R, C + f) = rs.Fields(f).Value
            ElseIf C + f = 7 Then
                If rs.Fields(3).Value = "" Then
                    oSheet.Rows.Cells(R, C + f) = rs.Fields(16).Value
                Else
                    oSheet.Rows.Cells(R, C + f) = rs.Fields(3).Value
                End If
            ElseIf C + f = 8 Then
            ElseIf C + f = 9 Then
                 oSheet.Rows.Cells(R, C + f) = rs.Fields(4).Value
            ElseIf C + f = 11 Then
                Dim range As String
              If rs.Fields(3) <> "" Then
                range = FindValue("Select range   From ExciseDetails Where Code = '" + mcode + "'")
                Div = FindValue("Select Div   From ExciseDetails Where Code = '" + mcode + "'")
                oSheet.Rows.Cells(R, C + f) = range + "-" + Div
              Else
                oSheet.Rows.Cells(R, C + f) = ""
              End If
            ElseIf C + f = 12 Then
                oSheet.Rows.Cells(R, C + f) = ""
            ElseIf C + f = 13 Then
                oSheet.Rows.Cells(R, C + f) = Val(IsNull(rs.Fields(9).Value))
            ElseIf C + f = 14 Then
                oSheet.Rows.Cells(R, C + f) = Val(IsNull(rs.Fields(10).Value))
            ElseIf C + f = 15 Then
                'oSheet.Rows.Cells(R, C + f) = IIf(Val(Round(Val((Val(rs.Fields(11).Value) / 2)), 0)) = 0, 0, Val(Round(Val((Val(rs.Fields(11).Value) / 2)), 0)))
                oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(11).Value)
                CBedTotal = CBedTotal + Val(rs.Fields(11).Value)
            ElseIf C + f = 16 Then
                oSheet.Rows.Cells(R, C + f) = Val(Round(Val(Val(rs.Fields(26).Value)), 0))
                CADCTotal = CADCTotal + Val(Round(Val(Val(rs.Fields(26).Value)), 0))
            ElseIf C + f = 17 Then
                'oSheet.Rows.Cells(R, C + f) = IIf(Val(Round(Val(Val(rs.Fields(12).Value) / 2), 0)) = 0, 0, Val(Round(Val(Val(rs.Fields(12).Value) / 2), 0)))
                oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(12).Value)
                CCessTotal = CCessTotal + Val(rs.Fields(12).Value)
            ElseIf C + f = 18 Then
                'oSheet.Rows.Cells(R, C + f) = IIf(Val(Round(Val(Val(rs.Fields(13).Value) / 2), 0)) = 0, 0, Val(Round(Val(Val(rs.Fields(13).Value) / 2), 0)))
                oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(13).Value)
                CShecessTotal = CShecessTotal + Val(rs.Fields(13).Value)
            ElseIf C + f = 19 Then
                oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(17).Value)
            ElseIf C + f = 20 Then
                oSheet.Rows.Cells(R, C + f) = ""
            ElseIf C + f = 21 Then
                If rs.Fields(16) <> "" Then
                    ECCNo = FindValue("Select ECCno From ExciseDetails Where Code = '" + mcode + "'")
                    oSheet.Rows.Cells(R, C + f) = ECCNo
                Else
                    oSheet.Rows.Cells(R, C + f) = ""
                End If
            ElseIf C + f = 22 Then
                'Dim ADate As String
                'If ADate <> rs.Fields(1).Value Then
                '    ADate = rs.Fields(1).Value
                    oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(22).Value)
                    mBedTotal = mBedTotal + Val(rs.Fields(22).Value)
                'Else
                '    oSheet.Rows.Cells(R, C + f) = 0
                'End If
            ElseIf C + f = 23 Then
                'Dim ADate1 As String
                'If ADate1 <> rs.Fields(1).Value Then
                'ADate1 = rs.Fields(1).Value
                    oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(23).Value)
                    mADCTotal = mADCTotal + Val(rs.Fields(23).Value)
                'Else
                '    oSheet.Rows.Cells(R, C + f) = 0
                'End If
            ElseIf C + f = 24 Then
                'Dim ADate2 As String
                'If ADate2 <> rs.Fields(1).Value Then
                'ADate2 = rs.Fields(1).Value
                    oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(24).Value)
                    mCCessTotal = mCessTotal + Val(rs.Fields(24).Value)
                'Else
                '    oSheet.Rows.Cells(R, C + f) = 0
                'End If
            ElseIf C + f = 25 Then
                'Dim ADate3 As String
                'If ADate3 <> rs.Fields(1).Value Then
                'ADate3 = rs.Fields(1).Value
                    oSheet.Rows.Cells(R, C + f) = Val(rs.Fields(25).Value)
                    mSheCessTotal = mSheCessTotal + Val(rs.Fields(25).Value)
                'Else
                '    oSheet.Rows.Cells(R, C + f) = 0
                'End If
            ElseIf C + f = 26 Then
                oSheet.Rows.Cells(R, C + f) = 0
            ElseIf C + f = 28 Then
                oSheet.Rows.Cells(R, C + f) = 0
            ElseIf C + f = 29 Then
                oSheet.Rows.Cells(R, C + f) = 0
            ElseIf C + f = 30 Then
                oSheet.Rows.Cells(R, C + f) = ""
            Else
                oSheet.Rows.Cells(R, C + f) = rs.Fields(f).Value
            End If
            
            oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 26).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 27).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 28).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 29).Borders.LineStyle = xlContinuous
            oSheet.Cells(R, 30).Borders.LineStyle = xlContinuous
         Next f
         oSheet.Rows.Cells(R, 26) = CStr(Val(Val(oSheet.Rows.Cells(R, 3).Value) + Val(oSheet.Rows.Cells(R, 15).Value)) - Val(oSheet.Rows.Cells(R, 22).Value))
         mGBedTotal = (Val(oSheet.Rows.Cells(R, 3).Value) + Val(oSheet.Rows.Cells(R, 15).Value)) - Val(oSheet.Rows.Cells(R, 22).Value)
         mGADCTotal = Val((Val(oSheet.Rows.Cells(R, 4).Value) + Val(oSheet.Rows.Cells(R, 16).Value)) - Val((oSheet.Rows.Cells(R, 23).Value)))
         oSheet.Rows.Cells(R, 27) = IIf(mGADCTotal = 0, 0, CStr(Val(mGADCTotal)))
         oSheet.Rows.Cells(R, 28) = CStr(Val(Val(oSheet.Rows.Cells(R, 5).Value) + Val(oSheet.Rows.Cells(R, 17).Value)) - Val(oSheet.Rows.Cells(R, 24).Value))
         mGCessTotal = (Val(oSheet.Rows.Cells(R, 5).Value) + Val(oSheet.Rows.Cells(R, 17).Value)) - Val(oSheet.Rows.Cells(R, 24).Value)
         oSheet.Rows.Cells(R, 29) = (Val(oSheet.Rows.Cells(R, 6).Value) + Val(oSheet.Rows.Cells(R, 18).Value)) - Val(oSheet.Rows.Cells(R, 25).Value)
         mGSheCesstotal = (Val(oSheet.Rows.Cells(R, 6).Value) + Val(oSheet.Rows.Cells(R, 18).Value)) - Val(oSheet.Rows.Cells(R, 25).Value)
         rs.MoveNext
         R = R + 1
    Loop
        R = R + 1
        oSheet.Rows.Cells(R, 1) = "TOTAL"
        oSheet.Rows.Cells(R, 1).Font.Bold = True
        oSheet.Rows.Cells(R, 15) = Val(CBedTotal)
        oSheet.Rows.Cells(R, 16) = Val(CADCTotal)
        oSheet.Rows.Cells(R, 17) = Val(CCessTotal)
        oSheet.Rows.Cells(R, 18) = Val(CShecessTotal)
        oSheet.Rows.Cells(R, 15).Font.Bold = True
        oSheet.Rows.Cells(R, 16).Font.Bold = True
        oSheet.Rows.Cells(R, 17).Font.Bold = True
        oSheet.Rows.Cells(R, 18).Font.Bold = True
        R = R + 2
'        oSheet.Rows.Cells(R, 1) = "Abstract"
'        oSheet.Rows.Cells(R, 1).Font.Bold = True
'        oSheet.Rows.Cells(R, 3) = "Excise"
'        oSheet.Rows.Cells(R, 3).Font.Bold = True
'        oSheet.Rows.Cells(R, 4) = "Ed.Cess"
'        oSheet.Rows.Cells(R, 4).Font.Bold = True
'        oSheet.Rows.Cells(R, 5) = "S.H.E.Cess"
'        oSheet.Rows.Cells(R, 5).Font.Bold = True
'        oSheet.Rows.Cells(R, 6) = "ADC "
'        oSheet.Rows.Cells(R, 6).Font.Bold = True
'        'For Opening Total
'        oSheet.Rows.Cells(R + 1, 1) = "Opening Balance"
'        oSheet.Rows.Cells(R + 1, 3) = Val(mOBedTotal)
'        oSheet.Rows.Cells(R + 1, 4) = Val(mOCessTotal)
'        oSheet.Rows.Cells(R + 1, 5) = Val(mOShecesstotal)
'        oSheet.Rows.Cells(R + 1, 6) = Val(mOADCtotal)
'        'For Input credit total print
'        oSheet.Rows.Cells(R + 2, 1) = "Input Credit Excise"
'        oSheet.Rows.Cells(R + 2, 3) = Val(CBedTotal)
'        oSheet.Rows.Cells(R + 2, 4) = Val(CCessTotal)
'        oSheet.Rows.Cells(R + 2, 5) = Val(CShecessTotal)
'        oSheet.Rows.Cells(R + 2, 6) = Val(CADCTotal)
'        'For input Ser tax
'        oSheet.Rows.Cells(R + 3, 1) = "Input Credit S.tax"
'        oSheet.Rows.Cells(R + 3, 3) = 0
'        oSheet.Rows.Cells(R + 3, 4) = 0
'        oSheet.Rows.Cells(R + 3, 5) = 0
'        oSheet.Rows.Cells(R + 3, 6) = 0
'        'total Input Credit
'        oSheet.Rows.Cells(R + 4, 1) = "Total Input Credit"
'        oSheet.Rows.Cells(R + 4, 3) = Val(mOBedTotal) + Val(CBedTotal)
'        oSheet.Rows.Cells(R + 4, 4) = Val(mOCessTotal) + Val(CCessTotal)
'        oSheet.Rows.Cells(R + 4, 5) = Val(mOShecesstotal) + Val(CShecessTotal)
'        oSheet.Rows.Cells(R + 4, 6) = Val(mOADCtotal) + Val(CADCTotal)
'        'Total Debit
'        oSheet.Rows.Cells(R + 5, 1) = "Debit Duty"
'        oSheet.Rows.Cells(R + 5, 3) = Val(mBedTotal)
'        oSheet.Rows.Cells(R + 5, 4) = Val(mCCessTotal)
'        oSheet.Rows.Cells(R + 5, 5) = Val(mSheCessTotal)
'        oSheet.Rows.Cells(R + 5, 6) = Val(mADCTotal)
'        'Debit Duty export
'        oSheet.Rows.Cells(R + 6, 1) = "Debit Duty (Export)"
'        oSheet.Rows.Cells(R + 6, 3) = 0
'        oSheet.Rows.Cells(R + 6, 4) = 0
'        oSheet.Rows.Cells(R + 6, 5) = 0
'        oSheet.Rows.Cells(R + 6, 6) = 0
'        'Closing Balance
'        oSheet.Rows.Cells(R + 7, 1) = "Closing Balance"
'        oSheet.Rows.Cells(R + 7, 3) = Val(mGBedTotal)
'        oSheet.Rows.Cells(R + 7, 4) = Val(mGCessTotal)
'        oSheet.Rows.Cells(R + 7, 5) = Val(mGSheCesstotal)
'        oSheet.Rows.Cells(R + 7, 6) = Val(mGADCTotal)
    End If
  End With
End Sub

Public Sub PrintAnnVIII(rs As ADODB.Recordset, TargetCell As range)
    If rs Is Nothing Then Exit Sub
    If rs.State <> adStateOpen Then Exit Sub
    If TargetCell Is Nothing Then Exit Sub
    With Application
        .ScreenUpdating = False
        .StatusBar = "Writing data from recordset..."
    End With
    With TargetCell.Cells(1, 1)
        R = .Row
        C = .Column
    End With
    
    With TargetCell.Parent
        .range(.Cells(R, C), .Cells(.Rows.Count, C + rs.Fields.Count - 1)).UnMerge
        .range(.Cells(R, C), .Cells(.Rows.Count, C + rs.Fields.Count - 1)).Clear
        On Error Resume Next
        rs.MoveFirst
        On Error GoTo 0
        With Application
            .StatusBar = False
            .ScreenUpdating = True
        End With
            R = 22
             
             Dim b As Integer
             Dim mSerial As String, mSerial1 As String, mSerial2 As String, mSerial3 As String, mSerial4 As String, mSerial5 As String
             Dim mOC As String, mOC1 As String, mOC2 As String, mOC3 As String, mOC4 As String, mOC5 As String, mOC6 As String, mOC7 As String, mOC8 As String, mOC9 As String, mOC10 As String
             
                b = 1
                Do While Not rs.EOF
                               
                    For f = 0 To rs.Fields.Count
                        If C + f = 1 Then
                                oSheet.Rows.Cells(R, C + f).Formula = Format(rs.Fields(0), "DD-MMM-YYYY")
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 2 Then
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(1)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 3 Then
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(2)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 4 Then
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(3)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 5 Then
                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(4))
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mOC1 = Val(mOC1) + Val(rs.Fields(4))
                        ElseIf C + f = 6 Then
                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(5))
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mOC2 = Val(mOC2) + Val(rs.Fields(5))
                        ElseIf C + f = 7 Then
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(6).Value
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 8 Then
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(7).Value
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 9 Then
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(8).Value
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 10 Then
                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(9).Value)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mOC3 = Val(mOC3) + Val(rs.Fields(9))
                        ElseIf C + f = 11 Then
                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(10).Value)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mOC4 = Val(mOC4) + Val(rs.Fields(10))
                        ElseIf C + f = 12 Then
                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(11).Value)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mOC5 = Val(mOC5) + Val(rs.Fields(11))
                        ElseIf C + f = 13 Then
                               oSheet.Rows.Cells(R, C + f).Formula = Format(rs.Fields(12).Value, "DD-MMM-YYYY")
                               oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 14 Then
                               oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(13).Value
                               oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 15 Then
                               oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(14).Value)
                               oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                               mOC6 = Val(mOC6) + Val(rs.Fields(14))
                        ElseIf C + f = 16 Then
                               oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(15).Value)
                               oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                               mOC7 = Val(mOC7) + Val(rs.Fields(15))
                        ElseIf C + f = 17 Then
                               oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(16).Value
                               oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 18 Then
                                oSheet.Rows.Cells(R, C + f).Formula = rs.Fields(17)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                        ElseIf C + f = 19 Then
                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(18).Value)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mOC8 = Val(mOC8) + Val(rs.Fields(18))
                        ElseIf C + f = 20 Then
                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(19).Value)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mOC9 = Val(mOC9) + Val(rs.Fields(19))
                        ElseIf C + f = 21 Then
                                oSheet.Rows.Cells(R, C + f).Formula = Val(rs.Fields(20).Value)
                                oSheet.Cells(R, C + f).Borders.LineStyle = xlContinuous
                                mOC10 = Val(mOC10) + Val(rs.Fields(20))
                        End If
                    Next f
                                        
                    If oSheet.Rows.Cells(R, 3).Value = "" Then
                        a = a
                    Else
                        a = a + 1
                    End If
                    R = R + 1
                    rs.MoveNext
                Loop
                
                oSheet.Rows.Cells(R + 1, 3).Value = "Total"
                oSheet.Rows.Cells(R + 1, 3).Font.Bold = True
                oSheet.Rows.Cells(R + 1, 5).Value = Val(mOC1)
                oSheet.Rows.Cells(R + 1, 5).Font.Bold = True
                oSheet.Rows.Cells(R + 1, 6).Value = Val(mOC2)
                oSheet.Rows.Cells(R + 1, 6).Font.Bold = True
                oSheet.Rows.Cells(R + 1, 10).Value = Val(mOC3)
                oSheet.Rows.Cells(R + 1, 10).Font.Bold = True
                oSheet.Rows.Cells(R + 1, 11).Value = Val(mOC4)
                oSheet.Rows.Cells(R + 1, 11).Font.Bold = True
                oSheet.Rows.Cells(R + 1, 12).Value = Val(mOC5)
                oSheet.Rows.Cells(R + 1, 12).Font.Bold = True
                oSheet.Rows.Cells(R + 1, 15).Value = Val(mOC6)
                oSheet.Rows.Cells(R + 1, 15).Font.Bold = True
                oSheet.Rows.Cells(R + 1, 16).Value = Val(mOC7)
                oSheet.Rows.Cells(R + 1, 16).Font.Bold = True
                oSheet.Rows.Cells(R + 1, 19).Value = Val(mOC8)
                oSheet.Rows.Cells(R + 1, 19).Font.Bold = True
                oSheet.Rows.Cells(R + 1, 20).Value = Val(mOC9)
                oSheet.Rows.Cells(R + 1, 20).Font.Bold = True
                oSheet.Rows.Cells(R + 1, 21).Value = Val(mOC10)
                oSheet.Rows.Cells(R + 1, 21).Font.Bold = True
                
         End With
End Sub



