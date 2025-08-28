VERSION 5.00
Begin VB.Form FrmPayroll 
   BackColor       =   &H0085FAF1&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Payroll Gateway"
   ClientHeight    =   4770
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   8400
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
   ScaleHeight     =   4770
   ScaleWidth      =   8400
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrameMain 
      BackColor       =   &H0085FAF1&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   3255
      Left            =   1680
      TabIndex        =   0
      Top             =   720
      Width           =   4455
      Begin VB.CommandButton cmdPayroll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Employee Leave GatePass Entry"
         Height          =   855
         Index           =   4
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "PayrollGatePass.Exe"
         Top             =   2280
         Width           =   1935
      End
      Begin VB.CommandButton cmdPayroll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Monthly Salary Entry"
         Height          =   855
         Index           =   3
         Left            =   2520
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Salary Entry.Exe"
         Top             =   1200
         Width           =   1935
      End
      Begin VB.CommandButton cmdPayroll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Employee Wise Allow Deduction Setup"
         Height          =   855
         Index           =   2
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "EmployeeWiseAllowanceDeduction.Exe"
         Top             =   1200
         Width           =   1935
      End
      Begin VB.CommandButton cmdPayroll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Master Setup"
         Height          =   855
         Index           =   1
         Left            =   2520
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "TFATPayCheck69.Exe"
         Top             =   0
         Width           =   1935
      End
      Begin VB.CommandButton cmdPayroll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Pick Time From BioMatrix Machine"
         Height          =   855
         Index           =   0
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "PickDataFromBiomatrix.Exe"
         Top             =   0
         Width           =   1935
      End
   End
End
Attribute VB_Name = "FrmPayroll"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    '

Private Sub Form_Activate()
    'FrameMain.Top = (Me.Height - FrameMain.Height) / 2
    'FrameMain.Left = (Me.Width - FrameMain.Width) / 2
End Sub

Private Sub cmdPayroll_Click(Index As Integer)
    
    On Error GoTo merror
    If Dir(App.Path + "\" + cmdPayroll(Index).ToolTipText) = "" Then
        MsgBox App.Path + "\" + cmdPayroll(Index).ToolTipText + " exe not found", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Shell App.Path + "\" + cmdPayroll(Index).ToolTipText, vbHide
merror:
    If Err.Number <> 0 Then MsgBox Err.Description
    
End Sub
