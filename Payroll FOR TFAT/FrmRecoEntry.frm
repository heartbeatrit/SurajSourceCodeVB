VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{4FA875B7-EC86-11D4-91BA-000021F158E4}#1.0#0"; "NumberC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmRecoEntry 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0FFFF&
   ClientHeight    =   9135
   ClientLeft      =   120
   ClientTop       =   120
   ClientWidth     =   12780
   ControlBox      =   0   'False
   DrawMode        =   14  'Copy Pen
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   9135
   ScaleWidth      =   12780
   Begin VB.ComboBox CmbPlant 
      BackColor       =   &H00C0C0FF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   6480
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   2160
      Width           =   2415
   End
   Begin MSComCtl2.DTPicker txtClearDate 
      Height          =   375
      Left            =   1080
      TabIndex        =   35
      Top             =   3840
      Visible         =   0   'False
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   291569665
      CurrentDate     =   43622
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Options"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   735
      Left            =   240
      TabIndex        =   28
      Top             =   1200
      Width           =   12495
      Begin VB.OptionButton OptPF 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "PF"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   5400
         TabIndex        =   6
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton OptOT 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "O.T."
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   4320
         TabIndex        =   24
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton OptMedical 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Medical Exp."
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   2640
         TabIndex        =   33
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton OptNet 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Net Payable"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   960
         TabIndex        =   3
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton OptPTax 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "P. Tax"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   6360
         TabIndex        =   32
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton OptComm 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Commission"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   7800
         TabIndex        =   31
         Top             =   240
         Width           =   1335
      End
      Begin VB.OptionButton OptGST 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "G.S.T Pay"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   9480
         TabIndex        =   30
         Top             =   240
         Width           =   1335
      End
      Begin VB.OptionButton OptDress 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Dress  Pay"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   11040
         TabIndex        =   29
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.TextBox txtChq 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   0
      TabIndex        =   27
      Top             =   2640
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton CmdPF 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "View Saved Records"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10320
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   2040
      Width           =   2175
   End
   Begin Numbers.NumberC TxtValue 
      Height          =   345
      Left            =   -600
      TabIndex        =   22
      Top             =   3960
      Visible         =   0   'False
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   609
      Decimals        =   1
      CheckRange      =   -1  'True
      HighValue       =   "99999999999"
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
      BackColor       =   16772846
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   13665
      TabIndex        =   17
      Top             =   0
      Width           =   13695
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   12240
         TabIndex        =   18
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmRecoEntry.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3869992
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Contractor to Worker Payment Entry"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808080&
         Height          =   255
         Left            =   240
         TabIndex        =   19
         Top             =   105
         Width           =   4215
      End
   End
   Begin VB.ComboBox CmbContractor 
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "FrmRecoEntry.frx":07BE
      Left            =   4560
      List            =   "FrmRecoEntry.frx":07C8
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   720
      Width           =   2895
   End
   Begin VB.ComboBox dbcMonth 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "FrmRecoEntry.frx":07D5
      Left            =   8655
      List            =   "FrmRecoEntry.frx":07FD
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   720
      Width           =   795
   End
   Begin VB.ComboBox dbcYr 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "FrmRecoEntry.frx":083D
      Left            =   10545
      List            =   "FrmRecoEntry.frx":08AD
      TabIndex        =   2
      Text            =   "Combo1"
      Top             =   720
      Width           =   1095
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   615
      Left            =   -120
      ScaleHeight     =   585
      ScaleWidth      =   13665
      TabIndex        =   7
      Top             =   8520
      Width           =   13695
      Begin VB.TextBox TxtSearch 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1680
         TabIndex        =   8
         Top             =   120
         Width           =   3255
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   11835
         TabIndex        =   20
         Top             =   80
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmRecoEntry.frx":0989
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9767098
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   10800
         TabIndex        =   21
         Top             =   80
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmRecoEntry.frx":1147
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9767098
      End
      Begin XButtons.XButton cmdDelete 
         Height          =   465
         Left            =   9720
         TabIndex        =   26
         Top             =   75
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Delete"
         Picture         =   "FrmRecoEntry.frx":1699
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   9767098
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Search Text"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   9
         Top             =   165
         Width           =   1095
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   5775
      Left            =   120
      TabIndex        =   10
      Top             =   2640
      Width           =   12375
      _ExtentX        =   21828
      _ExtentY        =   10186
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   350
      BackColorFixed  =   15919837
      BackColorBkg    =   15919837
      GridColorFixed  =   0
      GridLinesFixed  =   1
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Calibri"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton cmdRefresh 
      Height          =   465
      Left            =   9000
      TabIndex        =   5
      ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
      Top             =   2040
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Refresh"
      Picture         =   "FrmRecoEntry.frx":1CC7
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Reference Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   13043616
   End
   Begin MSComCtl2.DTPicker txtDate 
      Height          =   375
      Left            =   1080
      TabIndex        =   34
      Top             =   720
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   291569665
      CurrentDate     =   43622
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Plant"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5640
      TabIndex        =   36
      Top             =   2160
      Width           =   855
   End
   Begin VB.Label LBLPAID 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   3360
      TabIndex        =   23
      Top             =   2160
      Width           =   1815
   End
   Begin VB.Label LblNet 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "Cambria"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Left            =   1440
      TabIndex        =   16
      Top             =   2160
      Width           =   1815
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Net Total"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   15
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   240
      TabIndex        =   14
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Contractor"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   3120
      TabIndex        =   13
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Month"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   7800
      TabIndex        =   12
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Year"
      BeginProperty Font 
         Name            =   "MS Reference Sans Serif"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   9720
      TabIndex        =   11
      Top             =   720
      Width           =   615
   End
End
Attribute VB_Name = "FrmRecoEntry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancel_Click()
    txtDate.Enabled = True
    CmbContractor.Enabled = True
    dbcMonth.Enabled = True
    dbcYr.Enabled = True
    CmbPlant.Enabled = True
    Form_Load
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDelete_Click()
    Xmain.gsDbDbf.BeginTrans
    Dim z As Integer
    Dim mType As String
                
        If OptNet.Value = True Then
            mType = "Net Pay"
        ElseIf OptOT.Value = True Then
            mType = "OT"
        ElseIf OptPF.Value = True Then
            mType = "PF"
        ElseIf OptPTax.Value = True Then
            mType = "PTax"
        ElseIf OptComm.Value = True Then
            mType = "Commission"
        ElseIf OptDress.Value = True Then
            mType = "Dress"
        ElseIf OptGST.Value = True Then
            mType = "GST"
        ElseIf OptMedical.Value = True Then
            mType = "Medical"
        Else
            mType = ""
        End If
    If mType = "" Then
        MsgBox "Option not selected", vbOKOnly + vbInformation
        Exit Sub
   End If
   
    For z = 1 To GridData.Rows - 1
        GridData.Row = z
        GridData.Col = 1
'        If GridGRP.CellPicture.Type <> 0 Then
'           mGroup = mGroup + "'" + Right(GridGRP.TextMatrix(i, 1), 6) + "',"
'        End If
'    Next
'
        If GridData.CellBackColor = vbGreen Then
            Xmain.gsDbDbf.Execute "Delete From ContractorRecoEntry Where Contractor = '" + CmbContractor.Text + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Docdate ='" + Format(GridData.TextMatrix(z, 6), "DD-MMM-YYYY") + "' and empid ='" + GridData.TextMatrix(z, 1) + "' and plant='" + CmbPlant.Text + "' and type='" + mType + "'"
        'Else
        
        End If
    Next
    CmdPF_Click
    
    Xmain.gsDbDbf.CommitTrans
End Sub

Private Sub CmdPF_Click()
   If CmbContractor.Text = "" Then
        MsgBox "Contractor Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
   End If
   If dbcMonth.Text = "" Then
        MsgBox "Month Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
   End If
   If dbcYr.Text = "" Then
        MsgBox "Year Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
   End If
    
  Dim rsFind As New ADODB.Recordset, mDate As String
      On Error Resume Next
      mDate = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text) & "/" & dbcMonth.ListIndex + 1 & "/" & dbcYr.Text
Dim mType As String
                
        If OptNet.Value = True Then
            mType = "Net Pay"
        ElseIf OptOT.Value = True Then
            mType = "OT"
        ElseIf OptPF.Value = True Then
            mType = "PF"
        ElseIf OptPTax.Value = True Then
            mType = "PTax"
        ElseIf OptComm.Value = True Then
            mType = "Commission"
        ElseIf OptDress.Value = True Then
            mType = "Dress"
        ElseIf OptGST.Value = True Then
            mType = "GST"
        ElseIf OptMedical.Value = True Then
            mType = "Medical"
        End If
        
        
    If OptNet.Enabled = False Or OptOT.Enabled = False Then
        GridData.Clear
        GridData.Rows = 2
        Exit Sub
    End If
    If OptOT.Enabled = True Then
        With rsFind
            .CursorLocation = adUseClient
            .Open "Select isnull(Sum(isnull(PaidAmt,0)),0) as PaidAmt From ContractorPay Where Contractor = '" + CmbContractor.Text + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'  and type='" + mType + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .EOF = False Then
                 LblNet.Caption = Val(rsFind!Paidamt)
            Else
                LblNet.Caption = 0
            End If
            .Close
        End With
        lblPaid.Caption = FindValue("Select isnull(Sum(Paidamt),0) From ContractorRecoEntry Where Contractor='" + CmbContractor.Text + "' and mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'  and type='" + mType + "' ")
    Else
        With rsFind
            .CursorLocation = adUseClient
            .Open "Select isnull(Sum(isnull(PaidAmt,0)),0) as PaidAmt From ContractorPay Where Contractor = '" + CmbContractor.Text + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'  and type='" + mType + "' and plant='" + CmbPlant.Text + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .EOF = False Then
                 LblNet.Caption = Val(rsFind!Paidamt)
            Else
                LblNet.Caption = 0
            End If
            .Close
        End With
        lblPaid.Caption = FindValue("Select isnull(Sum(Paidamt),0) From ContractorRecoEntry Where Contractor='" + CmbContractor.Text + "' and mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'  and type='" + mType + "' and plant='" + CmbPlant.Text + "'")
    End If
    txtDate.Enabled = False
    CmbContractor.Enabled = False
    dbcMonth.Enabled = False
    dbcYr.Enabled = False
    
    
   With rsFind
        .CursorLocation = adUseClient
        .Open "Select Empid,(Select Name From Employee Where Empid = Monthly.Empid) as Name,Sum(isnull(NetSalary,0)) as NetPay,isnull((Select Top 1 sum(PaidAmt)  From ContractorRecoEntry Where Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and empid=monthly.empid and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'  and type='" + mType + "'  and plant='" + CmbPlant.Text + "'),0) as PaidAmt,0 as Pending,isnull((Select Top 1 Convert(Varchar(10),Docdate,103)  From ContractorRecoEntry Where Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and empid=monthly.empid and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'  and type='" + mType + "'  and plant='" + CmbPlant.Text + "'),'') " _
        & " as ClearDate,isnull((Select Top 1 Cheque  From ContractorRecoEntry Where Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and empid=monthly.empid and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'  and type='" + mType + "' and   plant='" + CmbPlant.Text + "'),'') as Cheque From Monthly Inner Join Addon@E ON Monthly.Empid = Addon@E.Code Where Monthly.Mondate ='" + Format(mDate, "DD-MMM-YYYY") + "' And F005='" + CmbContractor.Text + "' " _
            & " And F007 = '" + CmbPlant.Text + "' And Empid  in (Select empid From ContractorRecoEntry Where Contractor ='" + CmbContractor.Text + "' and Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "'  and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and Type='" + mType + "' and plant='" + CmbPlant.Text + "') Group By Empid ", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        If .EOF = False Then
            Set GridData.DataSource = rsFind
        Else
            Set GridData.DataSource = Nothing
            GridData.Clear
            GridData.Rows = 2
        End If
        .Close
    End With
    GridData.ColWidth(0) = 0
    GridData.ColWidth(2) = 2500
    GridData.ColWidth(5) = 0
    GridData.ColWidth(6) = 2000
End Sub

Private Sub cmdRefresh_Click()
    Dim rsFind As New ADODB.Recordset, mDate As String
    lblPaid.Caption = 0
    TxtValue.Text = ""
   If CmbPlant.Text = "" Then
        MsgBox "Plant Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
   End If
   If CmbContractor.Text = "" Then
        MsgBox "Contractor Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
   End If
   If dbcMonth.Text = "" Then
        MsgBox "Month Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
   End If
   If dbcYr.Text = "" Then
        MsgBox "Year Blank not allowed", vbOKOnly + vbInformation
        Exit Sub
   End If
   
    Dim mType As String
                
        If OptNet.Value = True Then
            mType = "Net Pay"
        ElseIf OptOT.Value = True Then
            mType = "OT"
        ElseIf OptPF.Value = True Then
            mType = "PF"
        ElseIf OptPTax.Value = True Then
            mType = "PTax"
        ElseIf OptComm.Value = True Then
            mType = "Commission"
        ElseIf OptDress.Value = True Then
            mType = "Dress"
        ElseIf OptGST.Value = True Then
            mType = "GST"
        ElseIf OptMedical.Value = True Then
            mType = "Medical"
        Else
            mType = ""
        End If
    If mType = "" Then
        MsgBox "Option not selected", vbOKOnly + vbInformation
        Exit Sub
   End If
   
   'On Error Resume Next
    mDate = XStd.LastDayOfMonth(dbcMonth.ListIndex + 1, dbcYr.Text) & "/" & dbcMonth.ListIndex + 1 & "/" & dbcYr.Text
    
    If mType = "OT" Then
        With rsFind
            .CursorLocation = adUseClient
            .Open "Select isnull(Sum(isnull(PaidAmt,0)),0) as PaidAmt From ContractorPay Where Contractor = '" + CmbContractor.Text + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and type='" + mType + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .EOF = False Then
                 LblNet.Caption = Val(rsFind!Paidamt)
            Else
                LblNet.Caption = 0
            End If
            .Close
        End With
        lblPaid.Caption = FindValue("Select isnull(Sum(Paidamt),0) From ContractorRecoEntry Where Contractor='" + CmbContractor.Text + "' and mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and Type='" + mType + "'")
    Else
    
        With rsFind
            .CursorLocation = adUseClient
            .Open "Select isnull(Sum(isnull(PaidAmt,0)),0) as PaidAmt From ContractorPay Where Contractor = '" + CmbContractor.Text + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and type='" + mType + "' and plant='" + CmbPlant.Text + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .EOF = False Then
                 LblNet.Caption = Val(rsFind!Paidamt)
            Else
                LblNet.Caption = 0
            End If
            .Close
        End With
        lblPaid.Caption = FindValue("Select isnull(Sum(Paidamt),0) From ContractorRecoEntry Where Contractor='" + CmbContractor.Text + "' and mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and Type='" + mType + "' and plant='" + CmbPlant.Text + "'")
    End If
    txtDate.Enabled = False
    CmbContractor.Enabled = False
    dbcMonth.Enabled = False
    dbcYr.Enabled = False
    CmbPlant.Enabled = False
    
    
    
    On Error Resume Next
    If OptNet.Value = True Then
        With rsFind
            .CursorLocation = adUseClient
            .Open "Select Empid,(Select Name From Employee Where Empid = Monthly.Empid) as Name,Sum(isnull(NetSalary,0)) as NetPay,isnull((Select Top 1 sum(PaidAmt)  From ContractorRecoEntry Where Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and empid=monthly.empid and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and type='" + mType + "'  and plant='" + CmbPlant.Text + "'),0) as PaidAmt,0 as Pending,isnull((Select Top 1 Convert(Varchar(10),Docdate,103)  From ContractorRecoEntry Where Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and empid=monthly.empid and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'  and type='" + mType + "'  and plant='" + CmbPlant.Text + "'),'') as ClearDate,'' as Cheque From Monthly Inner Join Addon@E ON Monthly.Empid = Addon@E.Code Where Monthly.Mondate ='" + Format(mDate, "DD-MMM-YYYY") + "' And F005='" + CmbContractor.Text + "' " _
                & " and F007 ='" + CmbPlant.Text + "'  And Empid not in (Select empid From ContractorRecoEntry Where Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "'  and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and type ='" + mType + "' and plant='" + CmbPlant.Text + "') Group By Empid ", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .EOF = False Then
                Set GridData.DataSource = rsFind
            Else
                Set GridData.DataSource = Nothing
                GridData.Clear
                GridData.Rows = 2
            End If
            .Close
        End With
    ElseIf OptOT.Value = True Then
        With rsFind
            .CursorLocation = adUseClient
            .Open "Select Empid,(Select Name From Employee Where Empid = Monthly.Empid) as Name,Sum(isnull(NetSalary,0)) as NetPay,isnull((Select Top 1 sum(PaidAmt)  From ContractorRecoEntry Where Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and empid=monthly.empid and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and type='" + mType + "' and plant='" + CmbPlant.Text + "'),0) as PaidAmt,0 as Pending,isnull((Select Top 1 Convert(Varchar(10),Docdate,103)  From ContractorRecoEntry Where Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and empid=monthly.empid and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'  and type='" + mType + "'  and plant='" + CmbPlant.Text + "'),'') as ClearDate,'' as Cheque From Monthly Inner Join Addon@E ON Monthly.Empid = Addon@E.Code Where Monthly.Mondate ='" + Format(mDate, "DD-MMM-YYYY") + "' And F005='" + CmbContractor.Text + "' " _
                & " and F007 ='" + CmbPlant.Text + "' And Empid not in (Select empid From ContractorRecoEntry Where Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "'  and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and type ='" + mType + "' and plant='" + CmbPlant.Text + "') Group By Empid ", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .EOF = False Then
                Set GridData.DataSource = rsFind
            Else
                Set GridData.DataSource = Nothing
                GridData.Clear
                GridData.Rows = 2
            End If
            .Close
        End With
    Else
        Set rsFind = Nothing
        With rsFind
            .CursorLocation = adUseClient
            .Open "Select '" + mType + "','" + mType + "' as Name,(isnull(PaidAmt,0)) as NetPay,isnull((Select Top 1 sum(PaidAmt)  From ContractorRecoEntry Where contractor='" + CmbContractor.Text + "' and   Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "'  and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and type='" + mType + "'),0) as PaidAmt,0 as Pending,isnull((Select Top 1 Convert(Varchar(10),Docdate,103)  From ContractorRecoEntry Where Contractor ='" + CmbContractor.Text + "' and  Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and  Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "'  and type='" + mType + "'),'') as ClearDate," _
            & " isnull((Select Top 1 Chqno  From ContractorRecoEntry Where contractor='" + CmbContractor.Text + "' and   Mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "'  and Docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and type='" + mType + "'),'')  as Cheque From ContractorPay Where Contractor='" + CmbContractor.Text + "' And mon='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and docdate<='" + Format(txtDate.Value, "DD-MMM-YYYY") + "' and Type='" + mType + "' and plant='" + CmbPlant.Text + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
            If .EOF = False Then
                Set GridData.DataSource = rsFind
            Else
                Set GridData.DataSource = Nothing
                GridData.Clear
                GridData.Rows = 2
            End If
            .Close
        End With
    End If
    
    GridData.ColWidth(0) = 0
    GridData.ColWidth(2) = 2500
    GridData.ColWidth(5) = 0
    GridData.ColWidth(6) = 2000
End Sub


Private Sub cmdSave_Click()
'ContractorReco (Contractor varchar(100),Mon varchar(10),Year varchar(10),Docdate datetime,NetPay Money,PaidAmt Money,Pending Money,Flag varchar(10)
    Dim mType As String
                
        If OptNet.Value = True Then
            mType = "Net Pay"
        ElseIf OptOT.Value = True Then
            mType = "OT"
        ElseIf OptPF.Value = True Then
            mType = "PF"
        ElseIf OptPTax.Value = True Then
            mType = "PTax"
        ElseIf OptComm.Value = True Then
            mType = "Commission"
        ElseIf OptDress.Value = True Then
            mType = "Dress"
        ElseIf OptGST.Value = True Then
            mType = "GST"
        ElseIf OptMedical.Value = True Then
            mType = "Medical"
        End If
    If Val(LblNet.Caption) = 0 Then
        MsgBox "Pending Amount not found", vbOKOnly + vbInformation
        Exit Sub
    End If
    Xmain.gsDbDbf.BeginTrans
        Dim rsAtten As New ADODB.Recordset
        
        For i = 1 To GridData.Rows - 1
            If Val(GridData.TextMatrix(i, 4)) <> 0 And GridData.TextMatrix(i, 6) <> "" Then
                Xmain.gsDbDbf.Execute "Delete From ContractorRecoEntry Where Plant='" + CmbPlant.Text + "' and Type='" + mType + "' and  Contractor = '" + CmbContractor.Text + "' and Mon ='" + dbcMonth.Text + "' and year='" + dbcYr.Text + "' and Docdate ='" + Format(GridData.TextMatrix(i, 6), "DD-MMM-YYYY") + "' and empid ='" + GridData.TextMatrix(i, 1) + "'"
                OpenRsAdd rsAtten, "ContractorRecoEntry", ""
                With rsAtten
                    .AddNew
                    !Mon = dbcMonth.Text
                    !Year = dbcYr.Text
                    !Docdate = Format(GridData.TextMatrix(i, 6), "DD-MMM-YYYY")
                    !Contractor = CmbContractor.Text
                    !NetPay = Val(GridData.TextMatrix(i, 3))
                    !Paidamt = Val(GridData.TextMatrix(i, 4))
                    !Pending = !NetPay - !Paidamt
                    !Empid = GridData.TextMatrix(i, 1)
                    !Flag = "c"
                    !Cheque = GridData.TextMatrix(i, 7)
                    !Type = mType
                    !Plant = CmbPlant.Text
                    .Update
                    .Close
                End With
            End If
        Next
    Xmain.gsDbDbf.CommitTrans
    MsgBox "Record Saved", vbOKOnly
    GridData.Rows = 2
    GridData.Clear
    'CmbPlant.Enabled = True
    
   ' Form_Load
End Sub

Private Sub Form_Load()
    txtDate.Value = Now
    Me.Top = 500
    Me.Height = 9420
    Me.Width = 13020
    dbcYr.Text = ""
    TxtValue.Text = ""
  Dim rsFind As New ADODB.Recordset
    
    With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F005' order by DFT", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        CmbContractor.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbContractor.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
      With rsFind
        .CursorLocation = adUseClient
        .Open "Select Distinct Dft From Addons Where Subtype='@E' And Fld ='F007' order by DFT", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        CmbPlant.Clear
        If .EOF = False Then
            .MoveFirst
            Do While .EOF = False
                CmbPlant.AddItem .Fields(0)
                .MoveNext
            Loop
        End If
        .Close
    End With
    If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorRecoEntry' ") = "" Then
              Xmain.gsDbDbf.Execute "Create Table ContractorRecoEntry (Empid varchar(10),Contractor varchar(100),Mon varchar(10),Year varchar(10),Docdate datetime,NetPay Money,PaidAmt Money,Pending Money,Flag varchar(10))"
    End If
      If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorRecoEntry' And Column_name='Cheque'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table ContractorRecoEntry Add Cheque varchar(100)"
              
              Xmain.gsDbDbf.Execute "Update ContractorRecoEntry Set Cheque =''"
    End If
     If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorRecoEntry' And Column_name='Type'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table ContractorRecoEntry Add Type varchar(100)"
              Xmain.gsDbDbf.Execute "Update ContractorRecoEntry Set Type =''"
    End If
      If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'ContractorRecoEntry' And Column_name='PLant'") = "" Then
              Xmain.gsDbDbf.Execute "Alter Table ContractorRecoEntry Add PLant varchar(100)"
              Xmain.gsDbDbf.Execute "Update ContractorRecoEntry Set PLant =''"
    End If
 GridData.Clear
 LblNet.Caption = 0
 lblPaid.Caption = 0
End Sub

Private Sub GridData_DblClick()
   Dim mrow As Integer, mCol As Integer
    mrow = GridData.RowSel
    mCol = GridData.ColSel
    GridData.Col = mCol
    GridData.Row = mrow
    If mCol = 4 Then
        If Val(lblPaid.Caption) >= Val(LblNet.Caption) Then Exit Sub
        If OptOT.Value = False Then
            'TxtValue.Text = GridData.TextMatrix(mRow, 3)
        End If
        lblPaid.Caption = Val(lblPaid.Caption) - Val(GridData.TextMatrix(GridData.Row, 4))
        TxtValue.Move GridData.Left + GridData.CellLeft, GridData.Top + GridData.CellTop, GridData.CellWidth
        TxtValue.Visible = True
        GridData.SetFocus
        TxtValue.SetFocus
        txtClearDate.Visible = False
        txtChq.Visible = False
    ElseIf mCol = 6 Then
       txtClearDate.Value = Format(txtDate.Value, "DD/MM/YYYY")
        If GridData.TextMatrix(mrow, mCol) <> "" Then TxtValue.Text = GridData.TextMatrix(mrow, mCol)
        txtClearDate.Move GridData.Left + GridData.CellLeft, GridData.Top + GridData.CellTop, GridData.CellWidth
        txtClearDate.Visible = True
        TxtValue.Visible = False
        txtChq.Visible = False
        GridData.SetFocus
        txtClearDate.SetFocus
    ElseIf mCol = 7 Then
        txtChq.Text = ""
        If GridData.TextMatrix(mrow, mCol) <> "" Then txtChq.Text = GridData.TextMatrix(mrow, mCol)
        txtChq.Move GridData.Left + GridData.CellLeft, GridData.Top + GridData.CellTop, GridData.CellWidth
        txtChq.Visible = True
        TxtValue.Visible = False
        txtClearDate.Visible = False
        
        GridData.SetFocus
        txtChq.SetFocus
    ElseIf mCol = 1 Then
        If UCase(FrmPassWord.gUser) <> "SUPER" Then Exit Sub
        GridData.RowSel = mrow
        GridData.ColSel = mCol
        If GridData.CellBackColor = vbGreen Then
            GridData.CellBackColor = vbWhite
        Else
            GridData.CellBackColor = vbGreen
        End If
    End If
End Sub

Private Sub txtChq_KeyDown(KeyCode As Integer, Shift As Integer)
 On Error GoTo mError

    If KeyCode = 38 Then
        If GridData.RowSel > 1 Then
            GridData.RowSel = GridData.RowSel - 1
            GridData.ColSel = GridData.ColSel
            txtChq.Visible = False
            GridData.TextMatrix(GridData.Row, 7) = txtChq.Text
            GridData_DblClick
        End If
    ElseIf KeyCode = 40 Then
        If GridData.RowSel < GridData.Rows - 1 Then
            GridData.RowSel = GridData.RowSel + 1
            GridData.ColSel = GridData.ColSel
            txtChq.Visible = False
            GridData.TextMatrix(GridData.Row, 7) = txtChq.Text
            GridData_DblClick
        End If
    ElseIf KeyCode = 13 Then
             If txtChq.Text <> "" Then
                    txtChq.Visible = False
                    GridData.TextMatrix(GridData.Row, 7) = txtChq.Text
                    If GridData.RowSel < GridData.Rows - 1 Then
                        GridData.RowSel = GridData.RowSel + 1
                        GridData.ColSel = GridData.ColSel
                        txtChq.Visible = False
                        'GridData.TextMatrix(GridData.Row, GridData.Col) = Format( txtClearDate.value, "DD/MM/YYYY")
                        'GridData_DblClick
                        
                    End If
            End If
    ElseIf KeyCode = 27 Then
        txtChq.Visible = False
    End If
mError:
Resume Next
End Sub

Private Sub txtClearDate_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo mError

    If KeyCode = 38 Then
        If GridData.RowSel > 1 Then
            GridData.RowSel = GridData.RowSel - 1
            GridData.ColSel = GridData.ColSel
            txtClearDate.Visible = False
            GridData.TextMatrix(GridData.Row, 6) = Format(txtClearDate.Value, "DD/MM/YYYY")
            GridData_DblClick
        End If
    ElseIf KeyCode = 40 Then
        If GridData.RowSel < GridData.Rows - 1 Then
            GridData.RowSel = GridData.RowSel + 1
            GridData.ColSel = GridData.ColSel
            txtClearDate.Visible = False
            GridData.TextMatrix(GridData.Row, 6) = Format(txtClearDate.Value, "DD/MM/YYYY")
            GridData_DblClick
        End If
    ElseIf KeyCode = 13 Then
             If txtClearDate.Value <> "" Then
                    txtClearDate.Visible = False
                    GridData.TextMatrix(GridData.Row, 6) = Format(txtClearDate.Value, "DD/MM/YYYY")
                    If GridData.RowSel < GridData.Rows - 1 Then
                        GridData.RowSel = GridData.RowSel + 1
                        GridData.ColSel = GridData.ColSel
                        txtClearDate.Visible = False
                        'GridData.TextMatrix(GridData.Row, GridData.Col) = Format( txtClearDate.value, "DD/MM/YYYY")
                        'GridData_DblClick
                        
                    End If
            End If
    ElseIf KeyCode = 27 Then
        txtClearDate.Visible = False
    End If
mError:
Resume Next
End Sub

Private Sub txtSearch_Change()
   mColSel = GridData.ColSel
    mRowSel = GridData.RowSel
    For i = GridData.FixedRows To GridData.Rows - 1
        If InStr(UCase(GridData.TextMatrix(i, mColSel)), UCase(TxtSearch.Text)) <> 0 Then
            GridData.Row = i
            GridData.Col = mColSel
            GridData.TopRow = i
            GridData.SetFocus
            Exit For
        End If
    Next
    TxtSearch.SetFocus
End Sub

Private Sub TxtValue_KeyDown(KeyCode As Integer, Shft As Integer)
    On Error GoTo mError
    If KeyCode = 38 Then
        If GridData.RowSel > 1 Then
            GridData.RowSel = GridData.RowSel - 1
            GridData.ColSel = GridData.ColSel
            TxtValue.Visible = False
            If Val(TxtValue.Text) > GridData.TextMatrix(GridData.Row, 3) Then
                GridData.TextMatrix(GridData.Row, 4) = GridData.TextMatrix(GridData.Row, 3)
            Else
                GridData.TextMatrix(GridData.Row, 4) = Val(TxtValue.Text)
            End If
            If Val(lblPaid.Caption) + Val(GridData.TextMatrix(GridData.Row, 4)) > Val(LblNet.Caption) Then
                GridData.TextMatrix(GridData.Row, 4) = Val(LblNet.Caption) - Val(lblPaid.Caption)
                lblPaid.Caption = Val(lblPaid.Caption) + Val(GridData.TextMatrix(GridData.Row, 4))
            Else
                lblPaid.Caption = Val(lblPaid.Caption) + Val(GridData.TextMatrix(GridData.Row, 4))
            End If
            GridData.TextMatrix(GridData.Row, 5) = Val(GridData.TextMatrix(GridData.Row, 3)) - Val(GridData.TextMatrix(GridData.Row, 4))
            TxtValue.Text = ""
            GridData_DblClick
        End If
    ElseIf KeyCode = 40 Then
        If GridData.RowSel < GridData.Rows - 1 Then
            GridData.RowSel = GridData.RowSel + 1
            GridData.ColSel = GridData.ColSel
            TxtValue.Visible = False
            'GridData.TextMatrix(GridData.Row, 4) = Val(TxtValue.Text)
            If Val(TxtValue.Text) > GridData.TextMatrix(GridData.Row, 3) Then
                GridData.TextMatrix(GridData.Row, 4) = GridData.TextMatrix(GridData.Row, 3)
            Else
                GridData.TextMatrix(GridData.Row, 4) = Val(TxtValue.Text)
            End If
            
            If Val(lblPaid.Caption) + Val(GridData.TextMatrix(GridData.Row, 4)) > Val(LblNet.Caption) Then
                GridData.TextMatrix(GridData.Row, 4) = Val(LblNet.Caption) - Val(lblPaid.Caption)
                lblPaid.Caption = Val(lblPaid.Caption) + Val(GridData.TextMatrix(GridData.Row, 4))
            Else
                lblPaid.Caption = Val(lblPaid.Caption) + Val(GridData.TextMatrix(GridData.Row, 4))
            End If
                    
            GridData.TextMatrix(GridData.Row, 5) = Val(GridData.TextMatrix(GridData.Row, 3)) - Val(GridData.TextMatrix(GridData.Row, 4))
            TxtValue.Text = ""
            GridData_DblClick
            TxtValue.SetFocus
        End If
    ElseIf KeyCode = 13 Then
             If TxtValue.Text <> "" Then
                    TxtValue.Visible = False
                    'GridData.TextMatrix(GridData.Row, 4) = Val(TxtValue.Text)
                    If Val(TxtValue.Text) > GridData.TextMatrix(GridData.Row, 3) Then
                        GridData.TextMatrix(GridData.Row, 4) = GridData.TextMatrix(GridData.Row, 3)
                    Else
                        GridData.TextMatrix(GridData.Row, 4) = Val(TxtValue.Text)
                    End If
            
                    If Val(lblPaid.Caption) + Val(GridData.TextMatrix(GridData.Row, 4)) > Val(LblNet.Caption) Then
                        GridData.TextMatrix(GridData.Row, 4) = Val(LblNet.Caption) - Val(lblPaid.Caption)
                        lblPaid.Caption = Val(lblPaid.Caption) + Val(GridData.TextMatrix(GridData.Row, 4))
                    Else
                        lblPaid.Caption = Val(lblPaid.Caption) + Val(GridData.TextMatrix(GridData.Row, 4))
                    End If
            
                    GridData.TextMatrix(GridData.Row, 5) = Val(GridData.TextMatrix(GridData.Row, 3)) - Val(GridData.TextMatrix(GridData.Row, 4))
                    'GridData.Row = GridData.Row
                    'GridData.RowSel = GridData.RowSel + 1
                    'GridData.ColSel = GridData.ColSel
                    TxtValue.Visible = False
                    TxtValue.Text = ""
                    'GridData_DblClick
            End If
    ElseIf KeyCode = 27 Then
        TxtValue.Visible = False
        TxtValue.Text = ""
    End If
mError:
    Resume Next
End Sub
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function
Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), CnndatabaseTarget, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function numtxt(keyvalue As Integer, KeyString As TextBox)
    If Val(KeyString.Text) = 0 Then KeyString.Text = ""
    If keyvalue = 8 Then
        If KeyString.Text <> "" Then
            If Len(KeyString.Text) <= 1 Then
                KeyString.Text = ""
            Else
                KeyString.Text = Mid(KeyString, 1, Len(KeyString.Text) - 1)
                KeyString.SelStart = Len(KeyString.Text) + 1
            End If
        End If
    End If
    If keyvalue >= 48 And keyvalue <= 57 Then
        keyvalue = keyvalue
    Else
        If keyvalue = 46 Then
            keyvalue = keyvalue
        Else
            keyvalue = 0
        End If
    End If
End Function

Private Sub TxtValue_KeyPress(KeyAscii As Integer)
       'numtxt KeyAscii, TxtValue
End Sub
