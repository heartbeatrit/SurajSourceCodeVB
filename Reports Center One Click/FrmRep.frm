VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{65E121D4-0C60-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCHRT20.OCX"
Begin VB.Form FrmRep 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8835
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   10530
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
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8835
   ScaleWidth      =   10530
   Begin VB.Frame FrameGraph 
      BackColor       =   &H00E0E0E0&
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
      Height          =   2295
      Left            =   1920
      TabIndex        =   5
      Top             =   2280
      Visible         =   0   'False
      Width           =   7215
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   11
         Top             =   1560
         Width           =   2415
         Begin VB.OptionButton OptFullScreen 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Full"
            Height          =   255
            Left            =   0
            TabIndex        =   13
            Top             =   0
            Value           =   -1  'True
            Width           =   615
         End
         Begin VB.OptionButton OptHalfScreen 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Half"
            Height          =   255
            Left            =   960
            TabIndex        =   12
            Top             =   0
            Width           =   855
         End
      End
      Begin VB.ComboBox cmb2D 
         Height          =   360
         ItemData        =   "FrmRep.frx":0000
         Left            =   1920
         List            =   "FrmRep.frx":0019
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   840
         Width           =   4095
      End
      Begin VB.ComboBox cmb3D 
         Height          =   360
         ItemData        =   "FrmRep.frx":0075
         Left            =   1920
         List            =   "FrmRep.frx":0088
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   840
         Width           =   4095
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1920
         TabIndex        =   6
         Top             =   240
         Width           =   1935
         Begin VB.OptionButton Opt3D 
            BackColor       =   &H00E0E0E0&
            Caption         =   "3D"
            Height          =   255
            Left            =   960
            TabIndex        =   8
            Top             =   0
            Width           =   735
         End
         Begin VB.OptionButton Opt2D 
            BackColor       =   &H00E0E0E0&
            Caption         =   "2D"
            Height          =   255
            Left            =   0
            TabIndex        =   7
            Top             =   0
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "View Mode"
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
         TabIndex        =   16
         Top             =   1560
         Width           =   1575
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Graph Type"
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
         Left            =   360
         TabIndex        =   15
         Top             =   840
         Width           =   1815
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Graph"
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
         TabIndex        =   14
         Top             =   240
         Width           =   1575
      End
      Begin VB.Shape Shape1 
         Height          =   2295
         Left            =   0
         Top             =   0
         Width           =   7215
      End
   End
   Begin VB.Frame FrameFooter 
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      TabIndex        =   2
      Tag             =   "NN"
      Top             =   7920
      Width           =   18975
      Begin VB.Frame Frame3 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         Caption         =   "Frame3"
         ForeColor       =   &H80000008&
         Height          =   615
         Left            =   120
         TabIndex        =   17
         Top             =   120
         Width           =   4215
         Begin VB.TextBox txtSearch 
            Appearance      =   0  'Flat
            Height          =   375
            Left            =   1320
            TabIndex        =   18
            Top             =   120
            Width           =   2775
         End
         Begin VB.Label Label2 
            BackStyle       =   0  'Transparent
            Caption         =   "Search"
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
            TabIndex        =   19
            Top             =   120
            Width           =   1335
         End
      End
      Begin VB.Frame FrameIcn 
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         Caption         =   "Frame3"
         Height          =   855
         Left            =   0
         TabIndex        =   3
         Top             =   -45
         Width           =   10095
         Begin VB.CommandButton CmdExit 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Caption         =   "&Exit"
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
            TabIndex        =   25
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton CmdGraph 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Caption         =   "&Graph"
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
            Left            =   6000
            TabIndex        =   24
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton cmdexcel 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Caption         =   "&Excel"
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
            Left            =   4440
            TabIndex        =   23
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton CmdPrint 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Caption         =   "&Print"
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
            Left            =   3000
            TabIndex        =   22
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton CmdOption 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Caption         =   "&Options"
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
            Left            =   1560
            TabIndex        =   21
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton CmdRefresh 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Caption         =   "&Refresh"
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
            Left            =   120
            TabIndex        =   20
            Top             =   240
            Width           =   1335
         End
      End
   End
   Begin MSChart20Lib.MSChart MSChart 
      Height          =   2895
      Left            =   1920
      OleObjectBlob   =   "FrmRep.frx":00CF
      TabIndex        =   0
      Top             =   4800
      Visible         =   0   'False
      Width           =   7215
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   6375
      Left            =   120
      TabIndex        =   1
      Top             =   1440
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   11245
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   450
      BackColorFixed  =   16761024
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      ScrollTrack     =   -1  'True
      FocusRect       =   2
      GridLines       =   2
      MergeCells      =   1
      AllowUserResizing=   3
      Appearance      =   0
      RowSizingMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label LblHeading 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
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
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   7695
   End
   Begin VB.Image ImageBar 
      Height          =   495
      Left            =   0
      Picture         =   "FrmRep.frx":1ADC
      Stretch         =   -1  'True
      Top             =   0
      Visible         =   0   'False
      Width           =   18975
   End
End
Attribute VB_Name = "FrmRep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mFormopen As Boolean, mRepCode As String, mRepQuery As String
    Dim mRepoption As Boolean, mParaStr As String
    Dim mArr() As String
Private Sub cmb2d_Click()
   MSChart.ChartType = Val(Left(cmb2D.Text, 2))
End Sub

Private Sub cmb3d_Click()
    MSChart.ChartType = Val(Left(cmb3D.Text, 2))
End Sub

Private Sub cmdExcel_Click()
    Dim Excel As Excel.Application, workbook As workbook, wsheet As Worksheet, mFactor As Currency, mRow As Integer, mCol As Integer
    Set Excel = New Excel.Application
    Set workbook = Excel.Workbooks.Add
    Set wsheet = workbook.ActiveSheet
    With wsheet.Rows
        'Report Heading
        mRow = 3
        
        '.Cells(mRow, 2) = "Popular Wheeler Pvt. Ltd. (" + gBranchName + ")"
        .Cells(mRow, 2) = "Suraj (" + gBranchName + ")"
        gRepHeading1 = FindData(gDataBaseGenStr + "TfatSearch", "FormatString", "Code='" + Grid.Tag + "' And Sno=0")
        .Cells(mRow + 2, 2) = gRepHeading1
        .Cells(mRow + 3, 2) = gRepHeading2
        
        mRow = mRow + 5
        
        Dim n As Integer, i As Integer
        For i = 0 To Grid.Rows - 1
            mCol = 2
            For n = Grid.FixedCols To Grid.Cols - 1
                If Grid.ColWidth(n) > 50 Then
                    .Cells(mRow, mCol) = Grid.TextMatrix(i, n)
                    mCol = mCol + 1
                End If
            Next
            mRow = mRow + 1
        Next
        wsheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True
    Unload Me
End Sub

Private Sub cmdExit_Click()
    If MSChart.Visible = True Then GraphTableDrop
    Unload Me
End Sub
    
Private Sub cmdGraph_Click()
    If FrameGraph.Visible = True Then
        FrameGraph.Visible = False
    Else
        FrameGraph.Top = MSChart.Top
        FrameGraph.Left = MSChart.Left + (MSChart.Width / 2)
        FrameGraph.Visible = True
    End If
End Sub

Private Sub cmdoption_Click()
'On Error Resume Next
    If mRepQuery <> "" Then mArr = Split(mRepQuery, "::")
    mRepoption = False
    With FrmRepOpt
        .Tag = mParaStr
        .Show vbModal
        If .Tag <> "" Then
            Dim i As Integer, n As Integer
            For i = 0 To UBound(mArr)
                For n = 0 To .mLen
                    If InStr(UCase(mArr(i)), "~" + UCase(.lblHeading(n).Caption)) <> 0 Then
                        mArr(i) = Replace(UCase(mArr(i)), "~" + UCase(.lblHeading(n).Caption), UCase(.lblHeading(n).Tag))
                    End If
                Next
            Next
            mRepoption = True
        If InStr(1, UCase(FrmRep.lblHeading.Caption), "EMPLOYEE HISTORY REPORT") = 0 And mOAtype <> "" Then
            FrmRep.cmdRefresh_Click
        End If
        End If
    End With
    Unload FrmRepOpt
End Sub
Private Sub cmdPrint_Click()
    FrmPrintRep.Show vbModal
    If FrmPrintRep.Tag <> "" Then GridPrint Grid
    Unload FrmPrintRep
End Sub

Public Sub cmdRefresh_Click()
    If FrmRep.Tag = "SPD - Deli. Date Wise Reports" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "SPD - Order Date Wise Report" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Sales Order HOLD Report" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pending OA SPD <= 32.00" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Yearly OA Booking-Datewise" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Monthly OA Booking-Datewise" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "OA Booking Report" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "OA Booking Report-Export" Then
        mOAtype = ReadFile(App.Path + "\TfatOATypeExport.inf")
    ElseIf FrmRep.Tag = "Pending Export Sales Order " Then
        mOAtype = ReadFile(App.Path + "\TfatOATypeExport.inf")
    ElseIf FrmRep.Tag = "Pending OA With Stage 41" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType41.inf")
    ElseIf FrmRep.Tag = "Pending OA With Stage 20" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
    ElseIf FrmRep.Tag = "Pending OA With Stage 10" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf FrmRep.Tag = "Pending OA With Stage 40" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    
    
    ''Issue Planning Date Report 42
    ElseIf FrmRep.Tag = "Issue Planning Date Report 40" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf FrmRep.Tag = "Issue Planning Date Report 42" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf FrmRep.Tag = "Issue Planning Date Report 44" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf FrmRep.Tag = "Issue Planning Date Report 10" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf FrmRep.Tag = "Issue Planning Date Report 20" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
        
        
    ''''
    ElseIf FrmRep.Tag = "RM Planning Date Report 10" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf FrmRep.Tag = "RM Planning Date Report 20" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
    ElseIf FrmRep.Tag = "RM Planning Date Report 40" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf FrmRep.Tag = "RM Planning Date Report 41" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType41.inf")
    ElseIf FrmRep.Tag = "RM Planning Date Report 42" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf FrmRep.Tag = "RM Planning Date Report 43" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType43.inf")
    ElseIf FrmRep.Tag = "RM Planning Date Report 44" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf FrmRep.Tag = "RM Planning Date Report 46" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType46f.inf")
    
    
        
      ''Issue Planning Date Report 42
    ElseIf FrmRep.Tag = "Planning Copy Issue Date 40" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf FrmRep.Tag = "Planning Copy Issue Date 42" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf FrmRep.Tag = "Planning Copy Issue Date 44" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf FrmRep.Tag = "Planning Copy Issue Date 10" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf FrmRep.Tag = "Planning Copy Issue Date 20" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
        
        
        
    ElseIf UCase(FrmRep.Tag) = "PENDING OA WITH STAGE 42" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf FrmRep.Tag = "Pending OA With Stage 43" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType43.inf")
    ElseIf FrmRep.Tag = "Pending OA With Stage 44" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf FrmRep.Tag = "Pending OA With Stage 45" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType45.inf")
    ElseIf FrmRep.Tag = "Pending OA With Stage 46" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType46.inf")
    ElseIf FrmRep.Tag = "Pending Domestic Sales Order" Then
        mOAtype = ReadFile(App.Path + "\TfatOATypeDom.inf")
    ElseIf FrmRep.Tag = "OA Booking Report-Domestic" Then
        mOAtype = ReadFile(App.Path + "\TfatOATypeDom.inf")
    ElseIf FrmRep.Tag = "Pending OA with RM Issue" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pending OA with RM Iss. All" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pend. OA with RM Iss.-SSBS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pend. OA Deli.Date Wise–SSUS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pend. OA Deli.Date Wise–SSTS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf FrmRep.Tag = "Pend OA RM Iss.-SSTS & SSUS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pending Sales Order - SSPS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pending OA Rep-Segment Wise" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pending PO Report-SSPS-Manf." Then
        mOAtype = "Pending PO Reports"
    ElseIf FrmRep.Tag = "Pending PO-SSPS STD - Manf." Then
        mOAtype = "Pending PO Reports"
    ElseIf FrmRep.Tag = "Pending Purchase Order - RM" Then
        mOAtype = "Pending PO Reports"
    ElseIf FrmRep.Tag = "Pending PO - SSPS SPD Length" Then
        mOAtype = "Pending PO Reports"
    ElseIf FrmRep.Tag = "Pending PO - S.S.R.Bar" Then
        mOAtype = "Pending PO Reports"
    ElseIf FrmRep.Tag = "Pending Sales OA-SSTS & SSUS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pending Sales Order - SPD" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date. Rep SSPS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pend. OA Deli.Date Wise–SSUS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date. Rep Srinox" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf FrmRep.Tag = "Pending Stock Order - SPD" Then
        mOAtype = ReadFile(App.Path + "\TfatStockOAType.inf")
        
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 40" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf FrmRep.Tag = "PTD - Deli. Date Wise Rep 10." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf FrmRep.Tag = "FFD - Deli. Date Wise Rep 20." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
    ElseIf FrmRep.Tag = "PTD - Deli. Date Wise Rep 10" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf FrmRep.Tag = "FFD - Deli. Date Wise Rep 20" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 41" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType41.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 42" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
        
    ElseIf Trim(FrmRep.Tag) = "SPD - Deli. Date Wise Rep 43" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType43.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 44" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 45" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType45.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 46" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType46.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 40." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 41." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType41.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 42." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 43." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType43.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 44." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 45." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType45.inf")
    ElseIf FrmRep.Tag = "SPD - Deli. Date Wise Rep 46." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType46.inf")
    ElseIf FrmRep.Tag = "Pending OA For WO-All Plant" Then
        mOAtype = "ALLPLANT"
    ElseIf FrmRep.Tag = "Pend. Ind. Gradewise-SSRBAR" Then
        mOAtype = "Indent"
    ElseIf FrmRep.Tag = "Pend. Ind. Grade wise - SSTS" Then
        mOAtype = "Indent"
    ElseIf FrmRep.Tag = "Pend. Ind. Grade Wise-SSPS 40" Then
        mOAtype = "Indent"
    ElseIf FrmRep.Tag = "Pend. Ind. Grade wise-SSPS 45" Then
        mOAtype = "Indent"
    ElseIf FrmRep.Tag = "Pending Int.Ord. For WO-All" Then
        mOAtype = ReadFile(App.Path + "\TfatIntOaType.inf")
    ElseIf FrmRep.Tag = "Pending WO for RM Plan.-SPD" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf FrmRep.Tag = "Pending WO for RM Plan.-MPD" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf FrmRep.Tag = "Pending WO for RM Plan.-STD" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf FrmRep.Tag = "Pending WO for RM Plan.-PTD" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf FrmRep.Tag = "PENDING INDENT PROJ. & MAIN" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf FrmRep.Tag = "PENDING ORDER - PROJ & MAIN" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf FrmRep.Tag = "PENDING GRN REPORT" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf FrmRep.Tag = "Pending OA With Stage" Then
        mOAtype = "PendingOA"
    ElseIf FrmRep.Tag = "Pending Plan.Copy with Stage" Then
        mOAtype = "PendingOA"
    ElseIf FrmRep.Tag = "Pending Order with WO" Then
        mOAtype = "PendingOA"
    ElseIf FrmRep.Tag = "Pending Order With Pln.Copy" Then
        mOAtype = "PendingOA"
    ElseIf FrmRep.Tag = "Pend Plan.Copy with Stage-All" Then
        mOAtype = "PendingOA"
    ElseIf FrmRep.Tag = "Pend Pln.Copy with Stage-SSPS" Then
        mOAtype = "PendingOA"
    ElseIf FrmRep.Tag = "Pend Pln.Copy with Stage-SSTS" Then
        mOAtype = "PendingOA"
    ElseIf FrmRep.Tag = "Pend Pln.Copy with Stage-SSUS" Then
        mOAtype = "PendingOA"
    ElseIf FrmRep.Tag = "Pend Pln.Copy with Stage-SSBS" Then
        mOAtype = "PendingOA"
    ElseIf FrmRep.Tag = "Pend Plan.Copy With Stage-OA" Then
        mOAtype = "PendingOA"
    ElseIf FrmRep.Tag = "10 Pending OA and Pln. Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf FrmRep.Tag = "20 Pending OA and Pln. Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
    ElseIf FrmRep.Tag = "40 Pending OA and Pln. Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf FrmRep.Tag = "42 Pending OA and Pln. Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf FrmRep.Tag = "44 Pending OA and Pln. Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf FrmRep.Tag = "SSBS Pending OA and Pl.Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    Else
        mOAtype = ""
    End If
        

    If mRepoption = False And mParaStr <> "" Then
        cmdoption_Click
        Exit Sub
    End If
    On Error Resume Next
    
    Dim i As Integer, mRepStr As String, mStr As String
    mRepStr = ""
    For i = 0 To UBound(mArr)
        If InStr(UCase(mArr(i)), "EXECUTE") <> 0 Then
            mStr = Mid(mArr(i), InStr(UCase(mArr(i)), "EXECUTE") + 8)
            If mStr <> "" Then cnnDataBase.Execute Trim(mStr)
        Else
            mRepStr = mArr(i)
        End If
    Next
    
    SetGridReport Grid, mRepStr
    
    'Set Graph
    If CmdGraph.Tag = "S" And mGraphTable <> "" Then
        Dim rsGraph As New ADODB.Recordset, rsRep As New ADODB.Recordset
        If Val(FindValue("Select count(*) from " + mGraphTable)) <> 0 Then
            OpenRsView rsRep, gDataBaseGenStr + "TfatSearch", "Code='" + mRepCode + "' and GraphCol=0 and Sno<>0"
            If rsRep.EOF = False Then
                rsRep.MoveFirst
                Do While rsRep.EOF = False
                    If FindFieldInTable(rsRep!ColField, mGraphTable) = True Then
                        cnnDataBase.Execute "Alter Table " + mGraphTable + " drop Column [" + rsRep!ColField + "]"
                    End If
                    rsRep.MoveNext
                Loop
            End If
            rsRep.Close
        End If
        OpenRsView rsGraph, mGraphTable
        If rsGraph.EOF = False Then
            Set MSChart.DataSource = rsGraph
            MSChart.Title = mRepCode
            MSChart.ColumnCount = rsGraph.Fields.Count
            For i = 0 To rsGraph.Fields.Count - 1
                MSChart.Column = i + 1
                MSChart.ColumnLabel = rsGraph.Fields(i).Name
            Next
        End If
        rsGraph.Close
        cnnDataBase.Execute "Drop Table " + mGraphTable
    End If
    
    If Grid.FixedCols <> 0 Then Grid.ColWidth(0) = 0
    
    mRepoption = False
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Sub

Private Sub Form_Activate()
    If mFormopen = False Then
    On Error Resume Next
        FrameFooter.Top = Me.Height - FrameFooter.Height - 50
        FrameFooter.Width = Me.Width + 500
        Frame3.Left = FrameFooter.Left + 500
        FrameIcn.Move (Me.Width - FrameIcn.Width) / 2
        mFormopen = True
        FrmRep.Width = Screen.Width
        Grid.Width = Screen.Width - 1000
        Grid.Left = 100
        Grid.Height = Me.Height - ImageBar.Height - FrameFooter.Height - 200
        Grid.Tag = Me.Tag
        Grid.Top = ImageBar.Height + 100
        GridHeading Grid
        mRepCode = Grid.Tag
        
        If FindData(gDataBaseGenStr + "TfatSearch", "Code", "Code='" + mRepCode + "' and GraphCol=1") <> "" Then
            CmdGraph.Tag = "S"
        Else
            CmdGraph.Tag = ""
        End If
        
        If CmdGraph.Tag = "S" Then
            With MSChart
                .Visible = True
                .Top = Grid.Top + (Grid.Height / 2) + 100
                .Height = (Grid.Height / 2)
                .Width = Grid.Width
                .Left = Grid.Left
            End With
            
            Grid.Height = (Grid.Height / 2) - 100
        End If
        
        mRepQuery = FindData(gDataBaseGen + ".Dbo.MyownReports", "UserQuery", "Code='" + mRepCode + "'")
        mParaStr = ""
        
        If InStr(UCase(mRepQuery), "~BRANCH") <> 0 Then
            mRepQuery = Replace(UCase(mRepQuery), "~BRANCH", "'" + gBranch + "'")
        End If
        If InStr(UCase(mRepQuery), "~YEARCODE") <> 0 Then
            mRepQuery = Replace(UCase(mRepQuery), "~YEARCODE", "'" + gYearCode + "'")
        End If
        
        If InStr(mRepQuery, "!!") <> 0 Then
            mParaStr = Mid(mRepQuery, InStr(mRepQuery, "!!") + 2)
            mRepQuery = Mid(mRepQuery, 1, InStr(mRepQuery, "!!") - 2)
        End If
        
        'ReDim Preserve mArr(0)
        
        If mRepQuery <> "" Then mArr = Split(mRepQuery, "::")
        
        If mParaStr <> "" Then
            If InStr(mParaStr, "{") <> 0 And InStr(UCase(mParaStr), "PARA") <> 0 Then
                mParaStr = Mid(mParaStr, InStr(UCase(mParaStr), "PARA") + 4, InStr(mParaStr, "}") - 1)
            Else
                mParaStr = ""
            End If
        End If
        
    End If
End Sub

Private Sub Form_Load()
On Error Resume Next
    Dim mHeight As Integer, mWidth As Integer
    mHeight = FrmMain.StatusBar.Top
    mWidth = FrmMain.Width
    Me.Height = mHeight - 500
    Me.Width = mWidth - 1000

    'FormSetup Me
    Me.Move FrmRepCenter.Left, FrmRepCenter.Top, FrmRepCenter.Width, FrmRepCenter.Height
    
    mFormopen = False
    ImageBar.Width = Me.Width
    lblHeading.Width = ImageBar.Width
    mRepoption = False
    SetImage
    Call WheelHook(Me.hwnd)
     
    'MSFlexGrid1.Rows = 500
   
  
End Sub

Private Sub SetImage()
'    CmdRefresh.ImageSetup "Refresh", "Refresh"
'    CmdExit.ImageSetup "Exit", "Exit"
'    CmdPrint.ImageSetup "Print", "Print"
'    CmdGraph.ImageSetup "Graph", "Graph Option"
'    CmdOption.ImageSetup "other", "Option"
'    cmdexcel.ImageSetup "other", "Excel Transfer"
End Sub

Private Sub Grid_Click()
    'MsgBox Grid.RowSel
    'Grid.Sort = MSHierarchicalFlexGridLib.SortSettings.flexSortGenericAscending
    GridSorting Grid
End Sub

Private Sub Grid_DblClick()
    Dim mRow As Integer
    mRow = Grid.RowSel
    If MSChart.Visible = True Then
        Dim rsRep As New ADODB.Recordset, rsGraph As New ADODB.Recordset, mStr As String, mCreate As Boolean, mhead As String
        OpenRsView rsRep, gDataBaseGenStr + "TfatSearch", "Code='" + mRepCode + "' and GraphCol=1 and Sno<>0"
        If rsRep.EOF = False Then
            cnnDataBase.Execute "IF (Select count(*) from Sysobjects where Name='TempGridGraph')>0 Begin Drop Table TempGridGraph End"
            rsRep.MoveFirst
            Do While rsRep.EOF = False
                mhead = IIf(Trim(rsRep!GroupHead) <> "", rsRep!GroupHead + " " + rsRep!ColHead, rsRep!ColHead)
                If mCreate = False Then
                    cnnDataBase.Execute "Create Table TempGridGraph ([" + mhead + "] Money)"
                    cnnDataBase.Execute "Insert TempGridGraph ([" + mhead + "]) Values (" + CStr(Val(Grid.TextMatrix(mRow, rsRep!Sno))) + ")"
                    mCreate = True
                Else
                    cnnDataBase.Execute "Alter Table TempGridGraph Add [" + mhead + "] Money"
                    cnnDataBase.Execute "Update TempGridGraph set [" + mhead + "]=" + CStr(Val(Grid.TextMatrix(mRow, rsRep!Sno)))
                End If
                rsRep.MoveNext
            Loop
            OpenRsView rsGraph, "TempGridGraph"
            If rsGraph.EOF = False Then
                Set MSChart.DataSource = rsGraph
            End If
            rsGraph.Close
        End If
        rsRep.Close
    End If
End Sub

Private Sub Opt2D_Click()
    cmb3D.Visible = False
    cmb2D.Visible = True
End Sub

Private Sub Opt3D_Click()
    cmb2D.Visible = False
    cmb3D.Visible = True
End Sub

Private Sub OptFullScreen_Click()
    'MSChart.Height = MSChart.top
    'MSChart.Top = Grid.Top
End Sub

Private Sub OptHalfScreen_Click()
    MSChart.Top = Grid.Top + (Grid.Height / 2) + 100
    MSChart.Height = (Grid.Height / 2)
End Sub

Private Sub GraphTableDrop()
    If mGraphTable <> "" Then
        cnnDataBase.Execute "IF (Select count(*) from Sysobjects where Name='" + mGraphTable + "')>0 Begin Drop Table " + mGraphTable + " End"
    End If
End Sub

Private Sub txtSearch_Change()
    Dim i As Integer
    If txtSearch.Text <> "" Then
        For i = 1 To Grid.Rows - 1
            If InStr(1, UCase(Grid.TextMatrix(i, Grid.ColSel)), UCase(txtSearch.Text)) <> 0 Then
                Grid.Row = i
                Grid.Col = Grid.ColSel
                Grid.TopRow = i
                txtSearch.SetFocus
                Exit For
            End If
        Next
    End If
End Sub
Public Sub MouseWheel(ByVal MouseKeys As Long, ByVal Rotation As Long, ByVal Xpos As Long, ByVal Ypos As Long)
  Dim ctl As Control
  
  For Each ctl In Me.Controls
    If TypeOf ctl Is MSHFlexGrid Then
      If IsOver(ctl.hwnd, Xpos, Ypos) Then FlexGridScroll ctl, MouseKeys, Rotation, Xpos, Ypos
    End If
  Next ctl
End Sub
