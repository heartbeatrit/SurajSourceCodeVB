VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmRepCenter 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7215
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11475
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
   ScaleHeight     =   7215
   ScaleWidth      =   11475
   Begin VB.Frame FramePreview 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   7575
      Left            =   7800
      TabIndex        =   4
      Top             =   1440
      Visible         =   0   'False
      Width           =   3615
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Report Preview"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   960
         TabIndex        =   5
         Top             =   1080
         Width           =   3495
      End
      Begin VB.Shape Shape1 
         Height          =   7575
         Left            =   120
         Top             =   120
         Width           =   4695
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridGrp 
      Height          =   5415
      Left            =   120
      TabIndex        =   0
      Top             =   1440
      Width           =   3495
      _ExtentX        =   6165
      _ExtentY        =   9551
      _Version        =   393216
      BackColor       =   16777215
      ForeColor       =   0
      Rows            =   0
      FixedRows       =   0
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   14737632
      BackColorSel    =   0
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      GridLines       =   0
      ScrollBars      =   2
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   5415
      Left            =   3840
      TabIndex        =   3
      Top             =   1440
      Width           =   3615
      _ExtentX        =   6376
      _ExtentY        =   9551
      _Version        =   393216
      BackColor       =   16777215
      ForeColor       =   0
      Rows            =   0
      FixedRows       =   0
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   14737632
      BackColorSel    =   0
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      GridLines       =   0
      ScrollBars      =   2
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin ReportCenter.xpcmdbutton cmdUserRight 
      Height          =   735
      Left            =   8520
      TabIndex        =   6
      Top             =   240
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   1296
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Image Image2 
      Height          =   495
      Left            =   120
      Picture         =   "FrmRepCenter.frx":0000
      Stretch         =   -1  'True
      Top             =   240
      Width           =   855
   End
   Begin VB.Image Image1 
      Height          =   735
      Left            =   1080
      Picture         =   "FrmRepCenter.frx":2701
      Stretch         =   -1  'True
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label lblRepList 
      BackStyle       =   0  'Transparent
      Caption         =   "Report List"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3840
      TabIndex        =   2
      Top             =   1080
      Width           =   2295
   End
   Begin VB.Label lblRepGrp 
      BackStyle       =   0  'Transparent
      Caption         =   "Report Group"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   1080
      Width           =   2295
   End
   Begin VB.Image ImagePreview 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   7575
      Left            =   7800
      Stretch         =   -1  'True
      Top             =   1440
      Width           =   6015
   End
End
Attribute VB_Name = "FrmRepCenter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mFormopen As Boolean
'    Dim mOAtype As String

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdExit_KeyDown(KeyCode As Integer, Shift As Integer)
    MsgBox KeyCode
End Sub

Private Sub cmdUserRight_Click()
    If Grid.Rows = 0 Then Exit Sub
'        FrameUser.Tag = rsRep!Users
'        mArr = Split(FrameUser.Tag, "^")
'        For i = 0 To UBound(mArr())
'            For n = 0 To listUser.ListCount - 1
'                listUser.ListIndex = n
'                If mArr(i) = listUser.Text Then
'                    listUser.Selected(n) = True
'                End If
'            Next
'        Next
            
    FrmUserRight.Tag = Grid.TextMatrix(Grid.RowSel, 0)
    FrmUserRight.Show vbModal
    Unload FrmUserRight
End Sub

Private Sub Form_Activate()
    On Error Resume Next
    If mFormopen = False Then
        mFormopen = True
        'FramePreview.Height = Grid.Height
        'ImagePreview.Height = Grid.Height
        'Shape1.Move 0, 0, FramePreview.Width, FramePreview.Height
    End If
End Sub

Private Sub Form_Load()
On Error Resume Next
    Dim mHeight As Integer, mWidth As Integer
    mHeight = FrmMain.StatusBar.Top
    mWidth = FrmMain.Width
    
    Me.Height = mHeight - 500
    Me.Width = mWidth - 1000
    
    ImagePreview.Width = Me.Width - (Grid.Left + Grid.Width) - 200
    ImagePreview.Left = Grid.Left + Grid.Width + 100
    
    FramePreview.Width = ImagePreview.Width
    FramePreview.Left = ImagePreview.Left
    
    Grid.Height = Me.Height - Grid.Top - 100
    GridGrp.Height = Grid.Height
    
    'Grid.Width = (FrmRep.Width / 2) - 2000
    'GridGrp.Width = Grid.Width
    
   ' Grid.Left = GridGrp.Width + 1000
   ' lblRepList.Left = Grid.Left
    
    Me.Move 0, 0, FrmMain.Width - 100, FrmMain.StatusBar.Top - 100
    mFormopen = False
    
    Dim rsRep As New ADODB.Recordset
    If UCase(gUser) <> "SUPER" Then
        OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports " + IIf(UCase(gUser) <> "SUPER", " Where CharIndex('" + gUser + "',Convert(Varchar(1000),Users))<>0", "") + ")", "Distinct SubCodeof", , "SubCodeof"
    Else
        OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports " + IIf(UCase(gUser) <> "SUPER", " Where CharIndex('" + gUser + "',Convert(Varchar(1000),Users))<>0", "") + ") ", "Distinct SubCodeof", , "SubCodeof"
    End If
    If rsRep.EOF = False Then
        Set GridGrp.DataSource = rsRep
        GridGrp.ColWidth(0) = GridGrp.Width - 100
    End If
    rsRep.Close
    cmdUserRight.ImageSetup "other", "User Right Setup"
    If UCase(gUser) = "SUPER" Then cmdUserRight.Visible = True
    'ReportFilterUserWise
End Sub

Private Sub Grid_Click()
On Error Resume Next
    Dim mFile As String
    On Error Resume Next
    mFile = FindData(gDataBaseGenStr + "TfatSearch", "ColHead", "Code='" + Grid.TextMatrix(Grid.Row, Grid.Col) + "' and Sno=0")
        
    If Dir(App.Path + "\Report Preview\" + mFile) <> "" Then
        If mFile <> "" Then
            ImagePreview.Picture = LoadPicture(App.Path + "\Report Preview\" + mFile)
            FramePreview.Visible = False
        End If
    Else
        Set ImagePreview.Picture = LoadPicture()
        FramePreview.Visible = False
    End If
End Sub

Private Sub Grid_DblClick()
On Error Resume Next
    FrmRep.lblHeading.Caption = GridGrp.TextMatrix(GridGrp.RowSel, 0) + " -> " + Trim(Grid.TextMatrix(Grid.RowSel, 0))
    FrmRep.Tag = Trim(Grid.TextMatrix(Grid.RowSel, 0))
    If Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Reports" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Order Date Wise Report" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Sales Order HOLD Report" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA SPD <= 32.00" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Yearly OA Booking-Datewise" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Monthly OA Booking-Datewise" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "OA Booking Report" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "OA Booking Report-Export" Then
        mOAtype = ReadFile(App.Path + "\TfatOATypeExport.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Export Sales Order " Then
        mOAtype = ReadFile(App.Path + "\TfatOATypeExport.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA With Stage 41" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType41.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA With Stage 20" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA With Stage 10" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA With Stage 40" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    
    
    ''Issue Planning Date Report 42
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Issue Planning Date Report 40" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Issue Planning Date Report 42" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Issue Planning Date Report 44" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Issue Planning Date Report 10" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Issue Planning Date Report 20" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
        
        
    ''''
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "RM Planning Date Report 10" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "RM Planning Date Report 20" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "RM Planning Date Report 40" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "RM Planning Date Report 41" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType41.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "RM Planning Date Report 42" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "RM Planning Date Report 43" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType43.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "RM Planning Date Report 44" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "RM Planning Date Report 46" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType46f.inf")
    
    
        
      ''Issue Planning Date Report 42
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Planning Copy Issue Date 40" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Planning Copy Issue Date 42" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Planning Copy Issue Date 44" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Planning Copy Issue Date 10" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Planning Copy Issue Date 20" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
        
        
        
    ElseIf UCase(Grid.TextMatrix(Grid.RowSel, 0)) = "PENDING OA WITH STAGE 42" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA With Stage 43" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType43.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA With Stage 44" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA With Stage 45" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType45.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA With Stage 46" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType46.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Domestic Sales Order" Then
        mOAtype = ReadFile(App.Path + "\TfatOATypeDom.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "OA Booking Report-Domestic" Then
        mOAtype = ReadFile(App.Path + "\TfatOATypeDom.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA with RM Issue" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA with RM Iss. All" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend. OA with RM Iss.-SSBS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend. OA Deli.Date Wise–SSUS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend. OA Deli.Date Wise–SSTS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend OA RM Iss.-SSTS & SSUS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Sales Order - SSPS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA Rep-Segment Wise" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending PO Report-SSPS-Manf." Then
        mOAtype = "Pending PO Reports"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending PO-SSPS STD - Manf." Then
        mOAtype = "Pending PO Reports"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Purchase Order - RM" Then
        mOAtype = "Pending PO Reports"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending PO - SSPS SPD Length" Then
        mOAtype = "Pending PO Reports"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending PO - S.S.R.Bar" Then
        mOAtype = "Pending PO Reports"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Sales OA-SSTS & SSUS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Sales Order - SPD" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date. Rep SSPS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend. OA Deli.Date Wise–SSUS" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date. Rep Srinox" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Stock Order - SPD" Then
        mOAtype = ReadFile(App.Path + "\TfatStockOAType.inf")
        
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 40" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "PTD - Deli. Date Wise Rep 10." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "FFD - Deli. Date Wise Rep 20." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "PTD - Deli. Date Wise Rep 10" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "FFD - Deli. Date Wise Rep 20" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 41" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType41.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 42" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
        
    ElseIf Trim(Grid.TextMatrix(Grid.RowSel, 0)) = "SPD - Deli. Date Wise Rep 43" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType43.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 44" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 45" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType45.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 46" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType46.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 40." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 41." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType41.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 42." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 43." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType43.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 44." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 45." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType45.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SPD - Deli. Date Wise Rep 46." Then
        mOAtype = ReadFile(App.Path + "\TfatOAType46.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA For WO-All Plant" Then
        mOAtype = "ALLPLANT"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend. Ind. Gradewise-SSRBAR" Then
        mOAtype = "Indent"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend. Ind. Grade wise - SSTS" Then
        mOAtype = "Indent"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend. Ind. Grade Wise-SSPS 40" Then
        mOAtype = "Indent"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend. Ind. Grade wise-SSPS 45" Then
        mOAtype = "Indent"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Int.Ord. For WO-All" Then
        mOAtype = ReadFile(App.Path + "\TfatIntOaType.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending WO for RM Plan.-SPD" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending WO for RM Plan.-MPD" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending WO for RM Plan.-STD" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending WO for RM Plan.-PTD" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "PENDING INDENT PROJ. & MAIN" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "PENDING ORDER - PROJ & MAIN" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "PENDING GRN REPORT" Then
        mOAtype = Format(Now, "DD-MMM-YYYY")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending OA With Stage" Then
        mOAtype = "PendingOA"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Plan.Copy with Stage" Then
        mOAtype = "PendingOA"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Order with WO" Then
        mOAtype = "PendingOA"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pending Order With Pln.Copy" Then
        mOAtype = "PendingOA"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend Plan.Copy with Stage-All" Then
        mOAtype = "PendingOA"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend Pln.Copy with Stage-SSPS" Then
        mOAtype = "PendingOA"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend Pln.Copy with Stage-SSTS" Then
        mOAtype = "PendingOA"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend Pln.Copy with Stage-SSUS" Then
        mOAtype = "PendingOA"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend Pln.Copy with Stage-SSBS" Then
        mOAtype = "PendingOA"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "Pend Plan.Copy With Stage-OA" Then
        mOAtype = "PendingOA"
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "10 Pending OA and Pln. Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType10.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "20 Pending OA and Pln. Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType20.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "40 Pending OA and Pln. Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType40.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "42 Pending OA and Pln. Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType42.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "44 Pending OA and Pln. Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType44.inf")
    ElseIf Grid.TextMatrix(Grid.RowSel, 0) = "SSBS Pending OA and Pl.Copy" Then
        mOAtype = ReadFile(App.Path + "\TfatOAType.inf")
    Else
        mOAtype = ""
    End If
    FrmRep.Show
End Sub

Private Sub Grid_KeyDown(KeyCode As Integer, Shift As Integer)
    If InStr("37 38 39 40", CStr(KeyCode)) <> 0 Then Grid_Click
End Sub

Private Sub GridGrp_Click()
    On Error Resume Next
    Grid.Rows = 0: Grid.Cols = 0
    Dim rsRep As New ADODB.Recordset, mStr As String
    mStr = GridGrp.TextMatrix(GridGrp.RowSel, 0)
    
    OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))='" + mStr + "' and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports " + IIf(UCase(gUser) <> "SUPER", " Where CharIndex('" + gUser + "',Convert(Varchar(1000),Users))<>0", "") + ")", "Distinct Code", , "Code"
    If rsRep.EOF = False Then
        Set Grid.DataSource = rsRep
        Grid.ColWidth(0) = Grid.Width - 100
    End If
    rsRep.Close
End Sub

Private Sub GridGrp_KeyDown(KeyCode As Integer, Shift As Integer)
    GridGrp_Click
End Sub

Private Sub GridGrp_KeyPress(KeyAscii As Integer)
    GridGrp_Click
End Sub

Private Sub Image1_Click()
On Error Resume Next
    Dim rsRep As New ADODB.Recordset
    'OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports) ", "Distinct SubCodeof", , "SubCodeof"
    'OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports) And Left(SubCodeof,3) = '" + FrmPassWord.mUserComp + "'", "Distinct SubCodeof", , "SubCodeof"
    If UCase(gUser) <> "SUPER" Then
        OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports " + IIf(UCase(gUser) <> "SUPER", " Where CharIndex('" + gUser + "',Convert(Varchar(1000),Users))<>0", "") + ")", "Distinct SubCodeof", , "SubCodeof"
    Else
        OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports " + IIf(UCase(gUser) <> "SUPER", " Where CharIndex('" + gUser + "',Convert(Varchar(1000),Users))<>0", "") + ") ", "Distinct SubCodeof", , "SubCodeof"
    End If
    
    If rsRep.EOF = False Then
        Set GridGrp.DataSource = rsRep
        GridGrp.ColWidth(0) = GridGrp.Width - 100
    End If
    rsRep.Close
    lblRepList.Tag = "S"
End Sub

Private Sub Image2_Click()
On Error Resume Next
    Dim rsRep As New ADODB.Recordset
    'OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports) ", "Distinct SubCodeof", , "SubCodeof"
    'OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports) And Left(SubCodeof,3) = '" + FrmPassWord.mUserComp + "'", "Distinct SubCodeof", , "SubCodeof"
    If UCase(gUser) <> "SUPER" Then
        OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports " + IIf(UCase(gUser) <> "SUPER", " Where CharIndex('" + gUser + "',Convert(Varchar(1000),Users))<>0", "") + ")", "Distinct SubCodeof", , "SubCodeof"
    Else
        OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports " + IIf(UCase(gUser) <> "SUPER", " Where CharIndex('" + gUser + "',Convert(Varchar(1000),Users))<>0", "") + ") ", "Distinct SubCodeof", , "SubCodeof"
    End If
    
    If rsRep.EOF = False Then
        Set GridGrp.DataSource = rsRep
        GridGrp.ColWidth(0) = GridGrp.Width - 100
    End If
    rsRep.Close
End Sub

Private Sub ImageBar_Click()
    lblRepList.Tag = "S"
End Sub

Private Sub lblRepCenter_Click()
On Error Resume Next
    Dim rsRep As New ADODB.Recordset
    OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Ltrim(Rtrim(SubCodeof))<>'' and SubCodeof <>'DefaultRep'  and Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports) ", "Distinct SubCodeof", , "SubCodeof"
    If rsRep.EOF = False Then
        Set GridGrp.DataSource = rsRep
        GridGrp.ColWidth(0) = GridGrp.Width - 100
    End If
    rsRep.Close
End Sub

Private Sub lblRepList_Click()
    If lblRepList.Tag = "S" Then
        FrmRepMaintain.Show
    End If
End Sub

Private Sub ReportFilterUserWise()
On Error Resume Next
    If UCase(gUser) = "SUPER" Then Exit Sub
    
    Grid.Rows = 0: Grid.Cols = 0
    
    Dim rsRep As New ADODB.Recordset, mStr As String
    mStr = GridGrp.TextMatrix(GridGrp.RowSel, 0)
    
    OpenRsView rsRep, gDataBaseGen + ".Dbo.TfatSearch", "Code in (Select Code from " + gDataBaseGen + ".dbo.MyownReports " + IIf(UCase(gUser) <> "SUPER", " Where CharIndex('" + gUser + "',Convert(Varchar(1000),Users))<>0", "") + ")", "Distinct Code", , "Code"
    If rsRep.EOF = False Then
        Set Grid.DataSource = rsRep
        Grid.ColWidth(0) = Grid.Width - 100
        GridGrp.Visible = False
        lblRepGrp.Visible = False
    End If
    rsRep.Close
End Sub
