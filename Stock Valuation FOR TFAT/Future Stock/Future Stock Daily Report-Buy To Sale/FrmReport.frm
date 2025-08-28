VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmReport 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Report"
   ClientHeight    =   8925
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   14145
   LinkTopic       =   "Form1"
   ScaleHeight     =   8925
   ScaleWidth      =   14145
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton CmdDelete 
      Caption         =   "DELETE"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   6
      Top             =   8280
      Width           =   1335
   End
   Begin VB.CommandButton CmdTxt 
      Caption         =   "TXT Generate"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11760
      TabIndex        =   5
      Top             =   8280
      Width           =   1335
   End
   Begin VB.CommandButton CmdRefresh 
      Caption         =   "Refresh"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7800
      TabIndex        =   4
      Top             =   8280
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox TxtValue 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   720
      TabIndex        =   3
      Top             =   6720
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Excel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10440
      TabIndex        =   2
      Top             =   8280
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Print"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   9120
      TabIndex        =   0
      Top             =   8280
      Width           =   1335
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   6375
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   13935
      _ExtentX        =   24580
      _ExtentY        =   11245
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   375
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
End
Attribute VB_Name = "FrmReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 
Private Sub CmdDelete_Click()
    If Grid.Rows = 2 And Grid.TextMatrix(1, 2) = "" Then Exit Sub
    If Grid.TextMatrix(Grid.RowSel, 2) <> "" Then
        cnnData.Execute "Delete From Tmpstkval1 Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
        CmdRefresh_Click
    End If
End Sub

Private Sub CmdRefresh_Click()
    FrmReport.Grid.Tag = "Future Stock Report"
    FrmReport.Grid.Cols = 16
    FrmReport.Grid.Clear
    FrmReport.Grid.Rows = 2
    Dim rsstock As New ADODB.Recordset
    FrmReport.Grid.Cols = 14
    Dim n As Integer
    For n = 1 To FrmReport.Grid.Cols - 1
        FrmReport.Grid.Col = n
        FrmReport.Grid.Row = 0
        FrmReport.Grid.CellFontBold = True
    Next
        Set Grid.DataSource = Nothing
        rsstock.Open "Select Row_Number() Over (Order By Code) as SrNo,* From TmpStkVal1 ", cnnData, adOpenStatic, adLockReadOnly
        If rsstock.EOF <> True Then
            Set FrmReport.Grid.DataSource = rsstock
        End If
        rsstock.Close
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        mrow = FrmReport.Grid.Rows - 1
        FrmReport.Grid.TextMatrix(mrow, 10) = Val(findvalue("Select isnull(sum(isnull(Samt,0)),0) from TmpStkVal1"))
        FrmReport.Grid.TextMatrix(mrow, 12) = findvalue("Select isnull(sum(isnull(GL,0)),0) from TmpStkVal1")
        FrmReport.Grid.TextMatrix(mrow, 13) = findvalue("Select isnull(sum(isnull(PL,0)),0) from TmpStkVal1")
        If FrmReport.Grid.TextMatrix(mrow, 12) <> 0 Then
           'FrmReport.Grid.TextMatrix(mrow, 13) = Round(FrmReport.Grid.TextMatrix(mrow, 10) / FrmReport.Grid.TextMatrix(mrow, 12), 2)
        End If
    
    For n = 1 To FrmReport.Grid.Cols - 1
        FrmReport.Grid.Col = n
        FrmReport.Grid.Row = mrow
        FrmReport.Grid.CellFontBold = True
    Next
        
        FrmReport.Grid.ColWidth(0) = 0
    FrmReport.Grid.TextMatrix(0, 1) = "Sr.No."
    FrmReport.Grid.TextMatrix(0, 2) = "Symbol"
    FrmReport.Grid.TextMatrix(0, 3) = "Ser/Exp"
    FrmReport.Grid.TextMatrix(0, 4) = "Buy Qty"
    FrmReport.Grid.TextMatrix(0, 5) = "Sale Per"
    FrmReport.Grid.TextMatrix(0, 6) = "Buy Rate"
    FrmReport.Grid.TextMatrix(0, 7) = "Buy Value"
    FrmReport.Grid.TextMatrix(0, 8) = "Sell Qty"
    FrmReport.Grid.TextMatrix(0, 9) = "Sell Rate"
    FrmReport.Grid.TextMatrix(0, 10) = "Sell Value"
    FrmReport.Grid.TextMatrix(0, 11) = "Close"
    FrmReport.Grid.TextMatrix(0, 12) = "MTM G/L"
    FrmReport.Grid.TextMatrix(0, 13) = "P/L (%)"
    
           ' FrmReport.Height = Screen.Height
           ' FrmReport.Width = Screen.Width
           ' FrmReport.Grid.Height = FrmReport.Height - 1500
           ' FrmReport.Grid.Width = FrmReport.Width - 500
            FrmReport.Grid.Rows = mrow + 1
            'FrmReport.Command1.Top = FrmReport.Grid.Height + 100
            'FrmReport.Command2.Top = FrmReport.Grid.Height + 100
            'FrmReport.CmdTxt.Top = FrmReport.Grid.Height + 100
            'FrmReport.CmdDelete.Top = FrmReport.Grid.Height + 100
    'Dim rsstock As New ADODB.Recordset
            

End Sub

Private Sub CmdTxt_Click()
    Dim i As Integer, mStr As String, mSr As String
    Open "C:\SellFuture.txt" For Output As #1  'open file for input'
    For i = 1 To Grid.Rows - 1
        If Grid.TextMatrix(i, 2) <> "" Then
            Dim mDec As String, mDecnew As Double, mCalrate As String
            mCalrate = Grid.TextMatrix(i, 9)
            mStr = "NSE,FUTSTK,"
            mStr = mStr + Grid.TextMatrix(i, 2) + ",,"
            If Grid.TextMatrix(i, 3) = "" Then
                mStr = mStr + ""
            Else
                mStr = mStr + Format(Grid.TextMatrix(i, 3), "DDMMMYYYY")
            End If
            mStr = mStr + ",,,CarryForward,SELL,RL,"
            mStr = mStr + Grid.TextMatrix(i, 8)
            mStr = mStr + "," + mCalrate
            mStr = mStr + ",,,DAY,NOCOL,"
            Print #1, mStr
        End If
    Next
    Close #1
    MsgBox "Txt Generated at C:\SellFuture.txt", vbOKOnly + vbInformation
End Sub

Private Sub Command1_Click()
    FrmPrintRep.Show vbModal
    If FrmPrintRep.Tag <> "" Then GridPrint Grid
    Unload FrmPrintRep
End Sub

Private Sub Command2_Click()
     Dim Excel As Excel.Application, workbook As workbook, wsheet As Worksheet, mFactor As Currency, mrow As Integer, mCol As Integer
    Set Excel = New Excel.Application
    Set workbook = Excel.Workbooks.Add
    Set wsheet = workbook.ActiveSheet
    With wsheet.Rows
        mrow = 3
        Dim n As Integer, i As Integer
        For i = 0 To Grid.Rows - 1
            mCol = 1
            For n = Grid.FixedCols To Grid.Cols - 1
                If IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)) > 50 Then
                    .Cells(mrow, mCol) = Grid.TextMatrix(i, n)
                    mCol = mCol + 1
                End If
            Next
            mrow = mrow + 1
        Next
        wsheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True
End Sub

Private Sub Grid_DblClick()
    Dim mrow As Integer, mCol As Integer
    mrow = Grid.RowSel
    mCol = Grid.ColSel
    Grid.Col = mCol
    Grid.Row = mrow
    If mCol = 5 Then
        TxtValue.Text = ""
        'Grid.TextMatrix(mrow, 5) = ""
        If Grid.TextMatrix(mrow, mCol) <> "" Then TxtValue.Text = Grid.TextMatrix(mrow, mCol)
        TxtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth
        TxtValue.Visible = True
        TxtValue.SetFocus
    End If

End Sub

Private Sub TxtValue_Click()
    TxtValue.Text = Grid.TextMatrix(Grid.RowSel, Grid.ColSel)
End Sub

Private Sub TxtValue_KeyDown(KeyCode As Integer, Shift As Integer)
        Dim mrow As Integer
        If KeyCode = 13 Then
             If TxtValue.Text <> "" Then
                    TxtValue.Visible = False
                    Grid.TextMatrix(Grid.RowSel, Grid.ColSel) = Val(TxtValue.Text)
                    If Val(TxtValue.Text) > 100 Then
                        MsgBox "Percentage not accept more than 100", vbOKOnly + vbInformation
                        GridData.TextMatrix(GridData.Row, GridData.Col) = 5
                        Exit Sub
                    ElseIf Val(TxtValue.Text) <> 0 Then
                        Dim mBuyQty As Double, mBuyPer As Double, mBuyAmt As Double, mBuyRate As Double
                        Dim mGL As Double, mPL As Double
                         PurchaseRate = Grid.TextMatrix(Grid.RowSel, 6)
                         mClose = Grid.TextMatrix(Grid.RowSel, 11)
                         mPL = Round(Val((Round(PurchaseRate, 2) - Val(mClose)) / PurchaseRate) * 100, 2)

                        cnnData.Execute "Update TmpStkVal1 Set BuyPer = " & Val(Grid.TextMatrix(Grid.RowSel, Grid.ColSel)) & " Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                        cnnData.Execute "Update TmpStkVal1 Set BuyRate = Round(SRate,2) - Round(Srate*" & Val(Grid.TextMatrix(Grid.RowSel, Grid.ColSel)) & "/100,2) Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                        cnnData.Execute "Update TmpStkVal1 Set BuyAmt = Round(BuyQty*BuyRate,2) Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                        cnnData.Execute "Update TmpStkVal1 Set GL = Round(SQty*SRate,2)-Round(SQty*Clos,2) Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                        cnnData.Execute "Update TmpStkVal1 Set PL = " & mPL & " Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                    End If
                    Grid.Row = Grid.RowSel
                    mCol = 1
                    Grid.ColSel = 1
                    CmdRefresh_Click
                    Grid.SetFocus
             Else
                    TxtValue.Visible = False
                    mCol = 1
                    Grid.RowSel = mrow
                    Grid.ColSel = 1
                    Grid.Col = 1
                    Grid.Row = mrow
            End If
       End If
End Sub
