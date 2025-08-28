VERSION 5.00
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
   Begin VB.CommandButton Command2 
      Caption         =   "Excel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11520
      TabIndex        =   1
      Top             =   8280
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Print"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10080
      TabIndex        =   0
      Top             =   8280
      Width           =   1335
   End
End
Attribute VB_Name = "FrmReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 
Private Sub Command1_Click()
    FrmPrintRep.Show vbModal
    If FrmPrintRep.Tag <> "" Then GridPrint Grid
    Unload FrmPrintRep
End Sub

Private Sub Command2_Click()
     Dim Excel As Excel.Application, workbook As workbook, wsheet As Worksheet, mFactor As Currency, mRow As Integer, mCol As Integer
    Set Excel = New Excel.Application
    Set workbook = Excel.Workbooks.Add
    Set wsheet = workbook.ActiveSheet
    With wsheet.Rows
        mRow = 3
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
End Sub

