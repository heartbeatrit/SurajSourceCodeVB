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
      RowHeightMin    =   300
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
            mCol = 2
            For n = Grid.FixedCols To Grid.Cols - 1
                'If n <> 12 Then
                    If Grid.ColWidth(n) <> 0 Then
                        .Cells(mrow, mCol) = Grid.TextMatrix(i, n)
                        mCol = mCol + 1
                    End If
                'Else
                 '       .Cells(mrow, mCol) = Grid.TextMatrix(i, n)
                 '       mCol = mCol + 1
                'End If
            Next
            mrow = mrow + 1
        Next
        wsheet.UsedRange.Font.Size = 14
        wsheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True
End Sub

Private Sub Form_Load()
    AutoAdjustColumnWidths
End Sub

Sub AutoAdjustColumnWidths()
    Dim col As Integer
    Dim row As Integer
    Dim maxWidth As Integer
    Dim textWidth As Integer
    Dim strText As String

    ' Loop through each column in the grid
    For col = 0 To Grid.Cols - 1
        ' Skip column if the width is 0
        If Grid.ColWidth(col) > 0 Then
            maxWidth = 0
            ' Loop through each row to calculate the max text width in this column
            For row = 0 To Grid.Rows - 1
                ' Get the text in the current cell
                strText = Grid.TextMatrix(row, col)
                
                ' Set the text width using Printer object's TextWidth method
                textWidth = Printer.textWidth(strText)
                
                ' Update the maxWidth if the current text width is larger
                If textWidth > maxWidth Then
                    maxWidth = textWidth
                End If
            Next row

            ' Set the column width to the max text width (optionally add padding)
            ' Ensure the width is not less than the default minimum column width
            If maxWidth > 0 Then
                Grid.ColWidth(col) = maxWidth + 500 ' Add padding (e.g., 500)
            End If
        End If
    Next col
End Sub

