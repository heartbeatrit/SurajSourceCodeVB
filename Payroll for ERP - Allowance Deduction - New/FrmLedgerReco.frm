VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmLedgerReco 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   ClientHeight    =   8805
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   15015
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8805
   ScaleWidth      =   15015
   WindowState     =   2  'Maximized
   Begin MSComCtl2.DTPicker txtClearDate 
      Height          =   375
      Left            =   1440
      TabIndex        =   20
      Top             =   3480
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
      Format          =   182779905
      CurrentDate     =   43622
   End
   Begin VB.PictureBox Picture3 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   0
      ScaleHeight     =   1185
      ScaleWidth      =   14985
      TabIndex        =   3
      Top             =   600
      Width           =   15015
      Begin VB.ComboBox CmbLedger 
         BackColor       =   &H00C0E0FF&
         Enabled         =   0   'False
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
         ItemData        =   "FrmLedgerReco.frx":0000
         Left            =   2040
         List            =   "FrmLedgerReco.frx":000A
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   120
         Width           =   6255
      End
      Begin MSComCtl2.DTPicker FromDate 
         Height          =   375
         Left            =   2040
         TabIndex        =   6
         Top             =   600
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
         Format          =   182779905
         CurrentDate     =   43622
      End
      Begin MSComCtl2.DTPicker ToDate 
         Height          =   375
         Left            =   4920
         TabIndex        =   8
         Top             =   600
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
         Format          =   182779905
         CurrentDate     =   43622
      End
      Begin XButtons.XButton CmdGenerate 
         Height          =   465
         Left            =   7200
         TabIndex        =   18
         ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
         Top             =   600
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Refresh"
         Picture         =   "FrmLedgerReco.frx":0017
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   525920
      End
      Begin VB.Label LblOpCr 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cr"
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
         Left            =   12840
         TabIndex        =   15
         Top             =   600
         Width           =   375
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Opening"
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
         Left            =   8760
         TabIndex        =   12
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label LblOp 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "0"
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
         Left            =   10320
         TabIndex        =   11
         Top             =   600
         Width           =   2295
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "To Date"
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
         Left            =   3720
         TabIndex        =   9
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "From Date"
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
         Left            =   120
         TabIndex        =   7
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Account"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   120
         TabIndex        =   5
         Top             =   120
         Width           =   4215
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      FillColor       =   &H00FDDCA4&
      ForeColor       =   &H80000008&
      Height          =   560
      Left            =   0
      ScaleHeight     =   525
      ScaleWidth      =   14985
      TabIndex        =   0
      Top             =   0
      Width           =   15015
      Begin XButtons.XButton cmdClose 
         Height          =   525
         Left            =   14520
         TabIndex        =   1
         ToolTipText     =   "Close the Form"
         Top             =   0
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   926
         ImageLeft       =   5
         Picture         =   "FrmLedgerReco.frx":038E
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   919004
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Bank Reco"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   4215
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   6135
      Left            =   0
      TabIndex        =   10
      Top             =   1920
      Width           =   14895
      _ExtentX        =   26273
      _ExtentY        =   10821
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   390
      BackColorFixed  =   15919837
      BackColorBkg    =   15919837
      GridColorFixed  =   0
      GridLinesFixed  =   1
      AllowUserResizing=   3
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton Command2 
      Height          =   465
      Left            =   120
      TabIndex        =   17
      Top             =   8280
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "Transfer"
      Picture         =   "FrmLedgerReco.frx":0B4C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   394816
   End
   Begin XButtons.XButton XButton1 
      Height          =   465
      Left            =   1440
      TabIndex        =   19
      ToolTipText     =   "Go Ahead"
      Top             =   8280
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmLedgerReco.frx":13BE
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   394816
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   2760
      TabIndex        =   21
      Top             =   8280
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmLedgerReco.frx":19F8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   394816
   End
   Begin VB.Label LblClCr 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Cr"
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
      Left            =   12960
      TabIndex        =   16
      Top             =   8400
      Width           =   375
   End
   Begin VB.Label LblCl 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "0"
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
      Left            =   10320
      TabIndex        =   14
      Top             =   8400
      Width           =   2295
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Closing"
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
      Left            =   8760
      TabIndex        =   13
      Top             =   8400
      Width           =   1095
   End
End
Attribute VB_Name = "FrmLedgerReco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim AccessDatabase As New ADODB.Connection, reptopmargin As Integer
  
Private Sub cmdClose_Click()
    Unload Me
End Sub
Public Function FindValueAccess(mstr As String) As String
    FindValueAccess = ""
    Dim rsData As New ADODB.Recordset
    rsData.CursorLocation = adUseClient
    rsData.Open mstr, AccessDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        If IsNull(rsData.Fields(0).Value) <> True Then
        FindValueAccess = rsData.Fields(0).Value
        Else
        End If
    End If
    rsData.Close
End Function

Private Sub CmdGenerate_Click()
    Dim mCode As String
    mCode = Mid(CmbLedger.Text, InStr(1, CmbLedger.Text, "^") + 2, Len(CmbLedger.Text))
    Dim mstr As String, mRecordSet As New ADODB.Recordset
    mstr = "Select  Subtype,Srl,DocDate,BillNo,BillDate,Contractor,Code,AltCode,Credit,Debit,Case When ClearDate>'" + Format(ToDate.Value, "DD-MMM-YYYY") + "' then '' else Convert(Varchar(10),Cleardate,103) end,Cheque From ContractorLedger Where Code ='" + mCode + "' and Docdate between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and '" + Format(ToDate.Value, "DD-MMM-YYYY") + "' ORDER BY ContractorLedger.Docdate,ContractorLedger.Subtype,ContractorLedger.Srl"
    mRecordSet.Open mstr, Xmain.gsDbDbf, adOpenDynamic, adLockReadOnly
    GridData.Rows = 2
    Dim i As Integer
    i = 0
    
    LblOp.Caption = Val(FindValueAccess("Select Opening from Master Where Id=" + Trim(mCode) + ""))
    LblOp.Caption = Val(LblOp.Caption) + Val(FindValue("Select isnull(sum(debit-Credit),0) From ContractorLedger Where Code ='" + mCode + "' and Docdate < '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and cleardate<'" + Format(FromDate.Value, "DD-MMM-YYYY") + "' and Convert(varchar(10),cleardate,103)<>'01/01/1900'"))
    If Val(LblOp.Caption) < 0 Then
        LblOpCr.Caption = "Cr"
    Else
        LblOpCr.Caption = "Dr"
    End If
    GridData.Clear
    GridData.Rows = 2
    GridData.Cols = 12
            GridData.TextMatrix(i, 0) = "Type"
            GridData.TextMatrix(i, 1) = "Srl"
            GridData.TextMatrix(i, 2) = "DocDate"
            GridData.TextMatrix(i, 3) = "Bill No"
            GridData.TextMatrix(i, 4) = "Bill Date"
            GridData.TextMatrix(i, 5) = "Contractor"
            GridData.TextMatrix(i, 6) = "Perticular"
            GridData.TextMatrix(i, 7) = "Credit"
            GridData.TextMatrix(i, 8) = "Debit"
            GridData.TextMatrix(i, 9) = "Balance"
            GridData.TextMatrix(i, 10) = "ClearDate"
            GridData.TextMatrix(i, 11) = "Cheque"
            
    
    GridData.ColWidth(0) = 500
    GridData.ColWidth(1) = 1100
    GridData.ColWidth(2) = 1200
    GridData.ColWidth(3) = 1100
    GridData.ColWidth(4) = 1200
    GridData.ColWidth(5) = 1000
    GridData.ColWidth(6) = 2500
    GridData.ColWidth(7) = 1000
    GridData.ColWidth(8) = 1000
    GridData.ColWidth(9) = 1200
    GridData.ColWidth(10) = 1500
    GridData.ColWidth(11) = 1500
    
    i = 1
    Dim mTotalCr As String
    Dim mTotalDr As String
    mTotalCr = 0
    mTotalDr = 0
    If mRecordSet.EOF <> True Then
        Do While mRecordSet.EOF <> True
            GridData.TextMatrix(i, 0) = mRecordSet.Fields(0)
            GridData.TextMatrix(i, 1) = mRecordSet.Fields(1)
            GridData.TextMatrix(i, 2) = mRecordSet.Fields(2)
            GridData.TextMatrix(i, 3) = mRecordSet.Fields(3)
            GridData.TextMatrix(i, 4) = mRecordSet.Fields(4)
            GridData.TextMatrix(i, 5) = mRecordSet.Fields(5)
            Dim mC As String
            mC = mRecordSet.Fields(7)
            GridData.TextMatrix(i, 6) = FindValueAccess("Select Name from Master Where Id=" + mRecordSet.Fields(7) + "")
            GridData.TextMatrix(i, 7) = mRecordSet.Fields(8)
            GridData.TextMatrix(i, 8) = mRecordSet.Fields(9)
            'GridData.TextMatrix(i, 9) = mRecordSet.Fields(10)
            
            If mRecordSet.Fields(10) = "01/01/1900" Then
                GridData.TextMatrix(i, 10) = ""
            Else
                GridData.TextMatrix(i, 10) = mRecordSet.Fields(10)
            End If
            
            GridData.TextMatrix(i, 11) = mRecordSet.Fields(11)
            
            If Val(GridData.TextMatrix(i - 1, 9)) <> 0 And Format(mRecordSet.Fields(10), "DD/MM/YYYY") <> "01/01/1900" And Format(mRecordSet.Fields(10), "DD/MM/YYYY") <> "" Then
                GridData.TextMatrix(i, 9) = Val(GridData.TextMatrix(i - 1, 9)) + Val(GridData.TextMatrix(i, 8)) - Val(GridData.TextMatrix(i, 7))
            ElseIf Val(GridData.TextMatrix(i - 1, 9)) = 0 And Format(mRecordSet.Fields(10), "DD/MM/YYYY") <> "01/01/1900" And Format(mRecordSet.Fields(10), "DD/MM/YYYY") <> "" Then
                GridData.TextMatrix(i, 9) = Val(LblOp.Caption) + Val(GridData.TextMatrix(i, 8)) - Val(GridData.TextMatrix(i, 7))
            ElseIf Val(GridData.TextMatrix(i - 1, 9)) <> 0 And Format(mRecordSet.Fields(10), "DD/MM/YYYY") = "01/01/1900" Then
                GridData.TextMatrix(i, 9) = Val(GridData.TextMatrix(i - 1, 9))
            ElseIf Val(GridData.TextMatrix(i - 1, 9)) = 0 And Format(mRecordSet.Fields(10), "DD/MM/YYYY") = "01/01/1900" Then
                GridData.TextMatrix(i, 9) = Val(LblOp.Caption)
            End If
            mTotalCr = Val(mTotalCr) + Val(GridData.TextMatrix(i, 7))
            mTotalDr = Val(mTotalDr) + Val(GridData.TextMatrix(i, 8))
            
            
            
            If TextWidth(GridData.TextMatrix(i, 6)) > GridData.ColWidth(6) Then
                GridData.RowHeight(i) = 1300
                GridData.Row = i
                GridData.Col = 6
                GridData.WordWrap = True
            End If
            i = i + 1
            GridData.Rows = GridData.Rows + 1
            mRecordSet.MoveNext
        Loop
        
    End If
    mRecordSet.Close
    'GridData.Rows = GridData.Rows + 1
    GridData.Col = 7
    GridData.Row = i
    GridData.CellFontBold = True
    GridData.TextMatrix(i, 7) = mTotalCr
    GridData.Col = 8
    GridData.Row = i
    GridData.TextMatrix(i, 8) = mTotalDr
    GridData.CellFontBold = True
    If GridData.Rows = 2 And GridData.TextMatrix(1, 0) = "" Then
        LblCl.Caption = LblOp.Caption
    Else
        LblCl.Caption = GridData.TextMatrix(i - 1, 9)
    End If
    If Val(LblCl.Caption) < 0 Then
        LblClCr.Caption = "Cr"
    Else
        LblClCr.Caption = "Dr"
    End If
End Sub

Private Sub cmdSave_Click()
    Dim i As Integer
    For i = 1 To GridData.Rows - 1
        Xmain.gsDbDbf.Execute "Update contractorLedger Set Cleardate = '" + Format(GridData.TextMatrix(i, 10), "DD-MMM-YYYY") + "' Where  Subtype='" + GridData.TextMatrix(i, 0) + "' and Srl ='" + GridData.TextMatrix(i, 1) + "' and Docdate = '" + Format(GridData.TextMatrix(i, 2), "DD-MMM-YYYY") + "'"
    Next
    MsgBox "Record Saved", vbOKOnly + vbInformation
    GridData.Clear
    GridData.Rows = 2
End Sub

Private Sub Command2_Click()
  Dim Excel As Excel.Application, WorkBook As WorkBook, wSheet As Worksheet, mFactor As Currency, mRow As Integer, mcol As Integer
  '  FrameProcess.Visible = True
    Set Excel = New Excel.Application
    Set WorkBook = Excel.Workbooks.Add
    Set wSheet = WorkBook.ActiveSheet
    With wSheet.Rows
        'Report Heading
        .Cells(1, 1).Font.Bold = True
        .Cells(1, 1) = "Account's Ledger of " + CmbLedger.Text
        .Cells(2, 1).Font.Bold = True
        .Cells(3, 1).Font.Bold = True
        .Cells(2, 1) = "Date from : " + Format(FromDate.Value, "DD-MMM-YYYY") + " To Date : " + Format(ToDate.Value, "DD-MMM-YYYY")
        .Cells(3, 1) = "Opening Balance : " + LblOp.Caption + " " + LblOpCr.Caption
        mRow = 5
        
        Dim n As Integer, i As Integer
        For i = 0 To GridData.Rows - 1
            mcol = 0
            For n = 1 To GridData.Cols - 1
                .Cells(5, n).Font.Bold = True
                .Cells(mRow, n) = GridData.TextMatrix(i, n)
            Next
            mRow = mRow + 1
        Next
        .Cells(mRow, 1).Font.Bold = True
        .Cells(mRow, 1) = "Closing Balance : " + LblCl.Caption + " " + LblClCr.Caption
        wSheet.Columns("B:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True
   ' FrameProcess.Visible = False

End Sub

Private Sub Form_Load()
'On Error Resume Next
 Me.Top = 500
 Me.Height = 9015
 Me.Width = 15135
 GridData.Width = FrmMain.Width - 500
 'dbcYr.Text = ""
    Set AccessDatabase = Nothing
    AccessDatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb;ms access;Pwd=Parmeshwar"
    FromDate.Value = Now
    ToDate.Value = Now
 'CmbBank.Clear
    CmbLedger.Clear
    Dim rsmain As New ADODB.Recordset
    rsmain.CursorLocation = adUseClient
    rsmain.Open "Select * from Master Where Flag='L'", AccessDatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
        Do While rsmain.EOF <> True
            CmbLedger.AddItem rsmain!Name + " ^ " + CStr(rsmain!ID)
            rsmain.MoveNext
        Loop
    End If
    rsmain.Close
    CmbLedger.Enabled = True
 GridData.Clear
    txtClearDate.Value = Now
End Sub

Private Sub GridData_DblClick()
Dim mRow As Integer, mcol As Integer
    mRow = GridData.RowSel
    mcol = GridData.ColSel
    GridData.Col = mcol
    GridData.Row = mRow
    If mcol = 10 Then
     txtClearDate.Value = Format(Now, "DD/MM/YYYY")
      If GridData.TextMatrix(mRow, mcol) <> "" Then txtClearDate.Value = Format(GridData.TextMatrix(mRow, mcol), "DD/MM/YYYY")
        txtClearDate.Move GridData.Left + GridData.CellLeft, GridData.Top + GridData.CellTop, GridData.CellWidth
        txtClearDate.Visible = True
        GridData.SetFocus
        txtClearDate.SetFocus
   End If
End Sub

Private Sub txtClearDate_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo mError

    If KeyCode = 38 Then
        If GridData.RowSel > 1 Then
            GridData.RowSel = GridData.RowSel - 1
            GridData.ColSel = GridData.ColSel
            txtClearDate.Visible = False
            If Format(txtClearDate.Value, "DD/MM/YYYY") = "01/01/1900" Then
                GridData.TextMatrix(GridData.Row, 10) = ""
            Else
                GridData.TextMatrix(GridData.Row, 10) = Format(txtClearDate.Value, "DD/MM/YYYY")
            End If
            GridData_DblClick
            CalAmt
        End If
    ElseIf KeyCode = 40 Then
        If GridData.RowSel < GridData.Rows - 1 Then
            GridData.RowSel = GridData.RowSel + 1
            GridData.ColSel = GridData.ColSel
            txtClearDate.Visible = False
            If Format(txtClearDate.Value, "DD/MM/YYYY") = "01/01/1900" Then
                GridData.TextMatrix(GridData.Row, 10) = ""
            Else
                GridData.TextMatrix(GridData.Row, 10) = Format(txtClearDate.Value, "DD/MM/YYYY")
            End If
            GridData_DblClick
            CalAmt
        End If
    ElseIf KeyCode = 13 Then
             If txtClearDate.Value <> "" Then
                    txtClearDate.Visible = False
            If Format(txtClearDate.Value, "DD/MM/YYYY") = "01/01/1900" Then
                GridData.TextMatrix(GridData.Row, 10) = ""
            Else
                GridData.TextMatrix(GridData.Row, 10) = Format(txtClearDate.Value, "DD/MM/YYYY")
            End If
                    If GridData.RowSel < GridData.Rows - 1 Then
                        GridData.RowSel = GridData.RowSel + 1
                        GridData.ColSel = GridData.ColSel
                        txtClearDate.Visible = False
                        'GridData.TextMatrix(GridData.Row, GridData.Col) = Format( txtClearDate.value, "DD/MM/YYYY")
                        'GridData_DblClick
                        CalAmt
                    End If
            End If
    ElseIf KeyCode = 27 Then
        txtClearDate.Visible = False
    End If
mError:
Resume Next
End Sub

Private Sub XButton1_Click()
     FrmPrintRep.Show vbModal
    If FrmPrintRep.Tag <> "" Then GridPrint GridData
    Unload FrmPrintRep
End Sub
Private Function CalAmt()
            Dim i As Integer
            For i = 1 To GridData.Rows - 2
                If Val(GridData.TextMatrix(i - 1, 9)) <> 0 And Format(GridData.TextMatrix(i, 10), "DD/MM/YYYY") <> "" Then
                ElseIf Val(GridData.TextMatrix(i - 1, 9)) = 0 And Format(GridData.TextMatrix(i, 10), "DD/MM/YYYY") <> "" Then
                    GridData.TextMatrix(i, 9) = Val(LblOp.Caption) + Val(GridData.TextMatrix(i, 8)) - Val(GridData.TextMatrix(i, 7))
                ElseIf Val(GridData.TextMatrix(i - 1, 9)) <> 0 And Format(GridData.TextMatrix(i, 10), "DD/MM/YYYY") = "" Then
                    GridData.TextMatrix(i, 9) = Val(GridData.TextMatrix(i - 1, 9))
                ElseIf Val(GridData.TextMatrix(i - 1, 9)) = 0 And Format(GridData.TextMatrix(i, 10), "DD/MM/YYYY") = "" Then
                    GridData.TextMatrix(i, 9) = Val(LblOp.Caption)
                End If
            Next
            If GridData.Rows = 2 And GridData.TextMatrix(1, 0) = "" Then
        LblCl.Caption = LblOp.Caption
    Else
        LblCl.Caption = GridData.TextMatrix(i - 1, 9)
    End If
    If Val(LblCl.Caption) < 0 Then
        LblClCr.Caption = "Cr"
    Else
        LblClCr.Caption = "Dr"
    End If
    
End Function
Public Function GridPrint(Grid As MSHFlexGrid)
    Dim mcurrentx As Currency, mcurrenty As Currency, mCellWidth As Integer
    Dim mTColWidth As Integer, mRowHeigh As Integer, mGridWidth As Integer
    Dim mColWidth As Integer, mScaleHeight As Integer, mScaleWidth As Integer
    Dim mRow As Integer, mxRow As Integer, myRow As Integer, mcol As Integer
    Dim LeftMargin As Integer, mtext As String, mTextLast As String, mPageNo As Integer
    Dim mRepCode As String, mFooter As String
    
    mRepCode = Grid.Tag
    mPageNo = 0
    RepLeftMargin = 250
    mScaleHeight = Printer.ScaleHeight
    mScaleWidth = Printer.ScaleWidth
    LeftMargin = RepLeftMargin
    mcurrentx = LeftMargin
    mcol = 0
    mTColWidth = 0
    Printer.Orientation = 2
    
   ' mFooter = FindData(gDataBaseGenStr + "TfatSearch", "SubCodeOf+' --> '+Code", "Code='" + mRepCode + "' And Ltrim(Rtrim(SubCodeOf))<>''")
    
    Do While mcol <> Grid.Cols
        If Grid.ColWidth(mcol) > 50 Then mTColWidth = mTColWidth + Grid.ColWidth(mcol)
        mcol = mcol + 1
    Loop
    
    printerwidthnotset = False
    
    If mTColWidth > mScaleWidth Then
       MsgBox "Print Width Not Proper. Please Resize Some Column.", vbOKOnly + vbInformation
       printerwidthnotset = True
       Exit Function
    End If
    Call GridPrintHeadingNoDatabase(mPageNo, Grid, mTColWidth, mScaleWidth)
    
    'Report Heading - Fixed row Print
    mcurrentx = RepLeftMargin
    mRow = 0
    mcurrenty = reptopmargin
    mcurrenty = 350 + reptopmargin
    Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
    mRow = 0
    mcurrentx = LeftMargin
    Do While mRow <> Grid.FixedRows
        mcol = 0
        Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mRow))
        Do While mcol <> Grid.Cols
            If Grid.ColWidth(mcol) > 50 Then
                Grid.Row = mRow
                Grid.Col = mcol
                mtext = Grid.TextMatrix(mRow, mcol)
                mColWidth = IIf(Grid.ColWidth(mcol) < 0, 1000, Grid.ColWidth(mcol))
                Printer.Font = Grid.CellFontName
                Printer.FontSize = Grid.CellFontSize
                Printer.FontItalic = Grid.CellFontItalic
                Printer.FontBold = True
                Printer.CurrentY = mcurrenty + ((Grid.RowHeight(mRow) - Printer.TextHeight(Trim(mtext))) / 2)
                Printer.CurrentX = mcurrentx + ((mColWidth - Printer.TextWidth(mtext)) / 2)
                Printer.Print mtext
                mcurrentx = mcurrentx + IIf(Grid.ColWidth(mcol) < 0, 1000, Grid.ColWidth(mcol))
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mRow))
            Else
                Grid.Row = mRow
                Grid.Col = mcol
                mtext = Grid.TextMatrix(mRow, mcol)
                mColWidth = IIf(Grid.ColWidth(mcol) < 0, 1000, Grid.ColWidth(mcol))
                Printer.Font = Grid.CellFontName
                Printer.FontSize = Grid.CellFontSize
                Printer.FontItalic = Grid.CellFontItalic
                Printer.FontBold = True
                Printer.CurrentY = mcurrenty + ((Grid.RowHeight(mRow) - Printer.TextHeight(Trim(mtext))) / 2)
                Printer.CurrentX = mcurrentx + ((mColWidth - Printer.TextWidth(mtext)) / 2)
                Printer.Print mtext
                mcurrentx = mcurrentx + IIf(Grid.ColWidth(mcol) < 0, 1000, Grid.ColWidth(mcol))
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mRow))
            
'            ElseIf mCol = 4 Or mCol = 11 Then
'                If frmStockVal.Opt1Above.Value = True And mCol = 11 Then
'
'                Else
'                    Grid.Row = mrow
'                    Grid.Col = mCol
'                    mtext = Grid.TextMatrix(mrow, mCol)
'                    mColWidth = 1000
'                    Printer.Font = Grid.CellFontName
'                    Printer.FontSize = Grid.CellFontSize
'                    Printer.FontItalic = Grid.CellFontItalic
'                    Printer.FontBold = True
'                    Printer.CurrentY = mcurrenty + ((Grid.RowHeight(mrow) - Printer.TextHeight(Trim(mtext))) / 2)
'                    Printer.CurrentX = mcurrentx + ((mColWidth - Printer.TextWidth(mtext)) / 2)
'                    Printer.Print mtext
'                    mcurrentx = mcurrentx + 1000
'                    Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mrow))
'                End If
            End If
            mcol = mcol + 1
        Loop
        mcurrentx = LeftMargin
        mcurrenty = mcurrenty + Grid.RowHeight(mRow)
        Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
        mRow = mRow + 1
    Loop
    
    'Report Body Print
    mRow = Grid.FixedRows
    Dim i As Integer, n As Integer, mMergeRowPrint As Boolean, mOldText As String
    For i = Grid.FixedRows To Grid.Rows - 1
        mcol = 0
        Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mRow))
        mMergeRowPrint = False
        mOldText = ""
        For n = 0 To Grid.Cols - 1
                Grid.Col = n
                Grid.Row = i
'                If n = 4 Or n = 11 Then
'                    If frmStockVal.Opt1Above.Value = True And n = 11 Then
'                        Grid.ColWidth(n) = 0
'                    Else
'                        Grid.ColWidth(n) = 1000
'                    End If
'                End If
            If Grid.ColWidth(n) > 50 Then
                mtext = Grid.TextMatrix(i, n)
                mColWidth = Grid.ColWidth(n)
                Grid.Col = n
                Grid.Row = i
                Printer.Font = Grid.CellFontName
                Printer.FontSize = Grid.CellFontSize
                Printer.FontBold = Grid.CellFontBold
                Printer.FontItalic = Grid.CellFontItalic
                Printer.CurrentX = mcurrentx + 50
                If Grid.RowHeight(i) > 350 Then
                   Printer.CurrentY = mcurrenty
                Else
                   Printer.CurrentY = mcurrenty + ((Grid.RowHeight(i) - Printer.TextHeight(Trim(mtext))) / 2)
                End If
                If n = 13 Then
                    If Grid.ColAlignment(n) >= 7 And Grid.ColAlignment(n) <= 9 Then
                       Printer.CurrentX = mcurrentx + mColWidth - Printer.TextWidth(mtext) - 50
                    End If
                End If
                If Grid.MergeCol(n) = True Then
                    If Grid.TextMatrix(i - 1, n) <> mtext Then
                        Printer.Print mtext
                    End If
                ElseIf Grid.MergeRow(i) = True Then
                    'Changed on 10-02-2011
                    'If mMergeRowPrint = False Then
                    '    Printer.Print mtext
                    '    mMergeRowPrint = True
                    'End If
                    If mtext = mOldText Then
                        mtext = ""
                    Else
                        Printer.Print "                      " + mtext
                        mOldText = mtext
                    End If
                Else
                    If Printer.TextWidth(mtext) > Grid.ColWidth(n) Then
                        'If FindData(gDataBaseGenStr + "TfatSearch", "FitToHeight", "Code='" + mRepCode + "' And Sno='" + CStr(n) + "'") = "True" Then
                         '   Printer.CurrentY = mcurrenty
                            Call GridPrintRowHeight(mRow, n, mtext, Grid.ColWidth(n), Printer.CurrentX, Printer.CurrentY)
                        'Else
                           '     Printer.Print mtext
                        'End If
                    Else
                                Printer.Print mtext
                    End If
                End If
                
                
                Printer.Line (mcurrentx, mcurrenty + Grid.RowHeight(i))-(mcurrentx + Grid.ColWidth(n), mcurrenty + Grid.RowHeight(i))
                If Grid.MergeRow(i) = True Then
                    If n = Grid.Cols - 1 Then
                        Printer.Line (mcurrentx + Grid.ColWidth(n), mcurrenty)-(mcurrentx + Grid.ColWidth(n), mcurrenty + Grid.RowHeight(i))
                    End If
                Else
                    Printer.Line (mcurrentx + IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)), mcurrenty)-(mcurrentx + IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)), mcurrenty + Grid.RowHeight(i))
                End If
                
                mcurrentx = mcurrentx + IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n))
                'mTextLast = Grid.TextMatrix(mRow, mCol)
            End If
            ''''jjmCol = mCol + 1
        Next
        mMergeRowPrint = False
        mcurrentx = LeftMargin
        mcurrenty = mcurrenty + Grid.RowHeight(i)
        
        
        '''jjjmRow = mRow + 1
        If mcurrenty >= (mScaleHeight - 1000) And i <> Grid.Rows Then
                       
            Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
            Printer.CurrentY = mScaleHeight - 250
            Printer.CurrentX = RepLeftMargin
            Printer.FontBold = True
            Printer.FontSize = 6
            Printer.FontName = "Verdana"
           ' Printer.Print "T.fat                    " + mFooter
            
            Printer.CurrentY = mScaleHeight - 250
            Printer.CurrentX = RepLeftMargin + 800
            Printer.FontSize = 6
            Printer.FontName = "Verdana"
            'Printer.Line (mx, my)-(mx + mwidth, my + mheight), , B
            
            Printer.NewPage
            ''Call gridprintheading(rsrep, mpageno, grid)
            Call GridPrintHeadingNoDatabase(mPageNo, Grid, mTColWidth, mScaleWidth)
            mcurrentx = LeftMargin
            mcurrenty = 1300
            Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
            mcurrentx = LeftMargin
            mxRow = 0
            mxcol = 0
            Do While mxRow <> Grid.FixedRows
                mxcol = 0
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mRow))
                Do While mxcol <> Grid.Cols
                    If Grid.ColWidth(mxcol) > 50 Then
                        Grid.Col = mxcol
                        Grid.Row = mxRow
                        mtext = Grid.TextMatrix(mxRow, mxcol)
                        mColWidth = Grid.ColWidth(mxcol)
                        Printer.Font = Grid.CellFontName
                        Printer.FontSize = Grid.CellFontSize
                        Printer.FontItalic = Grid.CellFontItalic
                        Printer.FontBold = True
                        Printer.CurrentY = mcurrenty + ((Grid.RowHeight(mxRow) - Printer.TextHeight(Trim(mtext))) / 2)
                        Printer.CurrentX = mcurrentx + ((mColWidth - Printer.TextWidth(mtext)) / 2)
                        Printer.Print mtext
                        mcurrentx = mcurrentx + Grid.ColWidth(mxcol)
                        Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mxRow))
                    End If
                    mxcol = mxcol + 1
                Loop
              '  Printer.Zoom = 60
                mcurrentx = LeftMargin
                mcurrenty = mcurrenty + Grid.RowHeight(mxRow)
                Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
                mxRow = mxRow + 1
            Loop
        End If
    Next
            
    
        Printer.CurrentY = mcurrenty + 350
        Printer.CurrentX = RepLeftMargin
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Verdana"
        Printer.Print "Closing Balance : " + FrmLedger.LblCl.Caption + " " + FrmLedger.LblClCr.Caption
        
            
'  If Dir(App.Path + "\GOLF.Inf") = "" Then
'    If InStr(1, mRepCode, "Salary") <> 0 Or InStr(1, mRepCode, "Bonus") <> 0 Then
'        Printer.CurrentY = mScaleHeight - 750
'        Printer.CurrentX = RepLeftMargin
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "  ___________"
'
'        Printer.CurrentY = mScaleHeight - 750
'        Printer.CurrentX = RepLeftMargin + 4500
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "___________"
'
'        Printer.CurrentY = mScaleHeight - 750
'        Printer.CurrentX = RepLeftMargin + 9000
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "___________"
'
'
'        Printer.CurrentY = mScaleHeight - 750
'        Printer.CurrentX = RepLeftMargin + 13500
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "___________"
'
'        '2
'        Printer.CurrentY = mScaleHeight - 500
'        Printer.CurrentX = RepLeftMargin
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print ""
'
'        Printer.CurrentY = mScaleHeight - 500
'        Printer.CurrentX = RepLeftMargin + 4500
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "Bipin Prajapati"
'
'        Printer.CurrentY = mScaleHeight - 500
'        Printer.CurrentX = RepLeftMargin + 9000
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "Shilpa Patel"
'
'
''        Printer.CurrentY = mScaleHeight - 500
''        Printer.CurrentX = RepLeftMargin + 13500
''        Printer.FontBold = True
''        Printer.FontSize = 8
''        Printer.FontName = "Verdana"
''        Printer.Print "Kunal Shah"
'
'
'        '3
'        Printer.CurrentY = mScaleHeight - 300
'        Printer.CurrentX = RepLeftMargin
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "Dy. Manager"
'
'        Printer.CurrentY = mScaleHeight - 300
'        Printer.CurrentX = RepLeftMargin + 4500
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "Sr. Manager"
'
'        Printer.CurrentY = mScaleHeight - 300
'        Printer.CurrentX = RepLeftMargin + 9000
'        Printer.FontBold = True
'        Printer.FontSize = 8
'        Printer.FontName = "Verdana"
'        Printer.Print "  Director(Comm.)"
'
'
''        Printer.CurrentY = mScaleHeight - 300
''        Printer.CurrentX = RepLeftMargin + 13500
''        Printer.FontBold = True
''        Printer.FontSize = 8
''        Printer.FontName = "Verdana"
''        Printer.Print "MD & CEO"
'
'    'Over
'   Else
'
'  End If
' End If

    Printer.CurrentY = mScaleHeight - 150
    Printer.CurrentX = RepLeftMargin
    Printer.FontBold = True
    Printer.FontSize = 6
    Printer.FontName = "Verdana"
    
    'Printer.Print "T.fat                    " + mFooter
    
    Printer.CurrentY = mScaleHeight - 150
    Printer.CurrentX = RepLeftMargin + 800
    Printer.FontSize = 6
    Printer.FontName = "Verdana"
    'Printer.Line (mx, my)-(mx + mwidth, my + mheight), , B
    'Printer.Print "Email Generate From T.fat ERP"
    'Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
    Printer.EndDoc
End Function
Public Function GridPrintRowHeight(mRow As Integer, mcol As Integer, mtext As String, mWidth As Integer, mcurx As Integer, mcury As Integer)
       If Printer.TextWidth(mtext) > mWidth Then
          Dim mstr As String
          Dim mstr1 As String
          Dim mline As String
          Dim mPos As Integer
          Dim mx1 As Integer
          Dim mfindmx1 As Boolean
          Dim mLen As Integer
          mbodynarrheight = 0
          mstr = mtext
          mLen = Len(mtext)
          mline = ""
          mfindmx1 = False
          Do While mLen <> 0
             mPos = InStr(1, mstr, " ")
             mx1 = InStr(1, mstr, Chr(10))
             If mx1 <> 0 And mx1 < mPos Then
                mstr1 = Mid(mstr, 1, mx1 - 2)
                mPos = mx1
                mfindmx1 = True
             Else
                mfindmx1 = False
                If mPos <> 0 Then
                   mstr1 = Mid(mstr, 1, mPos)
                   If mPos = Len(mstr) Then
                      mstr = ""
                      mLen = 0
                   End If
                Else
                   mPos = Len(mstr)
                   mstr1 = Mid(mstr, 1, Len(mstr))
                   mstr = ""
                   mLen = 0
                End If
             End If
             If mPos = 0 Then mLen = 0
             If mfindmx1 = True Then
                mline = mline + mstr1
                Printer.CurrentX = mcurx
                mbodynarrheight = mbodynarrheight + 250
                mline = ""
                mstr1 = ""
             ElseIf (Printer.TextWidth(mline) + Printer.TextWidth(mstr1)) > mWidth Then
                Printer.CurrentX = mcurx
                Printer.Print mline
                mbodynarrheight = mbodynarrheight + 260
                mline = ""
             End If
             mline = mline + mstr1
             If (mLen - Len(mstr1)) <> 0 Then
                mstr = Mid(mstr, mPos + 1, Len(mstr))
             End If
             If mLen = 0 Then
                Printer.CurrentX = mcurx
                Printer.Print mline
                mbodynarrheight = mbodynarrheight + 260
             End If
          Loop
       End If
End Function

Public Function GridPrintHeadingNoDatabase(mPageNo As Integer, gridrep As MSHFlexGrid, mTColWidth As Integer, mScaleWidth As Integer)
    Dim xleftmargin As Integer
    Dim xtopmargin As Integer
    Dim my As Integer
    Dim mx As Integer
    'gRepHeading1 = FindData(gDataBaseGenStr + "TfatSearch", "FormatString", "Code='" + gridrep.Tag + "' And Sno=0")
    
    gRepHeading1 = "Account's Ledger Of " + FrmLedger.CmbLedger.Text
    
    'If FindData(gDataBaseGenStr + "TfatSearch", "CalculatedCol", "Code='" + gridrep.Tag + "' And Sno=0") = 1 Then
    '    gRepHeading2 = ""
    'Else
    '    gRepHeading2 = Replace(gRepHeading2, "'", "")
    'End If
    RepLeftMargin = 250
    reptopmargin = 0
    mPageNo = mPageNo + 1
    mx = RepLeftMargin
    my = 200
    
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.FontName = "Tahoma"
    Printer.FontBold = True
    Printer.FontSize = 10
    Printer.FontBold = True
    my = my + 300
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.CurrentX = RepLeftMargin
    my = my + 200
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.Print gRepHeading1 + "                                        Page No. " + Trim(Str(mPageNo)) + "      Run Date " + Format(FindValue("Select getdate()"), "dd-mm-yyyy hh:mm")
    Printer.FontBold = False
    Printer.FontSize = 9
    'Printer.CurrentX = RepLeftMargin + (mScaleWidth / 2)
    
    'Printer.CurrentY = my
    'Printer.FontSize = 10
    'Printer.Print
    gRepHeading2 = "Date From " + Format(FrmLedger.FromDate.Value, "DD/MM/YYYY") + " To " + Format(FrmLedger.ToDate.Value, "DD/MM/YYYY")
    Dim mRepstr1 As String
    mRepstr1 = "Opening Balance : " + FrmLedger.LblOp.Caption + " " + FrmLedger.LblOpCr.Caption
    my = my + 300
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.FontBold = True
    Printer.Print gRepHeading2
    
    my = my + 300
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.FontBold = True
    Printer.Print mRepstr1
    
   ' my = my + 350
    Printer.CurrentY = my
    reptopmargin = my
    'Printer.FontBold = False
End Function

Public Function FitInHeight(mRepCode As String, Grid As MSHFlexGrid)
    Dim i As Integer, n As Integer
    Dim rsReport As New ADODB.Recordset
    Dim rsData As New ADODB.Recordset
    Dim mcol As Integer
    Dim mheading As Integer
    Dim msqlstr1 As String
    Dim mdataval As String
    Grid.Visible = True
    i = 2
    mcol = 0
    'rsReport.CursorLocation = adUseClient
   ' rsReport.Open "Select * from " + gDataBaseGen + ".Dbo.TfatSearch  where Code='" + mRepCode + "' order by Sno", cnndata, adOpenStatic, adLockReadOnly, adCmdText
    i = 1
    For i = Grid.FixedRows To Grid.Rows - 1
     '   rsReport.MoveFirst
        mcol = 0
      '  Do While Not rsReport.EOF
            mcol = mcol + 1
            Grid.Col = mcol
            Grid.Row = i
            If rsReport.Fields("FitToHeight") = True Then
                Dim mtext As String
                Dim mWidth As Integer
                mbodynarrheight = 0
                mWidth = Grid.ColWidth(mcol)
                mtext = Grid.TextMatrix(i, mcol)
                Grid.Row = i
                Grid.Col = mcol
                Printer.FontName = Grid.CellFontName
                Printer.FontSize = Grid.CellFontSize + 1
                If Printer.TextWidth(mtext) > mWidth And InStr(1, mtext, " ") > 0 Then
                    Dim mstr As String
                    Dim mstr1 As String
                    Dim mline As String
                    Dim mPos As Integer
                    Dim mx1 As Integer
                    Dim mLen As Integer
                    mstr = mtext
                    mLen = Len(mtext)
                    mline = ""
                    Do While mLen <> 0
                        mPos = InStr(1, mstr, " ")
                        mx1 = InStr(1, mstr, Chr(10))
                        If mx1 <> 0 And mx1 < mPos Then mbodynarrheight = mbodynarrheight + 250
                        If mPos <> 0 Then
                            mstr1 = Mid(mstr, 1, mPos)
                            If mPos = Len(mstr) Then
                                mstr = ""
                                mLen = 0
                            End If
                        Else
                            mPos = Len(mstr)
                            mstr1 = Mid(mstr, 1, mPos)
                            mLen = 0
                        End If
                        If mx1 = 0 And mPos = 0 Then mLen = 0
                        If mbodynarrheight > 32000 Then Exit Do
                        If (Printer.TextWidth(mline) + Printer.TextWidth(mstr1)) > mWidth Then
                            Printer.CurrentX = mx
                            mbodynarrheight = mbodynarrheight + 250
                            mline = ""
                        End If
                        mline = mline + mstr1
                        If (mLen - Len(mstr1)) <> 0 Then
                            mstr = Mid(mstr, mPos + 1, Len(mstr))
                        End If
                        If mLen = 0 Then
                            Printer.CurrentX = mx
                            mbodynarrheight = mbodynarrheight + 250
                        End If
                    Loop
                    Grid.Row = i
                    Grid.Col = mcol
                    If Grid.MergeCol(mcol) = False Then
                        If Grid.RowHeight(i) < mbodynarrheight Then Grid.RowHeight(i) = mbodynarrheight
                    Else
                        If Grid.TextMatrix(i - 1, mcol) <> Grid.TextMatrix(i, mcol) Then
                            If Grid.RowHeight(i) < mbodynarrheight Then Grid.RowHeight(i) = mbodynarrheight
                        End If
                    End If
                End If
            End If
            
      '      rsReport.MoveNext
      '  Loop
     '   mCol = 0
      '  rsReport.MoveFirst
    Next
    'rsReport.Close
    Grid.Visible = True
End Function

