VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmRefAdj 
   BackColor       =   &H008EAFC1&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Reference Adjustment"
   ClientHeight    =   4710
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11175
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
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4710
   ScaleWidth      =   11175
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtValue 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   6960
      TabIndex        =   7
      Top             =   4080
      Width           =   1335
   End
   Begin VB.TextBox txtAdjAmt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   360
      Left            =   4680
      Locked          =   -1  'True
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   4080
      Width           =   1335
   End
   Begin VB.TextBox txtAmt 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   360
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   4080
      Width           =   1335
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   3615
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   6376
      _Version        =   393216
      BackColor       =   16777215
      Cols            =   10
      FixedCols       =   0
      RowHeightMin    =   400
      BackColorFixed  =   14673902
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   "YearCode| Type |Prefix|  Doc.No. |Sno|   Doc. Date   |   Doc. Amt.   |  Pending Amt.  | Adjusted Amt. | Full Adjust"
      _NumberOfBands  =   1
      _Band(0).Cols   =   10
   End
   Begin XButtons.XButton cmdaccept 
      Height          =   465
      Left            =   8760
      TabIndex        =   1
      Top             =   4080
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmRefAdj.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1904686
   End
   Begin XButtons.XButton cmddiscard 
      Height          =   465
      Left            =   9840
      TabIndex        =   2
      Top             =   4080
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "FrmRefAdj.frx":03D2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1904686
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Adjusted Amt."
      Height          =   255
      Left            =   3120
      TabIndex        =   5
      Top             =   4080
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Amount "
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   4080
      Width           =   1335
   End
End
Attribute VB_Name = "FrmRefAdj"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mTempTableot As String, mSno As String, mFormat As String, mCode As String, mFlag As String
    Dim mRow As Integer, mCol As Integer
    
Private Sub cmdaccept_Click()
    'On Error Resume Next
    If Val(txtAmt.text) < Val(txtAdjAmt.text) Then
        MsgBox "Ajustment amount not allow more than document amount", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    SaveData
    
    Me.Tag = "S"
    Me.Hide
End Sub

Private Sub cmddiscard_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub Form_Activate()
   ' On Error Resume Next
    FetchData
End Sub

Private Sub Grid_Click()
    On Error Resume Next
    mRow = Grid.RowSel
    mCol = Grid.ColSel
    
    If Grid.TextMatrix(mRow, 8) = 0 Then Exit Sub
     Dim a As Integer
           
    If Grid.ColSel = 11 Then
        If Val(Grid.TextMatrix(mRow, 10)) <> 0 Then
            Grid.TextMatrix(mRow, 10) = 0
            For a = 0 To Grid.Cols - 1
                Grid.Row = mRow
                Grid.Col = a
                Grid.CellBackColor = vbWhite
            Next
        Else
            If Val(Grid.TextMatrix(mRow, 9)) > Val(txtAmt.text) Then
                Grid.TextMatrix(mRow, 10) = Val(txtAmt.text)
            Else
                Grid.TextMatrix(mRow, 10) = Val(Grid.TextMatrix(mRow, 9))
            End If
            For a = 0 To Grid.Cols - 1
            Grid.Row = mRow
            Grid.Col = a
            Grid.CellBackColor = vbGreen
            Next
        End If
    End If
    
    If mCol = 10 Then
        Grid.Row = mRow
        Grid.Col = mCol
        txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
        txtValue.text = Grid.TextMatrix(mRow, 10)
        txtValue.Visible = True
        txtValue.SetFocus
    End If
    CalcAmt
    'txtValue.Visible = False
End Sub

Private Sub Grid_LostFocus()
    'txtValue.Visible = False
End Sub

Private Sub txtValue_Change()
    If Val(txtValue.text) > Val(Grid.TextMatrix(mRow, 8)) Then
        txtValue.text = 0
    End If
    Grid.TextMatrix(mRow, 9) = Val(txtValue.text)
    CalcAmt
End Sub

Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then txtValue.Visible = False: Exit Sub
    If InStr("38 40", KeyCode) = 0 Then Exit Sub
    
    If KeyCode = 38 Then
        If mRow > 1 Then mRow = mRow - 1
    End If
    If KeyCode = 40 Then
        If mRow < Grid.Rows - 1 Then mRow = mRow + 1
    End If
    
    Grid.RowSel = mRow
    Grid.Row = mRow
    Grid.Col = mCol
    Grid_Click
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
    NumericText KeyAscii, txtValue
End Sub

Public Sub SaveData()
    'On Error Resume Next
    Dim rsData As New ADODB.Recordset, i As Integer
    CnnDatabase.BeginTrans
    CnnDatabase.Execute "Delete from " + mTempTableot + " where Sno='" + mSno + "'"
    
    OpenRsAdd rsData, mTempTableot, ""
    FrmReceiptEdit.txtNarr.text = "Bill No(s): "
    For i = Grid.FixedRows To Grid.Rows - 1
        If Val(Grid.TextMatrix(i, 10)) <> 0 Then
            'MainTYpe|SubType| Type |yearcode|Prefix|Doc.No.|Sno| Doc. Date | Doc. Amt. | Pending Amt. | Adjusted Amt. | Full Adjust
            '   1        2      3      4      5      6      7            8             9      |     10
            rsData.AddNew
            NullValueChange rsData
            rsData!Sno = mSno
            rsData!Code = mCode
            rsData!aType = Grid.TextMatrix(i, 2)
            rsData!aYearCode = Grid.TextMatrix(i, 3)
            rsData!aPrefix = Grid.TextMatrix(i, 4)
            rsData!aSerial = Grid.TextMatrix(i, 5)
            rsData!aSno = CStr(Grid.TextMatrix(i, 6))
            
            rsData!Amount = Val(Grid.TextMatrix(i, 10))
            rsData!BillNumber = CStr(Grid.TextMatrix(i, 12))
            rsData!AmainType = FindValue("Select MainType from Doctypes where Branch ='" + gBranch + "' and code ='" + Grid.TextMatrix(i, 2) + "'")
            rsData.Update
            If FrmReceiptEdit.txtNarr.text = "Bill No(s): " Then
                FrmReceiptEdit.txtNarr.text = FrmReceiptEdit.txtNarr.text + CStr(Grid.TextMatrix(i, 12))
            Else
                FrmReceiptEdit.txtNarr.text = FrmReceiptEdit.txtNarr.text + ", " + CStr(Grid.TextMatrix(i, 12))
            End If
        End If
    Next
    rsData.Close
    
   CnnDatabase.CommitTrans
End Sub

Private Sub FetchData()
    'On Error Resume Next
    'MainTYpe|SubType| Type |Prefix|Doc.No.|Sno| Doc. Date | Doc. Amt. | Pending Amt. | Adjusted Amt. | Full Adjust
    '   1        2      3      4      5      6      7            8             9      |     10
    txtValue.Visible = False
    With Grid
        .ColWidth(0) = 0
       ' .ColWidth(4) = 0
        '.ColWidth(6) = 0
    End With
    
    Dim rsData As New ADODB.Recordset
    
    If UCase(gEntrymode) <> "A" Then
        OpenRsView rsData, "", "", "Select O.MainType,O.SubType,O.Type,O.YearCode,O.Prefix,O.Srl as [Doc.No.],O.Sno," _
            & "Convert(Varchar(10),O.DocDate,103) as [Doc. Date],O.Amount as [Doc. Amt.],O.Pending as [Pending Amt.]," _
            & " 0 as [Adjusted Amt.],'' as  [Full Adjust],BillNUmber as BillNumber ,Convert(Varchar(10),O.BillDate,103) as BillDate " _
            & " from outstanding O left outer join addonrs on Addonrs.branch = o.branch and AddonRs.Type = O.Type and " _
            & " Addonrs.Prefix = O.Prefix And Addonrs.Srl = O.Srl " _
            & " Where O.Pending > 0 And O.Branch ='" + gBranch + "' And O.Code='" + mCode + "'" _
            & "   and O.Flag='" + mFlag + "'", ""
    Else
        Dim m As String
        m = "Select O.MainType,O.SubType,O.Type,O.Prefix,O.Srl as [Doc.No.],O.Sno," _
            & "Convert(Varchar(10),O.DocDate,103) as [Doc. Date],O.Amount as [Doc. Amt.],O.Pending as [Pending Amt.]," _
            & " isnull(T.Amount,0) as [Adjusted Amt.],'' as  [Full Adjust],Addonrs.F002 as BillNumber ,Convert(Varchar(10),O.BillDate,103) as BillDate " _
            & " from Outstanding O left outer join addonrs on Addonrs.branch = o.branch and AddonRs.Type = O.Type and " _
            & " Addonrs.Prefix = O.Prefix And Addonrs.Srl = O.Srl " _
            & " Left outer Join " + mTempTableot + " T on T.aType=O.Type and T.aPrefix=O.Prefix and T.aSerial=O.Srl and T.Sno='" + mSno + "' " _
            & " Where O.Branch ='" + gBranch + "' And O.Code='" + mCode + "'" _
            & " and O.Pending>0 and O.Flag='" + mFlag + "'"

        OpenRsView rsData, "", "", m, ""
    End If
'
    If rsData.EOF = False Then
        Set Grid.DataSource = rsData
    Else
        Set Grid.DataSource = Nothing
    End If
    rsData.Close
    Grid.ColWidth(1) = 0
    Grid.ColWidth(3) = 0
    Grid.ColWidth(4) = 0
End Sub

Private Sub CalcAmt()
    Dim i As Integer
    txtAdjAmt.text = ""
    For i = Grid.FixedRows To Grid.Rows - 1
        txtAdjAmt.text = Val(txtAdjAmt.text) + Val(Grid.TextMatrix(i, 10))
    Next
End Sub

Private Sub txtValue_LostFocus()
    txtValue.Visible = False
End Sub
