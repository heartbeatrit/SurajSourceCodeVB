VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmFind 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6075
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   10485
   ClipControls    =   0   'False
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
   ScaleHeight     =   6075
   ScaleWidth      =   10485
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtValue 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   3360
      TabIndex        =   7
      Top             =   5280
      Width           =   975
   End
   Begin VB.OptionButton optInAnyWord 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Any Where"
      Height          =   375
      Left            =   9000
      Style           =   1  'Graphical
      TabIndex        =   3
      Tag             =   "MM"
      Top             =   4380
      Width           =   1215
   End
   Begin VB.OptionButton optInWholeWord 
      BackColor       =   &H00E0E0E0&
      Caption         =   "By First Character"
      Height          =   375
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   2
      Tag             =   "MM"
      Top             =   4380
      Value           =   -1  'True
      Width           =   1815
   End
   Begin VB.TextBox txtSearch 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   630
      Left            =   2040
      TabIndex        =   1
      Top             =   4260
      Width           =   3135
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   3375
      Left            =   240
      TabIndex        =   0
      Top             =   720
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   5953
      _Version        =   393216
      FixedCols       =   0
      RowHeightMin    =   600
      BackColorFixed  =   14737632
      BackColorSel    =   16744576
      BackColorBkg    =   16777215
      FocusRect       =   0
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin ReportCenter.xpcmdbutton cmdAccept 
      Height          =   735
      Left            =   6840
      TabIndex        =   8
      Top             =   5160
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1296
      Caption         =   "Accept"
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
   Begin ReportCenter.xpcmdbutton cmdDiscard 
      Height          =   735
      Left            =   8640
      TabIndex        =   9
      Top             =   5160
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   1296
      Caption         =   "Discard"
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
   Begin VB.Line Line1 
      X1              =   0
      X2              =   10920
      Y1              =   5040
      Y2              =   5040
   End
   Begin VB.Label lblSearch 
      BackStyle       =   0  'Transparent
      Caption         =   "Search Text"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   6
      Tag             =   "NN"
      Top             =   4320
      Width           =   1575
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Searching By"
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
      Left            =   5280
      TabIndex        =   5
      Tag             =   "NN"
      Top             =   4380
      Width           =   1695
   End
   Begin VB.Label lblHeading 
      BackStyle       =   0  'Transparent
      Caption         =   "Product Group  Master"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Tag             =   "NN"
      Top             =   80
      Width           =   2535
   End
   Begin VB.Image ImageBar 
      Height          =   375
      Left            =   -120
      Picture         =   "FrmFind.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   18975
   End
End
Attribute VB_Name = "FrmFind"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mFormopen As Boolean, mMultiSelect As Boolean
    Dim mRow As Integer, mCol As Integer
    
    Public mFormat As String
    Public mName As String, mCode As String
    Public mType As String, mSrl As String, mYearCode As String, mDocDate As String
    Public mEffDate As String, mBomType As Integer
    
    Public mItem As String, mColor As String, mModel As String, mTillPurchDate As String
    Public mChassis As String, mEngine As String, mLocal As String, mKey As String
    
Private Sub cmdAccept_Click()
    Me.Tag = "": mCode = "": mName = ""
    Dim mRow As Integer, mCol As Integer
    If mMultiSelect = True Then
        If mFormat = "PURCHASEORDER" Then
            For mCol = Grid.FixedRows To Grid.Rows - 1
                Grid.Row = mCol
                Grid.Col = 1
                If Grid.CellBackColor = vbGreen Then
                    Me.Tag = Me.Tag + "'" + Grid.TextMatrix(mCol, 0) + Grid.TextMatrix(mCol, 1) + Grid.TextMatrix(mCol, 2) + Grid.TextMatrix(mCol, 3) + "',"
                End If
            Next
        End If
        If Me.Tag <> "" Then Me.Tag = Mid(Me.Tag, 1, Len(Me.Tag) - 1)
    Else
        mRow = Grid.RowSel
        If UCase(mFormat) = "ALLOTMENT" Then
            Me.Tag = Grid.TextMatrix(mRow, 0) + Grid.TextMatrix(mRow, 1)
        ElseIf mFormat = "CHASSIS" Then
            Me.Tag = "S"
            mChassis = Grid.TextMatrix(mRow, 1)
            mEngine = Grid.TextMatrix(mRow, 2)
            mLocal = Grid.TextMatrix(mRow, 3)
            mKey = Grid.TextMatrix(mRow, 4)
        ElseIf mFormat = "INTIMATION" Then
            Me.Tag = Grid.TextMatrix(mRow, 0) + Grid.TextMatrix(mRow, 1) + Grid.TextMatrix(mRow, 2)
        ElseIf mFormat = "PURCHASE" Or mFormat = "INVADJ" Or mFormat = "MRPPRODPLAN" Or mFormat = "TABLERESERVE" Then
            mYearCode = Grid.TextMatrix(mRow, 0)
            mType = Grid.TextMatrix(mRow, 1)
            mSrl = Grid.TextMatrix(mRow, 2)
            mDocDate = Grid.TextMatrix(mRow, 3)
            If mSrl <> "" Then Me.Tag = "S"
        Else
            If Grid.TextMatrix(mRow, 0) <> "" Then Me.Tag = Grid.TextMatrix(mRow, 0)
            mCode = Grid.TextMatrix(mRow, 0)
            mName = Grid.TextMatrix(mRow, 1)
        End If
    End If
    mFormat = ""
    Me.Hide
End Sub

Private Sub cmdDiscard_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub Form_Activate()
    If mFormopen = False Then
        Dim rsData As New ADODB.Recordset, mStr As String
        If Me.Tag <> "" Then
            If UCase(Me.Tag) = "ALLOTMENT" Then
                mFormat = Me.Tag
                lblHeading.Caption = "Allotment List"
                Grid.FixedRows = 1
                mStr = "Select o.Prefix,o.ordNumber as [Allotment No.],Convert(Varchar(10),o.DocDate,103) as [Booking Date],M.Name as [Party Name],I.Name as [Model], S.InvNumber as [Color] " _
                    & " from ordersStk S " _
                    & " Inner Join orders o on o.Type=S.Type And o.Prefix=S.Prefix and o.Srl=S.Srl" _
                    & " Inner Join Master M on M.Code=o.Code" _
                    & " Inner Join ItemMaster I on I.Code=S.Code" _
                    & " Where S.SubType='os' " _
                    & " order by o.ordNumber"
                OpenRsView rsData, , , , mStr
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                    Grid.ColWidth(0) = 2000
                    Grid.ColWidth(1) = 2000
                    Grid.ColWidth(2) = 2000
                    Grid.ColWidth(3) = 2000
                    Grid.ColWidth(4) = 2000
                End If
                rsData.Close
                mMultiSelect = False
            ElseIf UCase(Me.Tag) = "CHASSIS" Then
                mFormat = Me.Tag
                lblHeading.Caption = "Chassis/Engine List"
                Grid.FixedRows = 1
                mStr = "Select Convert(Varchar(10),S.DocDate,103) as [Purch. Date],S.BillNumber as [Chassis No.],S.GINNumber as [Engine No.],S.IssueNo as [Local No.],S.Process as [Key No] " _
                    & " From Stock S " _
                    & " Where S.Pending>0 And Code='" + mItem + "' And Workorder='" + mColor + "' and NotinStock=0 " _
                    & " " + IIf(mTillPurchDate <> "", " And DocDate<='" + MMddYY(mTillPurchDate) + "'", "") _
                    & " order by 1"
                OpenRsView rsData, , , , mStr
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                    Grid.ColWidth(0) = 1200
                    Grid.ColWidth(1) = 2000
                    Grid.ColWidth(2) = 2000
                    Grid.ColWidth(3) = 2000
                    Grid.ColWidth(4) = 2000
                End If
                rsData.Close
                mMultiSelect = False
            ElseIf UCase(Me.Tag) = "INTIMATION" Then
                mFormat = Me.Tag
                lblHeading.Caption = "Delivery order List"
                Grid.FixedRows = 1
                mStr = "Select S.Type,S.Prefix,S.Srl as [D.o. No.],Convert(Varchar(10),S.DocDate,103) as [Date],M.Name as [Party],K.BillNumber as [Chassis No.],Substring(S.ordNumber,9,20) as [Allotment No.]" _
                    & " From Sales S" _
                    & " Inner Join Stock K on K.Type=S.Type And K.Prefix=S.Prefix and K.Srl=S.Srl" _
                    & " Inner Join Master M on M.Code=S.Code" _
                    & " Inner Join ItemMaster I on I.Code=K.Code" _
                    & " Where S.SubType='oc' And K.Pending>0" _
                    & " order by K.Srl"
                OpenRsView rsData, , , , mStr
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                    Grid.ColWidth(0) = 0
                    Grid.ColWidth(1) = 0
                    Grid.ColWidth(2) = 2000
                    Grid.ColWidth(3) = 2000
                    Grid.ColWidth(4) = 2000
                End If
                rsData.Close
                mMultiSelect = False
            Else
                Dim mRepStr As String
                mMultiSelect = IIf(Left(Me.Tag, 1) = "M", True, False)
                mRepStr = Mid(Me.Tag, 2)
                If Mid(UCase(mRepStr), 1, 6) = "SELECT" Then
                    Grid.FixedRows = 1
                    OpenRsView rsData, , , , mRepStr
                    If rsData.EOF = False Then
                        Set Grid.DataSource = rsData
                        GridWidthDefine
                        If Grid.Rows > 1 Then Grid.FixedRows = 1
                    End If
                    rsData.Close
                End If
            End If
        End If
        mFormopen = True
        
        If mFormat = "TAXMASTER" Then
            Grid.ColWidth(0) = 1500
            Grid.ColWidth(1) = Grid.Width - 1700
        End If
    End If
End Sub

Private Sub Form_Load()
    mFormopen = False
    Grid.Rows = 1: Grid.Rows = 2
    mMultiSelect = False
End Sub

Private Sub GridWidthDefine()
    If UCase(mFormat) = "CODENAME" Or mFormat = "CUSTOMER" Then
        Grid.ColWidth(0) = 0
        Grid.ColWidth(1) = Grid.Width - 100
    ElseIf UCase(mFormat) = "PURCHASE" Then
        Grid.ColWidth(0) = 0
        Grid.ColWidth(1) = 0
        Grid.ColWidth(2) = 800
        Grid.ColWidth(3) = 1200
        Grid.ColWidth(4) = 1000
        Grid.ColWidth(5) = 1200
        Grid.ColWidth(6) = 3000
        Grid.ColWidth(7) = 1200
    ElseIf UCase(mFormat) = "INVADJ" Then
        '.Tag = "NSelect P.YearCode,P.Type,P.Srl,Convert(Varchar(10),P.DocDate,103) as DocDate,P.Code,I.Name,P.Qty"
        Grid.ColWidth(0) = 0
        Grid.ColWidth(1) = 500
        Grid.ColWidth(2) = 800
        Grid.ColWidth(3) = 1200
        Grid.ColWidth(4) = 1200
        Grid.ColWidth(5) = 3000
        Grid.ColWidth(6) = 1200
    ElseIf UCase(mFormat) = "TABLERESERVE" Then
        '.Tag = "NSelect P.YearCode,P.Type,P.Srl,Convert(Varchar(10),P.DocDate,103) as DocDate,P.Code,I.Name,P.Qty"
        Grid.ColWidth(0) = 0
        Grid.ColWidth(1) = 500
        Grid.ColWidth(2) = 800
        Grid.ColWidth(3) = 1200
        Grid.ColWidth(4) = 2000
        Grid.ColWidth(5) = 1000
        Grid.ColWidth(6) = 1000
    ElseIf UCase(mFormat) = "MRPBOM" Then
        Grid.ColWidth(0) = 1200
        Grid.ColWidth(1) = 3000
    ElseIf UCase(mFormat) = "SALESORDER" Then
        With Grid
            .ColWidth(0) = 0
            .ColWidth(1) = 0
            .ColWidth(2) = 800
            .ColWidth(3) = 0
            .ColWidth(4) = 1200   'date
            .ColWidth(5) = 1200   'DeliveryDate
            .ColWidth(6) = 1000   'Item Code
            .ColWidth(7) = 3000   'Item Name
            .ColWidth(8) = 1000   'Qty.
            .ColWidth(9) = 1000   'Pending
        End With
        'Select o.YearCode,o.Type,o.Srl,o.Sno,Convert(Varchar(10),o.DocDate,103) as DocDate,o.DeliveryDate as [Delivery Date],I.Code as [Item Code],I.Name as [Item Name],o.Qty,o.Pending,o.Rate from ordersStk where o.Party='" + mCode + "' And o.Type='Sor' And o.Pending>0 order by o.DocDate,o.Type,o.Srl
        
    End If
End Sub

Private Sub Grid_Click()
    'MsgBox Grid.Row
    'Grid.Sort = MSHierarchicalFlexGridLib.SortSettings.flexSortGenericAscending
    'Grid.Sort = MSHierarchicalFlexGridLib.SortSettings.flexSortGenericAscending
    GridSorting Grid
    lblSearch.Caption = "Search " + Grid.TextMatrix(0, Grid.ColSel)
End Sub

Private Sub Grid_DblClick()
    txtValue.Visible = False
    If mMultiSelect = False Then
        If mFormat = "MRPBOM" Then
            mRow = Grid.RowSel
            mCol = Grid.ColSel
            If mCol = 2 Then
                Grid.Row = mRow
                Grid.Col = mCol
                txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
                txtValue.Text = Grid.TextMatrix(mRow, mCol)
                txtValue.Visible = True
                txtValue.SetFocus
            End If
        Else
            cmdAccept_Click
        End If
    Else
        Dim n As Integer
        For n = 0 To Grid.Cols - 1
            Grid.Row = Grid.RowSel
            Grid.Col = n
            If Grid.CellBackColor = vbGreen Then
                Grid.CellBackColor = vbWhite
            Else
                Grid.CellBackColor = vbGreen
                If Left(Me.Tag, 15) = "PACKINGMATERIAL" Then
                    Grid.TextMatrix(Grid.Row, 2) = "1"
                    If Grid.Col = Grid.ColSel Then Grid.Col = Grid.FixedCols
                End If
            End If
        Next
    End If
End Sub

Private Sub Grid_KeyDown(KeyCode As Integer, Shift As Integer)
    txtSearch.Text = Grid.TextMatrix(Grid.Row, Grid.Col)
    Grid.SetFocus
    If InStr("37 38 39 40", CStr(KeyCode)) = 0 Then txtSearch.SetFocus
End Sub

Private Sub Grid_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Grid_DblClick
End Sub

Private Sub txtSearch_Change()
    Dim mCol As Integer, mRow As Integer, i As Integer
    mCol = Grid.Col
    mRow = Grid.Row
    For i = Grid.FixedRows To Grid.Rows - 1
        If optInWholeWord.Value = True Then
            If Mid(UCase(Grid.TextMatrix(i, mCol)), 1, Len(txtSearch.Text)) = UCase(txtSearch.Text) Then
                Grid.Row = i
                Grid.Col = mCol
                Grid.TopRow = i
                Grid.SetFocus
                Exit For
            End If
        Else
            If InStr(UCase(Grid.TextMatrix(i, mCol)), UCase(txtSearch.Text)) <> 0 Then
                Grid.Row = i
                Grid.Col = mCol
                Grid.TopRow = i
                Grid.SetFocus
                Exit For
            End If
        End If
    Next
    txtSearch.SetFocus
End Sub

Private Sub FindItemMaster()
    mMultiSelect = False
    Grid.FixedRows = 1
    Dim rsData As New ADODB.Recordset
    OpenRsView rsData, "ItemMaster", "Flag<>'G'", "Code,Name,Unit", , "Name"
    If rsData.EOF = False Then
        Set Grid.DataSource = rsData
    End If
    If Grid.Rows > 1 Then
        Grid.FixedRows = 1
        Grid.ColWidth(0) = 2000
        Grid.ColWidth(1) = 4000
        Grid.ColWidth(2) = 2000
        Grid.Col = 1
        Grid.Row = 1
        If mName <> "" Then txtSearch.Text = mName
        txtSearch.SetFocus
    End If
End Sub

Private Sub FindMenuMaster(mMenuCode As String)
    mMultiSelect = False
    Grid.FixedRows = 1
    Dim rsData As New ADODB.Recordset
    OpenRsView rsData, , , , "Select I.Code as [Item Code],I.Name as [Item Name],M.Rate as [Rate] from MenuMaster M Inner Join ItemMaster I on I.Code=M.ItemCode Where M.Code='" + mMenuCode + "' order by I.Name"
    If rsData.EOF = False Then
        Set Grid.DataSource = rsData
    End If
    If Grid.Rows > 1 Then
        Grid.FixedRows = 1
        Grid.ColWidth(0) = 2000
        Grid.ColWidth(1) = 4000
        Grid.ColWidth(2) = 2000
        Grid.Col = 1
        Grid.Row = 1
        If mName <> "" Then txtSearch.Text = mName
        txtSearch.SetFocus
    End If
End Sub

Private Sub txtSearch_KeyDown(KeyCode As Integer, Shift As Integer)
    If InStr("37 38 39 40", CStr(KeyCode)) <> 0 Then Grid.SetFocus
End Sub

Private Sub txtSearch_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdAccept_Click
End Sub

Private Sub txtValue_Change()
    Grid.TextMatrix(mRow, mCol) = Val(txtValue.Text)
End Sub

Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 38 Or KeyCode = 40 Then
        If KeyCode = 38 And mRow > 1 Then
            mRow = mRow - 1
        ElseIf KeyCode = 40 And mRow < Grid.Rows - 1 Then
            mRow = mRow + 1
        End If
        Grid.RowSel = mRow
        Grid.ColSel = mCol
        Grid_DblClick
    End If
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtValue.Visible = False
    If mFormat = "MRPBOM" Then NumericText KeyAscii, txtValue
End Sub


