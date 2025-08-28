VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "mshflxgd.ocx"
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
   Begin ReportCenter.xpcmdbutton cmdDiscard 
      Height          =   735
      Left            =   8760
      TabIndex        =   9
      Top             =   5160
      Width           =   1455
      _ExtentX        =   2566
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
   Begin ReportCenter.xpcmdbutton cmdAccept 
      Height          =   735
      Left            =   7200
      TabIndex        =   8
      Top             =   5160
      Width           =   1455
      _ExtentX        =   2566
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
      Height          =   390
      Left            =   1680
      TabIndex        =   1
      Top             =   4380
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
   Begin VB.Line Line1 
      X1              =   0
      X2              =   10920
      Y1              =   5040
      Y2              =   5040
   End
   Begin VB.Label Label1 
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
      Height          =   375
      Left            =   240
      TabIndex        =   6
      Tag             =   "NN"
      Top             =   4440
      Width           =   1695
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
        ElseIf mFormat = "PACKINGMATERIAL" Then
            For mCol = Grid.FixedRows To Grid.Rows - 1
                Grid.Row = mCol
                Grid.Col = 1
                If Grid.CellBackColor = vbGreen Then
                    Me.Tag = Me.Tag + Grid.TextMatrix(mCol, 0) + "^" + Grid.TextMatrix(mCol, 2) + "~"
                End If
            Next
        ElseIf mFormat = "SALESORDER" Then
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
        If mFormat = "PURCHASE" Or mFormat = "INVADJ" Or mFormat = "MRPPRODPLAN" Or mFormat = "TABLERESERVE" Then
            mYearCode = Grid.TextMatrix(mRow, 0)
            mType = Grid.TextMatrix(mRow, 1)
            mSrl = Grid.TextMatrix(mRow, 2)
            mDocDate = Grid.TextMatrix(mRow, 3)
            If mSrl <> "" Then Me.Tag = "S"
        ElseIf mFormat = "MRPBOM" Then
            Dim i As Integer
            For i = Grid.FixedRows To Grid.Rows - 1
                If Val(Grid.TextMatrix(i, 2)) <> 0 Then
                    Me.Tag = Me.Tag + Grid.TextMatrix(i, 0) + "~" + CStr(Val(Grid.TextMatrix(i, 2))) + "^"
                End If
            Next
        ElseIf mFormat = "CUSTOMER" Then
            If Grid.TextMatrix(mRow, 0) <> "" Then Me.Tag = Grid.TextMatrix(mRow, 0)
            mCode = Grid.TextMatrix(mRow, 0)
            mName = Grid.TextMatrix(mRow, 1)
            
        ElseIf mFormat = "PICKBOM" Then
            If Grid.TextMatrix(mRow, 0) <> "" Then Me.Tag = Grid.TextMatrix(mRow, 0)
            mCode = Grid.TextMatrix(mRow, 0)
            mName = Grid.TextMatrix(mRow, 1)
            mBomType = IIf(Left(Grid.TextMatrix(mRow, 2), 1) = "M", 0, IIf(Left(Grid.TextMatrix(mRow, 2), 1) = "C", 1, 2))
            mEffDate = Grid.TextMatrix(mRow, 3)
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
        Dim rsData As New ADODB.Recordset
        If Me.Tag <> "" Then
            If InStr(UCase(Me.Tag), "FIND") <> 0 Then
                If UCase(Me.Tag) = "FINDITEMMASTER" Then
                     FindItemMaster
                End If
            ElseIf InStr(UCase(Me.Tag), "MENUMASTER") <> 0 Then
                FindMenuMaster Mid(Me.Tag, 11)
            ElseIf Me.Tag = "MRPBOM" Then
                Grid.FixedRows = 1
                OpenRsView rsData, , , , "Select ItemBom.Code,ItemMaster.Name,Cast(0 as Money) as [Qty.] from ItemBom Inner Join ItemMaster on ItemMaster.Code=ItemBom.Code group by ItemBom.Code,ItemMaster.Code,ItemMaster.Name order by ItemMaster.Name"
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                End If
                rsData.Close
                GridWidthDefine
            ElseIf Me.Tag = "MRPPRODPLAN" Then
                Grid.FixedRows = 1
                OpenRsView rsData, , , , "Select P.YearCode,P.Type,P.Srl,P.DocDate,P.Code,I.Name,P.Qty from Production P Inner Join ItemMaster I on I.Code=P.Code order by P.DocDate,P.Type,P.Srl,P.Sno"
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                End If
                rsData.Close
            ElseIf Me.Tag = "CUSTOMER" Then
                Grid.FixedRows = 1
                OpenRsView rsData, , , , "Select Code,Name from Master where Flag='L' and BaseGr='D' order by Name"
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                End If
                rsData.Close
            ElseIf Me.Tag = "TABLERESERVE" Then
                Grid.FixedRows = 1
                OpenRsView rsData, , , , "Select YearCode,Type,Srl,Convert(Varchar(10),DocDate,103) as DocDate,ShortNote as Customer,DeliverAddr as Address,Ltrim(Rtrim(Str(Qty))) as [No. of Pax] from orders where Type='TRV'  order by DocDate"
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                End If
                rsData.Close
            ElseIf Me.Tag = "SALESORDER" Then
                lblHeading.Caption = "Sales order List"
                Grid.FixedRows = 1
                OpenRsView rsData, , , , "Select o.YearCode,o.Type,o.Srl,o.Sno,Convert(Varchar(10),o.DocDate,103) as DocDate,o.DeliveryDate as [Delivery Date],I.Code as [Item Code],I.Name as [Item Name],o.Qty,o.Pending,o.Rate from ordersStk o  Inner Join ItemMaster I on I.Code=o.Code where o.Party='" + mCode + "' And o.Type='Sor' And o.Pending>0 order by o.DocDate,o.Type,o.Srl"
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                End If
                rsData.Close
                mMultiSelect = True
            ElseIf Left(Me.Tag, 11) = "PARTYREMARK" Then
                lblHeading.Caption = "Party Remark"
                Grid.FixedRows = 1
                OpenRsView rsData, , , , "Select DocDate,PartyRemark from rSales Where PartyContact='" + Mid(Me.Tag, 12) + "' And Branch='" + gBranch + "'"
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                    Grid.ColWidth(0) = 1500
                    Grid.ColWidth(1) = Grid.Width - 1500 - 100
                End If
                rsData.Close
                mMultiSelect = False
            ElseIf Me.Tag = "PICKBOM" Then
                lblHeading.Caption = "Pick From Bill of Material"
                Grid.FixedRows = 1
                rsData.Open "Select Distinct B.Code as [Code],I.Name as [Product Name]," _
                    & " (Case when B.BomType=0 then 'Manufacturing' else (Case when B.BomType=1 then 'Consumption' else 'Kit & Set' End) End) as BomType, " _
                    & " Convert(Varchar(10),B.EffectiveDate,103) as [Effective Date]" _
                    & " From ItemBom B" _
                    & " Inner Join ItemMaster I on I.Code=B.Code" _
                    & " Where Convert(Varchar(10),EffectiveDate,103)+str(BomType) in (Select Top 1 Convert(Varchar(10),EffectiveDate,103)+str(Bomtype) From ItemBom A where Code=B.Code And BomType=B.BomType) " _
                    & " order by I.Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                    Grid.ColWidth(0) = 1500
                    Grid.ColWidth(1) = 3000
                    Grid.ColWidth(2) = 1000
                    Grid.ColWidth(3) = 1500
                End If
                rsData.Close
                mMultiSelect = False
                mFormat = Me.Tag
            ElseIf Left(Me.Tag, 15) = "PACKINGMATERIAL" Then
                mMultiSelect = True
                Grid.FixedRows = 1
                OpenRsView rsData, "ItemMaster", "Grp='" + FindData("ItemMaster", "Code", "Upper(Name)='PACKING MATERIAL'") + "'", "Code,Name,0 as Qty"
                If rsData.EOF = False Then
                    Set Grid.DataSource = rsData
                End If
                rsData.Close
                If InStr(Me.Tag, "~") <> 0 Then
                    Dim mArr() As String, i As Integer, n As Integer, X As Integer
                    mArr() = Split(Mid(Me.Tag, 16), "~")
                    For i = Grid.FixedRows To Grid.Rows - 1
                        For n = 0 To UBound(mArr())
                            If Grid.TextMatrix(i, 0) = Left(mArr(n), InStr(mArr(n), "^") - 1) Then
                                Grid.TextMatrix(i, 2) = Val(Mid(mArr(n), InStr(mArr(n), "^") + 1))
                                For X = 0 To Grid.Cols - 1
                                    Grid.Row = i: Grid.Col = X
                                    Grid.CellBackColor = vbGreen
                                Next
                                Exit For
                            End If
                        Next
                    Next
                End If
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
        If mFormat = "PURCHASE" Then
            mYearCode = "": mType = "": mSrl = ""
        End If
        
        If mFormat = "TAXMASTER" Then
            Grid.ColWidth(0) = 1500
            Grid.ColWidth(1) = Grid.Width - 1700
        End If
    End If
End Sub

Private Sub Form_Load()
    FormSetup Me, False
    mFormopen = False
    Grid.Rows = 1: Grid.Rows = 2
    mMultiSelect = False
    cmdAccept.ImageSetup "Select", "Select"
    cmdDiscard.ImageSetup "Delete", "Discard"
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
