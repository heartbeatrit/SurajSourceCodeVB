VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.UserControl allocation 
   ClientHeight    =   1935
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2535
   ScaleHeight     =   1935
   ScaleWidth      =   2535
   Begin VB.ComboBox cmballocation 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   840
      Sorted          =   -1  'True
      TabIndex        =   0
      Tag             =   "PROD"
      Top             =   720
      Visible         =   0   'False
      Width           =   1500
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   1935
      Left            =   0
      TabIndex        =   1
      Tag             =   "PROD"
      Top             =   0
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   3413
      _Version        =   393216
      BackColor       =   16777215
      Rows            =   1
      FixedRows       =   0
      RowHeightMin    =   350
      BackColorBkg    =   16777215
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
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
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
End
Attribute VB_Name = "allocation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
    Dim rsAllocation As New ADODB.Recordset
    Dim mRow As Integer
    Dim i As Integer
    Public Event nextsetfocus()
    Public mblankgrid As Boolean
    Public mCheckGrade As Boolean
    Public mTempFile As String
    Public mGridRow As Integer
    Public mAllocationCanEdit As String
    
Public Function GetData(xitemcode As String)
    'Grid.BackColorFixed = FrmLot.gridcycle.BackColorFixed
    OpenRsView rsAllocation, "", "", "Select allocation from allocated where code='" + xitemcode + "' order by displayorder"
    If rsAllocation.EOF = False Then
        With grid
            rsAllocation.MoveFirst
            .Rows = 0
            .Cols = 2
            Do Until rsAllocation.EOF
                .Rows = .Rows + 1
                    mRow = .Rows - 1
                .TextMatrix(mRow, 0) = rsAllocation.Fields("allocation")
                rsAllocation.MoveNext
            Loop
            .ColWidth(0) = 800
            .ColWidth(1) = .Width - 800 - 100
            .ColAlignment(1) = 1
            .FixedCols = 1
        End With
    Else
        grid.Rows = 0
        grid.Cols = 0
    End If
    rsAllocation.Close
    mGridRow = grid.Rows
End Function

Private Sub cmballocation_LostFocus()
    grid.TextMatrix(grid.RowSel, grid.ColSel) = cmballocation.text
End Sub

Private Sub Grid_Click()
    cmballocation.Visible = False
    If grid.ColSel = 0 Then Exit Sub
    mRow = grid.RowSel
    
    If InStr(UCase(mAllocationCanEdit), UCase(grid.TextMatrix(mRow, 0))) = 0 Then Exit Sub
    
    Call comboboxaddfromdata(cmballocation, "select dft from allocations where name='" + grid.TextMatrix(mRow, 0) + "'", "dft")
    With grid
        .Row = mRow
        .Col = 1
        cmballocation.Top = .Top + .CellTop
        cmballocation.Left = .Left + .CellLeft
        cmballocation.Width = .CellWidth - 150
        cmballocation.text = .TextMatrix(mRow, 1)
        'Addded By Ritesh in Edit mode
        'If UCase(gEntrymode) = "EDIT" Then
        cmballocation.text = ""
        'End If
        cmballocation.Visible = True
    End With
    cmballocation.SetFocus
End Sub


Private Sub cmballocation_Click()
    OpenRsView rsAllocation, "allocations", " name='" + grid.TextMatrix(mRow, 0) + "' and Dft='" + cmballocation.text + "'"
    If rsAllocation.EOF = False Then
        grid.TextMatrix(mRow, 1) = cmballocation.text
        If rsAllocation.Fields("RelatedTo") <> "" Then
            Dim mrelatedto  As String
            Dim mrelatedto1 As String
            mrelatedto = rsAllocation.Fields("RelatedTo")
            If InStr(1, mrelatedto, "~") <> 0 Then
                Do While mrelatedto <> ""
                    mrelatedto1 = Mid(mrelatedto, 1, InStr(1, mrelatedto, "~") - 1)
                    For i = 0 To grid.Rows - 1
                        If grid.TextMatrix(i, 0) = Mid(mrelatedto1, 1, InStr(1, mrelatedto1, "^") - 1) Then
                            grid.TextMatrix(i, 1) = Mid(mrelatedto1, InStr(1, mrelatedto1, "^") + 1, Len(mrelatedto1))
                        End If
                    Next
                    mrelatedto = Mid(mrelatedto, InStr(1, mrelatedto, "~") + 1, Len(mrelatedto))
                Loop
            End If
        End If
    End If
    rsAllocation.Close
End Sub

Private Sub cmballocation_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        grid.TextMatrix(mRow, 1) = cmballocation.text
        cmballocation.Visible = False
        If mRow < grid.Rows - 1 Then
            mRow = mRow + 1
            grid.RowSel = mRow
            grid.ColSel = 1
            grid.Row = mRow
            Grid_Click
        Else
            RaiseEvent nextsetfocus
        End If
    End If
End Sub

Private Sub Grid_Scroll()
    cmballocation.Visible = False
End Sub

Private Sub UserControl_Initialize()
    UserControl.Height = grid.Height
    UserControl.Width = grid.Width
End Sub

Private Sub UserControl_Resize()
    grid.Height = UserControl.Height
    grid.Width = UserControl.Width
End Sub

Public Function GetFirstRow()
    If grid.Rows > 0 Then
        With grid
            .Row = 0
            .Col = 1
            .RowSel = 0
            .ColSel = 1
        End With
    End If
    Grid_Click
End Function

Public Function SaveData(xdatabase As ADODB.Recordset)
    For i = 0 To grid.Rows - 1
        xdatabase.Fields("X" + grid.TextMatrix(i, 0)) = IIf(grid.TextMatrix(i, 1) <> "", grid.TextMatrix(i, 1), "")
    Next
End Function

Public Function CheckBlankGrid()
    mblankgrid = False
    mCheckGrade = False
    For i = 0 To grid.Rows - 1
        If Trim(grid.TextMatrix(i, 1)) = "" Then
            mblankgrid = True
            Exit For
        End If
        'Added By Ritesh for Validation of Grade match with finish product
        If gSubtype = "WO" And Right(gType, 1) <> "L" Then
            If UCase("X" + grid.TextMatrix(i, 0)) = "XGRADE" Then
                If grid.TextMatrix(i, 1) <> FindValue("Select Isnull(xGrade,'') from " + frmworkord.mTempFile + " Where Sno = '" + frmworkord.txtsno.text + "'") Then
                    mCheckGrade = True
                    Exit Function
                End If
            End If
        End If
    Next
    
End Function

Public Function PickDataFromTable(xdatabase As ADODB.Recordset)
    For i = 0 To grid.Rows - 1
        grid.TextMatrix(i, 1) = xdatabase.Fields("X" + grid.TextMatrix(i, 0))
    Next
End Function

Public Function UnitConvertion(xitemcode As String, xtype As String, xprefix As String, xsrl As String, xsno As String, xqty As numtxt, xqty2 As numtxt, xunit As String, xunit2 As String, xtempfile As String, xfirstqty As Boolean)
    If xitemcode = "" Then Exit Function
    Dim mdec As Integer
    Dim mdec2 As Integer
    mdec = Val(FindValue("select Isnull(NoOfDecimal,0) from unitmaster where ShortName='" + xunit + "'"))
    If xunit2 <> "" Then mdec2 = FindValue("select NoOfDecimal from unitmaster where ShortName='" + xunit2 + "'")
    
    DeleteData xtempfile, "", " type='" + xtype + "' and srl='" + xsrl + "' and sno='" + xsno + "'"
    OpenRsAdd rsAllocation, xtempfile, ""
    With rsAllocation
        .AddNew
        Call NullValueChange(rsAllocation)
        For i = 0 To grid.Rows - 1
            If Trim(grid.TextMatrix(i, 1)) <> "" Then
                .Fields(grid.TextMatrix(i, 0)) = Val(IIf(grid.TextMatrix(i, 1) <> "", grid.TextMatrix(i, 1), ""))
            End If
        Next
        !Type = xtype
        !Prefix = xprefix
        !srl = xsrl
        !Sno = xsno
        !Qty = xqty.text
        !Qty2 = xqty2.text
        .Update
    End With
    rsAllocation.Close
    
    Dim mequation As String
    mequation = FindValue("select " + IIf(Val(xqty2.text) = 0, "equation", "RevEquation") + " from unitconversion where code='" + xitemcode + "' and unit1code='" + xunit2 + "'")
    If mequation <> "" Then
        'On Error GoTo mError
        rsAllocation.CursorLocation = adUseClient
        rsAllocation.Open "Select isnull(" + mequation + ",0) as result from " + xtempfile + " where type='" + xtype + "' and sno='" + xsno + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsAllocation.RecordCount > 0 Then
            If Val(xqty.text) = 0 Then
                xqty.GetData Round(rsAllocation.Fields("result"), mdec)
            Else
                xqty2.GetData Round(rsAllocation.Fields("result"), mdec2)
            End If
        End If
        rsAllocation.Close
    Else
        Dim mFactor1 As Double, moperator1 As String
        mFactor1 = Val(FindValue("select IsNull(Factor1,0) From UnitConversion where code='" + xitemcode + "' and unit1code='" + xunit2 + "'"))
        moperator1 = FindValue("select IsNull(operator1,'') From UnitConversion where code='" + xitemcode + "' and unit1code='" + xunit2 + "'")
        If mFactor1 <> 0 And moperator1 <> "" Then
            Dim mQty As Double
            If xfirstqty = False Then
                If moperator1 = "/" Then mQty = xqty2.text / mFactor1
                If moperator1 = "*" Then mQty = xqty2.text * mFactor1
                If moperator1 = "+" Then mQty = xqty2.text + mFactor1
                If moperator1 = "-" Then mQty = xqty2.text - mFactor1
                If mQty <> 0 Then xqty.GetData Round(mQty, mdec)
            Else
                If moperator1 = "/" Then mQty = xqty.text / mFactor1
                If moperator1 = "*" Then mQty = xqty.text * mFactor1
                If moperator1 = "+" Then mQty = xqty.text + mFactor1
                If moperator1 = "-" Then mQty = xqty.text - mFactor1
                If mQty <> 0 Then xqty2.GetData Round(mQty, mdec)
            End If
        End If
    End If
'mError:
 '   Exit Function
End Function

Public Function EditData(xdatabase As ADODB.Recordset)
    For i = 0 To grid.Rows - 1
        grid.TextMatrix(i, 1) = xdatabase.Fields("X" + grid.TextMatrix(i, 0))
    Next
End Function

Public Function ChangeOdThk(xOd As String, xThk As String, xLength As String)
    With grid
        For i = 0 To .Rows - 1
            If UCase(.TextMatrix(i, 0)) = "OD" Then .TextMatrix(i, 1) = xOd
            If UCase(.TextMatrix(i, 0)) = "THK" Then .TextMatrix(i, 1) = xThk
            'Not required Length
            If UCase(.TextMatrix(i, 0)) = "LENGTH" And xLength <> "" Then .TextMatrix(i, 1) = xLength
        Next
    End With
End Function

Public Function ChangeAllocation(xName As String, xvalue As String)
    With grid
        For i = 0 To .Rows - 1
            If UCase(.TextMatrix(i, 0)) = UCase(xName) Then .TextMatrix(i, 1) = xvalue
        Next
    End With
End Function

Public Function FindAllocValue(mAlloc As String) As String
    FindAllocValue = ""
    For i = 0 To grid.Rows - 1
        If UCase(grid.TextMatrix(i, 0)) = UCase(mAlloc) Then FindAllocValue = grid.TextMatrix(i, 1)
    Next
End Function

Public Function AllocationString(Optional mSkipSomeAllocation As String = "", Optional mSetOnlyAllocations As String = "") As String
    AllocationString = ""
    If grid.Rows > 0 Then
        Dim i As Integer
        For i = 0 To grid.Rows - 1
            If mSetOnlyAllocations <> "" Then
                If InStr(UCase(mSetOnlyAllocations), UCase(grid.TextMatrix(i, 0))) <> 0 Then
                    AllocationString = AllocationString + "x" + grid.TextMatrix(i, 0) + "='" + grid.TextMatrix(i, 1) + "' And "
                End If
            ElseIf (mSkipSomeAllocation <> "" And InStr(UCase(mSkipSomeAllocation), UCase(grid.TextMatrix(i, 0))) = 0) Or mSkipSomeAllocation = "" Then
                AllocationString = AllocationString + "x" + grid.TextMatrix(i, 0) + "='" + grid.TextMatrix(i, 1) + "' And "
            End If
        Next
        If Right(AllocationString, 4) = "And " Then AllocationString = Mid(AllocationString, 1, Len(AllocationString) - 4)
    End If
End Function

Public Sub GridEnable(mEnable As Boolean)
    grid.Enabled = mEnable
End Sub

Public Sub BlankGrid()
    grid.Rows = 0: grid.Cols = 0
End Sub

Public Function AllocationValue() As String
    AllocationValue = ""
    If grid.Rows = 0 Then Exit Function
    For i = 0 To grid.Rows - 1
        AllocationValue = AllocationValue + grid.TextMatrix(i, 0) + "~" + grid.TextMatrix(i, 1) + "^"
    Next
    
End Function

Public Function SetAllocationValue(mStr As String) As String
    Dim mArr() As String, n As Integer
    mArr() = Split(UCase(mStr), "^")
    If grid.Rows <> 0 Then
        For i = 0 To UBound(mArr)
            For n = 0 To grid.Rows - 1
                If InStr(mArr(i), UCase(grid.TextMatrix(n, 0))) <> 0 Then
                    grid.TextMatrix(n, 1) = Mid(mArr(i), InStr(mArr(i), "~") + 1)
                End If
            Next
        Next
    End If
End Function
