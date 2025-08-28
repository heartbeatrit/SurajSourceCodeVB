VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmItemAddon 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5430
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9945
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
   ScaleHeight     =   5430
   ScaleWidth      =   9945
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmbAddon 
      Height          =   360
      Left            =   2040
      TabIndex        =   0
      Top             =   4920
      Visible         =   0   'False
      Width           =   2535
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   3855
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   6800
      _Version        =   393216
      Cols            =   5
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      Appearance      =   0
      FormatString    =   "Sno|  Heading |  Value | Type | Reqd."
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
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
      _Band(0).Cols   =   5
   End
   Begin XButtons.XButton cmdDiscard 
      Height          =   465
      Left            =   8565
      TabIndex        =   3
      Top             =   4800
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "FrmItemAddon.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1247874
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   465
      Left            =   7440
      TabIndex        =   4
      Top             =   4800
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmItemAddon.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1247874
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   9960
      Y1              =   4680
      Y2              =   4680
   End
   Begin VB.Label lblheading 
      BackStyle       =   0  'Transparent
      Caption         =   "Addon Field"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   2
      Top             =   120
      Width           =   5055
   End
End
Attribute VB_Name = "FrmItemAddon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mtempaddon As String, msubtype As String, mItemCode As String, mAllocWithUpdate As String, mOrdno As String
    Public mSno As String, mtype As String, mQty As Double, mqty2 As Currency, mAllocStr As String
    Public mUpdateQty As Currency, mUpdateQty2 As Currency
    Dim mRow As Integer, mFormOpen As Boolean
Public Sub PickData()
    On Error Resume Next
    Dim rsAddon As New ADODB.Recordset
    With rsAddon
        Dim MO As String, mO1 As String
        'End If
        If gSubtype = "OC" Then
            .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode+Type+Prefix+Sno+Srl in (" + FrmSaleChalan.txtWOOrderNo.text + ")", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        ElseIf gSubtype = "GT" Then
            'If gSubtype <> "" Then
            If frmgoodstrn.mInd <> "" Then
                .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode+Type+Prefix+Sno+Srl = '" + frmgoodstrn.mInd + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            Else
                .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode = '" + Left(FrmIndent.txtprodwonumber.text, 11) + "' and Type = '" + Mid(FrmIndent.txtprodwonumber.text, 12, 3) + "' And Sno = '" + Mid(FrmIndent.txtprodwonumber.text, 23, 5) + "' And Srl ='" + Right(FrmIndent.txtprodwonumber.text, 6) + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            End If
            'End If
        ElseIf gSubtype = "IP" Then
            .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode = '" + Left(FrmIndent.txtprodwonumber.text, 11) + "' and Type = '" + Mid(FrmIndent.txtprodwonumber.text, 12, 3) + "' And Prefix ='" + Mid(FrmIndent.txtprodwonumber.text, 15, 8) + "' And  Sno = '" + Mid(FrmIndent.txtprodwonumber.text, 23, 5) + "' And Srl ='" + Right(FrmIndent.txtprodwonumber.text, 6) + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        ElseIf gSubtype = "MR" Then
            .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode = '" + Left(FrmIndentMR.txtprodwonumber.text, 11) + "' and Type = '" + Mid(FrmIndentMR.txtprodwonumber.text, 12, 3) + "' And Prefix ='" + Mid(FrmIndentMR.txtprodwonumber.text, 15, 8) + "' And  Sno = '" + Mid(FrmIndentMR.txtprodwonumber.text, 23, 5) + "' And Srl ='" + Right(FrmIndentMR.txtprodwonumber.text, 6) + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        Else
            .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode = '" + Left(frmworkord.txtParent.text, 11) + "' and Type = '" + Mid(frmworkord.txtParent.text, 12, 3) + "' And Prefix ='" + Mid(frmworkord.txtParent.text, 15, 8) + "' And  Sno = '" + frmworkord.txtsno.text + "' And Srl ='" + Right(frmworkord.txtParent.text, 6) + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        End If
        'End If
        If .EOF = False Then
            Dim i As Integer
            For i = Grid.FixedRows To Grid.Rows - 1
                Grid.TextMatrix(i, 3) = .Fields(Grid.TextMatrix(i, 1))
            Next
        End If
        .Close
    End With
End Sub
Public Sub PickData1()
    
    Dim rsAddon As New ADODB.Recordset
    With rsAddon
        Dim MO As String, mO1 As String
        'End If
        If gSubtype = "OC" Then
            .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode+Type+Prefix+Sno+Srl in ('" + mOrdno + "')", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        ElseIf gSubtype = "GT" Then
            'If gSubtype <> "" Then
            If frmgoodstrn.mInd <> "" Then
                .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode+Type+Prefix+Sno+Srl = '" + frmgoodstrn.mInd + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            Else
                .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode = '" + Left(FrmIndent.txtprodwonumber.text, 11) + "' and Type = '" + Mid(FrmIndent.txtprodwonumber.text, 12, 3) + "' And Sno = '" + Mid(FrmIndent.txtprodwonumber.text, 23, 5) + "' And Srl ='" + Right(FrmIndent.txtprodwonumber.text, 6) + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
            End If
            'End If
        ElseIf gSubtype = "MR" Or gSubtype = "IP" Then
            .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode = '" + Left(FrmIndent.txtprodwonumber.text, 11) + "' and Type = '" + Mid(FrmIndent.txtprodwonumber.text, 12, 3) + "' And Prefix ='" + Mid(FrmIndent.txtprodwonumber.text, 15, 8) + "' And  Sno = '" + Mid(FrmIndent.txtprodwonumber.text, 23, 5) + "' And Srl ='" + Right(FrmIndent.txtprodwonumber.text, 6) + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        Else
            .Open "Select * from Addon@D where Branch = '" + gBranch + "' And YearCode = '" + Left(frmworkord.txtParent.text, 11) + "' and Type = '" + Mid(frmworkord.txtParent.text, 12, 3) + "' And Prefix ='" + Mid(frmworkord.txtParent.text, 15, 8) + "' And  Sno = '" + frmworkord.txtsno.text + "' And Srl ='" + Right(frmworkord.txtParent.text, 6) + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        End If
        'End If
        FrmItemAddon.SetData
        On Error Resume Next
        If .EOF = False Then
            Dim i As Integer
            For i = Grid.FixedRows To Grid.Rows - 1
                Grid.TextMatrix(i, 3) = .Fields(Grid.TextMatrix(i, 1))
            Next
        End If
        .Close
    End With
    TempSaveData
End Sub
Public Sub SetData()
    Grid.Rows = 1:    Grid.Rows = 2: Grid.FixedRows = 1
    Dim rsAddon As New ADODB.Recordset, i As Integer, mDate As String, mGrp As String
    mGrp = FindValue("Select IsNull(Grp,'') From ItemMaster where Code='" + mItemCode + "'")
    mDate = MMddYY(FindValue("Select Getdate()"))
    rsAddon.CursorLocation = adUseClient
    If gSubtype <> "WO" Then
        rsAddon.Open "select fld,head,fldtype,reqd,Convert(Varchar(1000),Eqsn) as Eqsn,Convert(Varchar(1000),QueryText) as QueryText From Addons where Hide<>'Y' And subtype='@D' and branch='" + gBranch + "' and effdate<='" + mDate + "' and effdate2>='" + mDate + "' and ApplFor like '%" + mtype + "%' And charindex('" + mGrp + "',convert(varchar(5000),applcode))<>0 group by fld,head,fldtype,reqd,Convert(Varchar(1000),Eqsn),Convert(Varchar(1000),QueryText) order by fld", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    Else
        'rsAddon.Open "select fld,head,fldtype,reqd,Convert(Varchar(1000),Eqsn) as Eqsn,Convert(Varchar(1000),QueryText) as QueryText From Addons where Hide<>'Y' And subtype='@D' and branch='" + gBranch + "' and effdate<='" + mDate + "' and effdate2>='" + mDate + "' and ApplFor like '%" + mtype + "%' And charindex('" + mGrp + "',convert(varchar(5000),applcode))<>0 And Fld in ('F002','F028','F089','F090','F091','F095','F096') group by fld,head,fldtype,reqd,Convert(Varchar(1000),Eqsn),Convert(Varchar(1000),QueryText) order by fld", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        rsAddon.Open "select fld,head,fldtype,reqd,Convert(Varchar(1000),Eqsn) as Eqsn,Convert(Varchar(1000),QueryText) as QueryText From Addons where Hide<>'Y' And subtype='@D' and branch='" + gBranch + "' and effdate<='" + mDate + "' and effdate2>='" + mDate + "' and ApplFor like '%" + mtype + "%' And charindex('" + mGrp + "',convert(varchar(5000),applcode))<>0  group by fld,head,fldtype,reqd,Convert(Varchar(1000),Eqsn),Convert(Varchar(1000),QueryText) order by fld", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    End If
    If rsAddon.EOF = False Then
        rsAddon.MoveFirst
        With Grid
            .Rows = 1
            .Cols = 8
            .TextMatrix(0, 1) = "Sno."
            .TextMatrix(0, 2) = "Heading"
            .TextMatrix(0, 3) = "Value"
            .TextMatrix(0, 4) = "Type"
            .TextMatrix(0, 5) = "Reqd."
            .TextMatrix(0, 6) = "Eqsn"
            .TextMatrix(0, 7) = "QueryText"
            Do Until rsAddon.EOF
                .Rows = .Rows + 1
                mRow = .Rows - 1
                .TextMatrix(mRow, 1) = rsAddon.Fields("fld")
                .TextMatrix(mRow, 2) = rsAddon.Fields("head")
                .TextMatrix(mRow, 3) = ""
                .TextMatrix(mRow, 4) = rsAddon.Fields("FldType")
                .TextMatrix(mRow, 5) = rsAddon.Fields("reqd")
                .TextMatrix(mRow, 6) = rsAddon.Fields("Eqsn")
                .TextMatrix(mRow, 7) = rsAddon.Fields("QueryText")
                rsAddon.MoveNext
            Loop
            .ColWidth(0) = 0
            .ColWidth(1) = 600
            .ColWidth(2) = 2500
            .ColWidth(4) = 0
            .ColWidth(5) = 0
            .ColWidth(6) = 0
            .ColWidth(7) = 0
            .ColWidth(3) = Grid.Width - 4000
            .FixedRows = 1
            .FixedCols = 2
            
            .ColAlignment(3) = 1
        End With
    End If
    rsAddon.Close
    
    If gSubtype <> "GT" And gSubtype <> "WO" And UCase(gEntrymode) <> "ADD" Then GetData
    If (gSubtype = "GT" Or gSubtype = "WO" Or gSubtype = "IP" Or gSubtype = "MR") And UCase(gEntrymode) = "ADD" Then PickData
    If (gSubtype = "GT" Or gSubtype = "WO" Or gSubtype = "IP" Or gSubtype = "MR") And UCase(gEntrymode) <> "ADD" Then GetData
End Sub

Private Sub cmbAddon_Change()
    Grid.TextMatrix(mRow, 3) = cmbAddon.text
End Sub

Private Sub cmbAddon_Click()
    Grid.TextMatrix(mRow, 3) = cmbAddon.text
End Sub

Private Sub cmbAddon_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        cmbAddon.Visible = False
        If (Grid.Rows - 1) > mRow Then
            mRow = mRow + 1
            Grid.RowSel = mRow
            Grid.ColSel = 3
            Grid_Click
        Else
            cmbAddon.Visible = False
            cmdAccept.SetFocus
        End If
    End If
End Sub

Private Sub cmbAddon_Validate(Cancel As Boolean)
    FetchEquation Grid.TextMatrix(mRow, 6)
End Sub

Private Sub cmdaccept_Click()
    If CheckValidations() = False Then Exit Sub
    TempSaveData
    cmbAddon.Clear
    Me.Hide
End Sub

Private Sub cmddiscard_Click()
    Me.Hide
End Sub

Private Sub Form_Activate()
    If mFormOpen = False Then
        mFormOpen = True
        mUpdateQty = 0
        mUpdateQty2 = 0
        mAllocWithUpdate = ""
        GetFirstRow
    End If
    If gSubtype = "GT" Or gSubtype = "MR" Or gSubtype = "IP" Then
        FrmItemAddon.SetData
        'FrmItemAddon.PickData
    End If
    
    If gSubtype = "OC" Then
        FrmItemAddon.PickData1
    End If
End Sub

Private Sub Form_Load()
    CenterMe Me
    mFormOpen = False
End Sub

Private Sub Grid_Click()
    'For suraj
   ' If gSubtype = "OC" Then Exit Sub
    If Grid.ColSel <> 3 Then Exit Sub
    If Grid.TextMatrix(Grid.RowSel, 1) = "" Then Exit Sub
    mRow = Grid.RowSel
    cmbAddon.Clear
    
    If Trim(Grid.TextMatrix(mRow, 7)) <> "" And gSubtype <> "GT" Then
        Dim mStr As String
        mStr = Grid.TextMatrix(mRow, 7)
        mStr = Replace(UCase(mStr), "~CODE", mItemCode)
        mStr = Replace(UCase(mStr), "~QTY2", CStr(mqty2))
        mStr = Replace(UCase(mStr), "~QTY", CStr(mQty))
        comboboxaddfromdata cmbAddon, mStr, ""
        If cmbAddon.ListCount > 0 Then cmbAddon.ListIndex = 0
    Else
        Call comboboxaddfromdata(cmbAddon, "Select dft from addons where subtype='@D' and fld='" + Grid.TextMatrix(mRow, 1) + "' order by fld", "dft")
    End If
    
    If Grid.TextMatrix(mRow, 1) = "F002" And gSubtype = "OC" Then
        Exit Sub
    End If
    If Grid.TextMatrix(mRow, 1) = "F028" And gSubtype = "OC" Then
        Exit Sub
    End If
    cmbAddon.text = Grid.TextMatrix(mRow, 3)
    Grid.Row = mRow
    Grid.Col = 3
    cmbAddon.Top = Grid.Top + Grid.CellTop
    cmbAddon.Left = Grid.Left + Grid.CellLeft
    cmbAddon.Width = Grid.CellWidth
    cmbAddon.Visible = True
    cmbAddon.SetFocus
End Sub

Public Sub SaveData(mYearCode As String, mMainType As String, msubtype As String, mtype As String, mprefix As String, msrl As String, mTouchValue As Currency, mDocDate As String)
    If UCase(gEntrymode) = "EDIT" Then CnnDatabase.Execute "Delete From Addon@D where Yearcode='" + mYearCode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    CnnDatabase.Execute "update " + mtempaddon + " set yearcode='" + mYearCode + "',branch='" + gBranch + "',type='" + mtype + "',prefix='" + mprefix + "',srl='" + msrl + "',docdate='" + Format(mDocDate, "mm/dd/yyyy") + "',touchvalue=" + CStr(mTouchValue)
    CnnDatabase.Execute "Insert Into Addon@D select * from " + mtempaddon
End Sub

Public Function GetFirstRow()
    If Grid.Visible = True Then
        Grid.Row = 1
        Grid.Col = 3
        Grid_Click
    End If
End Function

Public Sub TempSaveData()
    On Error Resume Next
    If Grid.TextMatrix(1, 1) = "" Then Exit Sub
    CnnDatabase.Execute "Delete From " + mtempaddon + " Where Sno='" + mSno + "'"
    Dim rsAddon As New ADODB.Recordset
    With rsAddon
        .Open "Select * from " + mtempaddon + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        .AddNew
        NullValueChange rsAddon
        !Sno = mSno
        !Code = mItemCode
        !Type = mtype
        '!Subtype = msubtype
        Dim i As Integer
            For i = 1 To Grid.Rows - 1
                .Fields(Grid.TextMatrix(i, 1)) = IIf(Grid.TextMatrix(i, 3) <> "", Grid.TextMatrix(i, 3), "")
            Next
        !Authorise = "A00"
        !Authids = gUser
        .Update
        .Close
    End With
End Sub

Public Function deletedatafromtmp()
    If mtempaddon <> "" Then DeleteData mtempaddon, ""
End Function

Public Sub GetData()
    Dim rsAddon As New ADODB.Recordset
    On Error Resume Next
    With rsAddon
        .Open "select * from " + mtempaddon + " where Sno='" + mSno + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        If .EOF = False Then
            Dim i As Integer
            For i = Grid.FixedRows To Grid.Rows - 1
                Grid.TextMatrix(i, 3) = .Fields(Grid.TextMatrix(i, 1))
            Next
        End If
        .Close
    End With
End Sub

Public Sub BlankGrid()
    Dim i As Integer
    With Grid
        For i = .FixedRows To .Rows - 1
            .TextMatrix(i, 3) = ""
        Next
    End With
End Sub

Public Function CheckValidations() As Boolean
    CheckValidations = False
    Dim mTQty As Double
    
    If Grid.TextMatrix(1, 1) <> "" Then
        With Grid
            Dim i As Integer
            For i = .FixedRows To .Rows - 1
                If .TextMatrix(i, 4) = "S" Then
                    If IsNumeric(.TextMatrix(i, 3)) = False Then
                        MsgBox "Dear " + gUser + ", Only numeric data accept in " + .TextMatrix(i, 1) + " " + .TextMatrix(i, 2), vbOKOnly + vbInformation
                        Exit Function
                    End If
                ElseIf .TextMatrix(i, 4) = "D" Then
                    If IsDate(.TextMatrix(i, 3)) = False Then
                        MsgBox "Dear " + gUser + ", Only Date  data accept in " + .TextMatrix(i, 1) + " " + .TextMatrix(i, 2), vbOKOnly + vbInformation
                        Exit Function
                    End If
                End If
                
                If Grid.TextMatrix(i, 5) = "Y" And Trim(.TextMatrix(i, 3)) = "" Then
                    If IsDate(.TextMatrix(i, 3)) = False Then
                        MsgBox "Dear " + gUser + ", Blank data not allowed in " + .TextMatrix(i, 1) + " " + .TextMatrix(i, 2), vbOKOnly + vbInformation
                        Exit Function
                    End If
                End If
                
                If InStr(UCase(Grid.TextMatrix(i, 6)), "%TQTY") <> 0 Then
                    mTQty = mTQty + Val(Grid.TextMatrix(i, 3))
                End If
            Next
        End With
    End If
    
    If mTQty <> 0 And mTQty <> mQty Then
        MsgBox gSal + " Quantity Not Match", vbOKOnly + vbInformation
        Exit Function
    End If
    CheckValidations = True
End Function

Private Function FetchEquation(mEq As String) As Double
    If Trim(mEq) = "" Then Exit Function
    
    On Error GoTo mError
    
    Dim i As Integer, mStr As String, mStr1 As String, mAlloc As String
    
    FetchEquation = 0
    mAlloc = ""
    mEq = UCase(mEq)
    mEq = Replace(UCase(mEq), "%QTY2", CStr(mqty2))
    mEq = Replace(UCase(mEq), "%QTY", CStr(mQty))
    mEq = Replace(UCase(mEq), "%CODE", mItemCode)
    
    If mAllocStr <> "" Then
        Dim mArr() As String
        mArr() = Split(UCase(mAllocStr), "^")
        For i = 0 To UBound(mArr)
            If InStr(mArr(i), "~") <> 0 Then
                mEq = Replace(mEq, "%" + Mid(mArr(i), 1, InStr(mArr(i), "~") - 1), Mid(mArr(i), InStr(mArr(i), "~") + 1))
            End If
        Next
    End If
    
    '~Storevar{2,~Round{(%F022*228600)/(%Width*%F019*(%F020+%F021)),0},|Denier|}
    
    For i = 1 To Grid.Rows - 1
        mEq = Replace(mEq, "%" + Grid.TextMatrix(i, 1), CStr(Val(Grid.TextMatrix(i, 3))))
    Next
    
    If InStr(mEq, "~ROUND{") <> 0 Then
        mStr = mEq
        mStr = Mid(mStr, InStr(mStr, "~ROUND{"))
        mStr = Mid(mStr, 1, InStr(mStr, "}"))
        mStr1 = Mid(mStr, 2)
        mStr1 = Replace(mStr1, "{", "(")
        mStr1 = Replace(mStr1, "}", ")")
        
        mEq = Replace(mEq, mStr, mStr1)
    End If
    
    
    If InStr(mEq, "~STOREVAR{") <> 0 Then
        Dim mValue As String
        mStr = mEq
        mStr = Mid(mStr, InStr(mStr, "~STOREVAR{"))
        mStr = Mid(mStr, 1, InStr(mStr, "}"))
        mStr1 = Mid(mStr, 11)
        If InStr(mStr, "|") <> 0 Then
            mAlloc = Mid(mStr, InStr(mStr, "|") + 1)
            mAlloc = Mid(mAlloc, 1, InStr(mAlloc, "|") - 1)
            mStr1 = Mid(mStr1, 1, InStr(mStr1, ",|") - 1) + "}"
        End If
        
        mStr1 = Mid(mStr1, InStr(mStr1, ",") + 1)
        mStr1 = Mid(mStr1, 1, Len(mStr1) - 1)
        mEq = Replace(mEq, mStr, mStr1)
    End If
    
    'FetchEquation = Val(Findvalue("Select " + mEq))
    FetchEquation = Access.Eval(mEq)
    'If IsNull(FetchEquation) = True Then FetchEquation = 0
    
    Grid.TextMatrix(mRow, 3) = FetchEquation
    
    If mAlloc <> "" Then
        If mAlloc = "QTY" Then
            mAlloc = ""
            mUpdateQty = FetchEquation
        ElseIf mAlloc = "QTY2" Then
            mAlloc = ""
            mUpdateQty2 = FetchEquation
        Else
            mAllocWithUpdate = mAllocWithUpdate + mAlloc + "~" + CStr(FetchEquation) + "^"
        End If
    End If
    
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

Private Sub Grid_Scroll()
    cmbAddon.Visible = False
End Sub

Public Sub CopyRecordOfSno(mSourceSno As String, mTargetSno As String)
    Dim rsSource As New ADODB.Recordset, rsTarget As New ADODB.Recordset
    OpenRsView rsSource, mtempaddon, "Sno='" + mSourceSno + "'"
    If rsSource.EOF = False Then
        Dim i As Integer
        OpenRsAdd rsTarget, mtempaddon, ""
        rsTarget.AddNew
        For i = 0 To rsSource.Fields.Count - 1
            rsTarget.Fields(rsSource.Fields(i).Name).Value = rsSource.Fields(rsTarget.Fields(i).Name).Value
        Next
        rsTarget!Sno = mTargetSno
        rsTarget.Update
    End If
    rsSource.Close
End Sub

Private Function FunctionSearch(mEqStr As String) As String
    '~Storevar{2,~Round{(%F022*228600)/(%Width*%F019*(%F020+%F021)),0},|Denier|}
    
    Dim mStr As String, mStr1 As String
    
    If InStr(mEqStr, "~ROUND") <> 0 Then
        mStr = Mid(mEqStr, InStr(mEqStr, "~ROUND{"))
        mStr = Mid(mEqStr, 1, InStr(mEqStr, "}"))
        mStr1 = Mid(mStr, 8)
        mStr1 = Mid(mStr1, 1, Len(mStr1) - 1)
        mEqStr = Replace(mEqStr, mStr, mStr1)
    End If
End Function

