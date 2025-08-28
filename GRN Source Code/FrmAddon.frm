VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmAddon 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5400
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   9960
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
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5400
   ScaleWidth      =   9960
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
      BackColorFixed  =   8454143
      BackColorBkg    =   12648447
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
      TabIndex        =   2
      Top             =   4800
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "FrmAddon.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   6817446
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   465
      Left            =   7440
      TabIndex        =   3
      Top             =   4800
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmAddon.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   6817446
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
      TabIndex        =   4
      Top             =   120
      Width           =   5055
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   9960
      Y1              =   4680
      Y2              =   4680
   End
End
Attribute VB_Name = "FrmAddon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public msubtype As String, mtype As String, mOrd As String
    Dim mRow As Integer, mF004 As String, mF003 As String
    Dim mFormOpen As Boolean
    
Public Sub SetData()
    Grid.Rows = 1:    Grid.Rows = 2: Grid.FixedRows = 1
    Dim rsAddon As New ADODB.Recordset, i As Integer, mDate As String, mGrp As String
    mDate = MMddYY(FindValue("Select Getdate()"))
    rsAddon.CursorLocation = adUseClient
    rsAddon.Open "select fld,head,fldtype,reqd,Convert(varchar(1000),Eqsn) as Eqsn,Convert(Varchar(1000),QueryText) as QueryText From Addons where Hide<>'Y' And subtype='" + msubtype + "' and branch='" + gBranch + "' and effdate<='" + mDate + "' and effdate2>='" + mDate + "' and ApplFor like '%" + mtype + "%' group by fld,head,fldtype,reqd,COnvert(Varchar(1000),Eqsn),COnvert(Varchar(1000),QueryText) order by fld", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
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
            .TextMatrix(0, 7) = "Query"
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
            .ColWidth(2) = 1500
            .ColWidth(4) = 0
            .ColWidth(5) = 0
            .ColWidth(6) = 0
            .ColWidth(7) = 0
            .ColWidth(3) = Grid.Width - 2500
            .FixedRows = 1
            .FixedCols = 2
            
            .ColAlignment(3) = 1
        End With
    End If
    rsAddon.Close
End Sub

Private Sub cmbAddon_Change()
    Grid.TextMatrix(mRow, 3) = cmbAddon.text
End Sub

Private Sub cmbAddon_Click()
    Grid.TextMatrix(mRow, 3) = cmbAddon.text
End Sub

Private Sub cmbAddon_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        If (Grid.Rows - 1) > mRow Then
            mRow = mRow + 1
            Grid.RowSel = mRow
            Grid.ColSel = 3
            Grid_Click
        Else
            cmbAddon.Visible = False
            cmdaccept.SetFocus
        End If
    End If
End Sub

Private Sub cmdaccept_Click()
    If CheckValidations() = False Then Exit Sub
    cmbAddon.Clear
    Me.Hide
End Sub

Private Sub cmddiscard_Click()
    Me.Hide
End Sub

Private Sub Form_Activate()
    If mFormOpen = False Then
        mFormOpen = True
        Grid_Click
    Else
        Grid_Click
    End If
End Sub

Private Sub Form_Load()
    formcenter Me
    Grid_Click
End Sub

Private Sub Grid_Click()
    'If Grid.ColSel <> 3 Then Exit Sub
    If Grid.TextMatrix(Grid.RowSel, 1) = "" Then Exit Sub
    mRow = Grid.RowSel
    cmbAddon.Clear
    
    If Trim(Grid.TextMatrix(mRow, 7)) <> "" Then
        comboboxaddfromdata cmbAddon, Trim(Grid.TextMatrix(mRow, 7)), ""
        If cmbAddon.ListCount > 0 Then cmbAddon.ListIndex = 0
    Else
        Call comboboxaddfromdata(cmbAddon, "select dft from addons where subtype='" + msubtype + "' and fld='" + Grid.TextMatrix(mRow, 1) + "' order by fld", "dft")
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
    If gEntrymode = "Edit" Then CnnDatabase.Execute "Delete From Addon" + msubtype + " where Yearcode='" + mYearCode + "' and branch='" + gBranch + "' and type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "'"
    Dim rsData As New ADODB.Recordset, i As Integer
    
    Dim mGno As String
    
    'mGno = FindValue("Select max(cast(isnull(F128,'') as Int)) from Addon" + msubtype + " Where Branch ='" + gBranch + "'")
    'If mGno = "" Then
    '    mGno = "000001"
    'Else
    '    mGno = GetSnoIncrease(mGno, 6)
    'End If
    OpenRsAdd rsData, "Addon" + gSubtype, ""
    With rsData
        .AddNew
        NullValueChange rsData
        !Yearcode = gYearcode
        !Type = mtype
        !Prefix = mprefix
        !Srl = msrl
        !Branch = gBranch
        !DocDate = MMddYY(mDocDate)
        !TouchValue = mTouchValue
        For i = 1 To Grid.Rows - 1
            If Grid.TextMatrix(i, 1) <> "" Then
                .Fields(Grid.TextMatrix(i, 1)) = IIf(Grid.TextMatrix(i, 3) <> "", Grid.TextMatrix(i, 3), "")
                If .Fields(Grid.TextMatrix(i, 1)) = "F128" Then
                    'If InStr(1, "IOP IPD IPI MOG OSG SOG TOG OLG POG", gType) <> 0 Then
                    '    .Fields(Grid.TextMatrix(i, 1)) = mGno
                    'Else
                        .Fields(Grid.TextMatrix(i, 1)) = ""
                    'End If
                End If
                
                
                If gCompany = "PARIKH" Then
                    If .Fields(Grid.TextMatrix(i, 1)) = "F003" Then
                        mF003 = .Fields(Grid.TextMatrix(i, 3))
                    ElseIf .Fields(Grid.TextMatrix(i, 1)) = "F003" Then
                        mF004 = .Fields(Grid.TextMatrix(i, 3))
                    End If
                End If
            End If
        Next
        .Update
        .Close
    End With
End Sub

Public Function GetFirstRow()
    If Grid.Visible = True Then
        Grid.Row = 1
        Grid.Col = 3
        Grid_Click
    End If
End Function

Public Sub GetDataEdit()
    On Error Resume Next
    Dim rsAddon As New ADODB.Recordset
    With rsAddon
        .Open "select * from Addon" + gSubtype + " where YearCode='" + gYearcode + "' And Branch='" + gBranch + "' And Type='" + gType + "' And Prefix='" + gPrefix + "' And Srl='" + gSrl + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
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
            If gCompany = "PARIKH" And gSubtype = "MP" Then
                If InStr("F003 F004", .TextMatrix(i, 1)) = 0 Then
                    .TextMatrix(i, 3) = ""
                End If
            Else
                .TextMatrix(i, 3) = ""
            End If
        Next
    End With
End Sub

Public Function CheckValidations() As Boolean
    CheckValidations = False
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
                    If UCase(.TextMatrix(i, 1)) <> "F141" Then
                        If IsDate(.TextMatrix(i, 3)) = False Then
                            MsgBox "Dear " + gUser + ", Only Date  data accept in " + .TextMatrix(i, 1) + " " + .TextMatrix(i, 2), vbOKOnly + vbInformation
                            Exit Function
                        End If
                    End If
                End If
                
                If Grid.TextMatrix(i, 5) = "Y" And Trim(.TextMatrix(i, 3)) = "" Then
                    If IsDate(.TextMatrix(i, 3)) = False Then
                        MsgBox "Dear " + gUser + ", Blank data not allowed in " + .TextMatrix(i, 1) + " " + .TextMatrix(i, 2), vbOKOnly + vbInformation
                        Exit Function
                    End If
                End If
            Next
        End With
    End If
    CheckValidations = True
End Function

Public Function UpdateAddonValueManually(mValue As String)
    If Grid.Rows <= 1 Then Exit Function
    Dim mArr() As String, i As Integer, n As Integer
    mArr() = Split(mValue, "^")
    
    For i = 1 To Grid.Rows - 1
        For n = 0 To UBound(mArr)
            If InStr(mArr(i), Grid.TextMatrix(i, 1)) <> 0 Then
                Grid.TextMatrix(i, 3) = Mid(mArr(i), InStr(mArr(i), "~") + 1)
            End If
        Next
    Next
End Function
Public Sub PickData()
    On Error Resume Next
    Dim rsAddon As New ADODB.Recordset
    With rsAddon
        Dim MO As String, mO1 As String
        
        .Open "Select * from AddonOP where Branch = '" + gBranch + "' And YearCode+Type+Prefix+srl = '" + mOrd + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        If .EOF = False Then
            Dim i As Integer
            For i = Grid.FixedRows To Grid.Rows - 1
                Grid.TextMatrix(i, 3) = .Fields(Grid.TextMatrix(i, 1))
            Next
        End If
        .Close
    End With
End Sub


