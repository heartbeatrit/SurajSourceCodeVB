VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmSalesAddon 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7920
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   12690
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7920
   ScaleWidth      =   12690
   Begin VB.ComboBox cmbAddon 
      Height          =   330
      Left            =   1920
      TabIndex        =   12
      Top             =   6000
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.CommandButton cmdData 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Pick OA"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11160
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   840
      Width           =   1215
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   11445
      TabIndex        =   2
      Top             =   7440
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmSalesAddon.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   525980
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   10320
      TabIndex        =   3
      Top             =   7440
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmSalesAddon.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   525980
   End
   Begin XButtons.XButton cmdexit 
      Height          =   525
      Left            =   12240
      TabIndex        =   4
      Top             =   0
      Width           =   510
      _ExtentX        =   900
      _ExtentY        =   926
      ForeColor       =   0
      ImageLeft       =   7
      Picture         =   "FrmSalesAddon.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   525980
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   5415
      Left            =   120
      TabIndex        =   13
      Top             =   1800
      Width           =   12495
      _ExtentX        =   22040
      _ExtentY        =   9551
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
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Docdate"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   1095
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   12495
      Begin VB.ComboBox cmbType 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   5280
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   360
         Width           =   4935
      End
      Begin MSComCtl2.DTPicker txtDateFrom 
         Height          =   375
         Left            =   840
         TabIndex        =   7
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   144244737
         CurrentDate     =   40985
      End
      Begin MSComCtl2.DTPicker txtDateTo 
         Height          =   375
         Left            =   2760
         TabIndex        =   8
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         OLEDropMode     =   1
         Format          =   144244737
         CurrentDate     =   40985
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Type"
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
         Left            =   4440
         TabIndex        =   15
         Top             =   360
         Width           =   975
      End
      Begin VB.Label lblLink 
         BackStyle       =   0  'Transparent
         Caption         =   "Link"
         Height          =   375
         Left            =   6360
         TabIndex        =   11
         Top             =   840
         Width           =   10695
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "From"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "To"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2400
         TabIndex        =   9
         Top             =   360
         Width           =   255
      End
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Order Addons Update"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   285
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   2625
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   645
      Left            =   0
      Top             =   7320
      Width           =   12735
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   525
      Left            =   0
      Top             =   0
      Width           =   12735
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Gate Pass Entry"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   100
      Width           =   2055
   End
End
Attribute VB_Name = "FrmSalesAddon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim mRow As Integer
 Public msubtype As String, mtype As String, mOAno As String
    
Private Sub cmdData_Click()
    cmdSave.Enabled = True
    cmbAddon.Visible = False
    Dim mPartycode As String
        mPickFrom = "SalesOrder"
        With frmpickdata
            Dim mAuth As String
            mAuth = "A"
            
            .mRepStr = "Select YearCode+Type+Prefix+Srl as Link,Type,Srl,Docdate,Master.Name as Party,Amt from Orders as a"
            .mRepStr = frmpickdata.mRepStr + " inner join master on master.code=a.Code"
            .mRepStr = frmpickdata.mRepStr + " where a.subtype in ('OS') and a.Type ='" + Left(CmbType.text, 3) + "' And a.Docdate between '" + Format(txtDateFrom.Value, "DD-MMM-YYYY") + "' and '" + Format(txtDateTo.Value, "DD-MMM-YYYY") + "' and left(A.Authorise,1) = '" + mAuth + "' And A.BRanch = '" + gBranch + "'"
            .mRepStr = frmpickdata.mRepStr + " order by a.docdate,a.srl"
            .lblheading.Caption = "Pick From Orders"
            .mlinkdocno = ""
            .mMultiSelect = False
            .Show vbModal
            If .mlinkdocno <> "" Then
                Dim mlinkdocno As String, mOType As String, mOYearCode As String, mOPrefix As String, mOSrl As String
                mlinkdocno = frmpickdata.mlinkdocno
                gType = Mid(mlinkdocno, 12, 3)
                lblLink.Caption = mlinkdocno
                If mlinkdocno = "" Then Exit Sub
                SetData
                Dim rspick As New ADODB.Recordset
                rspick.CursorLocation = adUseClient
                Dim i As Integer, n As Integer
                Dim mRs As New ADODB.Recordset
                PickData
'                    rspick.Open "Select Yearcode+Type+Prefix+srl as Link,* from AddonOS where yearcode+type+prefix+srl  = '" + mlinkdocno + "' and Branch='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
'                    n = 1
'                    If rspick.EOF <> True Then
'
'                    End If
'                    rspick.Close
            Else
            End If
        End With
        Unload frmpickdata
End Sub

Public Sub PickData()
    On Error Resume Next
    Dim rsAddon As New ADODB.Recordset
    With rsAddon
        .Open "Select * from AddonOS where Branch = '" + gBranch + "' And YearCode+Type+Prefix+Srl = '" + lblLink.Caption + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        If .EOF = False Then
            Dim i As Integer
            For i = Grid.FixedRows To Grid.Rows - 1
                Grid.TextMatrix(i, 3) = .Fields(Grid.TextMatrix(i, 1))
            Next
        End If
        .Close
    End With
End Sub



Private Sub cmdExit_Click()
    Unload frmpickdata
    Unload frmmain
    Unload Me
  
End Sub

Private Sub cmdsave_Click()
   ' On Error Resume Next
    If lblLink.Caption <> "Link" Then
        'If CheckValidations() = False Then Exit Sub
            Dim rsData As New ADODB.Recordset, i As Integer
            OpenRsChange rsData, "AddonOS", "Branch ='HO' And YearCode+Type+Prefix+Srl='" + lblLink.Caption + "'"
            With rsData
                !Authids = FrmPassWord.gUser
                !TouchValue = mTouchValue
                For i = 1 To Grid.Rows - 1
                    If Grid.TextMatrix(i, 1) <> "" Then
                        .Fields(Grid.TextMatrix(i, 1)) = IIf(Grid.TextMatrix(i, 3) <> "", Grid.TextMatrix(i, 3), "")
                    End If
                Next
                .Update
                .Close
            End With

    End If
    MsgBox "Saved Succesfully "
    cmbAddon.Visible = False
    Form_Load
End Sub

Public Function GetFirstRow()
    If Grid.Visible = True Then
        Grid.Row = 1
        Grid.Col = 3
        Grid_Click
    End If
End Function
   
    
Public Sub SetData()
    Grid.Rows = 1:    Grid.Rows = 2: Grid.FixedRows = 1
    Dim rsAddon As New ADODB.Recordset, i As Integer, mDate As String, mGrp As String
    mDate = MMddYY(FindValue("Select Getdate()"))
    rsAddon.CursorLocation = adUseClient
    rsAddon.Open "Select fld,head,fldtype,reqd,Convert(varchar(1000),Eqsn) as Eqsn,Convert(Varchar(1000),QueryText) as QueryText From Addons where Hide<>'Y' And subtype='" + gSubtype + "' and branch='" + gBranch + "' and effdate<='" + mDate + "' and effdate2>='" + mDate + "' and ApplFor like '%" + gType + "%' group by fld,head,fldtype,reqd,COnvert(Varchar(1000),Eqsn),COnvert(Varchar(1000),QueryText) order by fld", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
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
    
    'If gSubtype <> "GT" Then GetDataEdit
    
    'If gSubtype = "GT" And UCase(gEntrymode) = "ADD" Then PickData
    'If gSubtype = "GT" And UCase(gEntrymode) <> "ADD" Then GetDataEdit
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
           ' cmdAccept.SetFocus
        End If
    End If
End Sub


Private Sub Form_Load()
    gBranch = "HO"
    'Me.Height = 8625
    'Me.Width = 11535
    msubtype = "OS"
    gSubtype = "OS"
    txtDateFrom.Value = Now
    txtDateTo.Value = Now
    lblLink.Caption = "Link"
    gType = "OES"
    
    If UCase(FrmPassWord.gUser) = "SUPER" Then
        comboboxaddfromdata CmbType, "Select Doctypes.Code+'-'+Doctypes.Name as BookName From Doctypes Where Doctypes.Branch='" + gBranch + "' and Subtype='OS'", "BookName"
    Else
        comboboxaddfromdata CmbType, "Select Doctypes.Code+'-'+Doctypes.Name as BookName From Doctypes Inner Join " + gDataBaseGenStr + "TfatUserOpt T on t.Branch=Doctypes.Branch and Right(T.Descr,3)=Doctypes.Code And T.Ids='" + FrmPassWord.gUser + "' and Descr like '%Type%'  Where Doctypes.Branch='" + gBranch + "' and Subtype='OS' and xCess='Y'", "BookName"
    End If
    Dim mRs As New ADODB.Recordset
    Dim mStr As String
    SetData
    cmbAddon.Visible = False
End Sub

Private Sub Grid_Click()
    'If gSubtype = "OC" Then Exit Sub
    If Grid.ColSel <> 3 Then Exit Sub
    If Grid.TextMatrix(Grid.RowSel, 1) = "" Then Exit Sub
    mRow = Grid.RowSel
    cmbAddon.Clear
    If Trim(Grid.TextMatrix(mRow, 7)) <> "" Then
        comboboxaddfromdata cmbAddon, Trim(Grid.TextMatrix(mRow, 7)), ""
        If cmbAddon.ListCount > 0 Then cmbAddon.ListIndex = 0
    Else
        Call comboboxaddfromdata(cmbAddon, "select dft from addons where subtype='OS' and fld='" + Grid.TextMatrix(mRow, 1) + "' order by fld", "dft")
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

Private Sub Grid_Scroll()
    cmbAddon.Visible = False
End Sub
