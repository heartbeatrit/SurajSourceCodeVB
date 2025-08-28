VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmPackingSlip 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9705
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13320
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9705
   ScaleWidth      =   13320
   Begin VB.TextBox txtBatch 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   10320
      TabIndex        =   25
      Top             =   1920
      Width           =   1695
   End
   Begin VB.TextBox txtSearch 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1560
      TabIndex        =   22
      Top             =   8520
      Width           =   3015
   End
   Begin VB.TextBox txtReel 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   6120
      TabIndex        =   20
      Top             =   1800
      Width           =   1215
   End
   Begin VB.TextBox txtBoxSize 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   6120
      TabIndex        =   19
      Top             =   1320
      Width           =   1215
   End
   Begin SSLProd.printdoc PrintDoc 
      Height          =   3735
      Left            =   13200
      TabIndex        =   17
      Top             =   4800
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   7064
   End
   Begin VB.ComboBox cmbStore 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   10320
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   1320
      Width           =   2775
   End
   Begin VB.TextBox txtValue 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   6960
      TabIndex        =   14
      Top             =   720
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.ComboBox cmbEntry 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   1320
      Visible         =   0   'False
      Width           =   735
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   5895
      Left            =   240
      TabIndex        =   10
      Top             =   2400
      Width           =   12855
      _ExtentX        =   22675
      _ExtentY        =   10398
      _Version        =   393216
      Cols            =   14
      FixedCols       =   0
      RowHeightMin    =   700
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   $"FrmPackingSlip.frx":0000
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
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   14
   End
   Begin VB.TextBox txtwonumber 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2040
      Locked          =   -1  'True
      TabIndex        =   6
      Top             =   720
      Width           =   3975
   End
   Begin VB.Frame framefooter 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   0
      TabIndex        =   2
      Top             =   9000
      Width           =   13300
      Begin XButtons.XButton cmdPrint 
         Height          =   465
         Left            =   9840
         TabIndex        =   3
         Top             =   105
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Print"
         Picture         =   "FrmPackingSlip.frx":00A4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3146980
      End
      Begin XButtons.XButton cmdCancel 
         Height          =   465
         Left            =   12045
         TabIndex        =   4
         Top             =   105
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Cancel"
         Picture         =   "FrmPackingSlip.frx":05FE
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3146980
      End
      Begin XButtons.XButton cmdSave 
         Height          =   465
         Left            =   10920
         TabIndex        =   5
         Top             =   105
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "&Save"
         Picture         =   "FrmPackingSlip.frx":0B58
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3146980
      End
      Begin XButtons.XButton cmdRefresh 
         Height          =   465
         Left            =   240
         TabIndex        =   11
         Top             =   120
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   820
         ForeColor       =   0
         Caption         =   "Click Here To Get Data"
         Picture         =   "FrmPackingSlip.frx":10B2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ContainerID     =   3146980
      End
      Begin VB.Line Line1 
         X1              =   -960
         X2              =   15000
         Y1              =   0
         Y2              =   0
      End
   End
   Begin XButtons.XButton cmdexit 
      Height          =   405
      Left            =   12840
      TabIndex        =   0
      Top             =   0
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "FrmPackingSlip.frx":1484
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   5309800
   End
   Begin SSLProd.datecontrol txtDate 
      Height          =   375
      Left            =   11520
      TabIndex        =   8
      Top             =   720
      Width           =   1695
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Batch No."
      Height          =   375
      Left            =   8640
      TabIndex        =   24
      Top             =   1920
      Width           =   1695
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Search Text"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   23
      Top             =   8520
      Width           =   1095
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Reel No. Start From"
      Height          =   375
      Left            =   3480
      TabIndex        =   21
      Top             =   1800
      Width           =   2535
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Enter Standard Box Size"
      Height          =   375
      Left            =   3480
      TabIndex        =   18
      Top             =   1320
      Width           =   2535
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Packing Store"
      Height          =   375
      Left            =   8640
      TabIndex        =   15
      Top             =   1320
      Width           =   1695
   End
   Begin VB.Label lblLastEntry 
      BackStyle       =   0  'Transparent
      Caption         =   "Last Entry No."
      Height          =   375
      Left            =   240
      TabIndex        =   12
      Top             =   1320
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Doc. Date"
      Height          =   375
      Left            =   10320
      TabIndex        =   9
      Top             =   720
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Work Order No."
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   7
      Top             =   720
      Width           =   2175
   End
   Begin VB.Label lblheading 
      BackStyle       =   0  'Transparent
      Caption         =   "Packing Slip Entry"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   5415
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   495
      Left            =   0
      Top             =   0
      Width           =   13335
   End
End
Attribute VB_Name = "FrmPackingSlip"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mtype As String, mprefix As String, mSno As String
    Dim mStore As String, mEntrymode As String
    Dim mRow As Integer, mCol As Integer
    Dim mWONumber As String, mMRP As String
    
    'Printing
    Dim mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign1 As New ADODB.Recordset, rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency, mtable As String
    Dim mTableStk As String, mWoNo As String
    Dim mBarCodeStr As String
    
Private Sub cmdcancel_Click()
    mEntrymode = ""
    'cmdSave.Enabled = False
    cmdRefresh.Enabled = True
    cmbEntry.Enabled = True
    txtWonumber.Enabled = True
    cmbStore.Enabled = True
    txtWonumber.text = ""
    cmbEntry.Visible = False
    lblLastEntry.Visible = False
    cmbEntry.Clear
    txtWonumber.SetFocus
    Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
End Sub

Private Sub cmdexit_Click()
    Unload frmmain
End Sub

Private Sub cmdprint_Click()
    printdoc.getdesigndata "GT"
    printdoc.Top = (Me.Height - printdoc.Height) / 2
    printdoc.Left = (Me.Width - printdoc.Width) / 2
    printdoc.Visible = True
End Sub

Private Sub cmdRefresh_Click()
    mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbStore.text + "' and Branch='" + gBranch + "'")
    
    If txtWonumber.text = "" Then
        MsgBox "Dear " + gUser + ", Workorder not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If cmbStore.ListIndex = -1 Then
        MsgBox "Store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If cmbEntry.ListIndex = -1 Then
        MsgBox "Entry not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Dim mStr As String
    mStr = "Select S.YearCode,S.Type,S.Prefix,S.Srl,S.Sno,S.Code,ProdName=I.Name,Batch=S.ContainerNo,Qty=S.ActualQty,Qty2=S.ActualQty2," _
        & " CoreWeight=S.TareWt,GrossWeight=S.GrossWt,S.xLength,S.xWidth,ReelNo=PackQty,MachineNo=PackQty2,BoxSize=S.Container, " _
        & " S.xLength,S.xWidth,S.xThickness " _
        & " From PackingSlip S" _
        & " Inner Join ItemMaster I on I.Code=S.Code" _
        & " Where S.MRP=" + cmbEntry.text + " and S.QtyEqsn='" + txtWonumber.text + "'"
    mEntrymode = "Edit"
    mMRP = Val(cmbEntry.text)
    
    If mStr = "" Then
        MsgBox "Data not found", vbOKOnly + vbInformation
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    
    Dim rsData As New ADODB.Recordset, i As Integer, mReelNo As Currency
    rsData.CursorLocation = adUseClient
    rsData.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        If mEntrymode = "Add" And Val(txtReel.text) = 0 Then
            txtReel.text = Val(FindValue("Select IsNull(Max(PackQty),0) from PackingSlip where Ltrim(Rtrim(QtyEqsn))<>''")) + 1
            mReelNo = Val(txtReel.text)
        Else
            mReelNo = Val(txtReel.text)
        End If
        
        With Grid
            rsData.MoveFirst
            Do While rsData.EOF = False
                .Rows = .Rows + 1
                i = .Rows - 1
                .TextMatrix(i, 0) = rsData!YearCode + rsData!Type + rsData!Prefix + rsData!sno + rsData!srl
                .TextMatrix(i, 1) = rsData!Code
                .TextMatrix(i, 2) = rsData!Batch
                .TextMatrix(i, 3) = rsData!ProdName
                .TextMatrix(i, 4) = rsData!xLength       'Prod Addon
                .TextMatrix(i, 5) = rsData!xWidth        'Prod Addon
                .TextMatrix(i, 6) = rsData!xThickness    'Prod Addon
                .TextMatrix(i, 7) = IIf(mEntrymode = "Add", mReelNo, rsData!ReelNo)
                .TextMatrix(i, 8) = IIf(Trim(rsData!BoxSize) = "", txtBoxSize.text, rsData!BoxSize)
                .TextMatrix(i, 9) = rsData!MachineNo
                .TextMatrix(i, 10) = rsData!GrossWeight
                .TextMatrix(i, 11) = rsData!CoreWeight
                .TextMatrix(i, 12) = rsData!Qty
                .TextMatrix(i, 13) = rsData!Qty2
                If mEntrymode = "Add" Then mReelNo = mReelNo + 1
                rsData.MoveNext
            Loop
        End With
        cmdSave.Enabled = True
        cmdRefresh.Enabled = False
        cmbEntry.Enabled = False
        txtWonumber.Enabled = False
        cmbStore.Enabled = False
        Me.MousePointer = vbDefault
    Else
        Me.MousePointer = vbDefault
        MsgBox "Dear " + gUser + ", Data not Found", vbOKOnly + vbInformation
        cmdcancel_Click
    End If
    rsData.Close
    
    If Grid.Rows = 1 Then Grid.Rows = 2
    Grid.FixedRows = 1
    txtValue.Visible = False
End Sub

Private Sub cmdsave_Click()
    
    CnnDatabase.BeginTrans
    
    Dim i As Integer
    If mEntrymode = "Edit" Then
        Dim mStr As String
        For i = Grid.FixedRows To Grid.Rows - 1
            mStr = mStr + "'" + Grid.TextMatrix(i, 0) + "',"
        Next
        If mStr <> "" Then
            mStr = Mid(mStr, 1, Len(mStr) - 1)
            CnnDatabase.Execute "Delete from PackingSlip where YearCode+Type+Prefix+Sno+Srl in (" + mStr + ")"
        End If
    End If
    
    Dim rsPack As New ADODB.Recordset, mReelNo As Currency
    mReelNo = Val(txtReel.text)
    'mReelNo = Val(FindValue("Select IsNull(Max(PackQty),0) from PackingSlip where Ltrim(Rtrim(QtyEqsn))<>''")) + 1
    If mEntrymode <> "Edit" Then
        mMRP = Val(FindValue("Select IsNull(Max(MRP),0) from PackingSlip where QtyEqsn='" + txtWonumber.text + "'")) + 1
    Else
        mMRP = Val(cmbEntry.text)
    End If
    
    rsPack.CursorLocation = adUseClient
    rsPack.Open "Select * from PackingSlip where 1 =2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    With rsPack
        For i = Grid.FixedRows To Grid.Rows - 1
            If Trim(Grid.TextMatrix(i, 7)) = "" Then Exit For
            If (Val(Grid.TextMatrix(i, 10)) + Val(Grid.TextMatrix(i, 11))) <> 0 Then
                .AddNew
                NullValueChange rsPack
                !TouchValue = GetTouchValue
                !YearCode = Mid(Grid.TextMatrix(i, 0), 1, 11)
                !Type = Mid(Grid.TextMatrix(i, 0), 12, 3)
                !Prefix = Mid(Grid.TextMatrix(i, 0), 15, 8)
                !sno = Mid(Grid.TextMatrix(i, 0), 23, 5)
                !srl = Mid(Grid.TextMatrix(i, 0), 28)
                !Code = Grid.TextMatrix(i, 1)
                !QtyEqsn = txtWonumber.text
                'If mEntryMode = "Edit" Then
                '    !PackQty = Val(Grid.TextMatrix(i, 7))
                'Else
                '    !PackQty = mReelNo
                '    mReelNo = mReelNo + 1
                'End If
                !PackQty = Val(Grid.TextMatrix(i, 7))
                !packQty2 = Val(Grid.TextMatrix(i, 9))
                !GrossWt = Val(Grid.TextMatrix(i, 10))
                !TareWt = Val(Grid.TextMatrix(i, 11))
                !ActualQty = Val(Grid.TextMatrix(i, 12))
                !ActualQty2 = Val(Grid.TextMatrix(i, 13))
                !Container = Grid.TextMatrix(i, 8)
                !ContainerNo = Grid.TextMatrix(i, 2)
                
                !xLength = Grid.TextMatrix(i, 4)
                !xWidth = Grid.TextMatrix(i, 5)
                !xThickness = Grid.TextMatrix(i, 6)
                
                !MRP = mMRP
                !Branch = gBranch
                !Docdate = txtDate.mDate
                .Update
            End If
        Next
    End With
    CnnDatabase.CommitTrans
    
    mWONumber = txtWonumber.text
    
    cmdcancel_Click
    cmdprint_Click
End Sub

Private Sub Form_Load()
    'Packing slip data maintain in <PackingSlip> table
    'WoNumber = QtyEqsn
    'Reel No. = PackQty
    'Machine No. = PackQty2
    'Gross Weight = GrossWt
    'Core Weight  = TareWt
    'Net Weight  = ActQty
    'Nos. of Pouches  = ActQty2
    'ContainerNo = Batch
    'Container = BoxSize
    
    txtDate.periodcheck = ""
    
    formcenter Me
    'cmdSave.Enabled = False
    Grid.ColWidth(0) = 0
    Grid.ColWidth(1) = 0
    
    comboboxaddfromdata cmbStore, "Select Name from Stores where Branch='" + gBranch + "' order by Name", "Name"
    txtDate.getdate Format(FindValue("Select getdate()"), "dd/mm/yyyy")
End Sub

Private Sub Grid_DblClick()
    mRow = Grid.RowSel
    mCol = Grid.ColSel
    If mCol >= 7 And mCol <= 11 Then
        With Grid
            .Row = mRow: .Col = mCol
            txtValue.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
            txtValue.text = .TextMatrix(mRow, mCol)
            txtValue.Visible = True
            txtValue.SetFocus
        End With
    End If
End Sub

Private Sub Grid_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Grid_DblClick
End Sub

Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
End Sub

Private Sub printdoc_printdoc()
    mBarCodeStr = ""
    pointerglass
    If UCase(printdoc.mdesignname) = "PARIKH - PACKSLIP BARCODE" Then
        Dim rsBar As New ADODB.Recordset
        OpenRsView rsBar, "PackingSlip", " QtyEqsn='" + mWONumber + "' and MRP=" + CStr(mMRP), , "Distinct PackQty as PackQty"
        If rsBar.EOF = False Then
            rsBar.MoveFirst
            Do While rsBar.EOF = False
                mBarCodeStr = " and PackingSlip.PackQty=" + CStr(rsBar!PackQty)
                Call PrintVoucher(gYearcode, gType, gPrefix, gSrl, printdoc.mdesignname)
                rsBar.MoveNext
            Loop
        End If
        rsBar.Close
    Else
        Call PrintVoucher(gYearcode, gType, gPrefix, gSrl, printdoc.mdesignname)
    End If
    printdoc.Visible = False
    pointerdefault
End Sub

Private Sub Text1_Change()

End Sub

Private Sub Text1_Validate(Cancel As Boolean)

End Sub

Private Sub txtBatch_Validate(Cancel As Boolean)
    Dim i As Integer, mFind As Boolean
    For i = Grid.FixedRows To Grid.Rows - 1
        If Grid.TextMatrix(i, 2) = txtbatch.text Then
            MsgBox "This batch already entered", vbOKOnly + vbInformation
            mFind = True
            Exit For
        End If
    Next
    
    If mFind = True Then Exit Sub
    
    If Grid.Rows = 2 Then
        If Grid.TextMatrix(1, 1) = "" Then Grid.Rows = 1
    End If
    
    Dim mStr As String, mStore As String
    mStore = FindValue("Select IsNull(Code,'') as Code from Stores where Branch='" + gBranch + "' And Name='" + cmbStore.text + "'")
    mStr = "Select S.YearCode,S.Type,S.Prefix,S.Srl,S.Sno,S.Code,ProdName=I.Name,Batch=S.Batch,Qty=S.Qty,Qty2=S.Qty2," _
        & " CoreWeight=S.Wt,GrossWeight=S.Qty+S.Wt,ReelNo='',MachineNo='',BoxSize='', " _
        & " S.xLength,S.xWidth,S.xThickness " _
        & " From Stock S " _
        & " Inner Join ItemMaster I on I.Code=S.Code" _
        & " Where S.Store='" + mStore + "' and S.WoNumber='" + txtWonumber.text + "' and S.Qty>0 and S.YearCode='" + gYearcode + "' and S.SubType='GT'" _
        & " and Batch ='" + txtbatch.text + "'" _
        & " order by I.Name,S.Batch"
    Dim rsData As New ADODB.Recordset, n As Integer, mReelNo As Currency
    rsData.CursorLocation = adUseClient
    rsData.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        cmdSave.Enabled = True
        txtReel.text = Val(FindValue("Select IsNull(Max(PackQty),0) from PackingSlip where Ltrim(Rtrim(QtyEqsn))<>''")) + 1
        mReelNo = Val(txtReel.text)
        With Grid
            rsData.MoveFirst
            Do While rsData.EOF = False
                .Rows = .Rows + 1
                i = .Rows - 1
                .TextMatrix(i, 0) = rsData!YearCode + rsData!Type + rsData!Prefix + rsData!sno + rsData!srl
                .TextMatrix(i, 1) = rsData!Code
                .TextMatrix(i, 2) = rsData!Batch
                .TextMatrix(i, 3) = rsData!ProdName
                .TextMatrix(i, 4) = rsData!xLength       'Prod Addon
                .TextMatrix(i, 5) = rsData!xWidth        'Prod Addon
                .TextMatrix(i, 6) = rsData!xThickness    'Prod Addon
                .TextMatrix(i, 7) = IIf(mEntrymode = "Add", mReelNo, rsData!ReelNo)
                .TextMatrix(i, 8) = IIf(Trim(rsData!BoxSize) = "", txtBoxSize.text, rsData!BoxSize)
                .TextMatrix(i, 9) = rsData!MachineNo
                .TextMatrix(i, 10) = rsData!GrossWeight
                .TextMatrix(i, 11) = rsData!CoreWeight
                .TextMatrix(i, 12) = rsData!Qty
                .TextMatrix(i, 13) = rsData!Qty2
                If mEntrymode = "Add" Then mReelNo = mReelNo + 1
                rsData.MoveNext
            Loop
        End With
    End If
    rsData.Close
    If Grid.Rows = 1 Then Grid.Rows = 2
    Grid.FixedRows = 1
End Sub

Private Sub txtSearch_Change()
    Dim mColSel As Integer, mRowSel As Integer, i As Integer
    mColSel = Grid.ColSel
    mRowSel = Grid.RowSel
    For i = Grid.FixedRows To Grid.Rows - 1
        If InStr(UCase(Grid.TextMatrix(i, mColSel)), UCase(txtSearch.text)) <> 0 Then
            Grid.Row = i
            Grid.Col = mColSel
            Grid.TopRow = i
            Grid.SetFocus
            Exit For
        End If
    Next
    txtSearch.SetFocus
End Sub

Private Sub txtValue_Change()
    Grid.TextMatrix(mRow, mCol) = txtValue.text
End Sub


Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode >= 37 And KeyCode <= 40 Then
        If KeyCode = 37 Then  'Left Arrow
            If mCol > 7 Then mCol = mCol - 1
        ElseIf KeyCode = 38 Then 'Up Arrow
            If mRow > 1 Then mRow = mRow - 1
        ElseIf KeyCode = 39 Then 'Right Arrow
            If mCol < 11 Then mCol = mCol + 1
        ElseIf KeyCode = 40 Then 'Down Arrow
            If mRow < Grid.Rows - 1 Then mRow = mRow + 1
        End If
        Grid.RowSel = mRow
        Grid.ColSel = mCol
        Grid_DblClick
    End If
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        'Grid.TextMatrix(mRow, mCol) = txtValue.text
        txtValue.Visible = False
        'Changed On 29-03-2011
        'If mCol = 7 And mEntryMode = "Add" Then UpdateReelNo
        If mCol = 7 Then UpdateReelNo
    End If
    If mCol <> 8 Then numtxt KeyAscii, txtValue
End Sub

Private Sub txtwonumber_Click()
    With frmpickdata
        If gCompany <> "SURAJ" Then
            .mRepStr = " from workorder as a" & _
                " inner join itemmaster on itemmaster.code=a.code" & _
                " Where a.CloseFlag=0" & _
                " order by a.docdate,a.type,a.srl"
            .mRepCode = "PICKDATA - WORKORDER"
            .LblHeading.Caption = "Pick from Work Order"
            .Tag = "WorkOrder"
            .Show vbModal
            txtWonumber.text = .Tag
            comboboxaddfromdata cmbEntry, "Select distinct MRP from PackingSlip where QtyEqsn='" + txtWonumber.text + "' and MRP>0", "MRP"
            If cmbEntry.ListCount > 0 Then
                cmbEntry.Visible = True
                lblLastEntry.Visible = True
            End If
            mWONumber = txtWonumber.text
        End If
    End With
    
    Unload frmpickdata
End Sub

Private Function PrintVoucher(xyearcode As String, xtype As String, xprefix As String, xsrl As String, xdesignname As String)
    Dim rsDocDesign As New ADODB.Recordset, rsDocDesign1 As New ADODB.Recordset, msqlstr As String
    Dim rsDocBody As New ADODB.Recordset
    mtable = "Stock"
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatformats where code='" + xdesignname + "'", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        '04483 05585 09783 09798 14982
        '1     7     13    19    25
        '  ColHeader
        '         BodyStart
        '               ChargesHeader
        '                     Footer
        '                           End.
        mBodyTop = Val(Mid(rsDocDesign.Fields("Dividers"), 7, 5))
        mBodyBottom = Val(Mid(rsDocDesign.Fields("Dividers"), 13, 5))
        'mBase1 = "Stock"
        mTopMargin = 100
        mLeftMargin = 100
        mHeader = 0
        mColHeader = Val(Mid(rsDocDesign.Fields("Dividers"), 1, 5))
        mFooter = Val(Mid(rsDocDesign.Fields("Dividers"), 19, 5))
        mEnd = Val(Mid(rsDocDesign.Fields("Dividers"), 25, 5))
    End If
    rsDocDesign.Close
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from PackingSlip"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=PackingSlip.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " where PackingSlip.QtyEqsn='" + mWONumber + "' and PackingSlip.MRP=" + CStr(mMRP) + mBarCodeStr
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from PackingSlip"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=PackingSlip.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " where PackingSlip.QtyEqsn='" + mWONumber + "' and PackingSlip.MRP=" + CStr(mMRP) + mBarCodeStr
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    'Body Part Print
    Dim rsData As New ADODB.Recordset
    Dim rsdata1 As New ADODB.Recordset
    Dim mtop As Integer
    mbodylinetop = 0
    mtop = 0
    mxTop = 0
    mtopbody = 0
    
    rsData.CursorLocation = adUseClient
    If mBarCodeStr <> "" Then
        rsData.Open "select distinct ContainerNo,QtyEqsn,PackQty,MRP from PackingSlip where QtyEqsn='" + mWONumber + "' and MRP=" + CStr(mMRP) + mBarCodeStr + " order by PackQty", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "select * from PackingSlip where QtyEqsn='" + mWONumber + "' and MRP=" + CStr(mMRP) + mBarCodeStr + " order by PackQty", CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    If rsData.EOF = False Then
        rsDocBody.CursorLocation = adUseClient
        rsDocBody.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        rsData.MoveFirst
        mtop = 0
        Do While rsData.EOF = False
            If mBarCodeStr <> "" Then
                msqlstr = " from PackingSlip"
                msqlstr = msqlstr + " where PackingSlip.ContainerNo='" + rsData!ContainerNo + "' And PackingSlip.QtyEqsn='" + mWONumber + "' and PackingSlip.MRP=" + CStr(mMRP) + mBarCodeStr
            Else
                msqlstr = " from PackingSlip"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=PackingSlip.code"
                msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
                msqlstr = msqlstr + " where PackingSlip.QtyEqsn='" + mWONumber + "' and  PackingSlip.MRP=" + CStr(mMRP) + mBarCodeStr + " and PackingSlip.ContainerNo='" + rsData!ContainerNo + "' order by PackingSlip.PackQty"
            End If
            If blanktext = False Then mtop = mtop + mtopbody
            
            If (mtop + mBodyTop) >= mBodyBottom Then
                mtop = 0
                PageBreak xdesignname
            Else
                If rsDocBody.EOF = False Then Call printdocbody(rsDocBody, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            End If
            rsData.MoveNext
            If mxTop <> 0 Then
                If mtop < mxTop Then
                    mtop = mxTop
                Else
                    mxTop = mtop
                End If
            End If
        Loop
        rsDocBody.Close
    End If
    rsData.Close
    firstpage = False
    lastpage = True
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " From PackingSlip"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=PackingSlip.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " where PackingSlip.QtyEqsn='" + mWONumber + "' and PackingSlip.MRP=" + CStr(mMRP) + mBarCodeStr + " order by PackingSlip.PackQty"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function

Private Sub PageBreak(xdesignname As String)
    If rsDocDesign.State = adStateOpen Then rsDocDesign.Close
    Dim msqlstr As String
    
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " From PackingSlip"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=PackingSlip.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " where PackingSlip.QtyEqsn='" + mWONumber + "' and PackingSlip.MRP=" + CStr(mMRP) + mBarCodeStr + " order by PackingSlip.PackQty"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.NewPage
    
    firstpage = False
    
    Dim i As Integer
    For i = 0 To UBound(columntotal)
        columntotal(i) = 0
    Next
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from PackingSlip"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=PackingSlip.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " where PackingSlip.QtyEqsn='" + mWONumber + "' and PackingSlip.MRP=" + CStr(mMRP) + mBarCodeStr + " order by PackingSlip.PackQty"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from PackingSlip"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=PackingSlip.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".dbo.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " where PackingSlip.QtyEqsn='" + mWONumber + "' and PackingSlip.MRP=" + CStr(mMRP) + mBarCodeStr + " order by PackingSlip.PackQty"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Sub

Private Sub UpdateReelNo()
    Dim mReelNo As Currency, i As Integer
    mReelNo = Val(Grid.TextMatrix(mRow, mCol))
    If mReelNo <> 0 Then
        For i = mRow + 1 To Grid.Rows - 1
            If Grid.TextMatrix(i, 7) <> "" Then
                mReelNo = mReelNo + 1
                Grid.TextMatrix(i, 7) = mReelNo
            End If
        Next
    End If
End Sub

Private Sub cmdRefresh25032011_Click()
    mStore = FindValue("Select IsNull(Code,'') from Stores where Name='" + cmbStore.text + "' and Branch='" + gBranch + "'")
    
    If mStore = "" Then
        MsgBox "Dear " + gUser + ", Store not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    If txtWonumber.text = "" Then
        MsgBox "Dear " + gUser + ", Workorder not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    Grid.Rows = 1
    Me.MousePointer = vbHourglass
    
    Dim mStr As String, mBatch As String
    If cmbEntry.ListIndex = -1 Then
        mBatch = ""
        mStr = "Select Batch from Stock " _
            & " Where Batch Not in (Select Distinct Batch from PackingSlip where ContainerNo=Stock.Batch and QtyEqsn='" + txtWonumber.text + "') and Batch<>''" _
            & " and WoNumber='" + txtWonumber.text + "' and Store='" + mStore + "' and notinStock=0 group by Batch having sum(Qty)>0"
        Dim rsBatch As New ADODB.Recordset
        rsBatch.CursorLocation = adUseClient
        rsBatch.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsBatch.EOF = False Then
            mBatch = ""
            rsBatch.MoveFirst
            Do While rsBatch.EOF = False
                mBatch = mBatch + "'" + rsBatch!Batch + "',"
                rsBatch.MoveNext
            Loop
        End If
        rsBatch.Close
        If mBatch <> "" Then
            mBatch = Mid(mBatch, 1, Len(mBatch) - 1)
            mStr = "Select S.YearCode,S.Type,S.Prefix,S.Srl,S.Sno,S.Code,ProdName=I.Name,Batch=S.Batch,Qty=S.Qty,Qty2=S.Qty2," _
                & " CoreWeight=S.Wt,GrossWeight=S.Qty+S.Wt,ReelNo='',MachineNo='',BoxSize='', " _
                & " S.xLength,S.xWidth,S.xThickness " _
                & " From Stock S " _
                & " Inner Join ItemMaster I on I.Code=S.Code" _
                & " Where S.Store='" + mStore + "' and S.WoNumber='" + txtWonumber.text + "' and S.Qty>0 and S.YearCode='" + gYearcode + "' and S.SubType='GT'" _
                & " and Batch in (" + mBatch + ")" _
                & " order by I.Name,S.Batch"
            mEntrymode = "Add"
        End If
    Else
        mStr = "Select S.YearCode,S.Type,S.Prefix,S.Srl,S.Sno,S.Code,ProdName=I.Name,Batch=S.ContainerNo,Qty=S.ActualQty,Qty2=S.ActualQty2," _
            & " CoreWeight=S.TareWt,GrossWeight=S.GrossWt,S.xLength,S.xWidth,ReelNo=PackQty,MachineNo=PackQty2,BoxSize=S.Container, " _
            & " S.xLength,S.xWidth,S.xThickness " _
            & " From PackingSlip S" _
            & " Inner Join ItemMaster I on I.Code=S.Code" _
            & " Where S.MRP=" + cmbEntry.text + " and S.QtyEqsn='" + txtWonumber.text + "'"
        mEntrymode = "Edit"
        mMRP = Val(cmbEntry.text)
    End If
    
    If mStr = "" Then
        MsgBox "Data not found", vbOKOnly + vbInformation
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    
    Dim rsData As New ADODB.Recordset, i As Integer, mReelNo As Currency
    rsData.CursorLocation = adUseClient
    rsData.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        If mEntrymode = "Add" And Val(txtReel.text) = 0 Then
            txtReel.text = Val(FindValue("Select IsNull(Max(PackQty),0) from PackingSlip where Ltrim(Rtrim(QtyEqsn))<>''")) + 1
            mReelNo = Val(txtReel.text)
        Else
            mReelNo = Val(txtReel.text)
        End If
        
        With Grid
            rsData.MoveFirst
            Do While rsData.EOF = False
                .Rows = .Rows + 1
                i = .Rows - 1
                .TextMatrix(i, 0) = rsData!YearCode + rsData!Type + rsData!Prefix + rsData!sno + rsData!srl
                .TextMatrix(i, 1) = rsData!Code
                .TextMatrix(i, 2) = rsData!Batch
                .TextMatrix(i, 3) = rsData!ProdName
                .TextMatrix(i, 4) = rsData!xLength       'Prod Addon
                .TextMatrix(i, 5) = rsData!xWidth        'Prod Addon
                .TextMatrix(i, 6) = rsData!xThickness    'Prod Addon
                .TextMatrix(i, 7) = IIf(mEntrymode = "Add", mReelNo, rsData!ReelNo)
                .TextMatrix(i, 8) = IIf(Trim(rsData!BoxSize) = "", txtBoxSize.text, rsData!BoxSize)
                .TextMatrix(i, 9) = rsData!MachineNo
                .TextMatrix(i, 10) = rsData!GrossWeight
                .TextMatrix(i, 11) = rsData!CoreWeight
                .TextMatrix(i, 12) = rsData!Qty
                .TextMatrix(i, 13) = rsData!Qty2
                If mEntrymode = "Add" Then mReelNo = mReelNo + 1
                rsData.MoveNext
            Loop
        End With
        cmdSave.Enabled = True
        cmdRefresh.Enabled = False
        cmbEntry.Enabled = False
        txtWonumber.Enabled = False
        cmbStore.Enabled = False
        Me.MousePointer = vbDefault
    Else
        Me.MousePointer = vbDefault
        MsgBox "Dear " + gUser + ", Data not Found", vbOKOnly + vbInformation
        cmdcancel_Click
    End If
    rsData.Close
    
    If Grid.Rows = 1 Then Grid.Rows = 2
    Grid.FixedRows = 1
    txtValue.Visible = False
End Sub


