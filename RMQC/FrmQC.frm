VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmQC 
   Appearance      =   0  'Flat
   BackColor       =   &H0085FAF1&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8115
   ClientLeft      =   15
   ClientTop       =   30
   ClientWidth     =   13815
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
   MDIChild        =   -1  'True
   ScaleHeight     =   8115
   ScaleWidth      =   13815
   Begin TfatERP.printdoc printdoc 
      Height          =   3735
      Left            =   3360
      TabIndex        =   13
      Top             =   1800
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   6588
   End
   Begin MSComCtl2.DTPicker dtptodate 
      Height          =   375
      Left            =   3480
      TabIndex        =   9
      Top             =   720
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   7864321
      CurrentDate     =   41100
   End
   Begin MSComCtl2.DTPicker dtpFrmdate 
      Height          =   375
      Left            =   1080
      TabIndex        =   8
      Top             =   720
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   7864321
      CurrentDate     =   41100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H0085FAF1&
      Caption         =   "Option"
      Height          =   615
      Left            =   9960
      TabIndex        =   5
      Top             =   600
      Width           =   3255
      Begin VB.OptionButton optApp 
         BackColor       =   &H0085FAF1&
         Caption         =   "Apporved"
         Height          =   255
         Left            =   1800
         TabIndex        =   7
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optPending 
         BackColor       =   &H0085FAF1&
         Caption         =   "Pending"
         Height          =   255
         Left            =   480
         TabIndex        =   6
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdPickDocument 
      Caption         =   "Pick Pending Document of QC"
      Height          =   375
      Left            =   5160
      TabIndex        =   4
      Top             =   720
      Width           =   3135
   End
   Begin VB.CheckBox chkPending 
      BackColor       =   &H0085FAF1&
      Caption         =   "Pending"
      Height          =   255
      Left            =   8520
      TabIndex        =   2
      Top             =   840
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   6135
      Left            =   240
      TabIndex        =   0
      Top             =   1320
      Width           =   13335
      _ExtentX        =   23521
      _ExtentY        =   10821
      _Version        =   393216
      Rows            =   0
      FixedRows       =   0
      FixedCols       =   0
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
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
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   12405
      TabIndex        =   1
      Top             =   7560
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmQC.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1181168
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   11280
      TabIndex        =   12
      Top             =   7560
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmQC.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1181168
   End
   Begin XButtons.XButton cmdClose 
      Height          =   525
      Left            =   13320
      TabIndex        =   14
      ToolTipText     =   "Close the Form"
      Top             =   0
      Width           =   525
      _ExtentX        =   926
      _ExtentY        =   926
      ImageLeft       =   5
      Picture         =   "FrmQC.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1181168
   End
   Begin VB.Label lblTodate 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      Caption         =   "To"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   2880
      TabIndex        =   11
      Top             =   720
      Width           =   255
   End
   Begin VB.Label lblFrmDate 
      BackColor       =   &H0085FAF1&
      Caption         =   "From"
      Height          =   255
      Left            =   360
      TabIndex        =   10
      Top             =   720
      Width           =   495
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Press Double click on Doc. No. and Gird to get list "
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   7680
      Width           =   5295
   End
End
Attribute VB_Name = "FrmQC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mType As String, mPrefix As String, mSrl As String, mUserType As String, mRow As Integer, mCol As Integer
    Dim mYearCode As String
    Dim i As Integer
    Public mUserid As String
    Public mR As Integer
    Dim mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign1 As New ADODB.Recordset, rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency, mtable As String
    Dim mTableStk As String, mBatch As String, mFinalStore As String
    Dim msqlstr As String
    
    'Create new inf file  TfatUserWiseQCType.Inf for user wise transaction type defined for QC checking
    'put this string --> User1#MFG~MOR^User2#PUR~PXN^
    
Private Sub cmdcancel_Click()
    Grid.Rows = 0: Grid.Cols = 0
    Unload Me
    Unload FrmMain
    Unload FrmQCEdit
End Sub

Private Sub cmdSave_Click()
    If Grid.Rows < 2 Then Exit Sub
    
    Dim mTouchValue As Currency, mArr() As String, mArr1() As String, n As Integer, mStr As String, mPara As String, mDate As String
    mTouchValue = TouchValueGet
    mDate = MMddYY(FindValue("Select Getdate()"))
    
    Cnndatabase.BeginTrans
    
    For i = Grid.FixedRows To Grid.Rows - 1
        If Val(Grid.TextMatrix(i, 10)) <> 0 Then
            Cnndatabase.Execute "Update stock set Qty=" + CStr(Val(Grid.TextMatrix(mRow, 10))) + ",NotInStock=0,QcDone=1,TouchValue=" + CStr(mTouchValue) _
                & " where Type='" + Grid.TextMatrix(i, 0) + "' and Prefix='" + Grid.TextMatrix(i, 1) + "'" _
                & " and Srl='" + Grid.TextMatrix(i, 2) + "' and Sno='" + Grid.TextMatrix(i, 3) + "'"
            
            Cnndatabase.Execute "Update stockMore set RejectedQty=" + CStr(Val(Grid.TextMatrix(mRow, 11))) + ",AcceptedQty=" + CStr(Val(Grid.TextMatrix(mRow, 10))) + ",TouchValue=" + CStr(mTouchValue) _
                & " where Type='" + Grid.TextMatrix(i, 0) + "' and Prefix='" + Grid.TextMatrix(i, 1) + "'" _
                & " and Srl='" + Grid.TextMatrix(i, 2) + "' and Sno='" + Grid.TextMatrix(i, 3) + "'"
            
            If InStr(Grid.TextMatrix(i, Grid.Cols - 1), "^") <> 0 And InStr(Grid.TextMatrix(i, Grid.Cols - 1), "#") <> 0 Then
                mPara = Mid(Grid.TextMatrix(i, Grid.Cols - 1), 1, InStr(Grid.TextMatrix(i, Grid.Cols - 1), "#") - 1)
                mArr = Split(Mid(Grid.TextMatrix(i, Grid.Cols - 1), InStr(Grid.TextMatrix(i, Grid.Cols - 1), "#") + 1), "^")
                Cnndatabase.Execute "Delete from QCReadings " _
                    & " where Type='" + Grid.TextMatrix(i, 0) + "' and Prefix='" + Grid.TextMatrix(i, 1) + "'" _
                    & " and Srl='" + Grid.TextMatrix(i, 2) + "' and Sno='" + Grid.TextMatrix(i, 3) + "'"
                For n = 0 To UBound(mArr)
                    mStr = mArr(n)
                    If InStr(mStr, "~") <> 0 Then
                        Cnndatabase.Execute "Insert into QCReadings (AuthIds,Authorise,Branch,Code,DocDate,HWSerial,Prefix,QCPara,QCQtyCount,QCReading,QTY,Sno,Srl,Type,TouchValue,EnteredBy,HWSerial2)" _
                            & " Select AuthIds='SUPER',Authorise='A00',Branch='" + gBranch + "',Code='" + mPara + "',DocDate='" + mDate + "',HWSerial='" + gHWSerial + "',Prefix='" + Grid.TextMatrix(i, 1) + "'," _
                            & " QCPara='" + Mid(mStr, 1, InStr(mStr, "~") - 1) + "' ,QCQtyCount='1',QCReading='" + Mid(mStr, InStr(mStr, "~") + 1) + "',QTY=0," _
                            & "Sno='" + Grid.TextMatrix(i, 3) + "',Srl='" + Grid.TextMatrix(i, 2) + "',Type='" + Grid.TextMatrix(i, 0) + "'," _
                            & "TouchValue=" + CStr(mTouchValue) + ",EnteredBy='" + gUser + "',HWSerial2='" + gHWSerial + "'"
                    End If
                Next
            End If
            
        End If
    Next
    
    Cnndatabase.CommitTrans
    cmdcancel_Click
End Sub

Private Sub cmdClose_Click()
    Unload Me
    Unload FrmMain
    Unload FrmQCEdit
End Sub

Private Sub cmdprint_Click()
    If Grid.Rows = 2 And Grid.TextMatrix(1, 1) = "" Then Exit Sub
    mRow = 1
    
    printdoc.getdesigndata "IC"
    printdoc.Top = (FrmQC.Height - printdoc.Height) / 2
    printdoc.Left = (FrmQC.Width - printdoc.Width) / 2
    printdoc.Visible = True
    mYearCode = Grid.TextMatrix(mRow, 0)
    mType = Grid.TextMatrix(mRow, 1)
    mPrefix = Grid.TextMatrix(mRow, 2)
   ' mSno = Grid.TextMatrix(mRow, 4)
    mSrl = Grid.TextMatrix(mRow, 3)
    Grid.Enabled = False
End Sub

Private Sub Form_Load()
    'UserTypeChecking
    If FindFieldInTable("Remark", "QCReadings") = False Then
        Cnndatabase.Execute "Alter table QCReadings add Remark Varchar(250)"
        Cnndatabase.Execute "Update QCReadings set Remark=''"
    End If
    
    If FindFieldInTable("Narr", "QCReadings") = False Then
        Cnndatabase.Execute "Alter table QCReadings add Narr Text"
        Cnndatabase.Execute "Update QCReadings set Narr=''"
    End If
    
    If FindFieldInTable("Batch", "QCReadings") = False Then
        Cnndatabase.Execute "Alter table QCReadings add Batch Varchar(25)"
        Cnndatabase.Execute "Update QCReadings set Batch=''"
    End If
    
    If FindFieldInTable("RangeFrom", "QCReadings") = False Then
        Cnndatabase.Execute "Alter table QCReadings add RangeFrom Varchar(50)"
        Cnndatabase.Execute "Update QCReadings set RangeFrom=''"
    End If
    
    If FindFieldInTable("RangeTo", "QCReadings") = False Then
        Cnndatabase.Execute "Alter table QCReadings add RangeTo Varchar(50)"
        Cnndatabase.Execute "Update QCReadings set RangeTo=''"
    End If
    
    dtpFrmdate.value = Now
    dtptodate.value = Now
    
   ' If UCase(FrmQC.mUserid) <> "SUPER" Then optApp.Visible = False
    
End Sub

Private Sub Grid_dblClick()
    '"Select S.Type,S.Prefix,S.Srl,S.Sno,DocDate=Convert(Varchar(10),S.DocDate,103)," _
    '& " [Party Name]=IsNull(Master.Name,''), [Product COde]=S.Code, [Product Name]=I.Name,Unit=S.Unit," _
    '& " [Receive Qty]=M.InvoiceQty,[Rejected]=M.RejectedQty,[Accepted]=M.Qty"
    If optApp.value = True And UCase(mUserid) <> "SUPER" Then
        MsgBox "Already Qc done", vbOKOnly + vbInformation
        Exit Sub
    End If
    mRow = Grid.RowSel
    mCol = 1
    mR = Grid.RowSel
    
    Grid.ColSel = mCol
    Grid.RowSel = mRow
    If Grid.CellBackColor = vbGreen Then
        MsgBox "Already Qc done", vbOKOnly + vbInformation
        Exit Sub
    End If
    '' Change By Ramesh 26-06-2012 ''
    
    On Error Resume Next
    
    With FrmQCEdit
        'If Grid.TextMatrix(1, 1) <> "" And Grid.TextMatrix(1, 2) <> "" Then
        If Grid.Rows <> 0 Then
        TextBoxBlank Me
        .txtCode.Text = Grid.TextMatrix(mRow, 7)
        .txtName.Text = Grid.TextMatrix(mRow, 8)
        .lblUnit.Caption = Grid.TextMatrix(mRow, 9)
        .txtQty.Text = Val(Grid.TextMatrix(mRow, 10))
        .txtAccepted.Text = Val(Grid.TextMatrix(mRow, 12))
        .txtRejected.Text = Val(Grid.TextMatrix(mRow, 11))
        .txtSrl.Text = Grid.TextMatrix(mRow, 0) + Grid.TextMatrix(mRow, 1) + Grid.TextMatrix(mRow, 2) + Grid.TextMatrix(mRow, 3) + Grid.TextMatrix(mRow, 4)
        .mYearCode = Grid.TextMatrix(mRow, 0)
        .mType = Grid.TextMatrix(mRow, 1)
        .mPrefix = Grid.TextMatrix(mRow, 2)
        .mSno = Grid.TextMatrix(mRow, 4)
        .mSrl = Grid.TextMatrix(mRow, 3)
        
        .Grid.Rows = 1: .Grid.Rows = 2: .Grid.FixedRows = 1
        .mRow = mRow
                    
        .mQCString = ""
'        If FindValue("Select Stage from ProductWiseQC Where Code='" + .txtCode.Text + "'") <> "" Then
'            ComboAdd .cmbParameter, "Select Distinct Stage from ProductWiseQC Where Code='" + .txtCode.Text + "'"
'        Else
            ComboAdd .cmbParameter, "select Distinct Description from qcmaster Order by Description "
        'End If
        .Show vbModal
        If .Tag <> "" Then
            Grid.TextMatrix(mRow, 10) = Val(.txtAccepted.Text)
            Grid.TextMatrix(mRow, 11) = Val(.txtRejected.Text)
            Grid.TextMatrix(mRow, Grid.Cols - 1) = .mQCString
        End If
        Else
        MsgBox "Data Is Not Selected", vbInformation + vbOKCancel
    End If
    End With
    
    Unload FrmQCEdit
    
End Sub

Private Sub cmdPickDocument_Click()
    Grid.Rows = 0: Grid.Cols = 0
    With FrmFind
        '.Tag = "QC" + IIf(chkPending.value = 1, "P", " ") + mUserType
        '.Grid.Clear
        .Tag = "QC" + IIf(optPending.value = True, "P", "A") + mUserType
        Dim mQc As String, mNotInStock As String
        Grid.Clear
        
        If optPending.value = True Then
            mQc = "0"
            mNotInStock = "1"
        Else
            mQc = "1"
            mNotInStock = "0"
        End If
        .mMultiSelect = False
        .Tag = "QC" + IIf(optPending.value = True, "0", "1")
        .Show vbModal
        If .Tag <> "" Then
            cmdPickDocument.Tag = .Tag
            Dim rsData As New ADODB.Recordset
            Dim mStr As String
            mStr = "Select S.YearCode,S.Type,S.Prefix,S.Srl,S.Sno,DocDate=Convert(Varchar(10),S.DocDate,103)," _
                & " [Party Name]=IsNull(Master.Name,''), [Product Code]=S.Code, [Product Name]=I.Name,Unit=S.Unit," _
                & " [Receive Qty]=(Case when S.SubType in ('IC') then S.InvoiceQty else S.Qty end),[Rejected]=S.RejectedQty,[Accepted]=S.Qty" _
                & " From Stock S" _
                & " Inner Join ItemMaster I on I.Code=S.Code" _
                & " Left outer Join Master on Master.Code=S.Party" _
                & " where I.QAReqd = 1 And S.Qty>0 and S.QcDone='" + mQc + "' and S.NotInStock = '" + mNotInStock + "' and S.YearCode+S.Type+S.Prefix+S.Srl In ('" + cmdPickDocument.Tag + "')"
                
            OpenRsView rsData, , , , mStr
            If rsData.EOF = False Then
                With Grid
                    .Rows = 2: .FixedRows = 1
                    Set .DataSource = rsData
                    .ColWidth(0) = 800
                    .ColWidth(1) = 0    'Prefix
                    .ColWidth(2) = 800  'Srl
                    .ColWidth(3) = 800  'Sno
                    .ColWidth(4) = 800 'DocDate
                    .ColWidth(5) = 1200 'Party name
                    .ColWidth(6) = 4000 'Code
                    .ColWidth(7) = 800 'Name
                    .ColWidth(8) = 1500 'Name
                    
                    .Cols = .Cols + 1
                End With
            End If
        End If
    End With
End Sub

Private Sub UserTypeChecking()
    'Create new inf file  TfatUserWiseQCType.Inf for user wise transaction type defined for QC checking
    'put this string --> User1#MFG~MOR^User2#PUR~PXN^
    mUserType = ""
    If Dir(App.Path + "\TfatUserWiseQCType.Inf") <> "" Then
        Dim mStr As String
        mStr = UCase(ReadFile(App.Path + "\TfatUserWiseQCType.Inf"))
        If InStr(mStr, UCase(gUser) + "#") <> 0 Then
            mStr = Mid(mStr, InStr(mStr, UCase(gUser)))
            mStr = Mid(mStr, InStr(mStr, "#") + 1)
            mStr = Mid(mStr, 1, InStr(mStr, "^") - 1)
            mUserType = mStr
        End If
    End If
End Sub

Private Sub optApp_Click()
    cmdPickDocument.Caption = "Pick Approved Document of QC"
    '' Unload The Form the Find by Ramesh 12-07-2012 ''
    Unload FrmFind
End Sub

Private Sub optPending_Click()
    cmdPickDocument.Caption = "Pick Pending Document of QC"
End Sub

Private Sub printdoc_cancelprint()
      printdoc.Visible = False
      Grid.Enabled = True
End Sub

Private Sub printdoc_printdoc()
   ' pointerglass
    Call PrintVoucher(mYearCode, mType, mPrefix, mSrl, printdoc.mdesignname)
    printdoc.Visible = False
    Grid.Enabled = True
   ' pointerdefault
End Sub


Private Function PrintVoucher(xyearcode As String, xtype As String, xprefix As String, xsrl As String, xdesignname As String)
    mtable = "Purchase"
    mTableStk = "Stock"
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatsetstr + "tfatformats where code='" + xdesignname + "'", Cnndatabase, adOpenStatic, adLockReadOnly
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
        mBase1 = "ordersstk"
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
    rsDocDesign.Open "select * from " + gnTfatsetstr + "tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", Cnndatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatsetstr + "tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonIC  on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " Left outer join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' And Stock.Qty>0 order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatsetstr + "tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", Cnndatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatsetstr + "tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonIC on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " Left outer join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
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
    'If gCompany = "SURAJ" Then
        rsData.Open "select * from stock where yearcode='" + xyearcode + "' and  type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "' order by sno", Cnndatabase, adOpenStatic, adLockReadOnly
    'Else
    '    rsData.Open "select * from stock where yearcode='" + xyearcode + "' and  type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "' And Stock.Qty>0 order by sno", Cnndatabase, adOpenStatic, adLockReadOnly
    'End If
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatsetstr + "tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", Cnndatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
            msqlstr = " from stock"
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
            msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode+[addon@d].type+[addon@d].prefix+[addon@d].Srl+[addon@d].sno='" + rsData.Fields("yearcode") + rsData.Fields("type") + rsData.Fields("prefix") + rsData.Fields("srl") + rsData.Fields("sno") + "'"
            msqlstr = msqlstr + " Left outer join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
            msqlstr = msqlstr + " where  stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "'  order by stock.sno"
            
            'If (mtop + mBodyTop) >= mBodyBottom Then
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                'rsDocDesign1.Close
                mtop = 0
                PageBreak xdesignname, xyearcode, xtype, xprefix, xsrl
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatsetstr + "tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", Cnndatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from stock"
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
                msqlstr = msqlstr + " left outer join [addon@d] on [addon@d].yearcode='" + rsData.Fields("YearCode") + "' And[addon@d].type='" + rsData.Fields("Type") + "' And [addon@d].prefix='" + rsData.Fields("Prefix") + "' And [addon@d].Srl='" + rsData.Fields("Srl") + "' And [addon@d].sno='" + rsData.Fields("Sno") + "'"
                msqlstr = msqlstr + " Left outer join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
                msqlstr = msqlstr + " where  stock.yearcode='" + rsData.Fields("yearcode") + "' and  stock.type='" + rsData.Fields("type") + "' and stock.prefix='" + rsData.Fields("prefix") + "' and stock.srl='" + rsData.Fields("srl") + "' and stock.sno='" + rsData.Fields("sno") + "' order by stock.sno"
                'transferintextfile msqlstr
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            Else
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            End If
            If blanktext = False Then mtop = mtop + mtopbody
            'Base1 Print
            rsData.MoveNext
            If mxTop <> 0 Then
                If mtop < mxTop Then
                    mtop = mxTop
                Else
                    mxTop = mtop
                End If
            End If
        Loop
        rsDocDesign.Close
    End If
    rsData.Close
    
    lastpage = True
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatsetstr + "tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", Cnndatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatsetstr + "tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonIC on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " Left Outer join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function


Private Function PageBreak(xdesignname As String, xyearcode As String, xtype As String, xprefix As String, xsrl As String)
    multiplepage = True
    lastpage = False
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatsetstr + "tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", Cnndatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatsetstr + "tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonIC on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.NewPage
    pageno = pageno + 1
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatsetstr + "tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", Cnndatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatsetstr + "tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " left outer join AddonIC on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatsetstr + "tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", Cnndatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " from stock"
        msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=stock.code"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatsetstr + "tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " left outer join AddonIC on AddonIC.yearcode=stock.yearcode and AddonIC.type=stock.type and AddonIC.prefix=stock.prefix and AddonIC.srl=stock.srl"
        msqlstr = msqlstr + " Inner join Purchase  on Purchase.yearcode=stock.yearcode and Purchase.type=stock.type and Purchase.prefix=stock.prefix and Purchase.srl=stock.srl"
        msqlstr = msqlstr + " where stock.yearcode='" + xyearcode + "' and stock.type='" + xtype + "' and stock.prefix='" + xprefix + "' and stock.srl='" + xsrl + "' order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Function


