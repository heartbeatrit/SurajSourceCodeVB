VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmQC 
   BackColor       =   &H0085FAF1&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "QC Procedure"
   ClientHeight    =   8115
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   13815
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
   ScaleHeight     =   8115
   ScaleWidth      =   13815
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.DTPicker dtptodate 
      Height          =   375
      Left            =   3480
      TabIndex        =   9
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   158466049
      CurrentDate     =   41100
   End
   Begin MSComCtl2.DTPicker dtpFrmdate 
      Height          =   375
      Left            =   1080
      TabIndex        =   8
      Top             =   240
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   158466049
      CurrentDate     =   41100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H0085FAF1&
      Caption         =   "Frame1"
      Height          =   615
      Left            =   10080
      TabIndex        =   5
      Top             =   120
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
      Top             =   240
      Width           =   3135
   End
   Begin VB.CheckBox chkPending 
      BackColor       =   &H0085FAF1&
      Caption         =   "Pending"
      Height          =   255
      Left            =   8520
      TabIndex        =   2
      Top             =   360
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   6615
      Left            =   240
      TabIndex        =   0
      Top             =   840
      Width           =   13335
      _ExtentX        =   23521
      _ExtentY        =   11668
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
      ContainerID     =   1442940
   End
   Begin VB.Label lblTodate 
      Appearance      =   0  'Flat
      BackColor       =   &H0085FAF1&
      Caption         =   "To"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   2880
      TabIndex        =   11
      Top             =   240
      Width           =   255
   End
   Begin VB.Label lblFrmDate 
      BackColor       =   &H0085FAF1&
      Caption         =   "From"
      Height          =   255
      Left            =   360
      TabIndex        =   10
      Top             =   240
      Width           =   495
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Press Double click on Doc. No. and Gird to get list "
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   7560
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
    Dim i As Integer
    'Create new inf file  TfatUserWiseQCType.Inf for user wise transaction type defined for QC checking
    'put this string --> User1#MFG~MOR^User2#PUR~PXN^
    
Private Sub cmdCancel_Click()
    Grid.Rows = 0: Grid.Cols = 0
End Sub

Private Sub cmdSave_Click()
    If Grid.Rows < 2 Then Exit Sub
    
    Dim mTouchValue As Currency, mArr() As String, mArr1() As String, n As Integer, mstr As String, mPara As String, mDate As String
    mTouchValue = TouchValueGet
    mDate = MMddYY(FindValue("Select Getdate()"))
    
    Xmain.gsDbDbf.BeginTrans
    
    For i = Grid.FixedRows To Grid.Rows - 1
        If Val(Grid.TextMatrix(i, 10)) <> 0 Then
            Xmain.gsDbDbf.Execute "Update stock set Qty=" + CStr(Val(Grid.TextMatrix(mRow, 10))) + ",NotInStock=0,QcDone=1,TouchValue=" + CStr(mTouchValue) _
                & " where Type='" + Grid.TextMatrix(i, 0) + "' and Prefix='" + Grid.TextMatrix(i, 1) + "'" _
                & " and Srl='" + Grid.TextMatrix(i, 2) + "' and Sno='" + Grid.TextMatrix(i, 3) + "'"
            
            Xmain.gsDbDbf.Execute "Update stockMore set RejectedQty=" + CStr(Val(Grid.TextMatrix(mRow, 11))) + ",AcceptedQty=" + CStr(Val(Grid.TextMatrix(mRow, 10))) + ",TouchValue=" + CStr(mTouchValue) _
                & " where Type='" + Grid.TextMatrix(i, 0) + "' and Prefix='" + Grid.TextMatrix(i, 1) + "'" _
                & " and Srl='" + Grid.TextMatrix(i, 2) + "' and Sno='" + Grid.TextMatrix(i, 3) + "'"
            
            If InStr(Grid.TextMatrix(i, Grid.Cols - 1), "^") <> 0 And InStr(Grid.TextMatrix(i, Grid.Cols - 1), "#") <> 0 Then
                mPara = Mid(Grid.TextMatrix(i, Grid.Cols - 1), 1, InStr(Grid.TextMatrix(i, Grid.Cols - 1), "#") - 1)
                mArr = Split(Mid(Grid.TextMatrix(i, Grid.Cols - 1), InStr(Grid.TextMatrix(i, Grid.Cols - 1), "#") + 1), "^")
                Xmain.gsDbDbf.Execute "Delete from QCReadings " _
                    & " where Type='" + Grid.TextMatrix(i, 0) + "' and Prefix='" + Grid.TextMatrix(i, 1) + "'" _
                    & " and Srl='" + Grid.TextMatrix(i, 2) + "' and Sno='" + Grid.TextMatrix(i, 3) + "'"
                For n = 0 To UBound(mArr)
                    mstr = mArr(n)
                    If InStr(mstr, "~") <> 0 Then
                        Xmain.gsDbDbf.Execute "Insert into QCReadings (AuthIds,Authorise,Branch,Code,DocDate,HWSerial,Prefix,QCPara,QCQtyCount,QCReading,QTY,Sno,Srl,Type,TouchValue,EnteredBy,HWSerial2)" _
                            & " Select AuthIds='SUPER',Authorise='A00',Branch='" + gBranch + "',Code='" + mPara + "',DocDate='" + mDate + "',HWSerial='" + gHWSERial + "',Prefix='" + Grid.TextMatrix(i, 1) + "'," _
                            & " QCPara='" + Mid(mstr, 1, InStr(mstr, "~") - 1) + "' ,QCQtyCount='1',QCReading='" + Mid(mstr, InStr(mstr, "~") + 1) + "',QTY=0," _
                            & "Sno='" + Grid.TextMatrix(i, 3) + "',Srl='" + Grid.TextMatrix(i, 2) + "',Type='" + Grid.TextMatrix(i, 0) + "'," _
                            & "TouchValue=" + CStr(mTouchValue) + ",EnteredBy='" + gUser + "',HWSerial2='" + gHWSERial + "'"
                    End If
                Next
            End If
            
        End If
    Next
    
    Xmain.gsDbDbf.CommitTrans
    cmdCancel_Click
End Sub

Private Sub Form_Load()
    UserTypeChecking
    If FindFieldInTable("Remark", "QCReadings") = False Then
        Xmain.gsDbDbf.Execute "Alter table QCReadings add Remark Varchar(250)"
        Xmain.gsDbDbf.Execute "Update QCReadings set Remark=''"
    End If
    
    If FindFieldInTable("Narr", "QCReadings") = False Then
        Xmain.gsDbDbf.Execute "Alter table QCReadings add Narr Text"
        Xmain.gsDbDbf.Execute "Update QCReadings set Narr=''"
    End If
    
    If FindFieldInTable("Batch", "QCReadings") = False Then
        Xmain.gsDbDbf.Execute "Alter table QCReadings add Batch Varchar(25)"
        Xmain.gsDbDbf.Execute "Update QCReadings set Batch=''"
    End If
    
    If FindFieldInTable("RangeFrom", "QCReadings") = False Then
        Xmain.gsDbDbf.Execute "Alter table QCReadings add RangeFrom Varchar(50)"
        Xmain.gsDbDbf.Execute "Update QCReadings set RangeFrom=''"
    End If
    
    If FindFieldInTable("RangeTo", "QCReadings") = False Then
        Xmain.gsDbDbf.Execute "Alter table QCReadings add RangeTo Varchar(50)"
        Xmain.gsDbDbf.Execute "Update QCReadings set RangeTo=''"
    End If
    
    dtpFrmdate.Value = Now
    dtptodate.Value = Now
    
End Sub

Private Sub Grid_DblClick()
    '"Select S.Type,S.Prefix,S.Srl,S.Sno,DocDate=Convert(Varchar(10),S.DocDate,103)," _
    '& " [Party Name]=IsNull(Master.Name,''), [Product COde]=S.Code, [Product Name]=I.Name,Unit=S.Unit," _
    '& " [Receive Qty]=M.InvoiceQty,[Rejected]=M.RejectedQty,[Accepted]=M.Qty"
    mRow = Grid.RowSel
    
    '' Change By Ramesh 26-06-2012 ''
    
    On Error Resume Next
    
    With FrmQCEdit
        'If Grid.TextMatrix(1, 1) <> "" And Grid.TextMatrix(1, 2) <> "" Then
        If Grid.Rows <> 0 Then
        TextBoxBlank Me
        .txtCode.Text = Grid.TextMatrix(mRow, 6)
        .txtName.Text = Grid.TextMatrix(mRow, 7)
        .lblUnit.Caption = Grid.TextMatrix(mRow, 8)
        .txtQty.Text = Val(Grid.TextMatrix(mRow, 9))
        .txtAccepted.Text = Val(Grid.TextMatrix(mRow, 9))
        .txtRejected.Text = Val(Grid.TextMatrix(mRow, 10))
        .txtSrl.Text = Grid.TextMatrix(mRow, 0) + Grid.TextMatrix(mRow, 1) + Grid.TextMatrix(mRow, 2) + Grid.TextMatrix(mRow, 3)
        .Grid.Rows = 1: .Grid.Rows = 2: .Grid.FixedRows = 1
        .mQCString = ""
        If Val(FindValue("Select Stage from ProductWiseQC Where Code='" + .txtCode.Text + "'")) <> 0 Then
            ComboAdd .cmbParameter, "Select Distinct Stage from ProductWiseQC Where Code='" + .txtCode.Text + "'"
        Else
            ComboAdd .cmbParameter, "Select Distinct Name from QCMaster"
        End If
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
        .Tag = "QC" + IIf(optPending.Value = True, "P", "A") + mUserType
        
        '.Tag = "QC" + IIf(optPending.value = True, "0", "1")
        .Show vbModal
        If .Tag <> "" Then
            cmdPickDocument.Tag = .Tag
            Dim rsData As New ADODB.Recordset
            OpenRsView rsData, , , , "Select S.Type,S.Prefix,S.Srl,S.Sno,DocDate=Convert(Varchar(10),S.DocDate,103)," _
                & " [Party Name]=IsNull(Master.Name,''), [Product COde]=S.Code, [Product Name]=I.Name,Unit=S.Unit," _
                & " [Receive Qty]=(Case when S.SubType='IC' then M.InvoiceQty else S.Qty end),[Rejected]=M.RejectedQty,[Accepted]=M.Qty" _
                & " From Stock S" _
                & " Inner Join ItemMaster I on I.Code=S.Code" _
                & " Inner Join StockMore M on M.Type=S.Type and M.Prefix=S.Prefix and M.Srl=S.Srl and M.Sno=S.Sno" _
                & " Left outer Join Master on Master.Code=S.Party" _
                & " where S.Qty>0 and S.QcDone=0 and S.NotInStock=1 and S.Type+S.Prefix+S.Sno+S.Srl In (" + cmdPickDocument.Tag + ")"
            If rsData.EOF = False Then
                With Grid
                    .Rows = 2: .FixedRows = 1
                    Set .DataSource = rsData
                    .ColWidth(0) = 800
                    .ColWidth(1) = 0    'Prefix
                    .ColWidth(2) = 800  'Srl
                    .ColWidth(3) = 800  'Sno
                    .ColWidth(4) = 1200 'DocDate
                    .ColWidth(5) = 4000 'Party name
                    .ColWidth(6) = 1500 'Code
                    .ColWidth(7) = 3000 'Name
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
        Dim mstr As String
        mstr = UCase(ReadFile(App.Path + "\TfatUserWiseQCType.Inf"))
        If InStr(mstr, UCase(gUser) + "#") <> 0 Then
            mstr = Mid(mstr, InStr(mstr, UCase(gUser)))
            mstr = Mid(mstr, InStr(mstr, "#") + 1)
            mstr = Mid(mstr, 1, InStr(mstr, "^") - 1)
            mUserType = mstr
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
