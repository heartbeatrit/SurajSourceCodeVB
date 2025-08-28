VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmQCEdit 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7950
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   13290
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
   ScaleHeight     =   7950
   ScaleWidth      =   13290
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtQCCount 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   4080
      MaxLength       =   50
      TabIndex        =   22
      Top             =   3120
      Width           =   2055
   End
   Begin VB.TextBox txtSrl 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   9000
      Locked          =   -1  'True
      TabIndex        =   19
      Text            =   "Text1"
      Top             =   240
      Width           =   3375
   End
   Begin VB.TextBox txtNarr 
      Appearance      =   0  'Flat
      Height          =   720
      Left            =   1320
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   17
      Top             =   6360
      Width           =   11775
   End
   Begin VB.TextBox txtValue 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   1800
      MaxLength       =   250
      TabIndex        =   16
      Top             =   7440
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.ComboBox cmbParameter 
      Height          =   360
      Left            =   7800
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   3120
      Width           =   2415
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   2535
      Left            =   240
      TabIndex        =   13
      Top             =   3600
      Width           =   12855
      _ExtentX        =   22675
      _ExtentY        =   4471
      _Version        =   393216
      Cols            =   9
      FixedCols       =   0
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      FormatString    =   $"FrmQCEdit.frx":0000
      _NumberOfBands  =   1
      _Band(0).Cols   =   9
   End
   Begin VB.TextBox txtRejected 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   9
      Top             =   2400
      Width           =   1695
   End
   Begin VB.TextBox txtAccepted 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   1800
      TabIndex        =   7
      Top             =   1920
      Width           =   1695
   End
   Begin VB.TextBox txtQty 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   1440
      Width           =   1695
   End
   Begin VB.TextBox txtName 
      Appearance      =   0  'Flat
      Height          =   600
      Left            =   1800
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   3
      Text            =   "FrmQCEdit.frx":00A1
      Top             =   720
      Width           =   4935
   End
   Begin VB.TextBox txtCode 
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   240
      Width           =   2775
   End
   Begin XButtons.XButton cmddiscard 
      Height          =   465
      Left            =   12000
      TabIndex        =   10
      Tag             =   "9"
      Top             =   7320
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "FrmQCEdit.frx":00A7
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   394668
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   465
      Left            =   10880
      TabIndex        =   21
      Top             =   7320
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmQCEdit.frx":0601
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   394668
   End
   Begin VB.Label lblStore 
      BackStyle       =   0  'Transparent
      Caption         =   ".."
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
      Left            =   7560
      TabIndex        =   26
      Top             =   1440
      Width           =   5775
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Produce/Receive In :"
      Height          =   255
      Left            =   7560
      TabIndex        =   25
      Top             =   1080
      Width           =   2175
   End
   Begin VB.Label lblBatch 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Batch Available. Please do Batch Wise QC"
      ForeColor       =   &H000000FF&
      Height          =   375
      Left            =   8040
      TabIndex        =   24
      Top             =   2520
      Visible         =   0   'False
      Width           =   5055
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Sample"
      Height          =   255
      Left            =   2880
      TabIndex        =   23
      Top             =   3120
      Width           =   1455
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Voucher No."
      Height          =   255
      Left            =   7560
      TabIndex        =   20
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Note"
      Height          =   255
      Left            =   240
      TabIndex        =   18
      Top             =   6360
      Width           =   1455
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Parameter"
      Height          =   255
      Left            =   6600
      TabIndex        =   14
      Top             =   3120
      Width           =   975
   End
   Begin VB.Line Line3 
      X1              =   240
      X2              =   1440
      Y1              =   3360
      Y2              =   3360
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "QC Readings"
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   3120
      Width           =   1455
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   13320
      Y1              =   3000
      Y2              =   3000
   End
   Begin VB.Label lblUnit 
      BackStyle       =   0  'Transparent
      Caption         =   "."
      Height          =   255
      Left            =   3600
      TabIndex        =   11
      Top             =   1440
      Width           =   1455
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   13320
      Y1              =   7200
      Y2              =   7200
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Rejected Qty."
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   2400
      Width           =   1455
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Accepted Qty."
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   1920
      Width           =   1455
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Invoice Qty."
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   1440
      Width           =   1455
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Product Name"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   720
      Width           =   1455
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Product Code"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "FrmQCEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mRow As Integer, mCol As Integer, i As Integer
    Dim mType As String, mPrefix As String, mSrl As String, mSno As String
    Public mQCString As String

Private Sub cmbParameter_Validate(Cancel As Boolean)
    Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
    
    Dim rsData As New ADODB.Recordset
    If Val(FindData("StockBatch", "Code", "Type='" + Mid(txtSrl.Text, 1, 3) + "' and Prefix='" + Mid(txtSrl.Text, 4, 8) + "' and Srl='" + Mid(txtSrl.Text, 12, 6) + "' and Sno='" + Mid(txtSrl.Text, 18, 5) + "'", "N")) <> 0 Then
        OpenRsView rsData, , , , "select StockBatch.Batch,Parameter=QCMaster.Paramerter,[Range From]=QCMaster.SpRangeFrom,[Range To]=QCMaster.SpRangeTo, Result=IsNull(QCReadings.QCReading,''), Remark=IsNull(QCReadings.Remark,'')," _
            & " Qty=StockBatch.Qty,Accepted=StockBatch.Qty,Rejected=''" _
            & " from StockBatch" _
            & " Inner Join QCMaster on QCMaster.Name='" + cmbParameter.Text + "'" _
            & " Left outer Join QCReadings On QCReadings.Branch=StockBatch.Branch and QcReadings.Type=StockBatch.Type and QCReadings.Prefix=StockBatch.Prefix and QcReadings.Srl=StockBatch.Srl and QcReadings.Sno=StockBatch.Sno and QCReadings.Batch=StockBatch.Batch and QCReadings.QCPara=QCMaster.Paramerter" _
            & " where Ltrim(Rtrim(Paramerter))<>'' and StockBatch.Type='" + Mid(txtSrl.Text, 1, 3) + "' and StockBatch.Prefix='" + Mid(txtSrl.Text, 4, 8) + "' and StockBatch.Srl='" + Mid(txtSrl.Text, 12, 6) + "' and StockBatch.Sno='" + Mid(txtSrl.Text, 18, 5) + "'"
    Else
        OpenRsView rsData, , , , "select Batch='',Parameter=QCMaster.Paramerter,[Range From]=QCMaster.SpRangeFrom,[Range To]=QCMaster.SpRangeTo,Result=IsNull(QCReadings.QCReading,''), Remark=IsNull(QCReadings.Remark,'') " _
            & " from QCMaster" _
            & " Left outer Join QCReadings on QCReadings.Type='" + Mid(txtSrl.Text, 1, 3) + "' and QCReadings.Prefix='" + Mid(txtSrl.Text, 4, 8) + "' and QCReadings.Srl='" + Mid(txtSrl.Text, 12, 6) + "' and QCReadings.Sno='" + Mid(txtSrl.Text, 18, 5) + "'" _
            & " where Name='" + cmbParameter.Text + "' and Ltrim(Rtrim(Paramerter))<>''"
    End If
    
    Dim mPara As String
    
    If rsData.EOF = False Then
        rsData.MoveFirst
        mPara = rsData!Parameter
        Set Grid.DataSource = rsData
    End If
    rsData.Close
    
    If Grid.Rows > 1 And lblBatch.Visible = True And mPara <> "" Then
        For i = Grid.FixedRows To Grid.Rows - 1
            If Grid.TextMatrix(i, 1) <> mPara Then
                Grid.TextMatrix(i, 6) = 0
                Grid.TextMatrix(i, 7) = 0
                Grid.TextMatrix(i, 8) = 0
            Else
                Grid.TextMatrix(i, 7) = Grid.TextMatrix(i, 6)
            End If
        Next
    End If
End Sub

Private Sub cmdaccept_Click()
    mQCString = ""
'    If Val(txtAccepted.Text) < 0 Or Val(txtRejected.Text) < 0 Or Val(txtQty.Text) <> (Val(txtAccepted.Text) + Val(txtRejected.Text)) Then
'       MsgBox "Qty not match with invoice qty.", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    
    
    Dim mStore As String, mMfgDate As String, mMaxsrl As String
    
    'mMaxsrl = GetSnoIncrease("", 6, "Stock", "Srl", "Tpye='MYR'")
    If Grid.Rows > 1 Then
        mStore = FindData("Stock", "Store", "Type='" + mType + "' and Prefix='" + mPrefix + "' and Srl='" + mSrl + "'")
        mMfgDate = MMddYY(FindData("Stock", "DocDate", "Type='" + mType + "' and Prefix='" + mPrefix + "' and Srl='" + mSrl + "'"))
        For i = Grid.FixedRows To Grid.Rows - 1
        '' Add Comment By Ramesh 08-08-2012 ''
'            If Trim(Grid.TextMatrix(i, 4)) = "" Then
'               MsgBox "Result not entered in row no" + CStr(i) + " parameter " + Grid.TextMatrix(i, 1), vbOKOnly + vbInformation
'                Exit Sub
'            End If
           On Error Resume Next
            If lblBatch.Visible = True And Grid.Cols >= 8 And Val(Grid.TextMatrix(i, 6)) <> 0 Then
'                If (Val(Grid.TextMatrix(i, 7)) + Val(Grid.TextMatrix(i, 8))) <> Val(Grid.TextMatrix(i, 6)) Then
'                    MsgBox "Accepted/Rejected qty not match with Batch qty in Batch No." + Grid.TextMatrix(i, 0), vbOKOnly + vbInformation
'                    Exit Sub
'                End If
            End If
       Next
    End If
    
    Dim mDate As String, mTouchValue As Currency
    Dim mQuery As String
    mDate = MMddYY(FindValue("Select getdate()"))
    mTouchValue = TouchValueGet
    
    'cnnDataBase.BeginTrans
    
    If Val(txtAccepted.Text) <> 0 Or Val(txtRejected.Text) <> 0 Then
        
        'cnnDataBase.Execute
        
        mQuery = "Update stock set Qty=" + CStr(Val(txtAccepted.Text)) + ",NotInStock=0,QcDone=1,TouchValue=" + CStr(mTouchValue) + "" _
            & " where Type='" + mType + "' and Prefix='" + mPrefix + "'" _
            & " and Srl='" + mSrl + "' and Sno='" + mSno + "' And Store='" + mStore + "'"
        
        cnnDataBase.Execute mQuery
        cnnAccess.Execute mQuery
        
        mQuery = "Update stockMore set RejectedQty=" + CStr(Val(txtRejected.Text)) + ",AcceptedQty=" + CStr(Val(txtAccepted.Text)) + ",TouchValue=" + CStr(mTouchValue) + "" _
            & " where Type='" + mType + "' and Prefix='" + mPrefix + "'" _
            & " and Srl='" + mSrl + "' and Sno='" + mSno + "'"
        
        cnnDataBase.Execute mQuery
        cnnAccess.Execute mQuery
End If
    
    If cmbParameter.Text <> "" And Grid.Rows > 1 Then
        If Grid.TextMatrix(1, 1) <> "" Then
            For i = Grid.FixedRows To Grid.Rows - 1
                If Grid.TextMatrix(i, 1) <> "" And Grid.TextMatrix(i, 8) <> "" Then
                    cnnDataBase.Execute "Insert into QCReadings (AuthIds,Authorise,Branch,Code,DocDate,HWSerial,Prefix,QCPara,QCQtyCount,QCReading,QTY,Sno,Srl,Type,TouchValue,EnteredBy,HWSerial2,Batch,Remark,Narr,RangeFrom,RangeTo)" _
                        & " Select AuthIds='SUPER',Authorise='A00',Branch='" + gBranch + "',Code='" + cmbParameter.Text + "',DocDate='" + mDate + "',HWSerial='" + gHWSerial + "',Prefix='" + mPrefix + "'," _
                        & "QCPara='" + Grid.TextMatrix(i, 1) + "' ,QCQtyCount='1',QCReading='" + Grid.TextMatrix(i, 4) + "',QTY=0," _
                        & "Sno='" + mSno + "',Srl='" + mSrl + "',Type='" + mType + "'," _
                        & "TouchValue=" + CStr(mTouchValue) + ",EnteredBy='" + gUser + "',HWSerial2='" + gHWSerial + "'," _
                        & "Batch='" + Grid.TextMatrix(i, 0) + "',Remark='" + Grid.TextMatrix(i, 5) + "',Narr='" + txtNarr.Text + "'," _
                        & "RangeFrom='" + Grid.TextMatrix(i, 2) + "',RangeTo='" + Grid.TextMatrix(i, 3) + "'"
                    
                    If Val(Grid.TextMatrix(i, 7)) <> 0 Or Val(txtAccepted.Text) <> 0 Then
                        cnnDataBase.Execute "Delete from BatchOpen where Batch='" + Grid.TextMatrix(i, 0) + "'" _
                            & " and Code='" + txtCode.Text + "' and Branch='" + gBranch + "' and Store='" + mStore + "' and MfgDate='" + mMfgDate + "'"
                        
                        'cnnDataBase.Execute "Update Stockbatch Set qty=" + CStr(Val(txtAccepted.Text)) + " Where Batch='" + Grid.TextMatrix(i, 0) + "' And Srl='" + mSrl + "'"
                        
                        cnnDataBase.Execute "Insert into BatchOpen (AuthIds,Authorise,Balance,Batch,Branch,Code,DocDate,ExpDate," _
                            & "HWSerial,HWSerial2,Inward,ItemCategory,Locked,MfgDate,MRP,NoExpiry,Opening,Outward,Prefix,Rate," _
                            & "SalesRate,Store,TouchValue,EnteredBy,NewRate)" _
                            & "Select AuthIds='" + gUser + "',Authorise='A00',Balance=" + CStr(Val(txtAccepted.Text)) + ",Batch='" + Grid.TextMatrix(i, 0) + "',Branch='" + gBranch + "',Code='" + txtCode.Text + "',DocDate='" + mMfgDate + "' ,ExpDate='" + mMfgDate + "'," _
                            & "HWSerial='" + gHWSerial + "',HWSerial2='" + gHWSerial + "',Inward=" + CStr(Val(Grid.TextMatrix(i, 7))) + ",ItemCategory='',Locked=0, MfgDate='" + mMfgDate + "', MRP=0, NoExpiry=0, Opening=0, Outward=0, Prefix='" + mPrefix + "', Rate=0," _
                            & "SalesRate=0,Store='" + mStore + "',TouchValue=" + CStr(mTouchValue) + ",EnteredBy='" + gUser + "',NewRate=0"
                        
                    End If
                    
                    '' Add The Raw Materail Store In Rejected Qty Add And Minus By Ramesh 08-08-2012 ''
                    
                    If Val(Grid.TextMatrix(i, 8)) <> 0 Or Val(txtRejected.Text) <> 0 Then
                    
                        Dim mRejectedqty As Double, mRejstore As String
                        Dim msqlQry As String, mSqlqry1 As String
                        mMaxsrl = GetSnoIncrease("", 6, "Stock", "Srl", "Type='MYR'")
                        mRejstore = FindValue("Select Code From Stores Where Code='110032'")
                        
                        mRejectedqty = Val(Grid.TextMatrix(i, 7)) - Val(Grid.TextMatrix(i, 8))
                        msqlQry = "Update Stockbatch Set qty=" + CStr(Val(txtAccepted.Text)) + " Where Batch='" + Grid.TextMatrix(i, 0) + "' And Srl='" + mSrl + "'"
                        'OpenRsAdd , , msqlQry
                        If mRejectedqty > 0 Then
                        cnnDataBase.Execute msqlQry
                        cnnAccess.Execute msqlQry
                        mSqlqry1 = "Insert Into Stock (MainType,Store,subtype,TYpe,AuthIds,Authorise,Branch,Code,DocDate," _
                            & " HWSerial,hwserial2,Prefix,QTY,Sno,Srl,TouchValue,EnteredBy,Narr)" _
                            & " Select MainTYpe='IV',Store='" + mRejstore + "',Subtype='GT',Type='MYR',AuthIds='" + gUser + "',Authorise='A00'," _
                            & " Branch='" + gBranch + "',Code='" + txtCode.Text + "',Docdate='" + mMfgDate + "'," _
                            & " Hwserial='" + gHWSerial + "',hwserial2='" + gHWSerial + "',Prefix='" + mPrefix + "'," _
                            & " Qty=" + txtRejected.Text + ",Sno='" + mSno + "',Srl='" + mMaxsrl + "',Touchvalue=" + CStr(mTouchValue) + "," _
                            & " EnteredBy='" + gUser + "',Narr='" + txtNarr.Text + "' "
                        'OpenRsAdd , , mSqlqry1
                        
                        cnnDataBase.Execute mSqlqry1
                        cnnAccess.Execute mSqlqry1
                        mSqlqry1 = "Insert Into Stockbatch (MainType,Store,subtype,TYpe,AuthIds,Authorise,Branch,Code,DocDate," _
                            & " HWSerial,hwserial2,Prefix,QTY,Sno,Srl,TouchValue,EnteredBy,batch)" _
                            & " Select MainTYpe='IV',Store='" + mRejstore + "',Subtype='GT',Type='MYR',AuthIds='" + gUser + "',Authorise='A00'," _
                            & " Branch='" + gBranch + "',Code='" + txtCode.Text + "',Docdate='" + mMfgDate + "'," _
                            & " Hwserial='" + gHWSerial + "',hwserial2='" + gHWSerial + "',Prefix='" + mPrefix + "'," _
                            & " Qty=" + txtRejected.Text + ",Sno='" + mSno + "',Srl='" + mMaxsrl + "',Touchvalue=" + CStr(mTouchValue) + "," _
                            & " EnteredBy='" + gUser + "',batch= '" + Grid.TextMatrix(i, 0) + "'"
                        'OpenRsAdd , , mSqlqry1
                        
                        cnnDataBase.Execute mSqlqry1
                      
'                        msqlstring = "INSERT INTO Addon@D (AuthIds, Authorise,  Code, HWSerial, HWSerial2, Branch, Type, Prefix, Srl, DocDate, TouchValue, Sno, EnteredBy " _
'                        & " ) SELECT  AuthIds, Authorise,  Code, HWSerial, HWSerial2, Branch, Type, Prefix, Srl, DocDate, TouchValue, Sno, EnteredBy " _
'                        & " FROM " + " where branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mPrefix + "' and srl='" + mSrl + "'"
'
'                        cnnDataBase.Execute msqlstring
                      
                      End If
                    End If
                End If
            Next
            If mQCString <> "" Then mQCString = cmbParameter.Text + "#" + mQCString
        End If
    End If
        
    'cnnDataBase.CommitTrans
    
    Me.Tag = "S"
    Me.Hide
    FrmQC.Show
    Unload FrmQCEdit
End Sub

Private Sub cmddiscard_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub Form_Activate()
    If txtSrl.Text <> "" Then
        mType = Mid(txtSrl.Text, 1, 3)
        mPrefix = Mid(txtSrl.Text, 4, 8)
        mSrl = Mid(txtSrl.Text, 12, 6)
        mSno = Mid(txtSrl.Text, 18, 5)
        
        lblStore.Caption = FindData("Stock", "Store", "Type='" + mType + "' and Prefix='" + mPrefix + "' and Srl='" + mSrl + "'")
        
        lblStore.Caption = FindData("Stores", "Name", "Code='" + lblStore.Caption + "'")
        
        If Val(FindValue("Select count(*) from Stockbatch where Type='" + mType + "' and Prefix='" + mPrefix + "' and Srl='" + mSrl + "'")) <> 0 Then
            txtAccepted.Locked = True
            txtRejected.Locked = True
            lblBatch.Visible = True
        Else
            txtAccepted.Locked = False
            txtRejected.Locked = False
            lblBatch.Visible = False
        End If
    End If
    
    txtCode.SetFocus
End Sub

Private Sub Grid_Click()
    If Grid.ColSel < 2 Then Exit Sub
    If Grid.ColSel = 6 Then Exit Sub
    mCol = Grid.ColSel
    mRow = Grid.RowSel
    Grid.Col = mCol
    Grid.Row = mRow
    txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
    txtValue.Text = Grid.TextMatrix(mRow, mCol)
    txtValue.Visible = True
    txtValue.SetFocus
End Sub

Private Sub Grid_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Grid_Click
End Sub

Private Sub Grid_Scroll()
    txtValue.Visible = False
End Sub

Private Sub txtAccepted_KeyPress(KeyAscii As Integer)
    NumericText KeyAscii, txtAccepted
End Sub

Private Sub txtAccepted_Validate(Cancel As Boolean)
    txtRejected.Text = Val(txtQty.Text) - Val(txtAccepted.Text)
End Sub

Private Sub txtRejected_KeyPress(KeyAscii As Integer)
    NumericText KeyAscii, txtRejected
End Sub

Private Sub txtValue_Change()
    Grid.TextMatrix(mRow, mCol) = txtValue.Text
    If mCol >= 7 Then
        If Val(Grid.TextMatrix(mRow, 6)) = 0 Then
            Grid.TextMatrix(mRow, 7) = ""
            Grid.TextMatrix(mRow, 8) = ""
            txtValue.Text = ""
            Exit Sub
        End If
        CalcQty
        Grid.TextMatrix(mRow, 8) = Val(Val(Grid.TextMatrix(mRow, 6)) - Val(Grid.TextMatrix(mRow, 7)))
    End If
End Sub

Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
    'If InStr("38 40", CStr(KeyCode)) = 0 Then Exit Sub
    'If KeyCode = 38 And mRow > 1 Then mRow = mRow - 1
    'If KeyCode = 40 And mRow < Grid.Rows - 1 Then mRow = mRow + 1
'    Grid.Row = mRow
'    Grid.Col = mCol
    'txtValue.Visible = False
    'If mCol = 3 Then
        
    'Else
     '   Grid.ColSel = 4
     '   Grid_Click
    'End If
    'Grid.RowSel = mRow
    'Grid.ColSel = mCol
    'Grid_Click
If KeyCode >= 37 And KeyCode <= 40 Then
        
        If KeyCode = 37 Then  'Left Arrow
            If mCol > 1 And mCol <= Grid.Cols - 1 Then mCol = mCol - 1
        ElseIf KeyCode = 38 Then 'Up Arrow
            If mRow > 1 Then mRow = mRow - 1
        ElseIf KeyCode = 39 Then 'Right Arrow
            If mCol < 8 Then mCol = mCol + 1
        ElseIf KeyCode = 40 Then 'Down Arrow
            If mRow < Grid.Rows - 1 Then mRow = mRow + 1
        End If
    Grid.Row = mRow
    Grid.Col = mCol
        
        Grid.RowSel = mRow
        Grid.ColSel = mCol
        Grid_Click
End If
End Sub

Private Sub txtValue_KeyPress(KeyAscii As Integer)
    'If KeyAscii = 13 Then txtValue.Visible = False
    If mCol >= 7 Then NumericText KeyAscii, txtValue
    txtAccepted.Text = Val(txtAccepted.Text) - Val(txtRejected.Text)
End Sub

Private Sub CalcQty()
    txtAccepted.Text = 0: txtRejected.Text = 0
    If Grid.Rows <= 1 Then Exit Sub
    
    For i = Grid.FixedRows To Grid.Rows - 1
       'txtAccepted.Text = Val(txtAccepted.Text)
        '' Add the Comment In This Value  08-08-2012 ''
        txtAccepted.Text = Val(txtAccepted.Text) + Val(Grid.TextMatrix(i, 7))
        'txtRejected.Text = Val(txtRejected.Text) + Val(Grid.TextMatrix(i, 8))
        txtRejected.Text = Val(txtRejected.Text) + Val(Val(Grid.TextMatrix(i, 6)) - Val(Grid.TextMatrix(i, 7)))
        'Grid.TextMatrix(i, 8) = Val(txtRejected.Text)
        'txtAccepted.Text = Val(txtAccepted.Text) - Val(txtRejected.Text)
    Next
End Sub

Private Sub txtValue_KeyUp(KeyCode As Integer, Shift As Integer)
      If InStr("38 40", CStr(KeyCode)) = 0 Then Exit Sub
    If KeyCode = 38 And mRow > 1 Then mRow = mRow - 1
    If KeyCode = 40 And mRow < Grid.Rows - 1 Then mRow = mRow + 1
    Grid.Row = mRow
    Grid.Col = mCol
    'txtValue.Visible = False
    'If mCol = 3 Then
        
    'Else
     '   Grid.ColSel = 4
     '   Grid_Click
    'End If
    Grid.RowSel = mRow
    Grid.ColSel = mCol
    Grid_Click
End Sub
