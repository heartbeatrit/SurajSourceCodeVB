VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmQCEdit 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7890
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
   ScaleHeight     =   7890
   ScaleWidth      =   13290
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtAlloc 
      Appearance      =   0  'Flat
      Height          =   840
      Left            =   4200
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   27
      Top             =   1920
      Width           =   4935
   End
   Begin VB.TextBox txtQCCount 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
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
      Left            =   960
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   17
      Top             =   6360
      Width           =   12135
   End
   Begin VB.TextBox txtValue 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFC0&
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   1800
      MaxLength       =   250
      TabIndex        =   12
      Top             =   7440
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.ComboBox cmbParameter 
      Height          =   360
      Left            =   7800
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   3120
      Width           =   2415
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   2535
      Left            =   240
      TabIndex        =   14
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
      FormatString    =   "Batch No.     | Parameter               | Range From | Range To |  Actual Reslut   |    Remark            "
      _NumberOfBands  =   1
      _Band(0).Cols   =   9
   End
   Begin VB.TextBox txtRejected 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   1800
      TabIndex        =   9
      Top             =   2400
      Width           =   1695
   End
   Begin VB.TextBox txtAccepted 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   1920
      Width           =   1695
   End
   Begin VB.TextBox txtQty 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   360
      Left            =   1800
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
      Text            =   "FrmQCEdit.frx":0000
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
      Picture         =   "FrmQCEdit.frx":0006
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1901896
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
      Picture         =   "FrmQCEdit.frx":0560
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1901896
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
      Left            =   9360
      TabIndex        =   24
      Top             =   2640
      Visible         =   0   'False
      Width           =   3735
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Sample"
      Enabled         =   0   'False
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
      TabIndex        =   15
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
      TabIndex        =   13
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
    Public mRow As Integer, mCol As Integer, i As Integer
    Public mType As String, mPrefix As String, mSrl As String, mSno As String, mYearCode As String
    Public mQCString As String

Private Sub cmbParameter_Validate(Cancel As Boolean)
    Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
    If cmbParameter.Text = "" Then Exit Sub
    Dim rsData As New ADODB.Recordset
    Set rsData = Nothing
    'If FindData("Stock", "Code", "YearCode+Type+Prefix+srl ='" + txtSrl.Text + "'", "N") <> 0 Then
        OpenRsView rsData, , , , "Select Stock.Batch,Parameter=QCMaster.Paramerter,[Range From]=QCMaster.SpRangeFrom,[Range To]=QCMaster.SpRangeTo, Result=IsNull(QCReadings.QCReading,''), Remark=IsNull(QCReadings.Remark,'')" _
            & " " _
            & " from Stock" _
            & " Inner Join QCMaster on QCMaster.Description='" + cmbParameter.Text + "'" _
            & " Left outer Join QCReadings On QCReadings.Branch=Stock.Branch and QcReadings.YearCode=Stock.YearCode And QcReadings.Type=Stock.Type and QCReadings.Prefix=Stock.Prefix and QcReadings.Srl=Stock.Srl and QcReadings.Sno=Stock.Sno   and QCReadings.QCPara=QCMaster.Paramerter" _
            & " where Ltrim(Rtrim(Paramerter))<>'' and Stock.YearCode ='" + mYearCode + "' And Stock.Type ='" + mType + "' And Stock.Prefix = '" + mPrefix + "' And Stock.Sno = '" + mSno + "' And Stock.Srl = '" + mSrl + "'"
    'End If
    
    Dim mPara As String
    
    If rsData.EOF = False Then
        rsData.MoveFirst
        mPara = rsData!Parameter
        Set Grid.DataSource = rsData
    End If
   ' rsData.Close

'    If Grid.Rows > 1 And lblBatch.Visible = True And mPara <> "" Then
'        For i = 1 To Grid.Rows - 1
'            If Grid.TextMatrix(i, 1) <> mPara Then
'                Grid.TextMatrix(i, 6) = 0
'                Grid.TextMatrix(i, 7) = 0
'                Grid.TextMatrix(i, 8) = 0
'            Else
'                Grid.TextMatrix(i, 7) = Grid.TextMatrix(i, 6)
'            End If
'        Next
'    End If
End Sub

Private Sub cmdaccept_Click()
    mQCString = ""
'    If Val(txtAccepted.Text) < 0 Or Val(txtRejected.Text) < 0 Or Val(txtQty.Text) <> (Val(txtAccepted.Text) + Val(txtRejected.Text)) Then
'       MsgBox "Qty not match with invoice qty.", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    
    
    Dim mStore As String, mMfgDate As String, mmaxSrl As String
    
    'mMaxsrl = GetSnoIncrease("", 6, "Stock", "Srl", "Tpye='MYR'")
    If Grid.Rows > 1 Then
        mStore = FindData("Stock", "Store", "Branch = 'HO' And YearCode  = '" + mYearCode + "' And Type='" + mType + "' and Prefix='" + mPrefix + "' and Srl='" + mSrl + "'")
      '  mMfgDate = MMddYY(FindData("Stock", "DocDate", "Branch = 'HO' And Type='" + mType + "' and Prefix='" + mPrefix + "' and Srl='" + mSrl + "'"))
       ' For i = Grid.FixedRows To Grid.Rows - 1
        '' Add Comment By Ramesh 08-08-2012 ''
'            If Trim(Grid.TextMatrix(i, 4)) = "" Then
'               MsgBox "Result not entered in row no" + CStr(i) + " parameter " + Grid.TextMatrix(i, 1), vbOKOnly + vbInformation
'                Exit Sub
'            End If
           'On Error Resume Next
           ' If lblBatch.Visible = True And Grid.Cols >= 8 And Val(Grid.TextMatrix(i, 6)) <> 0 Then
'                If (Val(Grid.TextMatrix(i, 7)) + Val(Grid.TextMatrix(i, 8))) <> Val(Grid.TextMatrix(i, 6)) Then
'                    MsgBox "Accepted/Rejected qty not match with Batch qty in Batch No." + Grid.TextMatrix(i, 0), vbOKOnly + vbInformation
'                    Exit Sub
'                End If
            'End If
       'Next
    End If
    
    Dim mDate As String, mTouchValue As Currency
    Dim mQuery As String
    mDate = MMddYY(FindValue("Select getdate()"))
    mTouchValue = TouchValueGet
    
    Cnndatabase.BeginTrans
    
    If Val(txtAccepted.Text) <> 0 Or Val(txtRejected.Text) <> 0 Then
        
        'cnnDataBase.Execute
'        mQuery = "Update Purchase set Authorise = 'A00'" _
'            & " Where Branch = 'HO' And YearCode = '" + mYearCode + "' And Type='" + mType + "' and Prefix='" + mPrefix + "'" _
'            & " and Srl='" + mSrl + "'"
'
'        Cnndatabase.Execute mQuery
        
        
        
        mQuery = "Update stock set AcceptedQty = " & Val(txtAccepted.Text) & ",RejectedQty = " & Val(txtRejected.Text) & ", Qty=" + CStr(Val(txtQty.Text)) + ",NotInStock=0,QcDone=1,TouchValue=" + CStr(mTouchValue) + "" _
            & " where Branch = 'HO' And YearCode= '" + mYearCode + "' And Type='" + mType + "' and Prefix='" + mPrefix + "'" _
            & " and Srl='" + mSrl + "' and Sno='" + mSno + "' And Store='" + mStore + "'"
        
        Cnndatabase.Execute mQuery
        'cnnAccess.Execute mQuery
        
        
        'Cnndatabase.Execute mQuery
        'cnnAccess.Execute mQuery
End If
    
    If cmbParameter.Text <> "" And Grid.Rows > 1 Then
        If Grid.TextMatrix(1, 1) <> "" Then
            For i = Grid.FixedRows To Grid.Rows - 1
                If Grid.TextMatrix(i, 1) <> "" And Grid.TextMatrix(i, 4) <> "" Then
                    
                    
                    
                    If FindValue("Select Isnull(Srl,'') From QCReadings where Branch = 'HO' And YearCode = '" + mYearCode + "' And type = '" + mType + "' and prefix = '" + mPrefix + "' And srl = '" + mSrl + "' and Sno = '" + mSno + "' And QCPara='" + Grid.TextMatrix(i, 1) + "'") <> "" Then
                        Cnndatabase.Execute "Delete From QCReadings  where Branch = 'HO' And YearCode = '" + mYearCode + "' And type = '" + mType + "' and prefix = '" + mPrefix + "' And srl = '" + mSrl + "' and Sno = '" + mSno + "' And QCPara='" + Grid.TextMatrix(i, 1) + "'"
                    End If
                    
                    mQuery = "Insert into QCReadings (YearCode,AuthIds,Authorise,Branch,Code,DocDate,HWSerial,Prefix,QCPara,QCReading,QTY,Sno,Srl,Type,TouchValue,EnteredBy,HWSerial2,Batch,Remark,Narr,RangeFrom,RangeTo)" _
                        & " Select  '" + mYearCode + "',AuthIds='" + FrmQC.mUserid + "',Authorise='A00',Branch='HO',Code='" + cmbParameter.Text + "',DocDate='" + Format(mDate, "DD-MMM-YYYY") + "',HWSerial='" + gHWSerial + "',Prefix='" + mPrefix + "'," _
                        & "QCPara='" + Grid.TextMatrix(i, 1) + "' ,QCReading='" + Grid.TextMatrix(i, 4) + "',QTY= " + txtAccepted.Text + "," _
                        & "Sno='" + mSno + "',Srl='" + mSrl + "',Type='" + mType + "'," _
                        & "TouchValue=" + CStr(mTouchValue) + ",EnteredBy='" + gUser + "',HWSerial2='" + gHWSerial + "'," _
                        & "Batch='" + Grid.TextMatrix(i, 0) + "',Remark='" + Grid.TextMatrix(i, 5) + "',Narr='" + txtNarr.Text + "'," _
                        & "RangeFrom='" + Grid.TextMatrix(i, 2) + "',RangeTo='" + Grid.TextMatrix(i, 3) + "'"
                    
'
                Cnndatabase.Execute mQuery

                           ' If Val(Grid.TextMatrix(i, 7)) <> 0 Or Val(txtAccepted.Text) <> 0 Then
'                        Cnndatabase.Execute "Delete from BatchOpen where Batch='" + Grid.TextMatrix(i, 0) + "'" _
'                            & " and Code='" + txtCode.Text + "' and Branch='" + gBranch + "' and Store='" + mStore + "' and MfgDate='" + mMfgDate + "'"
'
'                        'cnnDataBase.Execute "Update Stockbatch Set qty=" + CStr(Val(txtAccepted.Text)) + " Where Batch='" + Grid.TextMatrix(i, 0) + "' And Srl='" + mSrl + "'"
'
'                        Cnndatabase.Execute "Insert into BatchOpen (AuthIds,Authorise,Balance,Batch,Branch,Code,DocDate,ExpDate," _
'                            & "HWSerial,HWSerial2,Inward,ItemCategory,Locked,MfgDate,MRP,NoExpiry,Opening,Outward,Prefix,Rate," _
'                            & "SalesRate,Store,TouchValue,EnteredBy,NewRate)" _
'                            & "Select AuthIds='" + gUser + "',Authorise='A00',Balance=" + CStr(Val(txtAccepted.Text)) + ",Batch='" + Grid.TextMatrix(i, 0) + "',Branch='" + gBranch + "',Code='" + txtCode.Text + "',DocDate='" + mMfgDate + "' ,ExpDate='" + mMfgDate + "'," _
'                            & "HWSerial='" + gHWSerial + "',HWSerial2='" + gHWSerial + "',Inward=" + CStr(Val(Grid.TextMatrix(i, 7))) + ",ItemCategory='',Locked=0, MfgDate='" + mMfgDate + "', MRP=0, NoExpiry=0, Opening=0, Outward=0, Prefix='" + mPrefix + "', Rate=0," _
'                            & "SalesRate=0,Store='" + mStore + "',TouchValue=" + CStr(mTouchValue) + ",EnteredBy='" + gUser + "',NewRate=0"
'
'                    End If
                    
                    '' Add The Raw Materail Store In Rejected Qty Add And Minus By Ramesh 08-08-2012 ''
                    
'                    If Val(Grid.TextMatrix(i, 8)) <> 0 Or Val(txtRejected.Text) <> 0 Then
'
'                        Dim mRejectedqty As Double, mRejstore As String
'                        Dim msqlQry As String, mSqlqry1 As String
'                        mmaxSrl = GetSnoIncrease("", 6, "Stock", "Srl", "Type='MYR'")
'                        mRejstore = FindValue("Select Code From Stores Where Code='110032'")
'
'                        mRejectedqty = Val(Grid.TextMatrix(i, 7)) - Val(Grid.TextMatrix(i, 8))
'                        msqlQry = "Update Stockbatch Set Authorise = 'A00',qty=" + CStr(Val(txtAccepted.Text)) + " Where Batch='" + Grid.TextMatrix(i, 0) + "' And Srl='" + mSrl + "'"
'                        'OpenRsAdd , , msqlQry
'                        If mRejectedqty > 0 Then
'                        Cnndatabase.Execute msqlQry
'                        cnnAccess.Execute msqlQry
'                        mSqlqry1 = "Insert Into Stock (MainType,Store,subtype,TYpe,AuthIds,Authorise,Branch,Code,DocDate," _
'                            & " HWSerial,hwserial2,Prefix,QTY,Sno,Srl,TouchValue,EnteredBy,Narr)" _
'                            & " Select MainTYpe='IV',Store='" + mRejstore + "',Subtype='MP',Type='MYR',AuthIds='" + gUser + "',Authorise='A00'," _
'                            & " Branch='" + gBranch + "',Code='" + txtCode.Text + "',Docdate='" + mMfgDate + "'," _
'                            & " Hwserial='" + gHWSerial + "',hwserial2='" + gHWSerial + "',Prefix='" + mPrefix + "'," _
'                            & " Qty=" + txtRejected.Text + ",Sno='" + mSno + "',Srl='" + mmaxSrl + "',Touchvalue=" + CStr(mTouchValue) + "," _
'                            & " EnteredBy='" + gUser + "',Narr='" + txtNarr.Text + "' "
'                        'OpenRsAdd , , mSqlqry1
'
'                        Cnndatabase.Execute mSqlqry1
'                        cnnAccess.Execute mSqlqry1
'                        mSqlqry1 = "Insert Into Stockbatch (MainType,Store,subtype,TYpe,AuthIds,Authorise,Branch,Code,DocDate," _
'                            & " HWSerial,hwserial2,Prefix,QTY,Sno,Srl,TouchValue,EnteredBy,batch)" _
'                            & " Select MainTYpe='IV',Store='" + mRejstore + "',Subtype='MP',Type='MYR',AuthIds='" + gUser + "',Authorise='A00'," _
'                            & " Branch='" + gBranch + "',Code='" + txtCode.Text + "',Docdate='" + mMfgDate + "'," _
'                            & " Hwserial='" + gHWSerial + "',hwserial2='" + gHWSerial + "',Prefix='" + mPrefix + "'," _
'                            & " Qty=" + txtRejected.Text + ",Sno='" + mSno + "',Srl='" + mmaxSrl + "',Touchvalue=" + CStr(mTouchValue) + "," _
'                            & " EnteredBy='" + gUser + "',batch= '" + Grid.TextMatrix(i, 0) + "'"
'                        'OpenRsAdd , , mSqlqry1
'
'                        Cnndatabase.Execute mSqlqry1
                      
'                        msqlstring = "INSERT INTO Addon@D (AuthIds, Authorise,  Code, HWSerial, HWSerial2, Branch, Type, Prefix, Srl, DocDate, TouchValue, Sno, EnteredBy " _
'                        & " ) SELECT  AuthIds, Authorise,  Code, HWSerial, HWSerial2, Branch, Type, Prefix, Srl, DocDate, TouchValue, Sno, EnteredBy " _
'                        & " FROM " + " where branch='" + gBranch + "' and type='" + mType + "' and prefix='" + mPrefix + "' and srl='" + mSrl + "'"
'
'                        cnnDataBase.Execute msqlstring
                      
                      'End If
                 '   End If
                End If
            Next
            If mQCString <> "" Then mQCString = cmbParameter.Text + "#" + mQCString
        End If
    End If
        
    Cnndatabase.CommitTrans
    
    Me.Tag = "S"
    Me.Hide
    FrmQC.Show
    For i = 0 To FrmQC.Grid.Cols - 1
        FrmQC.Grid.Row = FrmQC.mR
        FrmQC.Grid.Col = i
        FrmQC.Grid.CellBackColor = vbGreen
    Next
    Unload FrmQCEdit
End Sub

Private Sub cmddiscard_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub Form_Activate()
    If txtSrl.Text <> "" Then
'        mYearCode = Left(txtSrl.Text, 11)
'        mType = Mid(txtSrl.Text, 12, 3)
'        mPrefix = Mid(txtSrl.Text, 15, 8)
'        mSrl = Mid(txtSrl.Text, 23, 6)
'        mSno = Right(txtSrl.Text, 5)
        
        Dim mRs As New ADODB.Recordset
        
        mRs.Open "Select * From Stock Where Branch = 'HO' And YearCode = '" + mYearCode + "' And Type='" + mType + "' and Prefix='" + mPrefix + "' and Srl='" + mSrl + "'", Cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
        
        If mRs.EOF <> True Then
            lblStore.Caption = mRs!Store
            Do While mRs.EOF <> True
                Dim i As Integer
                For i = 0 To mRs.Fields.Count - 1
                    If Left(UCase(mRs.Fields(i).Name), 1) = "X" Then
                           txtAlloc.Text = txtAlloc.Text + mRs.Fields(i).Name + "~" + mRs.Fields(i).value + "^"
                    End If
                Next
                mRs.MoveNext
            Loop
        End If
        mRs.Close
        
        mRs.Open "Select Distinct Code From QCReadings where Branch = 'HO' And YearCode = '" + mYearCode + "' And Type ='" + mType + "' And Prefix = '" + mPrefix + "' And Sno ='" + mSno + "' and Srl = '" + mSrl + "'", Cnndatabase, adOpenDynamic, adLockReadOnly
        If mRs.EOF <> True Then
            cmbParameter.Text = mRs.Fields(0)
        End If
        mRs.Close
        
        cmbParameter_Validate True
        
        lblStore.Caption = FindData("Stores", "Name", "Code='" + lblStore.Caption + "'")
        
'        If Val(FindValue("Select count(*) from Stock where Branch = 'HO' And YearCode = '" + mYearCode + "' And  Type='" + mType + "' and Prefix='" + mPrefix + "' and Srl='" + mSrl + "'")) <> 0 Then
'            txtAccepted.Locked = True
'            txtRejected.Locked = True
'            lblBatch.Visible = True
'        Else
'            txtAccepted.Locked = False
'            txtRejected.Locked = False
'            lblBatch.Visible = False
'        End If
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

Private Sub txtRejected_Change()
    If Val(txtRejected.Text) > Val(txtQty.Text) Then txtRejected.Text = txtQty.Text
    CalcQty
End Sub

Private Sub txtRejected_KeyPress(KeyAscii As Integer)
    NumericText KeyAscii, txtRejected
End Sub

Private Sub txtValue_Change()
    mRow = Grid.RowSel
    mCol = Grid.ColSel
    Grid.TextMatrix(mRow, mCol) = txtValue.Text
    If mCol >= 7 Then
        If Val(Grid.TextMatrix(mRow, 6)) = 0 Then
            Grid.TextMatrix(mRow, 7) = ""
            Grid.TextMatrix(mRow, 8) = ""
            txtValue.Text = ""
            Exit Sub
        Else
            CalcQty
        End If
    End If
End Sub


Private Sub txtValue_KeyPress(KeyAscii As Integer)
    'If mCol >= 7 Then NumericText KeyAscii, txtValue
    If KeyAscii = 13 Then
        Grid.TextMatrix(mRow, mCol) = txtValue.Text
        txtValue.Visible = False
    End If
End Sub

Private Sub CalcQty()
         txtAccepted.Text = Val(txtQty.Text) - Val(txtRejected.Text)
End Sub


Private Sub txtValue_LostFocus()
    txtValue.Visible = False
End Sub
