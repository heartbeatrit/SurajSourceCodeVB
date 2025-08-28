VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmSalesUpate 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Sales Update"
   ClientHeight    =   2205
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   7350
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
   ScaleHeight     =   2205
   ScaleWidth      =   7350
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   1830
      Width           =   7350
      _ExtentX        =   12965
      _ExtentY        =   661
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   4410
            MinWidth        =   4410
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtExcelFile 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1680
      TabIndex        =   0
      ToolTipText     =   "Click here to fetch excel file"
      Top             =   480
      Width           =   5295
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   0
      Top             =   1680
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Select excel file"
      FileName        =   ".xls"
      Filter          =   ".xls"
   End
   Begin XButtons.XButton cmdUpdate 
      Height          =   510
      Left            =   5760
      TabIndex        =   1
      Top             =   1200
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   900
      ForeColor       =   0
      Caption         =   "&Update "
      Picture         =   "FrmSalesUpate.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2688608
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Select File   :"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   480
      Width           =   1335
   End
End
Attribute VB_Name = "FrmSalesUpate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Option Explicit
    Public gType As String
    Public gDataBase As String, gDataBaseGen As String, gDataBaseGenStr As String, gSQLServer As String
    Public xLib As New TfatStdLib
    Public rsmain As New ADODB.Recordset, mPWD As String
    Public cnn As New ADODB.Connection, mSqlServer As String
    Public Cnndatabase As New ADODB.Connection
    Public mlx As Long, mly   As Long, gHWSERial As String, gUser As String
    Public gBranch As String, mItemcode As String, mitemCodeTfat As String
    Dim mType As String, mPrefix As String, mSrl As String, mNarr As String, mSrNo As Integer
    Dim mCode As String, mAltCode As String, mDocDate As String, mVatAccount As String
    Dim rsDocType As New ADODB.Recordset, mSalesAccount As String, mPurchaseAccount As String
    Dim WorkBook As New Excel.WorkBook, wSheet As New Excel.Worksheet, i As Integer, rsOutst As New ADODB.Recordset
    Dim mSales1Ac As String, mSales2Ac As String, mSales3Ac As String, mSales4Ac As String, mSales5Ac As String, mSales6Ac As String
    Dim mWSales1Ac As String, mWSales2Ac As String, mWSales3Ac As String, mWSales4Ac As String, mWSales5Ac As String, mWSales6Ac As String, mWSales7Ac As String
    Dim mPurch1Ac As String, mPurch2Ac As String, mBankAccount As String, mPurch3Ac As String, mPurch4Ac As String, mCashAccount As String, mTaxCode As String
    Dim mVATReceivable As String, mConstant As String, mPurch1AcSTR As String, mPurch2AcSTR As String, mPurch3AcSTR As String, mPurch4AcSTR As String
    Dim mColorcode As String, mSno As String, mFCntrlNo As String
    Public mColorName As String, MChassisNo As String, mCheckChassisNo As String, mBillDate As String
    
    Public mTempStock As String, mTempPurchase As String, mTempAddon As String, mAddon As String, mLedger As String, mOutstanding As String, mTempAuditTrail As String, mTempStockClass As String
    Public mEngineno As String, mKeyno As String, mLocalNo As String, mTruckNo As String, mFctrlNo As String, mRate As Double, mFinancer As String, mTransmode As String
    Public mItemCodevalidate As String, mColorcodevalidate As String, mChassisnoValidate As String, mBillNumber As String
    Public CrCode As String, DrCode As String

Private Sub CmdUpdate_Click()
    If txtExcelFile.Text = "" Then
        MsgBox "Please select file first", vbOKOnly + vbInformation
        Exit Sub
    End If
    Set WorkBook = Excel.Workbooks.Open(txtExcelFile.Text)
    Set wSheet = WorkBook.ActiveSheet
    mSrNo = 0
    i = 0
    Dim MVno As String
    Dim n As Integer
    With wSheet
        For i = 2 To 7000
            StatusBar1.Panels(1).Text = "Updating row number " & i & ""
            mItemcode = FindValue("Select Code From Addon@P Where F002 ='" + .Cells(i, 5) + "'")
            If mItemcode = "" Then
                n = i
                wSheet.Range("U" + CStr(n), "U" + CStr(n)).Font.Color = vbRed
            End If
            mSrNo = mSrNo + 1
            If .Cells(i, 1) <> "" And .Cells(i, 5).Font.Color <> vbRed Then
                Dim mstore As String, mName As String
                mName = Replace(.Cells(i, 4), "'", " ")
                CrCode = FindValue("Select isnull(Code,'') From Master Where branch ='" + FrmPassWord.gBranch + "' And Name = '" + .Cells(i, 3) + "'")
                DrCode = FindValue("Select isnull(Code,'') From Master Where branch ='" + FrmPassWord.gBranch + "' And Name = '" + mName + "'")
                
                If CrCode <> "" And DrCode <> "" Then
                       mType = "SAL"
                       mDocDate = Format(.Cells(i, 1), "DD-MMM-YYYY")
                       mPrefix = GetPrefix(mDocDate)
                       mBillNumber = .Cells(i, 2)
                       mBillDate = .Cells(i, 1)
                       'mItemcode = .Cells(i, 21)
                       mRate = FormatNumber(.Cells(i, 8), 4)
                       Dim mAmt As Double, mNetAmt As Double, mAmt2 As Double, mAmt3 As Double
                       'Dim mNetAmt As Double
                       mNetAmt = FormatNumber(.Cells(i, 9), 4)
                       Dim mQty As Double, mUnit As String
                       mUnit = .Cells(i, 6)
                       Dim mRemark As String
                       mRemark = .Cells(i, 25)
                       mQty = FormatNumber(.Cells(i, 7), 2)
                       
                       mAmt2 = FormatNumber(Val(.Cells(i, 26)), 2)
                       mAmt3 = FormatNumber(Val(.Cells(i, 27)), 2)
                       
                       mstore = "100000"
                       If MVno = "" Or MVno <> .Cells(i, 2) Then
                            mSrl = FindValue("Select Isnull(Max(Srl),'') From Stock Where Subtype ='RS' And Type ='" + mType + "' And Prefix = '" + mPrefix + "' And Branch ='" + FrmPassWord.gBranch + "'")
                            If mSrl = "" Then mSrl = FindValue("Select Isnull(Max(Srl),'') From " + mTempStock + " Where Subtype ='RS' And Type ='" + mType + "' And Prefix = '" + mPrefix + "' And Branch ='" + FrmPassWord.gBranch + "'")
                            mSrl = GetSnoIncrease(mSrl, 6)
                            mSno = "00000"
                            mSno = GetSnoIncrease(mSno, 5)
                       Else
                            mSrl = mSrl
                            mSno = mSno
                            mSno = GetSnoIncrease(mSno, 5)
                       End If
                        
                  If FindValue("Select Billnumber from stock where Billnumber = '" + CStr(.Cells(i, 2)) + "' And code = '" + .Cells(i, 21) + "' And Qty = " & mQty & "") = "" Then
                       If MVno = "" Or MVno <> .Cells(i, 2) Then
                            Dim rsData As New ADODB.Recordset
                                OpenRsAdd rsData, mTempStock
                                With rsData
                                    .AddNew
                                    NullValueCheck rsData
                                    !Type = mType
                                    !Branch = FrmPassWord.gBranch
                                    !Prefix = mPrefix
                                    !Srl = mSrl
                                    !DocDate = mDocDate
                                    !Sno = mSno
                                    !maintype = "SL"
                                    !SubType = "RS"
                                    !Code = mItemcode
                                    !Store = mstore
                                    !BillNumber = mBillNumber
                                    !BillDate = MMddYY(mBillDate)
                                    !Qty = FormatNumber(mQty, 4) * -1
                                    !Pending = mQty
                                    !Party = DrCode
                                    !Unit = mUnit
                                    !Rate = FormatNumber(mRate, 4)
                                    !Amt = FormatNumber(mNetAmt, 4) * -1
                                    !Notinstock = 0
                                    !ChlnDate = MMddYY(mBillDate)
                                    !Authorise = "A00"
                                    !Notinstock = 0
                                    !Hwserial = "SS006"
                                    !HwSerial2 = "SS006"
                                    !QtyEqsn = CrCode
                                    !Narr = mRemark
                                    !zQty = !Qty
                                    !WorkOrder = CStr(mAmt2)
                                    !WoNumber = CStr(mAmt3)
                                    .Update
                                    .Close
                                End With
                            MVno = .Cells(i, 2)
                       Else
                             OpenRsAdd rsData, mTempStock
                                With rsData
                                    .AddNew
                                    NullValueCheck rsData
                                    !Type = mType
                                    !Branch = FrmPassWord.gBranch
                                    !Prefix = mPrefix
                                    !Srl = mSrl
                                    !DocDate = mDocDate
                                    !Sno = mSno
                                    !maintype = "SL"
                                    !SubType = "RS"
                                    !Code = mItemcode
                                    !Store = mstore
                                    !BillNumber = mBillNumber
                                    !BillDate = MMddYY(mBillDate)
                                    !Qty = mQty * -1
                                    !Pending = mQty
                                    !Party = DrCode
                                    !Unit = "Pcs"
                                    !Rate = FormatNumber(mRate, 4)
                                    !Amt = FormatNumber(mNetAmt, 4) * -1
                                    !Notinstock = 0
                                    !ChlnDate = MMddYY(mBillDate)
                                    !Authorise = "A00"
                                    !Notinstock = 0
                                    !Narr = mRemark
                                    !Hwserial = "SS006"
                                    !HwSerial2 = "SS006"
                                    !QtyEqsn = CrCode
                                    !zQty = !Qty
                                    !WorkOrder = CStr(mAmt2)
                                    !WoNumber = CStr(mAmt3)
                                    .Update
                                    .Close
                                End With
                            MVno = .Cells(i, 2)
                       End If
                    End If
                End If
            End If
        Next
    End With
    Dim rsStock As New ADODB.Recordset, rsPurch As New ADODB.Recordset
    OpenRsView rsStock, mTempStock, , "Branch,Prefix,SubType,Type,Srl,Docdate,Sum(abs(Qty)) as Qty,Sum(Abs(Amt)) as Value,SUm(CAST(Workorder as Money)) as Amt2,SUm(CAST(WoNumber as Money)) as Amt3, Chlnnumber,BillDate,OrdNumber,QtyEqsn,Party", , , "Branch,Prefix,SubType,Type,Srl,Docdate,Chlnnumber,BillDate,OrdNUmber,QtyEqsn,Party"
    If rsStock.EOF <> True Then
       rsStock.MoveFirst
            Do While rsStock.EOF <> True
                OpenRsAdd rsPurch, mTempPurchase, ""
                With rsPurch
                     .AddNew
                     NullValueCheck rsPurch
                     !Branch = FrmPassWord.gBranch
                     !maintype = "SL"
                     !SubType = rsStock!SubType
                     !Type = rsStock!Type
                     !Prefix = rsStock!Prefix
                     !Srl = rsStock!Srl
                     !DocDate = rsStock!DocDate
                     !Code = rsStock!Party
                     !BillNumber = rsStock!Chlnnumber
                     '!BillDate = rsStock!BillDate
                     !Amt = rsStock!Value + rsStock!Amt2 + rsStock!Amt3
                     !Amt1 = rsStock!Value
                     !Amt2 = rsStock!Amt2
                     !Amt3 = rsStock!Amt3
                     !TaxAmt = 0
                     !TaxCode = "NT"
                     !Qty = rsStock!Qty
                     !Authorise = "A00"
                     !Hwserial = "SS006"
                     !HwSerial2 = "SS006"
                     !Ordnumber = rsStock!QtyEqsn
                     .Update
                     .Close
                End With
                rsStock.MoveNext
            Loop
    End If
    rsStock.Close
    
    Dim rsLedger As New ADODB.Recordset
    OpenRsView rsStock, mTempPurchase, "", "", "", "", ""
    If rsStock.EOF <> True Then
       rsStock.MoveFirst
            Do While rsStock.EOF <> True
               OpenRsAdd rsLedger, mLedger, ""
               With rsLedger
                 For i = 0 To 1
                    .AddNew
                    NullValueCheck rsLedger
                     !Branch = FrmPassWord.gBranch
                     !maintype = "SL"
                     !SubType = rsStock!SubType
                     !Type = rsStock!Type
                     !Prefix = rsStock!Prefix
                     !Srl = rsStock!Srl
                     !DocDate = rsStock!DocDate
                     If i = 0 Then
                        !AltCode = rsStock!Code
                        !Credit = rsStock!Amt
                        !Debit = 0
                        !Code = rsStock!Ordnumber
                        !Sno = "00001"
                     ElseIf i = 1 Then
                        !AltCode = rsStock!Ordnumber
                        !Code = rsStock!Code
                        !Sno = "00002"
                        !Debit = rsStock!Amt
                        !Credit = 0
                     End If
                     !BillNumber = rsStock!BillNumber
                     '!BillDate = rsStock!BillDate
                     !Authorise = "A00"
                     !Hwserial = "SS006"
                     !HwSerial2 = "SS006"
                     .Update
                Next
                rsStock.MoveNext
               End With
               rsLedger.Close
            Loop
            
    End If
    rsStock.Close
    
    OpenRsView rsStock, mTempPurchase, "", "", "", "", ""
    If rsStock.EOF <> True Then
             rsStock.MoveFirst
             Do While rsStock.EOF <> True
                Dim rsOutStanding As New ADODB.Recordset
                OpenRsAdd rsOutStanding, mOutstanding, ""
                With rsOutStanding
                    .AddNew
                    NullValueCheck rsOutStanding
                    !maintype = "SL"
                    !SubType = "RS"
                    !Type = mType
                    !Srl = rsStock!Srl
                    !Prefix = rsStock!Prefix
                    !Sno = "00001"
                    !aType = mType
                    !aSerial = rsStock!Srl
                    !aPrefix = rsStock!Prefix
                    !aSno = "00001"
                    !Flag = "D"
                    !DocDate = rsStock!DocDate
                    !Amount = rsStock!Amt
                    !Pending = rsStock!Amt
                    !Branch = FrmPassWord.gBranch
                    !Code = DrCode
                    !Authids = "SUPER"
                    !Broker = "100000"
                    !CurrName = "INR"
                    !CurrRate = 1
                    !ChlnDate = !DocDate
                    !Authorise = "A00"
                    !Hwserial = "SS006"
                    !HwSerial2 = "SS006"
                    
                    .Update
                    rsStock.MoveNext
                End With
                rsOutStanding.Close
            Loop
    End If
    rsStock.Close
    
    
    
    
    
    Xmain.gsDbDbf.Execute "Insert into Stock Select * from " + mTempStock + " "
    Xmain.gsDbDbf.Execute "Insert into Sales Select * from  " + mTempPurchase + " "
    Xmain.gsDbDbf.Execute "Insert into Ledger Select * from " + mLedger + " "
    Xmain.gsDbDbf.Execute "Insert into OutStanding Select * from " + mOutstanding + " "
    StatusBar1.Panels(1).Text = "Updating Successfully"
    
    tempfiledelete mTempStock
    tempfiledelete mTempPurchase
    tempfiledelete mLedger
    tempfiledelete mOutstanding
    MsgBox "Updated Successfully"
End Sub

Private Sub Form_Load()
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Stock' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Stock DROP COLUMN RecordKey"
    End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Ledger' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Ledger DROP COLUMN RecordKey"
    End If
        
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Sales' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Sales DROP COLUMN RecordKey"
    End If
    
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Outstanding' And Column_Name='RecordKey'") <> "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE Outstanding DROP COLUMN RecordKey"
    End If
    
    mTempStock = TempFileCreate("stock", "")
    mTempPurchase = TempFileCreate("Sales", "")
    mLedger = TempFileCreate("Ledger", "")
    mOutstanding = TempFileCreate("OutStanding", "")
End Sub

Private Sub txtExcelFile_click()
    With CommonDialog1
        .Filter = ".xls"
        .DialogTitle = "Select excel file"
        .InitDir = App.Path
        .ShowOpen
         txtExcelFile.Text = .FileName
    End With
End Sub

Public Function MMddYY(mDate As String)
    MMddYY = Format(mDate, "dd-mmm-yyyy")
End Function
Public Function GetPrefix(mDate As String) As String
    '10041103
    GetPrefix = ""
    mDate = MMddYY(mDate)
    GetPrefix = IIf(Month(mDate) <= 3, Right(CStr(Year(mDate) - 1), 2), Right(CStr(Year(mDate)), 2)) + "04"
    GetPrefix = GetPrefix + IIf(Month(mDate) <= 3, Right(CStr(Year(mDate)), 2), Right(CStr(Year(mDate) + 1), 2)) + "03"
End Function
Private Sub AddDocTypes(mDocType As String, mName As String, xMainType As String, xSubType As String)
    If FindData("DocTypes", "Code", "Code='" + mDocType + "' And Branch='" + gBranch + "'") = mDocType Then Exit Sub
    
    Dim rsData As New ADODB.Recordset
    With rsData
        OpenRsAdd rsData, "DocTypes"
        .AddNew
        NullValueCheck rsData
        !Branch = gBranch
        !maintype = xMainType
        !SubType = xSubType
        !Code = mDocType
        !Name = mName
        !TouchValue = TouchValueGet
        .Update
        .Close
    End With
End Sub
Private Sub LedgerPosting(xMainType As String, xSubType As String, xType As String, xPrefix As String, xSrl As String, xSno As String, xDocDate As String, xCode As String, xAltCode As String, xDebit As Currency, xCredit As Currency, xNarr As String, xCheque As String, xBillNo As String, Optional mBillNumber As String = "")
    Dim rsData As New ADODB.Recordset
    OpenRsAdd rsData, mLedger
    With rsData
        .AddNew
        NullValueCheck rsData
        !Branch = gBranch
        !maintype = xMainType
        !SubType = xSubType
        !Type = xType
        !Prefix = xPrefix
        !Srl = Mid(xSrl, 1, 15)
        !Sno = xSno
        !DocDate = xDocDate
        !Code = xCode
        !AltCode = xAltCode
        !Debit = xDebit
        !Credit = xCredit
        !Narr = xNarr
        !Cheque = xCheque
        '!BillNumber = Left(mBillNumber, 1, 12)
        .Update
        .Close
    End With
End Sub
Private Sub AddPurchase(xSubType As String, xType As String, xPrefix As String, xSrl As String, xDocDate As String, xCode As String, xAmt1 As Currency, xAmt2 As Currency, xAmt3 As Currency, xAmt4 As Currency, xVatAmt As Currency, xAmt As Currency, xBillNumber As String)
    Dim rsData As New ADODB.Recordset
    OpenRsAdd rsData, mTempPurchase
    With rsData
        .AddNew
        NullValueCheck rsData
        !Branch = gBranch
        !maintype = "PR"
        !SubType = xSubType
        !Type = xType
        !Prefix = xPrefix
        !Srl = xSrl
        !DocDate = xDocDate
        !Code = xCode
        !BillNumber = xBillNumber
        !Amt = xAmt
        !Amt1 = xAmt1
        !Amt2 = xAmt2
        !Amt3 = xAmt3
        !Amt4 = xAmt4
        !TaxAmt = xVatAmt
        !TaxCode = mTaxCode
        .Update
        .Close
    End With
End Sub
Private Sub AddOutstanding(xMainType As String, xSubType As String, xType As String, xPrefix As String, xSrl As String, xDocDate As String, xCode As String, xAmt As Currency, xFlag As String, Optional xSalesman As String = "", Optional mSalesBill As String = "")
    Dim rsData As New ADODB.Recordset
    With rsData
        OpenRsAdd rsData, mOutstanding
        .AddNew
        NullValueCheck rsData
        !maintype = xMainType
        !SubType = xSubType
        !Type = xType
        !Srl = Mid(xSrl, 1, 15)
        !Prefix = xPrefix
        !Sno = "00001"
        !aType = xType
        !aSerial = Mid(xSrl, 1, 15)
        !aPrefix = xPrefix
        !aSno = "00001"
        !Flag = xFlag
        !DocDate = xDocDate
        !Amount = xAmt
        !Pending = xAmt
        !Branch = gBranch
        !Salesman = xSalesman
        !Code = xCode
        !Authids = "SUPER"
        !Broker = "100000"
        !CurrName = "INR"
        !CurrRate = 1
        !ChlnDate = !DocDate
        .Update
        rsData.Close
    End With
End Sub
Public Function FindData(mTable As String, mField As String, Optional mCond As String = "", Optional mDataType As String = "T", Optional mSqlStr As String = "", Optional mTSGeneral As Boolean = False)
    If mDataType = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mTable = "TSGeneral.Dbo." + mTable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(mSqlStr <> "", mSqlStr, "Select " + mField + " from " + mTable + IIf(mCond <> "", " Where " + mCond, "")), Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
End Function

Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function

Public Function OpenRsView(ByVal xDb As ADODB.Recordset, Optional ByVal mDataBase As String = "", Optional ByVal mCond As String = "", Optional ByVal mField As String = "", Optional ByVal mSqlStr As String = "", Optional ByVal mOrder As String = "", Optional ByVal mGroup As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(Trim(mSqlStr) <> "", mSqlStr, "Select " + IIf(Trim(mField) <> "", mField, "*") + " From " + mDataBase + IIf(mCond <> "", " Where " + mCond, " ") + IIf(mGroup <> "", " Group By " + mGroup, " ") + IIf(mOrder <> "", " Order By " + mOrder, " ")), Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 202 Then  'varchar
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 6 Then 'money
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 5 Then 'float
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 3 Then 'int
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 135 Then 'datetime
                xdatabase.Fields(i) = "01/01/1900"
            ElseIf xdatabase.Fields(i).Type = 131 Then 'numeric
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 201 Then 'text
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 11 Then 'bit
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 2 Then 'smallint
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 17 Then 'TinyInt
                xdatabase.Fields(i) = 0
            End If
        End If
        
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


Public Function TouchValueGet() As Currency
    Dim mStr As String
    TouchValueGet = Val(Format(FindValue("Select getdate()"), "YYYYMMDDHHMM"))
End Function

Public Function GetSnoIncrease(mSno As String, mlength As Integer, Optional mTable As String = "", Optional mField As String = "", Optional mCond As String = "")
    If mTable = "" Then
        mSno = CStr(Val(mSno) + 1)
    Else
        mSno = CStr(Val(FindData(mTable, "IsNull(Max(" + mField + "),0)", mCond)) + 1)
    End If
    If Len(mSno) < mlength Then
        mSno = Replace(Space(mlength - Len(mSno)), " ", "0") + mSno
    End If
    GetSnoIncrease = mSno
End Function

Public Function TempFileCreate(ByVal xbasetable As String, xSqlstr As String)
    TempFileCreate = ""
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
       TempFileCreate = Mid(Rs.Fields("name"), 8, Len(Rs.Fields("name")) - 1)
    End If
    Rs.Close
    If TempFileCreate <> "" Then
        TempFileCreate = "TempOth" + Trim(Str(Val(TempFileCreate) + 1))
    Else
        TempFileCreate = "TempOth10001"
    End If
    Rs.CursorLocation = adUseClient
    If TempFileCreate <> "" Then
        If xSqlstr = "" Then
            Rs.Open "select * into " + TempFileCreate + " from " + xbasetable + " where 1=2", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        Else
            Rs.Open "select * into " + TempFileCreate + " from " + xbasetable + " where " + xSqlstr, Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
        End If
    End If
End Function
Public Function tempfiledelete(ByVal xTable As String)
    Dim Rs As New ADODB.Recordset
    Rs.CursorLocation = adUseClient
    Rs.Open "select name from sysobjects where name='" + xTable + "'", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If Rs.EOF = False Then
        Rs.Close
        Rs.CursorLocation = adUseClient
        Rs.Open "drop table " + xTable, Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
    Else
        Rs.Close
    End If
End Function

