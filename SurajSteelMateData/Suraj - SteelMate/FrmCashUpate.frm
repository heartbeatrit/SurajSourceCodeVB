VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmCashUpate 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cash Update"
   ClientHeight    =   2955
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   7740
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
   ScaleHeight     =   2955
   ScaleWidth      =   7740
   Begin VB.ComboBox CmbParty 
      Appearance      =   0  'Flat
      Height          =   330
      Left            =   1920
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1200
      Width           =   5415
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   2580
      Width           =   7740
      _ExtentX        =   13653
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
      Left            =   1920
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
      Left            =   6120
      TabIndex        =   1
      Top             =   1800
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   900
      ForeColor       =   0
      Caption         =   "&Update "
      Picture         =   "FrmCashUpate.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1378732
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Bank Account"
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
      TabIndex        =   4
      Top             =   1200
      Width           =   1575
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
Attribute VB_Name = "FrmCashUpate"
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
    Dim mCode As String, mAltcode As String, mDocdate As String, mVatAccount As String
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
    If Cmbparty.Text = "" Then
        MsgBox "Please select party", vbOKOnly + vbInformation
        Exit Sub
    End If
    Set WorkBook = Excel.Workbooks.Open(txtExcelFile.Text)
    Set wSheet = WorkBook.ActiveSheet
    mSrNo = 0
    i = 0
    Dim MVno As String
    Dim n As Integer, msubtype As String
    With wSheet
        For i = 2 To 7000
            StatusBar1.Panels(1).Text = "Updating row number " & i & ""
            mSrNo = mSrNo + 1
            If .Cells(i, 3) <> "" And .Cells(i, 3) <> "Opening Balances Control" And .Cells(i, 3) <> "Balance b/f" And .Cells(i, 2) <> "<<->>" And .Cells(i, 3) <> "Balance c/f" Then
                Dim mstore As String, mName As String
                Dim mInv As String
                'If UCase(.Cells(i, 3)) = "TOTAL" Then
                'Else
                mInv = Left(.Cells(i, 2), 2)
                If mInv = "" Then mInv = Left(MVno, 2)
                If mInv = "CR" Then
                    msubtype = "CR"
                    mType = "CRC"
                Else
                    msubtype = "HP"
                    mType = "CPM"
                End If
                
                mName = Replace(.Cells(i, 3), "'", " ")
                
                CrCode = FindValue("Select isnull(Code,'') From Master Where branch ='" + FrmPassWord.gBranch + "' And Name = '" + Cmbparty.Text + "'")
                
                DrCode = FindValue("Select isnull(Code,'') From Master Where branch ='" + FrmPassWord.gBranch + "' And Name = '" + mName + "'")
                If msubtype = "HP" Or msubtype = "CR" Then
                    If CrCode <> "" Then
                        If UCase(.Cells(i, 3)) <> "TOTAL" And .Cells(i, 3) <> "Balance b/f" And .Cells(i, 2) <> "<<->>" And DrCode <> "" Then
                           mDocdate = Format(.Cells(i, 1), "DD-MMM-YYYY")
                           mPrefix = GetPrefix(mDocdate)
                           mBillNumber = .Cells(i, 2)
                           mBillDate = .Cells(i, 1)
                           Dim mAmt As Double
                           If msubtype = "CR" Then
                                mAmt = FormatNumber(.Cells(i, 4), 4)
                           ElseIf msubtype = "HP" Then
                                mAmt = FormatNumber(Val(.Cells(i, 5)), 4)
                           End If
                           Dim mQty As Double
                           Dim mNarr As String
                           mNarr = .Cells(i, 8)
                           mNarr = mNarr + "    " + CStr(.Cells(i, 7))
                           Dim mChqNo As String
                           mChqNo = .Cells(i, 6)
                           Dim mTotAmt As Double
                           If MVno = "" Or MVno <> .Cells(i, 2) Then
                                mSrl = FindValue("Select Isnull(Max(Srl),'') From Ledger Where Subtype ='" + msubtype + "' And Type ='" + mType + "' And Prefix = '" + mPrefix + "' And Branch ='" + FrmPassWord.gBranch + "'")
                                If mSrl = "" Then mSrl = FindValue("Select Isnull(Max(Srl),'') From " + mLedger + "  Where Subtype ='" + msubtype + "' And Type ='" + mType + "' And Prefix = '" + mPrefix + "' And Branch ='" + FrmPassWord.gBranch + "'")
                                mSrl = GetSnoIncrease(mSrl, 6)
                                mSno = "00000"
                                mSno = GetSnoIncrease(mSno, 5)
                           Else
                                mSrl = mSrl
                                mSno = mSno
                                mSno = GetSnoIncrease(mSno, 5)
                           End If
                           If MVno = "" Or MVno <> .Cells(i, 2) Then
                                Dim rsData As New ADODB.Recordset
                                Dim rsLedger As New ADODB.Recordset
                                 OpenRsAdd rsLedger, mLedger, ""
                                 With rsLedger
                                      .AddNew
                                      NullValueCheck rsLedger
                                       !Branch = FrmPassWord.gBranch
                                       !SubType = msubtype
                                       !Type = mType
                                       !Prefix = mPrefix
                                       !Srl = mSrl
                                       !DocDate = mDocdate
                                       If msubtype = "CR" Then
                                          !MainType = "RC"
                                          !Altcode = CrCode
                                          !Credit = mAmt
                                          !Debit = 0
                                          !Code = DrCode
                                          !Sno = mSno
                                          !Cheque = mChqNo
                                       ElseIf msubtype = "HP" Then
                                          !MainType = "PM"
                                          !Altcode = CrCode
                                          !Code = DrCode
                                          !Debit = mAmt
                                          !Credit = 0
                                          !Cheque = mChqNo
                                          !Sno = mSno
                                       End If
                                       !BillNumber = mBillNumber
                                       !Authorise = "A00"
                                       !HWSerial = "SS006"
                                       !HWSerial2 = "SS006"
                                       !Narr = mNarr
                                       .Update
                                       .Close
                                End With
                                If msubtype = "HP" Then
                                    mTotAmt = mAmt
                                Else
                                    mTotAmt = mAmt
                                End If
                               If MVno <> .Cells(i, 2) And .Cells(i, 2) <> .Cells(i + 1, 2) Then
                                   mSno = GetSnoIncrease(mSno, 5)
                                   OpenRsAdd rsLedger, mLedger, ""
                                    With rsLedger
                                         .AddNew
                                         NullValueCheck rsLedger
                                          !Branch = FrmPassWord.gBranch
                                          !SubType = msubtype
                                          !Type = mType
                                          !Prefix = mPrefix
                                          !Srl = mSrl
                                          !DocDate = mDocdate
                                          If msubtype = "CR" Then
                                             !MainType = "RC"
                                             !Altcode = DrCode
                                             !Credit = 0
                                             !Debit = mTotAmt
                                             !Code = CrCode
                                          ElseIf msubtype = "HP" Then
                                             !MainType = "PM"
                                             !Altcode = DrCode
                                             !Code = CrCode
                                             !Debit = 0
                                             !Credit = mTotAmt
                                          End If
                                          !Sno = mSno
                                          !BillNumber = mInv
                                          !Authorise = "A00"
                                          !HWSerial = "SS006"
                                          !HWSerial2 = "SS006"
                                          .Update
                                          .Close
                                   End With
                              End If
                              MVno = .Cells(i, 2)
                           Else
                                OpenRsAdd rsLedger, mLedger, ""
                                With rsLedger
                                      .AddNew
                                      NullValueCheck rsLedger
                                       !Branch = FrmPassWord.gBranch
                                       '!maintype = Main
                                       !SubType = msubtype
                                       !Type = mType
                                       !Prefix = mPrefix
                                       !Srl = mSrl
                                       !DocDate = mDocdate
                                       If msubtype = "CR" Then
                                          !MainType = "RC"
                                          !Altcode = CrCode
                                          !Credit = mAmt
                                          !Debit = 0
                                          !Code = DrCode
                                          !Sno = mSno
                                          !Cheque = mChqNo
                                       ElseIf msubtype = "HP" Then
                                          !MainType = "PM"
                                          !Altcode = CrCode
                                          !Code = DrCode
                                          !Debit = mAmt
                                          !Credit = 0
                                          !Cheque = mChqNo
                                          !Sno = mSno
                                       End If
                                       !BillNumber = mInv
                                       !Authorise = "A00"
                                       !HWSerial = "SS006"
                                       !HWSerial2 = "SS006"
                                       .Update
                                       .Close
                                End With
                                If msubtype = "CR" Then
                                    mTotAmt = mTotAmt + FormatNumber(.Cells(i, 4), 4)
                                Else
                                    mTotAmt = mTotAmt + FormatNumber(.Cells(i, 5), 4)
                                End If
                                If MVno = .Cells(i, 2) And .Cells(i, 2) <> .Cells(i + 1, 2) Then
                                   mSno = GetSnoIncrease(mSno, 5)
                                   OpenRsAdd rsLedger, mLedger, ""
                                    With rsLedger
                                         .AddNew
                                         NullValueCheck rsLedger
                                          !Branch = FrmPassWord.gBranch
                                          !MainType = "SL"
                                          !SubType = msubtype
                                          !Type = mType
                                          !Prefix = mPrefix
                                          !Srl = mSrl
                                          !DocDate = mDocdate
                                          If msubtype = "CR" Then
                                            !MainType = "RC"
                                             !Altcode = DrCode
                                             !Credit = 0
                                             !Debit = mTotAmt
                                             !Code = CrCode
                                          ElseIf msubtype = "HP" Then
                                             !MainType = "PM"
                                             !Altcode = DrCode
                                             !Code = CrCode
                                             !Debit = 0
                                             !Credit = mTotAmt
                                          End If
                                          !Sno = mSno
                                          !BillNumber = mBillNumber
                                          !Authorise = "A00"
                                          !HWSerial = "SS006"
                                          !HWSerial2 = "SS006"
                                          .Update
                                          .Close
                                   End With
                              End If
                              MVno = .Cells(i, 2)
                           End If
                        Else
                                
                            If FindValue("Select Isnull(Code,'') From " + mLedger + " where code ='" + CrCode + "' and srl = '" + mSrl + "' And subtype ='" + msubtype + "'") = "" Then
                                mSno = GetSnoIncrease(mSno, 5)
                                OpenRsAdd rsLedger, mLedger, ""
                                 With rsLedger
                                      .AddNew
                                      NullValueCheck rsLedger
                                       !Branch = FrmPassWord.gBranch
                                       '!maintype = "SL"
                                       !SubType = msubtype
                                       !Type = mType
                                       !Prefix = mPrefix
                                       !Srl = mSrl
                                       !DocDate = mDocdate
                                       If msubtype = "CR" Then
                                         !MainType = "RC"
                                          !Altcode = DrCode
                                          !Credit = 0
                                          !Debit = mTotAmt
                                          !Code = CrCode
                                       ElseIf msubtype = "HP" Then
                                          !MainType = "PM"
                                          !Altcode = DrCode
                                          !Code = CrCode
                                          !Debit = 0
                                          !Credit = mTotAmt
                                       End If
                                       !Sno = mSno
                                       !BillNumber = mBillNumber
                                       !Authorise = "A00"
                                       !HWSerial = "SS006"
                                       !HWSerial2 = "SS006"
                                       .Update
                                       .Close
                                End With
                            End If
                    End If
                End If
                End If
            End If
        Next
    End With
    
    Dim rsStock As New ADODB.Recordset
    OpenRsView rsStock, mLedger, "", "", "", "", ""
    If rsStock.EOF <> True Then
             rsStock.MoveFirst
             Do While rsStock.EOF <> True
                Dim rsOutStanding As New ADODB.Recordset
                OpenRsAdd rsOutStanding, mOutstanding, ""
                With rsOutStanding
                    .AddNew
                    NullValueCheck rsOutStanding
                    !MainType = rsStock!MainType
                    !SubType = rsStock!SubType
                    !Type = rsStock!Type
                    !Srl = rsStock!Srl
                    !Prefix = rsStock!Prefix
                    !Sno = "00001"
                    !aType = !Type
                    !aSerial = rsStock!Srl
                    !aPrefix = rsStock!Prefix
                    !aSno = "00001"
                    If !SubType = "CR" Then !Flag = "C"
                    If !SubType = "HP" Then !Flag = "D"
                    !DocDate = rsStock!DocDate
                    !Amount = IIf(rsStock!Debit = 0, rsStock!Credit, rsStock!Debit)
                    !Pending = !Amount
                    !Branch = FrmPassWord.gBranch
                    !Code = rsStock!Code
                    !AuthIds = "SUPER"
                    !Broker = "100000"
                    !Currname = "INR"
                    !CurrRate = 1
                    !ChlnDate = !DocDate
                    !Authorise = "A00"
                    !HWSerial = "SS006"
                    !HWSerial2 = "SS006"
                    .Update
                    rsStock.MoveNext
                End With
                rsOutStanding.Close
            Loop
    End If
    rsStock.Close
    
    
    
    
    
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
    
    'mTempStock = TempFileCreate("stock", "")
    'mTempPurchase = TempFileCreate("Sales", "")
    mLedger = TempFileCreate("Ledger", "")
    mOutstanding = TempFileCreate("OutStanding", "")
    
    Dim mRs As New ADODB.Recordset
    mRs.Open "Select Name From Master Where basegr = 'C' And flag = 'L' Order By 1", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        Cmbparty.Clear
        Do While mRs.EOF <> True
            Cmbparty.AddItem mRs.Fields(0)
            mRs.MoveNext
        Loop
    End If
    mRs.Close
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
        !MainType = xMainType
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
        !MainType = xMainType
        !SubType = xSubType
        !Type = xType
        !Prefix = xPrefix
        !Srl = Mid(xSrl, 1, 15)
        !Sno = xSno
        !DocDate = xDocDate
        !Code = xCode
        !Altcode = xAltCode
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
        !MainType = "PR"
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
        !MainType = xMainType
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
        !AuthIds = "SUPER"
        !Broker = "100000"
        !Currname = "INR"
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

