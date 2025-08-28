VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmReport 
   BackColor       =   &H00158C7D&
   Caption         =   "Rate Comparison"
   ClientHeight    =   7920
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14910
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7920
   ScaleWidth      =   14910
   StartUpPosition =   2  'CenterScreen
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Gridquote 
      Height          =   6135
      Left            =   120
      TabIndex        =   8
      Top             =   840
      Width           =   14415
      _ExtentX        =   25426
      _ExtentY        =   10821
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   350
      BackColorFixed  =   8454143
      BackColorBkg    =   12648447
      AllowUserResizing=   3
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton BtnSelParty 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Select Quotes"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   7200
      Width           =   1215
   End
   Begin MSComCtl2.DTPicker FromDate 
      Height          =   375
      Left            =   11400
      TabIndex        =   1
      Top             =   120
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   223543297
      CurrentDate     =   41176
   End
   Begin MSComCtl2.DTPicker ToDate 
      Height          =   375
      Left            =   13320
      TabIndex        =   2
      Top             =   120
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   223543297
      CurrentDate     =   41176
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   615
      Left            =   13440
      TabIndex        =   6
      Top             =   7200
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   1085
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "Quotation Comparison.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   3214500
   End
   Begin VB.Label lblDemo 
      BackStyle       =   0  'Transparent
      Caption         =   "Demo Version Expires on 31/01/2017"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1560
      TabIndex        =   7
      Top             =   7200
      Visible         =   0   'False
      Width           =   8535
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "To"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000004&
      Height          =   375
      Left            =   12960
      TabIndex        =   5
      Top             =   120
      Width           =   375
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "From Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000004&
      Height          =   375
      Left            =   10320
      TabIndex        =   4
      Top             =   120
      Width           =   1095
   End
   Begin VB.Line Line2 
      X1              =   1200
      X2              =   1200
      Y1              =   8640
      Y2              =   9240
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   -120
      X2              =   19080
      Y1              =   8480
      Y2              =   8480
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00158C7D&
      Caption         =   "Transport Comparison"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   5280
      TabIndex        =   0
      Top             =   120
      Width           =   4455
   End
   Begin VB.Shape Shape1 
      FillColor       =   &H00158C7D&
      FillStyle       =   0  'Solid
      Height          =   735
      Left            =   0
      Top             =   0
      Width           =   19095
   End
End
Attribute VB_Name = "FrmReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public cnnDataBase As New ADODB.Connection
    Public cnnGeneral As New ADODB.Connection
    Public gUser As String, gSal As String
    Public gBranch As String, gYearcode As String, gBranchName As String
    Public gHWSerial As String
    Public gDataBase As String, gDataBaseGen As String, gDataBaseGenStr As String
    Public gActiveDate As String
    Public gCurrName As String
    Public gTokenNumber As Integer
    Public gSQLServer As String
    Public rsData As New ADODB.Recordset
    Public msqlstr As String
    Public BtnFlag As String
    Public mFromdate As String, mToDate As String
    Public Cnn As New ADODB.Connection, mSqlServer As String
    Public rsmain As New ADODB.Recordset, mPWD As String
    Public mSrlCheck As String
    Dim mSrl As String, mDocDate As String, mPlant As String
    Dim mDocdatePrint As String
    Dim AppFlag As String
Private Sub Enable()
    'BtnRefresh.Enabled = True
    'BtnSelParty.Enabled = True
    'BtnSelProduct.Enabled = True
    'BtnUpdate.Enabled = True
    'BtnUnAuthorise.Enabled = True
End Sub
Private Sub disable()
    'BtnRefresh.Enabled = False
    'BtnSelParty.Enabled = False
    'BtnSelProduct.Enabled = False
    'BtnUpdate.Enabled = False
    'BtnUnAuthorise.Enabled = False
End Sub

Private Sub BtnDiscard_Click()
    PanClose
End Sub
Private Sub PanClose()
'    PanSelectQuote.Visible = False
'   BtnRefresh.Enabled = True
'    BtnSelParty.Enabled = True
'    BtnSelProduct.Enabled = True
'    BtnUpdate.Enabled = True
End Sub

Private Sub BtnItemAccept_Click()
'    PnlListItem.Visible = False
'    Enable
End Sub
Public Sub ClickPartyBtn()
    
End Sub
Private Sub BtnSelParty_Click()
    Dim SqlStr As String
    mFromdate = Format(FromDate.Value, "DD-mmm-YYYY")
    mToDate = Format(ToDate.Value, "DD-mmm-YYYY")
    Gridquote.Clear
    Gridquote.Rows = 2
    With frmpickdata
        .mMultiSelect = True
        '.mRepStr = "Select Distinct M.Name as 'Party Name',Q.Srl,Q.YearCode+Q.Type+Q.Prefix+Q.Srl as mSerial,Convert(varchar(10),Q.Docdate,103) as QtnDate, M.code as Code from Quote Q Inner join Quotestk on Q.Branch = Quotestk.Branch And Q.YearCode = QuoteStk.YEarcode And  Q.type = Quotestk.type And Q.Prefix = Quotestk.Prefix And Q.Srl = Quotestk.Srl Inner join Master m on m.Code = Q.Code  Where Q.Branch = 'HO' And Q.MainType='PR' And Q.code=m.code and Left(Q.Authorise,1) = 'A' AND PENDING <> 0 And Q.Docdate Between '" + mFromdate + "' And '" + mToDate + "'"
        .mRepStr = "Select Distinct Indentstk.Srl as IndentNo,Indentstk.Code,convert(varchar(10),Indentstk.Docdate,103) as IndentDate,Indentstk.Yearcode+Indentstk.type+Indentstk.prefix+Indentstk.sno+Indentstk.Srl as Ind,AddonQP.F003 as ComparisionNo " _
         & " from Quote Q  Inner join  QuoteStk on Q.Branch = QuoteStk.Branch And Q.YearCode = QuoteStk.Yearcode And  Q.type = QuoteStk.type And Q.Prefix = QuoteStk.Prefix And Q.Srl = QuoteStk.Srl " _
         & " Inner Join Indentstk On Indentstk.branch = Q.Branch And Quotestk.Indnumber = Indentstk.YEarcode+Indentstk.type+IndentStk.prefix+Indentstk.Sno+Indentstk.Srl " _
         & " Inner join Master m on m.Code = Q.Code  " _
         & " Left Outer Join AddonQP On Q.Branch = AddonQP.Branch And Q.YearCode = AddonQP.YearCode And " _
         & " Q.Type = AddonQP.Type And Q.Prefix = AddonQP.Prefix And Q.Srl = AddonQP.Srl " _
         & " Where Q.Branch = '" + gBranch + "' And Q.MainType='PR' And Q.code=m.code and Left(Q.Authorise,1) = 'A' AND Quotestk.PENDING <> 0 And Q.Docdate Between '" + mFromdate + "' And '" + mToDate + "' And Indentstk.Pending > 0 And IndentStk.CloseFlag=0 And Indentstk.Cancflag=0 "
        
        .Show vbModal
        Dim i As Integer
        i = 1
        Gridquote.Cols = 4
        If .Tag <> "" Then
    
            If FindValue("Select Isnull(Name,'') from SysObjects Where name = 'TmpQuote'") <> "" Then
                cnnDataBase.Execute "Drop table TmpQuote"
            End If
            If FindValue("Select Isnull(Name,'') from SysObjects Where name = 'TmpQuoteStk'") <> "" Then
                cnnDataBase.Execute "Drop table TmpQuoteStk"
            End If
            If FindValue("Select Isnull(Name,'') from SysObjects Where name = 'TmpStock'") <> "" Then
                cnnDataBase.Execute "Drop table TmpStock"
            End If
            
            Dim mIndentRec As New ADODB.Recordset
            cnnDataBase.Execute "Select * into TmpQuote from Quote Where 1 = 2"
            cnnDataBase.Execute "Select * into TmpQuoteStk from QuoteStk Where 1 = 2"
            
            SqlStr = "Select Distinct YearCode+Type+Prefix+Srl as Link from QuoteStk Where Branch = '" + gBranch + "' and Indnumber in (" + .Tag + ")  and Pending <> 0 And Docdate between '" + Format(FromDate.Value, "DD-MMM-YYYY") + "' And '" + Format(ToDate.Value, "DD-MMM-YYYY") + "'"
            mIndentRec.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
            If mIndentRec.EOF <> True Then
                Do While mIndentRec.EOF <> True
                    cnnDataBase.Execute "Insert into TmpQuote Select *  from Quote Q Where Q.Branch = '" + gBranch + "' And Q.YearCode+Q.Type+Q.Prefix+Q.Srl in ('" + mIndentRec!link + "')"
                    cnnDataBase.Execute "Insert into TmpQuoteStk Select *  from QuoteStk Q Where Q.Branch = '" + gBranch + "' And Q.YearCode+Q.Type+Q.Prefix+Q.Srl in ('" + mIndentRec!link + "')"
                    mIndentRec.MoveNext
                Loop
            End If
            mIndentRec.Close
            
            SqlStr = "Select * into TmpStock From Stock Where Branch = '" + gBranch + "' And Code in (Select Distinct Code From TmpQuoteStk) "
            cnnDataBase.Execute SqlStr
            
            Dim mRs As New ADODB.Recordset
            SqlStr = "Select Distinct IndentStk.Srl as Indnumber,Cast(TmpQuoteStk.Narr as varchar(254)) as INarr, (Select Name From Itemmaster Where code = TmpQuoteStk.Code) as Descr," _
             & "  case when TmpQuoteStk.xod<>'' then  ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='OD'),'') + ' : ' + TmpQuoteStk.XOD +" _
                            & "   (Case when TmpQuoteStk.xthk <> '' then ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='THK'),'') +' : ' + TmpQuoteStk.XTHK else '' end) + " _
                            & "   (case when TmpQuoteStk.xlength<>'' then  ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='LENGTH'),'') +' : ' + TmpQuoteStk.XLength else '' end)+ " _
                            & "   (case when TmpQuoteStk.xgrade<>'' then   ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='Grade'),'') +' : ' + TmpQuoteStk.XGrade  else '' end)+" _
                            & "     (case when TmpQuoteStk.xspec<>'' then ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='SPEC'),'') +' : '+ TmpQuoteStk.XSPEC  else '' end)+" _
                            & "     (case when TmpQuoteStk.xnoi<>'' then ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='NOI'),'') +' : ' + TmpQuoteStk.XNOI   else '' end)+" _
                            & "     (case when TmpQuoteStk.xwfi<>'' then ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='WFI'),'') +' : ' + TmpQuoteStk.XWFI else '' end) else '' End as Alloc, " _
             & " TmpQuoteStk.Qty,TmpQuoteStk.Unit,(Case When isnull((Select SecondUnit From Itemmaster Where code = TmpQuoteStk.Code),0)=0 then 0 else TmpQuotestk.Qty2 End) as Qty2 ,(Case When isnull((Select SecondUnit From Itemmaster Where code = TmpQuoteStk.Code),0) = 0 then TmpQuoteStk.Unit else TmpQuotestk.Unit2 End) as Unit2 from TmpQuote Q Inner join  TmpQuoteStk on Q.Branch = TmpQuoteStk.Branch And Q.YearCode = TmpQuoteStk.Yearcode And  Q.type = TmpQuoteStk.type And Q.Prefix = TmpQuoteStk.Prefix And Q.Srl = TmpQuoteStk.Srl " _
             & " Inner join Master m on m.Code = Q.Code  Inner Join indentstk On INdentStk.Branch = '" + gBranch + "' And  TmpQuotestk.Indnumber = Indentstk.YEarcode+Indentstk.type+IndentStk.prefix+Indentstk.Sno+Indentstk.Srl  " _
             & " Where Q.Branch = '" + gBranch + "' And tmpquotestk.code in ('TranspotationChargesForM&O(F.A)','transportationchargesondomesticsale',  'loading/unloadingchargesdom.sale', 'transportationchargesrmlocal', 'transportationchargesfprsludge',   'octroichargesondomesticsales', 'DetentionCharges-Domestic',    'TransportationChargesRMLocal(Kg)', 'TransportationOnDomesticSales(MT)',    'DetentionCharges-Domestic-Sales') And Q.MainType='PR' And Q.code=m.code and Left(Q.Authorise,1) = 'A' Order By TmpQuoteStk.Qty"
            
            Gridquote.TextMatrix(0, 0) = "SR. NO."
            Gridquote.TextMatrix(0, 1) = "DESCRIPTION OF CHA"
            Gridquote.TextMatrix(0, 2) = "QTY "
            
            Gridquote.Col = 1
            Gridquote.Row = 0
            Gridquote.CellFontBold = True
            Gridquote.Col = 2
            Gridquote.Row = 0
            Gridquote.CellFontBold = True
            
            mRs.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
            If mRs.EOF <> True Then
                Do While mRs.EOF <> True
                    Gridquote.TextMatrix(0, 1) = "|" + "  Indent No. : " + mRs!Indnumber
                    Gridquote.TextMatrix(i, 0) = i
                    Gridquote.TextMatrix(i, 1) = mRs!Descr + "       " + mRs!Alloc + "  " + Replace(mRs!INarr, "'", " ")
                    Gridquote.TextMatrix(i, 2) = CStr(Round(mRs!Qty, 2)) + "  " + mRs!unit
                    
                    If InStr(1, UCase(Gridquote.TextMatrix(i, 1)), "LAFA") <> 0 Then
                        Gridquote.TextMatrix(i, 2) = Gridquote.TextMatrix(i, 2) + "  " + CStr(Round(mRs!Qty2, 2)) + "  " + mRs!unit2
                    End If
                    
                    Gridquote.ColWidth(1) = 4500
                    'Gridquote.RowHeight(i) = 800
                    Gridquote.WordWrap = True
                    Gridquote.Col = 1
                    Gridquote.Row = i
                    Gridquote.CellFontBold = False
                    
                    Gridquote.Col = 2
                    Gridquote.Row = i
                    Gridquote.CellFontBold = False
                    Gridquote.WordWrap = True
                    i = i + 1
                    Gridquote.Rows = Gridquote.Rows + 1
                    mRs.MoveNext
                Loop
            End If
            mRs.Close
            
            Dim x As Integer, mRow As Integer
            Gridquote.ColWidth(2) = 650
            Gridquote.ColWidth(0) = 500
            'x = 3
            Gridquote.Cols = Gridquote.Cols + 1
            Dim n As Integer, y As Integer
            n = 5
            y = n
            Dim mAmountTot As Double
            mAmountTot = 0
            Dim mRecordSet As New ADODB.Recordset
            Dim mQuoteStk As New ADODB.Recordset
            SqlStr = "Select Distinct YearCode+Type+Prefix+Srl as Link from QuoteStk Where Branch = '" + gBranch + "' and Indnumber in (" + .Tag + ") and Code in ('transpotationchargesondomesticsales',  'loading/unloadingchargesdom.sale', 'transportationchargesrmlocal', 'transportationchargesfprsludge',   'octroichargesondomesticsales', 'DetentionCharges-Domestic',    'TransportationChargesRMLocal(Kg)', 'TransportationOnDomesticSales(MT)',    'DetentionCharges-Domestic-Sales','TranspotationChargesForM&O(F.A)','transportationchargesondomesticsale')"
            mIndentRec.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
            If mIndentRec.EOF <> True Then
                Do While mIndentRec.EOF <> True
                        SqlStr = "Select Distinct Q.YearCode+Q.Type+Q.Prefix+Q.Srl as Link From TmpQuote Q Where Branch = '" + gBranch + "' And Q.YearCode+Q.Type+Q.Prefix+Q.Srl in ('" + mIndentRec!link + "') "
                        mRecordSet.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
                        If mRecordSet.EOF <> True Then
                            Do While mRecordSet.EOF <> True
                                SqlStr = "Select Distinct M.Name as PartyName,Q.Srl as QSrl from TmpQuote Q Inner join TmpQuoteStk on Q.Branch = TmpQuoteStk.Branch And Q.YearCode = TmpQuoteStk.Yearcode And  Q.type = TmpQuoteStk.type And Q.Prefix = TmpQuoteStk.Prefix And Q.Srl = TmpQuoteStk.Srl Inner join Master m on m.Code = Q.Code  Where Q.Branch = '" + gBranch + "' And Q.MainType='PR' And Q.code=m.code and Left(Q.Authorise,1) = 'A' AND PENDING <> 0 And Q.YearCode+Q.Type+Q.Prefix+Q.Srl in ('" + mRecordSet!link + "') And Q.Branch = '" + gBranch + "' Order By 2"
                                mRs.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
                                i = 1
                                If mRs.EOF <> True Then
                                    Do While mRs.EOF <> True
                                        If n >= Gridquote.Cols Then
                                            Gridquote.Cols = Gridquote.Cols + 1
                                        End If
                                        Gridquote.TextMatrix(0, y) = mRs!PartyName + "QtnNo :" + mRs!QSrl
                                        Gridquote.Col = n
                                        Gridquote.Row = 0
                                        Gridquote.CellFontBold = True
                                        Gridquote.WordWrap = True
                                        Gridquote.RowHeight(0) = 700
                                        Gridquote.ColWidth(n) = 2500
                                        Dim mQuoteOld As String, xn As Integer
                                        mQuoteOld = ""
                                   For i = 1 To Gridquote.Rows - 1
                                        If Gridquote.TextMatrix(i, 1) <> "" Then
                                            SqlStr = "Select TmpQuoteStk.CurrName,TmpQuoteStk.Srl,TmpQuoteStk.Type,Round(TmpQuotestk.Rate/TmpQuoteStk.Currrate,3) as Rate,TmpQuoteStk.Qty*Round(TmpQuotestk.Rate/TmpQuoteStk.Currrate,3) as Val,TmpQuoteStk.Disc from TmpQuote Q Inner join TmpQuoteStk on Q.Branch = TmpQuoteStk.Branch And Q.YearCode = TmpQuoteStk.Yearcode And  Q.type = TmpQuoteStk.type And Q.Prefix = TmpQuoteStk.Prefix And Q.Srl = TmpQuoteStk.Srl Inner join Master m on m.Code = Q.Code  Where Q.Branch = '" + gBranch + "' And Q.MainType='PR' And Q.code=m.code and Left(Q.Authorise,1) = 'A' AND PENDING <> 0 And " _
                                                & " Q.YearCode+Q.Type+Q.Prefix+Q.Srl in ('" + mRecordSet!link + "') And (Select Name From Itemmaster Where code = TmpQuoteStk.Code)+'       '+ " _
                                                & "  case when xod<>'' then  ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='OD'),'') + ' : ' + TmpQuoteStk.XOD +" _
                                                & "   (Case when xthk <> '' then ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='THK'),'') +' : ' + TmpQuoteStk.XTHK else '' end) + " _
                                                & "   (case when xlength<>'' then  ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='LENGTH'),'') +' : ' + TmpQuoteStk.XLength else '' end)+ " _
                                                & "   (case when xgrade<>'' then   ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='Grade'),'') +' : ' + TmpQuoteStk.XGrade  else '' end)+" _
                                                & "     (case when xspec<>'' then ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='SPEC'),'') +' : '+ TmpQuoteStk.XSPEC  else '' end)+" _
                                                & "     (case when xnoi<>'' then ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='NOI'),'') +' : ' + TmpQuoteStk.XNOI   else '' end)+" _
                                                & "     (case when xwfi<>'' then ' ' +ISNULL((Select Top 1 Descr From Allocated Where Code = TmpQuoteStk.code and Allocation ='WFI'),'') +' : ' + TmpQuoteStk.XWFI else '' end) else '' End +'  ' + cast(TmpQuoteStk.Narr as varchar(254))  = '" + Gridquote.TextMatrix(i, 1) + "' "
                                            mQuoteStk.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
                                            If mQuoteStk.EOF <> True Then
                                                Do While mQuoteStk.EOF <> True
                                                    'GridQuote.TextMatrix(i, 0) = mRecordSet!link
                                                    If mQuoteOld <> "" And mQuoteOld = mQuoteStk!Srl Then
                                                        Gridquote.TextMatrix(i, y) = IIf(IsNull(mQuoteStk!Rate) = True, 0, Round(mQuoteStk!Rate, 2))
                                                        Gridquote.Col = y
                                                        Gridquote.Row = 1
                                                        Gridquote.CellFontBold = False
                                                        Gridquote.WordWrap = True
                                                        Gridquote.TextMatrix(0, y + 1) = "VALUE in " + "(" + mQuoteStk!CurrName + ")"
                                                        Gridquote.TextMatrix(i, y + 1) = IIf(IsNull(mQuoteStk!Val) = True, 0, Round(mQuoteStk!Val, 2))
                                                        mAmountTot = mAmountTot + IIf(IsNull(mQuoteStk!Val) = True, 0, Round(mQuoteStk!Val, 2))
                                                        Gridquote.Col = y
                                                        Gridquote.Row = 1
                                                        Gridquote.CellFontBold = False
                                                        Gridquote.WordWrap = True
                                                    Else
                                                        n = n
                                                        xn = n
                                                        Gridquote.TextMatrix(i, n) = IIf(IsNull(mQuoteStk!Rate) = True, 0, Round(mQuoteStk!Rate, 2))
                                                        Gridquote.Col = n
                                                        Gridquote.Row = 1
                                                        Gridquote.CellFontBold = False
                                                        Gridquote.WordWrap = True
                                                        If n + 1 >= Gridquote.Cols Then
                                                            Gridquote.Cols = Gridquote.Cols + 1
                                                        End If
                                                        Gridquote.Cols = Gridquote.Cols + 1
                                                        n = n + 1
                                                        Gridquote.TextMatrix(0, n) = "VALUE in " + "(" + mQuoteStk!CurrName + ")"
                                                        Gridquote.TextMatrix(i, n) = IIf(IsNull(mQuoteStk!Val) = True, 0, Round(mQuoteStk!Val, 2))
                                                        mAmountTot = mAmountTot + IIf(IsNull(mQuoteStk!Val) = True, 0, Round(mQuoteStk!Val, 2))
                                                        Gridquote.Col = n
                                                        Gridquote.Row = 1
                                                        Gridquote.CellFontBold = False
                                                        Gridquote.WordWrap = True
                                                    End If
                                                    mQuoteOld = mQuoteStk!Srl
                                                    mQuoteStk.MoveNext
                                                Loop
                                            End If
                                            mQuoteStk.Close
                                        End If
                                   Next
                                        n = n + 1
                                        y = n
                                        'GridQuote.Cols = GridQuote.Cols + 1
                                        mRs.MoveNext
                                    Loop
                                End If
                                mRs.Close
                                mRecordSet.MoveNext
                            Loop
                        End If
                        mRecordSet.Close
                    mIndentRec.MoveNext
                 Loop
            End If
         mIndentRec.Close
         
         
         
            Gridquote.ColWidth(3) = 0
            Gridquote.ColWidth(4) = 0
            Gridquote.ColWidth(2) = 0
            n = Gridquote.Cols - 1
            Dim mChargesRec As New ADODB.Recordset
            Dim mRowFix As Integer, mLastSrl As String, mLastSrlNEw As String
                Gridquote.Rows = Gridquote.Rows + 1
                mRowFix = Gridquote.Rows - 2
                mRow = Gridquote.Rows - 2
                Gridquote.TextMatrix(mRow, 1) = "Net Amount"
                Gridquote.Col = 1
                Gridquote.Row = mRow
                Gridquote.CellFontBold = True
                For x = 1 To Gridquote.Cols - 1
                     If Left(Gridquote.TextMatrix(0, x), 5) = "VALUE" Then
                        SqlStr = "Select isnull(sum(Round((Q.Qty*Q.Rate)/Q.Currrate,3)),0) as amt1 from tmpquotestk Q " _
                                    & " Inner join Master m on m.Code = Q.Party  Where Q.Branch = '" + gBranch + "' And Q.MainType='PR' And Q.Party=m.code and Left(Q.Authorise,1) = 'A' And " _
                                    & " M.Name+'QtnNo :'+ Q.srl in ('" + Gridquote.TextMatrix(0, x - 1) + "') And q.Code in ('transpotationchargesondomesticsales',  'loading/unloadingchargesdom.sale', 'transportationchargesrmlocal', 'transportationchargesfprsludge',   'octroichargesondomesticsales', 'DetentionCharges-Domestic',    'TransportationChargesRMLocal(Kg)', 'TransportationOnDomesticSales(MT)',    'DetentionCharges-Domestic-Sales','TranspotationChargesForM&O(F.A)','transportationchargesondomesticsale') "
                        mChargesRec.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
                        If mChargesRec.EOF <> True Then
                            Do While mChargesRec.EOF <> True
                                Gridquote.TextMatrix(mRow, x) = IIf(IsNull(mChargesRec!Amt1) = True, 0, Round(mChargesRec!Amt1, 2))
                                Gridquote.Col = x
                                Gridquote.Row = mRow
                                Gridquote.CellFontBold = True
                                mChargesRec.MoveNext
                            Loop
                        End If
                        mChargesRec.Close
                    End If
                Next
                
                Gridquote.Rows = Gridquote.Rows + 1
                mRowFix = Gridquote.Rows - 1
                mRow = Gridquote.Rows - 1
                Gridquote.TextMatrix(mRow, 1) = "QTN. NO. "
                For x = 1 To Gridquote.Cols - 1
                     If Left(Gridquote.TextMatrix(0, x), 5) = "VALUE" Then
                        SqlStr = "Select Srl as QtnNo from TmpQuote Q Inner join Master m on m.Code = Q.Code  Where Q.Branch = '" + gBranch + "' And Q.MainType='PR' And Q.code=m.code and Left(Q.Authorise,1) = 'A' And " _
                                    & " M.Name+'QtnNo :'+ Q.srl in ('" + Gridquote.TextMatrix(0, x - 1) + "') "
                              
                        mChargesRec.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
                        If mChargesRec.EOF <> True Then
                            Do While mChargesRec.EOF <> True
                                Gridquote.TextMatrix(mRow, x - 1) = mChargesRec!QtnNo
                                mChargesRec.MoveNext
                            Loop
                        End If
                        mChargesRec.Close
                    End If
                Next
                      
                
                
                For x = 0 To 0
                    For i = 5 To Gridquote.Cols - 1
                        If InStr(1, Gridquote.TextMatrix(x, i), "QtnNo :") <> 0 Then
                            Gridquote.TextMatrix(x, i) = Trim(Left(Gridquote.TextMatrix(x, i), InStr(1, Gridquote.TextMatrix(x, i), "QtnNo :") - 1))
                        End If
                    Next
                Next
                
                
                
                
                Dim xyz As Integer
                'VAT
                Gridquote.Rows = Gridquote.Rows + 1
                mRowFix = Gridquote.Rows - 1
                mRow = Gridquote.Rows - 1
                Gridquote.Rows = Gridquote.Rows + 1
                xyz = 0
                'GridQuote.TextMatrix(mRow, 1) = "VAT / CST / SERVICE TAX  ****  CREDIT / NON CREDIT "
                For x = 1 To Gridquote.Cols - 1
                     If xyz = 0 Then
                        If Gridquote.TextMatrix(x, 1) = "QTN. NO. " Then
                               xyz = x
                        Else
                               xyz = 0
                        End If
                     End If
                     
                     If Left(Gridquote.TextMatrix(0, x), 5) = "VALUE" Then
                        
                        SqlStr = "Select Q.TaxCode,isnull(sum(Round(Q.TaxAmt/Q.Currrate,3)),0) as TaxAmt from TmpQuote Q Inner join Master m on m.Code = Q.Code  Where Q.Branch = '" + gBranch + "' And Q.MainType='PR' And Q.code=m.code and Left(Q.Authorise,1) = 'A' And " _
                                    & " M.Name in ('" + Gridquote.TextMatrix(0, x - 1) + "')  and Q.Srl in ('" + Gridquote.TextMatrix(xyz, x - 1) + "') Group BY TaxCode "
                              
                        mChargesRec.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
                        If mChargesRec.EOF <> True Then
                            Do While mChargesRec.EOF <> True
                                If mChargesRec!TaxCode = "15%11" Then
                                    Gridquote.TextMatrix(mRow, x - 1) = "15%"
                                ElseIf mChargesRec!TaxCode = "22%11" Then
                                    Gridquote.TextMatrix(mRow, x - 1) = "22%"
                                ElseIf mChargesRec!TaxCode = "5%11" Then
                                    Gridquote.TextMatrix(mRow, x - 1) = "5%"
                                ElseIf mChargesRec!TaxCode = "2%" Then
                                    Gridquote.TextMatrix(mRow, x - 1) = "C.S.T 2%"
                                Else
                                    Gridquote.TextMatrix(mRow, x - 1) = CStr(FindValue("Select Top 1 Pct from TaxMaster Where Scope='P' and Code='" + mChargesRec!TaxCode + "'"))
                                End If
                                Gridquote.TextMatrix(mRow, 1) = CStr(FindValue("Select Top 1 Name from TaxMaster Where Scope='P' and Code='" + mChargesRec!TaxCode + "'"))
                                Gridquote.TextMatrix(mRow, x) = IIf(IsNull(Round(mChargesRec!TaxAmt, 2)) = True, 0, Round(mChargesRec!TaxAmt, 2))
                                mChargesRec.MoveNext
                            Loop
                        End If
                        mChargesRec.Close
                    End If
                Next
                
                'SGSTAmt
                mRowFix = Gridquote.Rows - 1
                mRow = Gridquote.Rows - 1
                Gridquote.Rows = Gridquote.Rows + 1
                xyz = 0
                'GridQuote.TextMatrix(mRow, 1) = "VAT / CST / SERVICE TAX  ****  CREDIT / NON CREDIT "
                For x = 1 To Gridquote.Cols - 1
                     If xyz = 0 Then
                        If Gridquote.TextMatrix(x, 1) = "QTN. NO. " Then
                               xyz = x
                        Else
                               xyz = 0
                        End If
                     End If
                     If Left(Gridquote.TextMatrix(0, x), 5) = "VALUE" Then
                        
                        SqlStr = "Select Q.TaxCode,isnull(sum(Round(Q.Addtax/Q.Currrate,3)),0) as TaxAmt from TmpQuote Q Inner join Master m on m.Code = Q.Code  Where Q.Branch = '" + gBranch + "' And Q.MainType='PR' And Q.code=m.code and Left(Q.Authorise,1) = 'A' And " _
                                    & " M.Name in ('" + Gridquote.TextMatrix(0, x - 1) + "')  and Q.Srl in ('" + Gridquote.TextMatrix(xyz, x - 1) + "') Group BY TaxCode "
                              
                        mChargesRec.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
                        If mChargesRec.EOF <> True Then
                            Do While mChargesRec.EOF <> True
                                If mChargesRec!TaxCode = "15%11" Then
                                    Gridquote.TextMatrix(mRow, x - 1) = "15%"
                                ElseIf mChargesRec!TaxCode = "22%11" Then
                                    Gridquote.TextMatrix(mRow, x - 1) = "22%"
                                ElseIf mChargesRec!TaxCode = "5%11" Then
                                    Gridquote.TextMatrix(mRow, x - 1) = "5%"
                                ElseIf mChargesRec!TaxCode = "2%" Then
                                    Gridquote.TextMatrix(mRow, x - 1) = "C.S.T 2%"
                                Else
                                    Gridquote.TextMatrix(mRow, x - 1) = CStr(FindValue("Select Top 1 AddTax from TaxMaster Where Scope='P' and Code='" + mChargesRec!TaxCode + "'"))
                                End If
                                Gridquote.TextMatrix(mRow, 1) = CStr(FindValue("Select Top 1 ADescr from TaxMaster Where Scope='P' and Code='" + mChargesRec!TaxCode + "'"))
                                Gridquote.TextMatrix(mRow, x) = Round(mChargesRec!TaxAmt, 2)
                                mChargesRec.MoveNext
                            Loop
                        End If
                        mChargesRec.Close
                    End If
                Next
            Gridquote.Rows = Gridquote.Rows + 1
            mRowFix = Gridquote.Rows - 1
            mRow = Gridquote.Rows - 1
            'Charges
            xyz = 0
                For x = 1 To Gridquote.Cols - 1
                     If xyz = 0 Then
                        If Gridquote.TextMatrix(x, 1) = "QTN. NO. " Then
                               xyz = x
                        Else
                               xyz = 0
                        End If
                     End If
                     Dim mval As String
                     If Left(Gridquote.TextMatrix(0, x), 5) = "VALUE" Then
                        SqlStr = "Select Distinct Fld,Head from Charges where Branch = '" + gBranch + "' and Doctype in (select Top 1 Type From TmpQuoteStk)  and Fld='V005' and ToPrint = 1 order by Fld  "
                        mChargesRec.CursorLocation = adUseServer
                        mChargesRec.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
                        If mChargesRec.EOF <> True Then
                            Do While mChargesRec.EOF <> True
                                'Dim mVal As String
                                'If mChargesRec!Fld = "V005" Then
                                    If InStr(1, mChargesRec!Fld, "00") <> 0 Then
                                        mval = Replace(mChargesRec!Fld, "00", "AL")
                                    Else
                                        mval = Replace(mChargesRec!Fld, "0", "AL")
                                    End If
                                    
                                    SqlStr = "Select Q.Srl,Round(Q." + mval + "/Q.Currrate,3) as Val from TmpQuote Q Inner join Master m on m.Code = Q.Code  Where Q.Branch = '" + gBranch + "' And Q.MainType='PR' And Q.code=m.code and Left(Q.Authorise,1) = 'A' And " _
                                        & " M.Name in ('" + Gridquote.TextMatrix(0, x - 1) + "') and Q.Srl in ('" + Gridquote.TextMatrix(xyz, x - 1) + "') Order By Q.srl"
                                    
                                    mQuoteStk.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
                                    'mQuoteStk.Close
                                    If mQuoteStk.EOF <> True Then
                                        Do While mQuoteStk.EOF <> True
                                            If mLastSrl = "" Or mLastSrl = mQuoteStk!Srl Then
                                                'GridQuote.TextMatrix(mRow, 0) = mQuoteStk!Srl
                                                Gridquote.TextMatrix(mRow, 1) = UCase(mChargesRec!Head)
                                                Gridquote.TextMatrix(mRow, x) = IIf(IsNull(Round(mQuoteStk!Val, 2)) = True, 0, Round(mQuoteStk!Val, 2))
                                                Gridquote.Col = x
                                                Gridquote.Row = mRow
                                            Else
                                                mRow = mRowFix
                                                'GridQuote.TextMatrix(mRow, 0) = mQuoteStk!Srl
                                                Gridquote.TextMatrix(mRow, 1) = UCase(mChargesRec!Head)
                                                Gridquote.TextMatrix(mRow, x) = IIf(IsNull(Round(mQuoteStk!Val, 2)) = True, 0, Round(mQuoteStk!Val, 2))
                                                Gridquote.Col = x
                                                Gridquote.Row = mRow
                                                mLastSrlNEw = CStr(mLastSrlNEw) + CStr(mQuoteStk!Srl)
                                            End If
                                            Gridquote.CellFontBold = False
                                            Gridquote.WordWrap = True
                                            mLastSrl = mQuoteStk!Srl
                                            
                                            mQuoteStk.MoveNext
                                        Loop
                                    End If
                                    mQuoteStk.Close
                                    mRow = mRow + 1
                                    Dim mRecord As Integer
                                    If Len(mLastSrlNEw) <= 6 Then
                                        'Dim mRecord As String
                                        mRecord = Val(FindValue("Select Count(Fld) as Nos from Charges where Branch = '" + gBranch + "' and Doctype in (select Top 1 Type From TmpQuoteStk)  and Fld <>'V001'"))
                                        Gridquote.Rows = Gridquote.Rows + mRecord
                                        mLastSrlNEw = "ABCDEFGHIJKLMN"
                                    End If
                                'End If
                                mChargesRec.MoveNext
                            Loop
                        End If
                        mChargesRec.Close
                    End If
                Next
                
                
                'TRANSPORTATION
                
                'GridQuote.Rows = GridQuote.Rows - 1
                mRow = Gridquote.Rows - 1
                Gridquote.TextMatrix(mRow, 1) = "GRAND TOTAL"
                Gridquote.Col = 1
                Gridquote.Row = mRow
                Gridquote.CellFontBold = True
                For x = 1 To Gridquote.Cols - 1
                     If Left(Gridquote.TextMatrix(0, x), 5) = "VALUE" Then
                        SqlStr = "Select Q.AMT as amt1 from TmpQuote Q " _
                                    & " Inner join tmpquotestk on tmpquotestk.Yearcode = Q.YearCode and tmpquotestk.type  =Q.type and tmpquotestk.prefix = q.prefix and tmpquotestk.Srl =q.srl " _
                                    & " Inner join Master m on m.Code = Q.Code  Where Q.Branch = '" + gBranch + "' And Q.MainType='PR' And Q.code=m.code and Left(Q.Authorise,1) = 'A' And " _
                                    & " M.Name in ('" + Gridquote.TextMatrix(0, x - 1) + "') AND Q.SRL  in ('" + Gridquote.TextMatrix(xyz, x - 1) + "') Order By Q.srl"
                        mChargesRec.Open SqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
                        If mChargesRec.EOF <> True Then
                            Do While mChargesRec.EOF <> True
                                Gridquote.TextMatrix(mRow, x) = IIf(IsNull(Round(mChargesRec!Amt1, 2)) = True, 0, Round(mChargesRec!Amt1, 2))
                                Gridquote.Col = x
                                Gridquote.Row = mRow
                                Gridquote.CellFontBold = True
                                mChargesRec.MoveNext
                            Loop
                        End If
                        mChargesRec.Close
                    End If
                Next
           
                Gridquote.Rows = Gridquote.Rows + 1
                Dim mRemarks As String
                mRowFix = Gridquote.Rows - 1
                mRow = Gridquote.Rows - 1
                Gridquote.TextMatrix(mRow, 1) = "APPROVED PARTY"
                
                Gridquote.Cols = Gridquote.Cols - 1
                
                For i = 1 To Gridquote.Rows - 1
                    If Gridquote.TextMatrix(i, 1) = "QTN. NO. " Then
                        For x = 1 To Gridquote.Cols - 1
                            Gridquote.TextMatrix(i, x) = ""
                        Next
                    Else
                        Gridquote.RowHeight(i) = 350
                    End If
                Next
                
                
                'GridQuote.Rows = GridQuote.Rows - 1
        End If
    End With
    Unload frmpickdata
End Sub
'Private Sub PopupSelect(Command As String, msqlstr As String)
'   'PnlListItem.Visible = True
'   'LblHeader.Caption = Command
'   'LVItem.ListItems.Clear
'   'connectionOPen
'    Dim rsData As New ADODB.Recordset
'        rsData.CursorLocation = adUseClient
'        rsData.Open msqlstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
'
'        With rsData
'            If .RecordCount > 0 Then
'               ' LVItem.ListItems.Clear
'                .MoveFirst
'                Do While rsData.EOF = False
'                    Set Objlist = LVItem.ListItems.Add(, , "") ' Adds Items to List
'                    Objlist.SubItems(1) = !Name
'                    Objlist.SubItems(2) = !Srl
'                    Objlist.SubItems(3) = !Mserial
'                    Objlist.Tag = !Mserial
'                    .MoveNext
'                Loop
'            Else
'                'LVItem.ListItems.Clear
'            End If
'        End With
'    rsData.Close
   'ConnectionClose
'End Sub
 

Private Sub cmdPrint_Click()
    Dim mRsNew As New ADODB.Recordset
    Dim mValidation As Boolean
    Dim x As Integer, y As Integer
    
    For y = 0 To Gridquote.Rows - 1
        For x = 0 To Gridquote.Cols - 1
            Gridquote.Col = x
            Gridquote.Row = y
            If Gridquote.CellBackColor = vbRed Then
                mValidation = True
                Exit For
            Else
                mValidation = False
            End If
        Next
        If mValidation = True Then
            Exit For
        End If
    Next
    mSrlCheck = ""
    mSrl = ""
    mPlant = ""
    mDocdatePrint = ""
    
  If mValidation = False Then
    mRsNew.Open "Select Distinct Branch,YearCode,Type,Prefix,Srl From TmpQuote", cnnDataBase, adOpenDynamic, adLockReadOnly
    
    If mRsNew.EOF <> True Then
        Do While mRsNew.EOF <> True
            If mSrlCheck = "" Then
                mSrlCheck = FindValue("Select Max(isnull(Cast(F003 as Money),'')) From AddonQP Where Branch='" + mRsNew!Branch + "' AND TYPE = 'QGC'")
                mSrlCheck = GetSnoIncrease(mSrlCheck, 6)
            End If
            mDocDate = Format(Now, "DD/MM/YYYY")
            If FindValue("Select isnull(F003,'') From AddonQP Where Branch='" + mRsNew!Branch + "' And YearCode = '" + mRsNew!YearCode + "' " _
                    & " And  Type ='" + mRsNew!Type + "'  And  Prefix ='" + mRsNew!Prefix + "'  And  Srl ='" + mRsNew!Srl + "'") = "" Then
                    
                cnnDataBase.Execute "Update AddonQP Set F003 = '" + mSrlCheck + "' Where Branch='" + mRsNew!Branch + "' And YearCode = '" + mRsNew!YearCode + "' " _
                    & " And  Type ='" + mRsNew!Type + "'  And  Prefix ='" + mRsNew!Prefix + "'  And  Srl ='" + mRsNew!Srl + "'"
            Else
                mSrl = FindValue("Select isnull(F003,'') From AddonQP Where Branch='" + mRsNew!Branch + "' And YearCode = '" + mRsNew!YearCode + "' " _
                    & " And  Type ='" + mRsNew!Type + "'  And  Prefix ='" + mRsNew!Prefix + "'  And  Srl ='" + mRsNew!Srl + "'")
            End If
            'If mDocdatePrint = "" Or mDocdatePrint = " " Then
                    mDocdatePrint = FindValue("Select isnull(F008,'') From AddonQP Where Branch='" + mRsNew!Branch + "' And YearCode = '" + mRsNew!YearCode + "' " _
                            & " And  Type ='" + mRsNew!Type + "'  And  Prefix ='" + mRsNew!Prefix + "'  And  Srl ='" + mRsNew!Srl + "'")
            'End If
            If mDocdatePrint = "" Or mDocdatePrint = " " Then
                cnnDataBase.Execute "Update AddonQP Set F008 = '" + mDocDate + "' Where Branch='" + mRsNew!Branch + "' And YearCode = '" + mRsNew!YearCode + "' " _
                    & " And  Type ='" + mRsNew!Type + "'  And  Prefix ='" + mRsNew!Prefix + "'  And  Srl ='" + mRsNew!Srl + "'"
                mDocdatePrint = mDocDate
            Else
                'mDocdatePrint = FindValue("Select isnull(F008,'') From AddonQP Where Branch='" + mRsNew!Branch + "' And YearCode = '" + mRsNew!YearCode + "' " _
                '    & " And  Type ='" + mRsNew!Type + "'  And  Prefix ='" + mRsNew!Prefix + "'  And  Srl ='" + mRsNew!Srl + "'")
            End If
            If mPlant = "" Or mPlant = " " Then
                mPlant = FindValue("Select isnull(F007,'') From AddonQP Where Branch='" + mRsNew!Branch + "' And YearCode = '" + mRsNew!YearCode + "' " _
                    & " And  Type ='" + mRsNew!Type + "'  And  Prefix ='" + mRsNew!Prefix + "'  And  Srl ='" + mRsNew!Srl + "'")
            End If
            mRsNew.MoveNext
        Loop
    End If
    mRsNew.Close
    
    FrmPrintRep.Show vbModal
    If FrmPrintRep.Tag <> "" Then GridPrint Gridquote
    Unload FrmPrintRep
  End If
End Sub

Private Sub Form_Load()
    Cnn.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\MergeGeneralData.mdb;ms access;Pwd=Parmeshwar"
    rsmain.CursorLocation = adUseClient
   ' FrmReport.Height = Screen.Height - 100
   ' FrmReport.Width = Screen.Width - 100
    
    rsmain.Open "select * from sqlserver", Cnn, adOpenStatic, adLockReadOnly, adCmdText
        If rsmain.EOF = False Then
            gDataBase = rsmain.Fields("databasename")
            gDataBaseGen = rsmain.Fields("nTfatset")
            gDataBaseGenStr = rsmain.Fields("nTfatset") + ".dbo."
            mSqlServer = rsmain.Fields("servername")
            gSQLServer = mSqlServer
            'gBranch = rsmain.Fields("branch")
            gHWSerial = rsmain!HWSerial
         mPWD = IIf(IsNull(rsmain!Password) = True, "", rsmain!Password)
        End If
    rsmain.Close
    Cnn.Close
    initlist
    connectionOPen
    'GvQoutes.BackColor = vbYellow
    'FromDate.SetFocus
    AppFlag = 0
    FromDate.Value = Now
    ToDate.Value = Now
    mFromdate = Format(FromDate.Value, "DD-mmm-YYYY")
    mToDate = Format(ToDate.Value, "DD-mmm-YYYY")
    
    SaveSetting "RateComparison", "Tfat", "Date", "31-Jan-2050"
'    Dim MDATE As String
'    MDATE = GetSetting("RateComparison", "Tfat", "Date")
'
'    Dim mDateCheck As String
'    mDateCheck = DateAdd("D", 15, MDATE)
'
'    lblDemo.Caption = "Demo Version Expires on " + MDATE
'    'lblDemo.Visible = True
'    If DateValue(Format(mDateCheck, "DD-MMM-YYYY")) < DateValue(Format(Now, "DD-MMM-YYYY")) Then
'        Unload Me
'    End If
    gBranch = "SLCHND"
    'gBranch = "HO"
    'BtnRefresh_Click
End Sub
Private Sub connectionOPen()
Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password='" & mPWD & "';server=" + mSqlServer + ";Initial Catalog=" + gDataBase
    cnnDataBase.ConnectionString = mconnstr
    cnnDataBase.Open
    cnnDataBase.CommandTimeout = 500
End Sub
Private Sub ConnectionClose()
        cnnDataBase.Close
End Sub
Public Sub initlist()        ' Used to Inialize the properties of ListView
'    With LVItem
'      '  .View = lvwReport
'        .Appearance = ccFlat
'        .FullRowSelect = True
'        '.GvQouteslines = False
'        .HotTracking = True
'        .HoverSelection = True
'        .HideSelection = False
'        .ColumnHeaders.Add 1, "d1", "", 400
'        .ColumnHeaders.Add 2, "d2", "Name", 4500
'        .ColumnHeaders.Add 3, "d3", "Code", 1000
'        .ColumnHeaders.Add 4, "d4", "Prifix"
'    End With
End Sub


Public Function FindValue(ByVal xSqlStr As String)
    FindValue = ""
    Dim mRecordSet As New ADODB.Recordset
    If (xSqlStr) <> "" Then
        mRecordSet.Open xSqlStr, cnnDataBase, adOpenDynamic, adLockReadOnly
        If mRecordSet.EOF <> True Then
            FindValue = mRecordSet.Fields(0)
        End If
    End If
    If IsNull(FindValue) = True Then FindValue = ""
End Function
Public Function GridPrint(Grid As MSHFlexGrid)
    Dim mcurrentx As Currency, mcurrenty As Currency, mCellWidth As Integer
    Dim mTColWidth As Integer, mRowHeigh As Integer, mGridWidth As Integer
    Dim mColWidth As Integer, mScaleHeight As Integer, mScaleWidth As Integer
    Dim mRow As Integer, mXRow As Integer, myRow As Integer, mCol As Integer
    Dim LeftMargin As Integer, mtext As String, mTextLast As String, mPageNo As Integer, RepLeftMargin As Integer
    Dim mRepCode As String, mFooter As String, reptopmargin As Integer
    
    mRepCode = Grid.Tag
    mPageNo = 0
    RepLeftMargin = 250
    mScaleHeight = Printer.ScaleHeight
    mScaleWidth = Printer.ScaleWidth
    LeftMargin = RepLeftMargin
    mcurrentx = LeftMargin
    mCol = 0
    mTColWidth = 0
    Printer.Orientation = 2
    
   ' mFooter = FindData(gDataBaseGenStr + "TfatSearch", "SubCodeOf+' --> '+Code", "Code='" + mRepCode + "' And Ltrim(Rtrim(SubCodeOf))<>''")
    Do While mCol <> Grid.Cols
        mTColWidth = mTColWidth + IIf(Grid.ColWidth(mCol) = -1, 750, Grid.ColWidth(mCol))
        mCol = mCol + 1
    Loop
    Dim printerwidthnotset As Boolean
    printerwidthnotset = False
    
    If mTColWidth > mScaleWidth Then
       MsgBox "Print Width Not Proper. Please Resize Some Column.", vbOKOnly + vbInformation
       printerwidthnotset = True
       Exit Function
    End If
    
    Call GridPrintHeadingNoDatabase(mPageNo, Grid, mTColWidth, mScaleWidth)
    
    'Report Heading - Fixed row Print
    mcurrentx = RepLeftMargin
    mRow = 0
    mcurrenty = reptopmargin
    mcurrenty = 2600
    
    Printer.Line (LeftMargin, mcurrenty)-(mTColWidth + 150, mcurrenty)
    
    mRow = 0
    mcurrentx = LeftMargin
    
    Do While mRow <> Grid.FixedRows
        mCol = 0
        Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mRow))
        'Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
        Do While mCol <> Grid.Cols
            If IIf(Grid.ColWidth(mCol) = -1, 750, Grid.ColWidth(mCol)) > 150 Then
                Grid.Row = mRow
                Grid.Col = mCol
                mtext = Grid.TextMatrix(mRow, mCol)
                mColWidth = IIf(Grid.ColWidth(mCol) = -1, 750, Grid.ColWidth(mCol))
                Printer.Font = Grid.CellFontName
                Printer.FontSize = 8
                Printer.FontItalic = Grid.CellFontItalic
                Printer.FontBold = True
                Printer.CurrentY = mcurrenty + ((Grid.RowHeight(mRow) - Printer.TextHeight(Trim(mtext))) / 2)
                
                If mCol = 1 Then
                    mtext = "ITEM NAME "
                End If
                
                If Printer.TextWidth(mtext) > IIf(Grid.ColWidth(mCol) = -1, 750, Grid.ColWidth(mCol)) Then
                    Printer.CurrentX = mcurrentx + 100
                Else
                    Printer.CurrentX = mcurrentx + 200
                End If
                If Printer.TextWidth(mtext) > IIf(Grid.ColWidth(mCol) = -1, 750, Grid.ColWidth(mCol)) Then
                     Call GridPrintRowHeight(mRow, mCol, mtext, IIf(Grid.ColWidth(mCol) = -1, 750, Grid.ColWidth(mCol)), Printer.CurrentX, Printer.CurrentY)
                Else
                     Printer.Print mtext
                End If
                
                mcurrentx = mcurrentx + IIf(Grid.ColWidth(mCol) = -1, 750, Grid.ColWidth(mCol))
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mRow))
                'Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
            End If
            mCol = mCol + 1
        Loop
        mcurrentx = LeftMargin
        mcurrenty = mcurrenty + Grid.RowHeight(mRow)
        'Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mRow))
        Printer.Line (LeftMargin, mcurrenty)-(mTColWidth + 150, mcurrenty)
        
        mRow = mRow + 1
    Loop
    
    'Report Body Print
    mRow = Grid.FixedRows
    Dim i As Integer, n As Integer, mMergeRowPrint As Boolean, mOldText As String
    For i = Grid.FixedRows To Grid.Rows - 1
        mCol = 0
        Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mRow))
        mMergeRowPrint = False
        mOldText = ""
        For n = 0 To Grid.Cols - 1
            If IIf(Grid.ColWidth(n) = -1, 750, Grid.ColWidth(n)) > 50 Then
                ''If grid.ColWidth(mcol) <> 0 Then
                mtext = Grid.TextMatrix(i, n)
                mColWidth = IIf(Grid.ColWidth(n) = -1, 750, Grid.ColWidth(n))
                Grid.Col = n
                Grid.Row = i
                Printer.Font = Grid.CellFontName
                Printer.FontSize = Grid.CellFontSize
                Printer.FontBold = Grid.CellFontBold
                Printer.FontItalic = Grid.CellFontItalic
                Printer.CurrentX = mcurrentx + 50
                If Grid.RowHeight(i) > 350 Then
                   Printer.CurrentY = mcurrenty
                Else
                   Printer.CurrentY = mcurrenty + ((Grid.RowHeight(i) - Printer.TextHeight(Trim(mtext))) / 2)
                End If
                
                'If n = 12 Then
                If n <> 1 And n <> 6 And n <> 2 Then
                If Grid.ColAlignment(n) >= 7 And Grid.ColAlignment(n) <= 9 Then
                   Printer.CurrentX = mcurrentx + mColWidth - Printer.TextWidth(mtext) - 50
                End If
                End If
                'End If
                If Grid.MergeCol(n) = True And n <> 2 And n <> 6 Then
                    If Grid.TextMatrix(i, n - 1) <> mtext Then
                        Printer.Print mtext
                    'ElseIf Grid.TextMatrix(i, n - 1) <> mtext Then
                    '    Printer.Print mtext
                    Else
                        mOldText = mtext
                        If i < 14 Then Printer.Print mtext
                    End If
                ElseIf Grid.MergeRow(i) = True Then
                    'Changed on 10-02-2011
                    'If mMergeRowPrint = False Then
                    '    Printer.Print mtext
                    '    mMergeRowPrint = True
                    'End If
                    If mtext = mOldText Then
                        mtext = ""
                    Else
                        If n = 1 Then
                            Printer.Print mtext
                        Else
                            Printer.Print "                      " + mtext
                        End If
                        mOldText = mtext
                    End If
                Else
                    If Printer.TextWidth(mtext) > IIf(Grid.ColWidth(n) = -1, 750, Grid.ColWidth(n)) Then
                       ' If FindData(gDataBaseGenStr + "TfatSearch", "FitToHeight", "Code='" + mRepCode + "' And Sno='" + CStr(n) + "'") = "True" Then
                            Printer.CurrentY = mcurrenty
                            Call GridPrintRowHeight(i, n, mtext, IIf(Grid.ColWidth(n) = -1, 750, Grid.ColWidth(n)), Printer.CurrentX, Printer.CurrentY)
                       ' Else
                           ' Printer.Print mtext
                       ' End If
                    Else
                        Printer.Print mtext
                    End If
                End If
                
                
                'Horizontal Line
              '  Printer.Zoom = 60
                Printer.Line (mcurrentx, mcurrenty + Grid.RowHeight(i))-(mcurrentx + IIf(Grid.ColWidth(n) = -1, 750, Grid.ColWidth(n)), mcurrenty + Grid.RowHeight(i))
                
                'Vertical Line
                'Printer.Line (mCurrentx + Grid.ColWidth(n), mCurrenty)-(mCurrentx + Grid.ColWidth(n), mCurrenty + Grid.RowHeight(i))
                'Changed on 12-05-2010
                'Printer.Line (mCurrentx + Grid.ColWidth(n), mCurrenty)-(mCurrentx + Grid.ColWidth(n), mCurrenty + Grid.RowHeight(i))
                If Grid.MergeRow(i) = True And n <> 1 Then
                    If n = Grid.Cols - 1 Then
                        Printer.Line (mcurrentx + IIf(Grid.ColWidth(n) = -1, 750, Grid.ColWidth(n)), mcurrenty)-(mcurrentx + IIf(Grid.ColWidth(n) = -1, 750, Grid.ColWidth(n)), mcurrenty + Grid.RowHeight(i))
                    End If
                Else
                    Printer.Line (mcurrentx + IIf(Grid.ColWidth(n) = -1, 750, Grid.ColWidth(n)), mcurrenty)-(mcurrentx + IIf(Grid.ColWidth(n) = -1, 750, Grid.ColWidth(n)), mcurrenty + Grid.RowHeight(i))
                End If
                
                mcurrentx = mcurrentx + IIf(Grid.ColWidth(n) = -1, 750, Grid.ColWidth(n))
                'mTextLast = Grid.TextMatrix(mRow, mCol)
            End If
            ''''jjmCol = mCol + 1
        Next
        mMergeRowPrint = False
        mcurrentx = LeftMargin
        mcurrenty = mcurrenty + Grid.RowHeight(i)
        
        
        '''jjjmRow = mRow + 1
        If mcurrenty >= (mScaleHeight - 1000) And i <> Grid.Rows Then
                       
            Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
            Printer.CurrentY = mScaleHeight - 250
            Printer.CurrentX = RepLeftMargin
            Printer.FontBold = True
            Printer.FontSize = 6
            Printer.FontName = "Verdana"
           ' Printer.Print "T.fat                    " + mFooter
            
            Printer.CurrentY = mScaleHeight - 250
            Printer.CurrentX = RepLeftMargin + 800
            Printer.FontSize = 6
            Printer.FontName = "Verdana"
            'Printer.Line (mx, my)-(mx + mwidth, my + mheight), , B
            
            Printer.NewPage
            ''Call gridprintheading(rsrep, mpageno, grid)
            Call GridPrintHeadingNoDatabase(mPageNo, Grid, mTColWidth, mScaleWidth)
            mcurrentx = LeftMargin
            mcurrenty = 1300
            Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
            mcurrentx = LeftMargin
            mXRow = 0
            Dim mxCol As Integer
            mxCol = 0
            Do While mXRow <> Grid.FixedRows
                mxCol = 0
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mRow))
                Do While mxCol <> Grid.Cols
                    If IIf(Grid.ColWidth(mxCol) = -1, 750, Grid.ColWidth(mxCol)) > 150 Then
                        Grid.Col = mxCol
                        Grid.Row = mXRow
                        mtext = Grid.TextMatrix(mXRow, mxCol)
                        mColWidth = IIf(Grid.ColWidth(mxCol) = -1, 750, Grid.ColWidth(mxCol))
                        Printer.Font = Grid.CellFontName
                        Printer.FontSize = Grid.CellFontSize
                        Printer.FontItalic = Grid.CellFontItalic
                        Printer.FontBold = True
                        Printer.CurrentY = mcurrenty + ((Grid.RowHeight(mXRow) - Printer.TextHeight(Trim(mtext))) / 2)
                        Printer.CurrentX = mcurrentx + ((mColWidth - Printer.TextWidth(mtext)) / 2)
                        Printer.Print mtext
                        mcurrentx = mcurrentx + IIf(Grid.ColWidth(mxCol) = -1, 750, Grid.ColWidth(mxCol))
                        Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + Grid.RowHeight(mXRow))
                    End If
                    mxCol = mxCol + 1
                Loop
              '  Printer.Zoom = 60
                mcurrentx = LeftMargin
                mcurrenty = mcurrenty + Grid.RowHeight(mXRow)
                Printer.Line (LeftMargin, mcurrenty)-(mTColWidth, mcurrenty)
                mXRow = mXRow + 1
            Loop
        End If
    Next
        Printer.CurrentY = mcurrenty + 100
        Printer.CurrentX = RepLeftMargin + 500
        Printer.FontBold = True
        Printer.FontSize = 8
        Printer.FontName = "Tahoma"
'        Printer.Print "PO NO : ______________________"
            
            
  If Dir(App.Path + "\GOLF.Inf") = "" Then
    'If InStr(1, mRepCode, "Salary") <> 0 Or InStr(1, mRepCode, "Bonus") <> 0 Then
        
        
        Printer.CurrentY = mcurrenty + 1000
        Printer.CurrentX = RepLeftMargin
        Printer.FontBold = True
        Printer.FontSize = 9
        Printer.FontName = "Verdana"
        Printer.Print "VEHICLE REQ. DATE : " + CStr(FindValue("Select F100  From AddonQP Where Branch = '" + gBranch + "' and Yearcode+type+prefix+srl in (Select Yearcode+type+prefix+srl From tmpQuote)"))
            
            Printer.CurrentY = mcurrenty + 2000 + 1000
            Printer.CurrentX = RepLeftMargin
            Printer.FontBold = True
            Printer.FontSize = 8
            Printer.FontName = "Verdana"
            Printer.Print "  ___________"
                    
            Printer.CurrentY = mcurrenty + 2000 + 1000
            Printer.CurrentX = RepLeftMargin + 3000
            Printer.FontBold = True
            Printer.FontSize = 8
            Printer.FontName = "Verdana"
            Printer.Print "___________"
            
            Printer.CurrentY = mcurrenty + 2000 + 1000
            Printer.CurrentX = RepLeftMargin + 6000
            Printer.FontBold = True
            Printer.FontSize = 8
            Printer.FontName = "Verdana"
            Printer.Print "___________"
            
            
            Printer.CurrentY = mcurrenty + 2000 + 1000
            Printer.CurrentX = RepLeftMargin + 9000
            Printer.FontBold = True
            Printer.FontSize = 8
            Printer.FontName = "Verdana"
            Printer.Print "___________"
            
            
            If gBranch <> "HO" Then
            
            Printer.CurrentY = mcurrenty + 2000 + 1000
            Printer.CurrentX = RepLeftMargin + 12000
            Printer.FontBold = True
            Printer.FontSize = 8
            Printer.FontName = "Verdana"
            Printer.Print "___________"
            
            End If
            
            
            '2
            Printer.CurrentY = mcurrenty + 2000 + 1300
            Printer.CurrentX = RepLeftMargin
            Printer.FontBold = True
            Printer.FontSize = 8
            Printer.FontName = "Verdana"
            Printer.Print "PREPARED BY"
                    
            Printer.CurrentY = mcurrenty + 2000 + 1300
            Printer.CurrentX = RepLeftMargin + 3000
            Printer.FontBold = True
            Printer.FontSize = 8
            Printer.FontName = "Verdana"
            Printer.Print "DIV. HEAD"
            
            Printer.CurrentY = mcurrenty + 2000 + 1500
            Printer.CurrentX = RepLeftMargin + 3000
            Printer.FontBold = True
            Printer.FontSize = 8
            Printer.FontName = "Verdana"
            Printer.Print "(COMM.,R.O.)"
            
            
            Printer.CurrentY = mcurrenty + 2000 + 1300
            Printer.CurrentX = RepLeftMargin + 6000
            Printer.FontBold = True
            Printer.FontSize = 8
            Printer.FontName = "Verdana"
            Printer.Print "DIRECTOR"
            
            Printer.CurrentY = mcurrenty + 2000 + 1500
            Printer.CurrentX = RepLeftMargin + 6000
            Printer.FontBold = True
            Printer.FontSize = 8
            Printer.FontName = "Verdana"
            Printer.Print "(COMM.,R.O.)"
            
            
            If gBranch = "HO" Then
                Printer.CurrentY = mcurrenty + 2000 + 1300
                Printer.CurrentX = RepLeftMargin + 9000
                Printer.FontBold = True
                Printer.FontSize = 8
                Printer.FontName = "Verdana"
                Printer.Print "     CEO/MD"
            Else
                Printer.CurrentY = mcurrenty + 2000 + 1300
                Printer.CurrentX = RepLeftMargin + 9000
                Printer.FontBold = True
                Printer.FontSize = 8
                Printer.FontName = "Verdana"
                Printer.Print "     D.S"
            End If
            If gBranch <> "HO" Then
                Printer.CurrentY = mcurrenty + 2000 + 1300
                Printer.CurrentX = RepLeftMargin + 12000
                Printer.FontBold = True
                Printer.FontSize = 8
                Printer.FontName = "Verdana"
                Printer.Print "     CEO"
            End If
            
    'Over
   'Else4
    
  'End If
 End If
    Printer.CurrentY = mScaleHeight - 150
    Printer.CurrentX = RepLeftMargin
    Printer.FontBold = True
    Printer.FontSize = 6
    Printer.FontName = "Verdana"
    
    'Printer.Print "T.fat                    " + mFooter
    
    Printer.CurrentY = mScaleHeight - 150
    Printer.CurrentX = RepLeftMargin + 800
    Printer.FontSize = 6
    Printer.FontName = "Verdana"
    'Printer.Line (mx, my)-(mx + mwidth, my + mheight), , B
    'Printer.Print "Email Generate From T.fat ERP"
    'Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
    Printer.EndDoc
End Function
Public Function GridPrintHeadingNoDatabase(mPageNo As Integer, gridrep As MSHFlexGrid, mTColWidth As Integer, mScaleWidth As Integer)
    Dim xleftmargin As Integer
    Dim xtopmargin As Integer, RepLeftMargin As Integer
    Dim my As Integer, reptopmargin As Integer
    Dim mx As Integer
    Dim gRepHeading1 As String, gRepHeading2 As String
    
    gRepHeading1 = "SURAJ LIMITED "
    gRepHeading2 = "TRANSPORT COMPARISION"
    RepLeftMargin = 250
    reptopmargin = 0
    mPageNo = mPageNo + 1
    mx = RepLeftMargin
    my = 100
    
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.FontName = "Tahoma"
    Printer.FontBold = True
    Printer.FontSize = 10
    Printer.FontBold = True
    my = my + 100
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Dim myFix As Integer
    myFix = my
    Dim mstr As String
    Call Printpicture(my, RepLeftMargin, 500, 2000, "SL.jpg", App.Path, "")
    Printer.CurrentX = RepLeftMargin + 2000
    
    
    
    my = my + 500
    Dim m As Integer
    
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    mstr = "SRL : " + CStr(FindValue("Select F003 From AddonQP Where Branch = '" + gBranch + "' and Yearcode+type+prefix+srl in (Select Yearcode+type+prefix+srl From tmpQuote)"))
    Printer.Print mstr
    
    m = TextWidth(gRepHeading2)
    Printer.CurrentX = mTColWidth - (m - 50)
    Printer.CurrentY = my
    Printer.FontSize = 9
    Printer.FontBold = True
    Printer.Print gRepHeading2
    Printer.FontSize = 9
    Printer.FontBold = False
    my = my + 350
    mstr = CStr(FindValue("Select F085 From AddonQP Where Branch = '" + gBranch + "' and Yearcode+type+prefix+srl in (Select Yearcode+type+prefix+srl From tmpQuote)"))
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.Print "OA NO. :  " + mstr
    
    mstr = "DATE : " + CStr(Format(mDocdatePrint, "DD/MM/YYYY")) + ""
    'm = TextWidth(mstr)
    Printer.CurrentX = mTColWidth - (m - 50)
    Printer.CurrentY = my
    Printer.Print mstr
    
    my = my + 300
    mstr = "PARTY NAME : " + CStr(FindValue("Select f086 From AddonQP Where Branch = '" + gBranch + "' and Yearcode+type+prefix+srl in (Select Yearcode+type+prefix+srl From tmpQuote)"))
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.Print mstr
    
    mstr = Replace(Gridquote.TextMatrix(0, 1), "Description   |  ", "")
    mstr = Trim(Replace(Gridquote.TextMatrix(0, 1), "|", ""))
    Printer.CurrentX = mTColWidth - (m - 50)
    Printer.CurrentY = my
    Printer.Print mstr
    
    my = my + 300
    mstr = "FROM : " + CStr(FindValue("Select F096 From AddonQP Where Branch = '" + gBranch + "' and Yearcode+type+prefix+srl in (Select Yearcode+type+prefix+srl From tmpQuote)"))
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.Print mstr
    
    mstr = "GROSS WEIGHT : " + CStr(FindValue("Select f088 From AddonQP Where Branch = '" + gBranch + "' and Yearcode+type+prefix+srl in (Select Yearcode+type+prefix+srl From tmpQuote)"))
    Printer.CurrentX = mTColWidth - (m - 50)
    Printer.CurrentY = my
    Printer.Print mstr
    
    my = my + 300
    mstr = "TO : " + CStr(FindValue("Select F097 From AddonQP Where Branch = '" + gBranch + "' and Yearcode+type+prefix+srl in (Select Yearcode+type+prefix+srl From tmpQuote)"))
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.Print mstr
    
    mstr = "LENGTH OF MATERIAL : " + CStr(FindValue("Select F095 From AddonQP Where Branch = '" + gBranch + "' and Yearcode+type+prefix+srl in (Select Yearcode+type+prefix+srl From tmpQuote)"))
    Printer.CurrentX = mTColWidth - (m - 50)
    Printer.CurrentY = my
    Printer.Print mstr
    
    my = my + 300
    mstr = "VEHICLE TYPE : " + CStr(FindValue("Select F087 From AddonQP Where Branch = '" + gBranch + "' and Yearcode+type+prefix+srl in (Select Yearcode+type+prefix+srl From tmpQuote)"))
    Printer.CurrentX = RepLeftMargin
    Printer.CurrentY = my
    Printer.Print mstr
    
    mstr = "NO. OF BOX/BUNDLE : " + CStr(FindValue("Select f084 From AddonQP Where Branch = '" + gBranch + "' and Yearcode+type+prefix+srl in (Select Yearcode+type+prefix+srl From tmpQuote)"))
    Printer.CurrentX = mTColWidth - (m - 50)
    Printer.CurrentY = my
    Printer.Print mstr
    
End Function

Public Function FitInHeight(mRepCode As String, Grid As MSHFlexGrid)
    Dim i As Integer, n As Integer
    Dim rsReport As New ADODB.Recordset
    Dim rsData As New ADODB.Recordset
    Dim mCol As Integer
    Dim mheading As Integer
    Dim msqlstr1 As String
    Dim mdataval As String
    Grid.Visible = True
    i = 2
    mCol = 0
    Dim mbodynarrheight As Integer
    'rsReport.CursorLocation = adUseClient
   ' rsReport.Open "Select * from " + gDataBaseGen + ".Dbo.TfatSearch  where Code='" + mRepCode + "' order by Sno", cnndata, adOpenStatic, adLockReadOnly, adCmdText
    i = 1
    For i = Grid.FixedRows To Grid.Rows - 1
     '   rsReport.MoveFirst
        mCol = 0
      '  Do While Not rsReport.EOF
            mCol = mCol + 1
            Grid.Col = mCol
            Grid.Row = i
            If rsReport.Fields("FitToHeight") = True Then
                Dim mtext As String
                Dim mWidth As Integer
                mbodynarrheight = 0
                mWidth = Grid.ColWidth(mCol)
                mtext = Grid.TextMatrix(i, mCol)
                Grid.Row = i
                Grid.Col = mCol
                Printer.FontName = Grid.CellFontName
                Printer.FontSize = Grid.CellFontSize + 1
                If Printer.TextWidth(mtext) > mWidth And InStr(1, mtext, " ") > 0 Then
                    Dim mstr As String
                    Dim mstr1 As String
                    Dim mline As String
                    Dim mPos As Integer
                    Dim mx1 As Integer, mx As Integer
                    Dim mLen As Integer
                    mstr = mtext
                    mLen = Len(mtext)
                    mline = ""
                    Do While mLen <> 0
                        mPos = InStr(1, mstr, " ")
                        mx1 = InStr(1, mstr, Chr(10))
                        If mx1 <> 0 And mx1 < mPos Then mbodynarrheight = mbodynarrheight + 250
                        If mPos <> 0 Then
                            mstr1 = Mid(mstr, 1, mPos)
                            If mPos = Len(mstr) Then
                                mstr = ""
                                mLen = 0
                            End If
                        Else
                            mPos = Len(mstr)
                            mstr1 = Mid(mstr, 1, mPos)
                            mLen = 0
                        End If
                        If mx1 = 0 And mPos = 0 Then mLen = 0
                        If mbodynarrheight > 32000 Then Exit Do
                        If (Printer.TextWidth(mline) + Printer.TextWidth(mstr1)) > mWidth Then
                            Printer.CurrentX = mx
                            mbodynarrheight = mbodynarrheight + 250
                            mline = ""
                        End If
                        mline = mline + mstr1
                        If (mLen - Len(mstr1)) <> 0 Then
                            mstr = Mid(mstr, mPos + 1, Len(mstr))
                        End If
                        If mLen = 0 Then
                            Printer.CurrentX = mx
                            mbodynarrheight = mbodynarrheight + 250
                        End If
                    Loop
                    Grid.Row = i
                    Grid.Col = mCol
                    If Grid.MergeCol(mCol) = False Then
                        If Grid.RowHeight(i) < mbodynarrheight Then Grid.RowHeight(i) = mbodynarrheight
                    Else
                        If Grid.TextMatrix(i - 1, mCol) <> Grid.TextMatrix(i, mCol) Then
                            If Grid.RowHeight(i) < mbodynarrheight Then Grid.RowHeight(i) = mbodynarrheight
                        End If
                    End If
                End If
            End If
    Next
    Grid.Visible = True
End Function

Public Function GridPrintRowHeight(mRow As Integer, mCol As Integer, mtext As String, mWidth As Integer, mcurx As Integer, mcury As Integer)
       If Printer.TextWidth(mtext) > mWidth Then
          Dim mstr As String
          Dim mstr1 As String
          Dim mline As String
          Dim mPos As Integer
          Dim mx1 As Integer, mbodynarrheight As Integer
          Dim mfindmx1 As Boolean
          Dim mLen As Integer
          mbodynarrheight = 0
          mstr = mtext
          mLen = Len(mtext)
          mline = ""
          mfindmx1 = False
          Do While mLen <> 0
             mPos = InStr(1, mstr, " ")
             mx1 = InStr(1, mstr, Chr(10))
             If mx1 <> 0 And mx1 < mPos Then
                mstr1 = Mid(mstr, 1, mx1 - 2)
                mPos = mx1
                mfindmx1 = True
             Else
                mfindmx1 = False
                If mPos <> 0 Then
                   mstr1 = Mid(mstr, 1, mPos)
                   If mPos = Len(mstr) Then
                      mstr = ""
                      mLen = 0
                   End If
                Else
                   mPos = Len(mstr)
                   mstr1 = Mid(mstr, 1, Len(mstr))
                   mstr = ""
                   mLen = 0
                End If
             End If
             If mPos = 0 Then mLen = 0
             If mfindmx1 = True Then
                mline = mline + mstr1
                Printer.CurrentX = mcurx
                mbodynarrheight = mbodynarrheight + 250
                mline = ""
                mstr1 = ""
             ElseIf (Printer.TextWidth(mline) + Printer.TextWidth(mstr1)) > mWidth Then
                Printer.CurrentX = mcurx
                Printer.Print mline
                mbodynarrheight = mbodynarrheight + 260
                mline = ""
             End If
             
             mline = mline + mstr1
             
             If (mLen - Len(mstr1)) <> 0 Then
                mstr = Mid(mstr, mPos + 1, Len(mstr))
             End If
             
             If mLen = 0 Then
                Printer.CurrentX = mcurx
                Printer.Print mline
                mbodynarrheight = mbodynarrheight + 260
             End If
          Loop
       End If
End Function
Public Function GetSnoIncrease(mSno As String, mLength As Integer, Optional mtable As String = "", Optional mField As String = "", Optional mCond As String = "", Optional mSkipLengthFill As Boolean = False)
    If mtable = "" Then
        mSno = CStr(Val(mSno) + 1)
    Else
        mSno = CStr(Val(FindData(mtable, "IsNull(Max(Cast(" + mField + " as int)),0)", mCond)) + 1)
    End If
    If Len(mSno) < mLength And mSkipLengthFill = False Then
        mSno = Replace(Space(mLength - Len(mSno)), " ", "0") + mSno
    End If
    GetSnoIncrease = mSno
End Function
Public Function FindData(mtable As String, mField As String, Optional mCond As String = "", Optional mdatatype As String = "T", Optional msqlstr As String = "", Optional mTSGeneral As Boolean = False)
    On Error GoTo mError
    If mdatatype = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mtable = "TSGeneral.Dbo." + mtable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(msqlstr <> "", msqlstr, "Select " + mField + " From " + mtable + IIf(mCond <> "", " Where " + mCond, "")), cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
mError:
    If Err.Number <> 0 Then MsgBox Err.Description
End Function

Public Function Printpicture(mtop As Integer, mleft As Integer, mHeight As Integer, mWidth As Integer, mfldtext As String, mdatapath As String, mfldcond As String)
    FrmDesktop.ImagePicture.Picture = LoadPicture(mdatapath + "\" + mfldtext)
    Printer.PaintPicture FrmDesktop.ImagePicture.Picture, mleft, mtop, mWidth, mHeight
    FrmDesktop.Hide
End Function

Private Sub Form_Unload(Cancel As Integer)
    Unload frmpickdata
    Unload FrmPrintRep
    Unload FrmDesktop
    Unload FrmReport
End Sub

