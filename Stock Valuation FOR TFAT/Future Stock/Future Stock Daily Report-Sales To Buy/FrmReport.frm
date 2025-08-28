VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmReport 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Report"
   ClientHeight    =   8925
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   14145
   LinkTopic       =   "Form1"
   ScaleHeight     =   8925
   ScaleWidth      =   14145
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton CmdSave 
      Caption         =   "SAVE"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1560
      TabIndex        =   8
      Top             =   8280
      Width           =   1335
   End
   Begin VB.CommandButton CmdDelete 
      Caption         =   "DELETE"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   240
      TabIndex        =   7
      Top             =   8280
      Width           =   1335
   End
   Begin VB.CommandButton Command3 
      Caption         =   "TXT SELL"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11880
      TabIndex        =   6
      Top             =   8280
      Width           =   1335
   End
   Begin VB.CommandButton CmdTxt 
      Caption         =   "TXT BUY"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   10560
      TabIndex        =   5
      Top             =   8280
      Width           =   1335
   End
   Begin VB.TextBox TxtValue 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   720
      TabIndex        =   3
      Top             =   6720
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Excel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   9240
      TabIndex        =   2
      Top             =   8280
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Print"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7920
      TabIndex        =   0
      Top             =   8280
      Width           =   1335
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   6375
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   13935
      _ExtentX        =   24580
      _ExtentY        =   11245
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   375
      BackColorFixed  =   16761024
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      ScrollTrack     =   -1  'True
      FocusRect       =   2
      GridLines       =   2
      MergeCells      =   1
      AllowUserResizing=   3
      Appearance      =   0
      RowSizingMode   =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Cambria"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton CmdRefresh 
      Caption         =   "Refresh"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6600
      TabIndex        =   4
      Top             =   8280
      Visible         =   0   'False
      Width           =   1335
   End
End
Attribute VB_Name = "FrmReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 
Private Sub CmdDelete_Click()
    If Grid.Rows = 2 And Grid.TextMatrix(1, 2) = "" Then Exit Sub
    If Grid.TextMatrix(Grid.RowSel, 2) <> "" Then
        cnnData.Execute "Delete From Tmpstkval1 Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
        CmdRefresh_Click
    End If
End Sub

Private Sub CmdRefresh_Click()
    Dim rsstock As New ADODB.Recordset
    FrmReport.Grid.Tag = "Future Stock Report"
       rsstock.Open "Select Row_Number() Over (Order By PL,Code) as SrNo,* From TmpStkVal1 Order By PL", cnnData, adOpenStatic, adLockReadOnly
        If rsstock.EOF <> True Then
            Set FrmReport.Grid.DataSource = rsstock
        End If
        rsstock.Close
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        mrow = FrmReport.Grid.Rows - 1
        FrmReport.Grid.TextMatrix(mrow, 12) = findvalue("Select isnull(sum(Samt),0) from TmpStkVal1")
        FrmReport.Grid.TextMatrix(mrow, 14) = findvalue("Select isnull(sum(GL),0) from TmpStkVal1")
        Dim mCalper As Double
        If Val(FrmReport.Grid.TextMatrix(mrow, 14)) <> 0 Then
            mCalper = Round((Val(FrmReport.Grid.TextMatrix(mrow, 14)) * 100) / Val(FrmReport.Grid.TextMatrix(mrow, 12)), 2)
        End If
        FrmReport.Grid.TextMatrix(mrow, 15) = mCalper
        
    For n = 1 To FrmReport.Grid.Cols - 1
        FrmReport.Grid.Col = n
        FrmReport.Grid.Row = mrow
        FrmReport.Grid.CellFontBold = True
        FrmReport.Grid.CellBackColor = &HFFC0C0
    Next
        
    FrmReport.Grid.ColWidth(0) = 0
    FrmReport.Grid.TextMatrix(0, 1) = "Sr.No."
    FrmReport.Grid.TextMatrix(0, 2) = "Symbol"
    FrmReport.Grid.TextMatrix(0, 3) = "Ser/Exp"
    FrmReport.Grid.TextMatrix(0, 4) = "Buy Qty"
    FrmReport.Grid.TextMatrix(0, 5) = "Buy Per"
    FrmReport.Grid.TextMatrix(0, 6) = "Buy Rate"
    FrmReport.Grid.TextMatrix(0, 7) = "Buy Value"
    FrmReport.Grid.TextMatrix(0, 8) = "Sell Qty"
    FrmReport.Grid.TextMatrix(0, 9) = "Sell Avg."
    FrmReport.Grid.TextMatrix(0, 10) = "Last Sell Avg."
    FrmReport.Grid.TextMatrix(0, 11) = "New Rate"
    FrmReport.Grid.TextMatrix(0, 12) = "Sell Value"
    FrmReport.Grid.TextMatrix(0, 13) = "Close"
    FrmReport.Grid.TextMatrix(0, 14) = "MTM G/L"
    FrmReport.Grid.TextMatrix(0, 15) = "P/L (%)"
        
        FrmReport.Grid.ColWidth(0) = 0
      '  Grid.Enabled = True
            

End Sub

Private Sub CmdSave_Click()
    Dim mString As String
    If findvalue("Select Docdate From TmpSelltoBuy Where Docdate = '" + Format(frmStockVal.EndDate.Value, "DD-MMM-YYYY") + "'") = "" Then
            mString = "Insert into TmpSelltoBuy Select Code,ExpDate,BuyQty,BuyPer,BuyRate,BuyAmt,SQty,SRate,SRateAvg,mRate,SAmt,Clos,GL,PL,'" + Format(frmStockVal.EndDate.Value, "DD-MMM-YYYY") + "' From TmpStkVal1"
            cnnData.Execute mString
    Else
            cnnData.Execute "Delete From TmpSelltoBuy Where Docdate = '" + Format(frmStockVal.EndDate.Value, "DD-MMM-YYYY") + "'"
            mString = "Insert into TmpSelltoBuy Select Code,ExpDate,BuyQty,BuyPer,BuyRate,BuyAmt,SQty,SRate,SRateAvg,mRate,SAmt,Clos,GL,PL,'" + Format(frmStockVal.EndDate.Value, "DD-MMM-YYYY") + "' From TmpStkVal1"
            cnnData.Execute mString
    End If
End Sub
Private Sub CmdTxt_Click()
    Dim i As Integer, mStr As String, mSr As String
    Open "C:\BuyFuture.txt" For Output As #1  'open file for input'
    For i = 1 To Grid.Rows - 1
        If Grid.TextMatrix(i, 2) <> "" Then
            Dim mDec As String, mDecnew As Double, mCalrate As String
            mCalrate = Grid.TextMatrix(i, 6)
            mDec = Round(mCalrate - Int(mCalrate), 2)
            If Val(mDec) = 0 Then
                mCalrate = mCalrate + ".00"
            End If
            If mDec <> 0 Then
            If Len(Mid(mDec, InStr(1, mDec, "."), Len(mDec) - InStr(1, mDec, "."))) = 1 Then
                mCalrate = mCalrate + "0"
            End If
            End If


            mStr = "NSE,FUTSTK,"
            mStr = mStr + Grid.TextMatrix(i, 2) + ",,"
            If Grid.TextMatrix(i, 3) = "" Then
                mStr = mStr + ""
            Else
                mStr = mStr + Format(Grid.TextMatrix(i, 3), "DDMMMYYYY")
            End If
            mStr = mStr + ",,,CarryForward,BUY,RL,"
            mStr = mStr + Grid.TextMatrix(i, 4)
            mStr = mStr + "," + mCalrate
            mStr = mStr + ",,,DAY,,NOCOL,"
            Print #1, mStr
        End If
    Next
        Dim ms As String
'        ms = Chr(34)
'        mStr = "    <TALLYMESSAGE xmlns:UDF="
'        mStr = mStr + "" + ms + "TallyUDF" + ms + ">"
'        Print #1, mStr
'        mStr = "        <VOUCHER VCHTYPE=" + ms + "Ashram Road Sales" + ms + "   ACTION=" + ms + "Create" + ms + ">"
'        Print #1, mStr
'        mStr = "         <DATE>20150331</DATE>"
'        Print #1, mStr
'        mStr = "         <VOUCHERTYPENAME>Ashram Road Sales</VOUCHERTYPENAME>"
'        Print #1, mStr
'        mStr = "         <VOUCHERNUMBER>000001</VOUCHERNUMBER>"
'        Print #1, mStr
'        mStr = "         <REFERENCE>1</REFERENCE>"
'        Print #1, mStr
'        mStr = "         <PARTYLEDGERNAME>100 Drive In Road Karnavati Realty Society</PARTYLEDGERNAME>"
'        Print #1, mStr
'        mStr = "         <PARTYNAME>100 Drive In Road Karnavati Realty Society</PARTYNAME>"
'        Print #1, mStr
'        mStr = "         <BASICBASEPARTYNAME>100 Drive In Road Karnavati Realty Society</BASICBASEPARTYNAME>"
'        Print #1, mStr
        
        Close #1
        MsgBox "Txt Generated at C:\BuyFuture.txt", vbOKOnly + vbInformation
End Sub

Private Sub Command1_Click()
    FrmPrintRep.Show vbModal
    If FrmPrintRep.Tag <> "" Then GridPrint Grid
    Unload FrmPrintRep
End Sub

Private Sub Command2_Click()
     Dim Excel As Excel.Application, workbook As workbook, wsheet As Worksheet, mFactor As Currency, mrow As Integer, mCol As Integer
    Set Excel = New Excel.Application
    Set workbook = Excel.Workbooks.Add
    Set wsheet = workbook.ActiveSheet
    With wsheet.Rows
        mrow = 3
        Dim n As Integer, i As Integer
        For i = 0 To Grid.Rows - 1
            mCol = 1
            For n = Grid.FixedCols To Grid.Cols - 1
                If IIf(Grid.ColWidth(n) < 0, 1000, Grid.ColWidth(n)) > 50 Then
                    .Cells(mrow, mCol) = Grid.TextMatrix(i, n)
                    mCol = mCol + 1
                End If
            Next
            mrow = mrow + 1
        Next
        wsheet.Columns("A:Z").AutoFit
    End With
    Me.MousePointer = vbDefault
    Excel.Visible = True
End Sub
Private Sub Command3_Click()
    Dim i As Integer, mStr As String, mSr As String
    Open "C:\SELLFuture.txt" For Output As #1  'open file for input'
    For i = 1 To Grid.Rows - 1
        If Grid.TextMatrix(i, 2) <> "" Then
            Dim mDec As String, mDecnew As Double, mCalrate As String
            mCalrate = Grid.TextMatrix(i, 13)
            mDec = Round(mCalrate - Int(mCalrate), 2)
            If Val(mDec) = 0 Then
                mCalrate = mCalrate + ".00"
            End If
            If mDec <> 0 Then
            If Len(Mid(mDec, InStr(1, mDec, "."), Len(mDec) - InStr(1, mDec, "."))) = 1 Then
                mCalrate = mCalrate + "0"
            End If
            End If
            mStr = "NSE,FUTSTK,"
            mStr = mStr + Grid.TextMatrix(i, 2) + ",,"
            If Grid.TextMatrix(i, 3) = "" Then
                mStr = mStr + ""
            Else
                mStr = mStr + Format(Grid.TextMatrix(i, 3), "DDMMMYYYY")
            End If
            mStr = mStr + ",,,CarryForward,SELL,RL,"
            mStr = mStr + Grid.TextMatrix(i, 8)
            mStr = mStr + "," + mCalrate
            mStr = mStr + ",,,DAY,,NOCOL,"
            
        Print #1, mStr
        End If
    Next
    Close #1
    MsgBox "Txt Generated at C:\SELLFuture.txt", vbOKOnly + vbInformation
End Sub

Private Sub Grid_DblClick()
    Dim mrow As Integer, mCol As Integer
    mrow = Grid.RowSel
    mCol = Grid.ColSel
    Grid.Col = mCol
    Grid.Row = mrow
    If mCol = 5 Or mCol = 8 Or mCol = 11 Then
        TxtValue.Text = ""
        If Grid.TextMatrix(Grid.RowSel, Grid.ColSel) <> "" Then TxtValue.Text = Grid.TextMatrix(mrow, mCol)
        TxtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth
        TxtValue.Visible = True
        TxtValue.SetFocus
    End If

End Sub

Private Sub TxtValue_Click()
    'TxtValue.Text = Grid.TextMatrix(Grid.RowSel, Grid.ColSel)
End Sub

Private Sub TxtValue_KeyDown(KeyCode As Integer, Shift As Integer)
        Dim mrow As Integer
        If KeyCode = 13 Then
             If TxtValue.Text <> "" Then
                    TxtValue.Visible = False
                    Grid.TextMatrix(Grid.RowSel, Grid.ColSel) = Val(TxtValue.Text)
                    If Val(TxtValue.Text) <> 0 Then
                        Dim mqty As Double
                        Dim mBuyQty As Double, mBuyPer As Double, mBuyAmt As Double, mBuyRate As String
                        Dim mGL As Double, mPL As Double
                        Dim PurchaseRate As String
                        If Grid.ColSel = 5 Then
                                'mBuyQty = mqty
                                'mBuyPer = Val(TxtValue.Text)
        '                        mBuyRate = Round(PurChaseRate * 5 / 100, 2)
        '                        mBuyRate = Round(PurChaseRate - mBuyRate, 2)
        '                        mBuyAmt = mBuyQty * mBuyRate
                                 PurchaseRate = Grid.TextMatrix(Grid.RowSel, 9)
                                 mClose = Grid.TextMatrix(Grid.RowSel, 13)
                                 mPL = Round(Val((Round(PurchaseRate, 2) - Val(mClose)) / PurchaseRate) * 100, 2)
        '                        mGL = Round(mqty * Val(PurChaseRate), 2) - Round(mqty * Val(mClose), 2)
                            
                                cnnData.Execute "Update TmpStkVal1 Set BuyPer = " & Val(Grid.TextMatrix(Grid.RowSel, Grid.ColSel)) & " Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                cnnData.Execute "Update TmpStkVal1 Set BuyRate = Round(SRate,2) - Round(Srate*" & Val(Grid.TextMatrix(Grid.RowSel, Grid.ColSel)) & "/100,2) Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                cnnData.Execute "Update TmpStkVal1 Set BuyAmt = Round(BuyQty*BuyRate,2) Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                cnnData.Execute "Update TmpStkVal1 Set GL = Round(SQty*SRate,2)-Round(SQty*Clos,2) Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                cnnData.Execute "Update TmpStkVal1 Set PL = " & mPL & " Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                        ElseIf Grid.ColSel = 11 Then
                                mqty = Grid.TextMatrix(Grid.RowSel, 8)
                                mBuyQty = mqty
                                mBuyPer = Val(Grid.TextMatrix(Grid.RowSel, 5))
                                Dim mCalrate As Double, mrate As String
                                mrate = TxtValue.Text
                                mCalrate = Grid.TextMatrix(Grid.RowSel, 10) + Round(mrate, 2)
                                mCalrate = Round(mCalrate / 2, 2)
                                'mCalRate = mRate
                                Dim mDec As String, mDecnew As Double
                                'mDec = Round(mCalrate - Int(mCalrate), 2)
'                                If Right(mDec, 1) < 5 Then
'                                    mDecnew = 5 - Right(mDec, 1)
'                                    mDecnew = Round(mDecnew / 100, 2)
'                                    Dim mActdec As String
'                                    mActdec = Round(Val(Round(Grid.TextMatrix(Grid.RowSel, 10), 0)) - Val(Round(Grid.TextMatrix(Grid.RowSel, 10), 2)), 2)
'                                    If mActdec = 0 Then
'                                    If Val(mDecnew) < 0.05 Then
'                                        Dim mDecDiff As String
'                                        mDecDiff = 0.05 - mDecnew
'                                        mDecnew = mDecnew + mDecDiff
'                                    End If
'                                    End If
'                                    PurchaseRate = Round(mCalrate + mDecnew, 2)
'                                Else
'                                    mDecnew = 10 - Right(mDec, 1)
'                                    mDecnew = Round(mDecnew / 10, 2)
'                                    PurchaseRate = FormatNumber(Round(mCalrate + mDecnew, 0), 2)
'                                End If
                                mDec = Round(mCalrate - Int(mCalrate), 2)
                                If mDec <> 0 Then
                                    If Len(Mid(mDec, InStr(1, mDec, "."), Len(mDec) - 1)) > 2 Then
                                        If Right(mDec, 1) < 5 Then
                                            mDecnew = Right(mDec, 1)
                                            mDecnew = 0.5 - (mDecnew / 10)
                                            mDecnew = mDecnew / 10
                                            PurchaseRate = Round(Val(mCalrate) + Val(mDecnew), 2)
                                        Else
                                            mDecnew = (Right(mDec, 1))
                                            mDecnew = 10 - mDecnew
                                            mDecnew = mDecnew / 100
                                            PurchaseRate = Round(Val(mCalrate) + Val(mDecnew), 2)
                                        End If
                                    Else
                                        PurchaseRate = mCalrate + "0"
                                    End If
                                Else
                                    PurchaseRate = mCalrate + "0"
                                End If
                                mBuyRate = Round(PurchaseRate * mBuyPer / 100, 2)
                                mBuyRate = Round(PurchaseRate - mBuyRate, 2)
                                mDec = Round(mBuyRate - Int(mBuyRate), 2)
'                                If Right(mDec, 1) <= 5 Then
'                                    mDecnew = 5 - Right(mDec, 1)
'                                    mDecnew = Round(mDecnew / 100, 2)
'                                    mActdec = Round(Val(Round(mBuyRate, 0)) - Val(Round(mBuyRate, 2)), 2)
'                                    If mActdec = 0 Then
'                                        If Val(mDecnew) < 0.05 Then
'                                            'Dim mDecDiff As String
'                                            mDecDiff = 0.05 - mDecnew
'                                            mDecnew = mDecnew + mDecDiff
'                                        End If
'                                    End If
'                                    mBuyRate = Round(mBuyRate + mDecnew, 2)
'                                Else
'                                    mDecnew = 10 - Right(mDec, 1)
'                                    mDecnew = Round(mDecnew / 10, 2)
'                                    mBuyRate = FormatNumber(Round(mBuyRate + mDecnew, 0), 2)
'                                End If
                                'x = Fix((mBuyRate * 1.05) * 100) / 100
                                'mBuyRate = Round(x, 2)
                                mDec = Round(mBuyRate - Int(mBuyRate), 2)
                                If mDec <> 0 Then
                                If Len(Mid(mDec, InStr(1, mDec, "."), Len(mDec) - 1)) > 2 Then
                                    If Right(mDec, 1) < 5 Then
                                        mDecnew = Right(mDec, 1)
                                        mDecnew = 0.5 - (mDecnew / 10)
                                        mDecnew = mDecnew / 10
                                        mBuyRate = Round(Val(mBuyRate) + Val(mDecnew), 2)
                                    Else
                                        mDecnew = (Right(mDec, 1))
                                        mDecnew = 10 - mDecnew
                                        mDecnew = mDecnew / 100
                                        mBuyRate = Round(Val(mBuyRate) + Val(mDecnew), 2)
                                    End If
                                 Else
                                    mBuyRate = mBuyRate + "0"
                                 End If
                                 Else
                                    mBuyRate = mBuyRate
                                 End If
                                 
                                mBuyAmt = mBuyQty * mBuyRate
                                mClose = Grid.TextMatrix(Grid.RowSel, 13)
                                mPL = Round(Val((Round(PurchaseRate, 2) - Val(mClose)) / PurchaseRate) * 100, 2)
                                mGL = Round(mqty * Val(PurchaseRate), 2) - Round(mqty * Val(mClose), 2)
                                
                                cnnData.Execute "Update TmpStkVal1 Set SQty = " & Val(Round(mqty, 2)) & ",sRate=" & Val(Round(PurchaseRate, 2)) & ",mRate = " & Val(Round(mrate, 2)) & ", BuyRate = " & Val(Round(mBuyRate, 2)) & ",BuyAmt = " & Val(Round(mBuyAmt, 2)) & ",BuyQty=" & Val(Round(mBuyQty, 2)) & " Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                cnnData.Execute "Update TmpStkVal1 Set SAmt = Round(Sqty*SRate,2) Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                cnnData.Execute "Update TmpStkVal1 Set GL = Round(SQty*SRate,2)-Round(SQty*Clos,2) Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                cnnData.Execute "Update TmpStkVal1 Set PL = " & mPL & " Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                        ElseIf Grid.ColSel = 8 Then
                                mqty = Val(TxtValue.Text)
                                mBuyQty = mqty
                                mBuyPer = Val(Grid.TextMatrix(Grid.RowSel, 5))
                               ' Dim mCalRate As Double, mRate As Double
                                If Val(Grid.TextMatrix(Grid.RowSel, 11)) <> 0 Then
                                    mrate = Val(Round((Grid.TextMatrix(Grid.RowSel, 11)), 2))
                                Else
                                    mrate = Round(Grid.TextMatrix(Grid.RowSel, 9), 2)
                                End If
                                If Val(Grid.TextMatrix(Grid.RowSel, 11)) <> 0 Then
                                    mCalrate = Grid.TextMatrix(Grid.RowSel, 10) + Val(mrate)
                                    mCalrate = Round(mCalrate / 2, 2)
                                Else
                                    mCalrate = Round(Grid.TextMatrix(Grid.RowSel, 9), 2)
                                End If
                                
                                'PurchaseRate = mCalrate
'                                mDec = Round(mCalrate - Int(mCalrate), 2)
'                                If Right(mDec, 1) <= 5 Then
'                                    mDecnew = 5 - Right(mDec, 1)
'                                    mDecnew = Round(mDecnew / 100, 2)
'                                    PurchaseRate = Round(mCalrate + mDecnew, 2)
'                                Else
'                                    mDecnew = 10 - Right(mDec, 1)
'                                    mDecnew = Round(mDecnew / 10, 2)
'                                    PurchaseRate = FormatNumber(Round(mCalrate + mDecnew, 0), 2)
'                                End If
                                mDec = Round(mCalrate - Int(mCalrate), 2)
                                
                                If mDec <> 0 Then
                                    If Len(Mid(mDec, InStr(1, mDec, "."), Len(mDec) - 1)) > 2 Then
                                        If Right(mDec, 1) < 5 Then
                                            mDecnew = Right(mDec, 1)
                                            mDecnew = 0.5 - (mDecnew / 10)
                                            mDecnew = mDecnew / 10
                                            PurchaseRate = Round(mCalrate + mDecnew, 2)
                                        Else
                                            mDecnew = (Right(mDec, 1))
                                            mDecnew = 10 - mDecnew
                                            mDecnew = mDecnew / 100
                                            PurchaseRate = Round(mCalrate + mDecnew, 2)
                                        End If
                                    Else
                                        PurchaseRate = mCalrate + "0"
                                    End If
                                Else
                                    PurchaseRate = Round(mCalrate, 2)
                                End If
                                mBuyRate = Round(PurchaseRate * mBuyPer / 100, 2)
                                mBuyRate = Round(PurchaseRate - mBuyRate, 2)
                                
                                mDec = Round(mBuyRate - Int(mBuyRate), 2)
                                If mDec <> 0 Then
                                    If Len(Mid(mDec, InStr(1, mDec, "."), Len(mDec) - 1)) > 2 Then
                                    If Right(mDec, 1) < 5 Then
                                        mDecnew = Right(mDec, 1)
                                        mDecnew = 0.5 - (mDecnew / 10)
                                        mDecnew = mDecnew / 10
                                        mBuyRate = Round(mBuyRate + mDecnew, 2)
                                    Else
                                        mDecnew = (Right(mDec, 1))
                                        mDecnew = 10 - mDecnew
                                        mDecnew = mDecnew / 100
                                        mBuyRate = Round(mBuyRate + mDecnew, 2)
                                    End If
                                    Else
                                        mBuyRate = mBuyRate + "0"
                                    End If
                                Else
                                    mBuyRate = mBuyRate
                                End If
                                mBuyAmt = mBuyQty * mBuyRate
                                mClose = Grid.TextMatrix(Grid.RowSel, 13)
                                mPL = Round(Val((Round(PurchaseRate, 2) - Val(mClose)) / PurchaseRate) * 100, 2)
                                mGL = Round(mqty * Val(PurchaseRate), 2) - Round(mqty * Val(mClose), 2)
                                
                                cnnData.Execute "Update TmpStkVal1 Set SQty = " & mqty & ",sRate=" & Val(Round(PurchaseRate, 2)) & ",mRate = " & Val(Round(mrate, 2)) & ", BuyRate = " & Val(Round(mBuyRate, 2)) & ",BuyAmt = " & Val(Round(mBuyAmt, 2)) & ",BuyQty=" & Val(Round(mBuyQty, 2)) & " Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                cnnData.Execute "Update TmpStkVal1 Set SAmt = Round(Sqty*SRate,2) Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                cnnData.Execute "Update TmpStkVal1 Set GL = Round(SQty*SRate,2)-Round(SQty*Clos,2) Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                cnnData.Execute "Update TmpStkVal1 Set PL = " & mPL & " Where Code = '" + Grid.TextMatrix(Grid.RowSel, 2) + "'"
                                
                        End If
                    End If
                    Grid.Row = Grid.RowSel
                    mCol = 1
                    Grid.ColSel = 1
                    CmdRefresh_Click
                    Grid.SetFocus
             Else
                    TxtValue.Visible = False
                    mCol = 1
                    Grid.RowSel = mrow
                    Grid.ColSel = 1
                    Grid.Col = 1
                    Grid.Row = mrow
            End If
       End If
End Sub
