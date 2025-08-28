VERSION 5.00
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmTDS 
   BackColor       =   &H00AED0BB&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "TDS Register..."
   ClientHeight    =   4245
   ClientLeft      =   4800
   ClientTop       =   3015
   ClientWidth     =   8985
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "FrmTDS.frx":0000
   ScaleHeight     =   4245
   ScaleWidth      =   8985
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CmbChallan 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   5640
      TabIndex        =   6
      Top             =   1440
      Width           =   2295
   End
   Begin ProjetXPButton.XPButton CmdGenerate 
      DragIcon        =   "FrmTDS.frx":3FE6
      Height          =   495
      Left            =   7200
      TabIndex        =   0
      Top             =   3600
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   873
      State           =   2
      Enabled         =   0   'False
      Caption         =   "&Generate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComCtl2.DTPicker DTPStart 
      Height          =   330
      Left            =   5400
      TabIndex        =   9
      Top             =   3000
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   102432769
      CurrentDate     =   40355
   End
   Begin MSComCtl2.DTPicker DTPEnd 
      Height          =   330
      Left            =   7560
      TabIndex        =   10
      Top             =   3000
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   102432769
      CurrentDate     =   40355
   End
   Begin MSForms.Label lblqrt 
      Height          =   240
      Left            =   4440
      TabIndex        =   14
      Top             =   1440
      Visible         =   0   'False
      Width           =   735
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Quarter"
      Size            =   "1296;423"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label lblchln 
      Height          =   240
      Left            =   4440
      TabIndex        =   13
      Top             =   1440
      Visible         =   0   'False
      Width           =   1335
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Challan No."
      Size            =   "2355;423"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label Lblfromdate 
      Height          =   255
      Left            =   4440
      TabIndex        =   12
      Top             =   3050
      Visible         =   0   'False
      Width           =   975
      BackColor       =   16777215
      VariousPropertyBits=   8388627
      Caption         =   "From Date"
      Size            =   "1720;450"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label LblToDate 
      Height          =   255
      Left            =   6840
      TabIndex        =   11
      Top             =   3050
      Visible         =   0   'False
      Width           =   855
      BackColor       =   16777215
      VariousPropertyBits=   8388627
      Caption         =   "To Date"
      Size            =   "1508;450"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00404040&
      X1              =   5640
      X2              =   7680
      Y1              =   480
      Y2              =   480
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "TDS Register"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   360
      Left            =   5640
      TabIndex        =   8
      Top             =   120
      Width           =   1980
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00808080&
      X1              =   4320
      X2              =   4320
      Y1              =   120
      Y2              =   4080
   End
   Begin MSForms.OptionButton OBJForm26Q 
      Height          =   330
      Left            =   4560
      TabIndex        =   7
      Top             =   2040
      Width           =   5205
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "9181;582"
      Value           =   "0"
      Caption         =   "FORM NO. 26 Q (ANNEXURE - 1)"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin VB.Shape Shape1 
      Height          =   975
      Left            =   4440
      Top             =   1920
      Width           =   4455
   End
   Begin MSForms.OptionButton OBJAnnexure 
      Height          =   330
      Left            =   4560
      TabIndex        =   5
      Top             =   2400
      Width           =   5205
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "9181;582"
      Value           =   "0"
      Caption         =   "ANNEXURE-DEDUCTEE WISE BREAK-UP OF TDS"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.ComboBox CmbComp 
      Height          =   300
      Left            =   5640
      TabIndex        =   4
      Top             =   720
      Width           =   3135
      VariousPropertyBits=   746604571
      BackColor       =   16777215
      BorderStyle     =   1
      DisplayStyle    =   3
      Size            =   "5530;529"
      MatchEntry      =   1
      ShowDropButtonWhen=   2
      SpecialEffect   =   0
      FontName        =   "Arial"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.ComboBox CmbPeriod 
      Height          =   300
      Left            =   5640
      TabIndex        =   3
      Top             =   1080
      Width           =   3135
      VariousPropertyBits=   746604571
      BorderStyle     =   1
      DisplayStyle    =   3
      Size            =   "5530;529"
      MatchEntry      =   1
      ShowDropButtonWhen=   2
      SpecialEffect   =   0
      FontName        =   "Arial"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label Label1 
      Height          =   240
      Left            =   4440
      TabIndex        =   2
      Top             =   720
      Width           =   690
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Branch"
      Size            =   "1217;423"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label Label2 
      Height          =   240
      Left            =   4440
      TabIndex        =   1
      Top             =   1080
      Width           =   765
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Period"
      Size            =   "1349;423"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
End
Attribute VB_Name = "FrmTDS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mConnData As New ADODB.Connection, mConnTfat As New ADODB.Connection
Public mRs As New ADODB.Recordset
Public nRs As New ADODB.Recordset
Public mRs1 As New ADODB.Recordset
Public mRs2 As New ADODB.Recordset
Public mRs3 As New ADODB.Recordset
Public mtax As New ADODB.Recordset
Public mBookType As New ADODB.Recordset
Public Database As String
Public nTfat As String, Server As String
Public mCount As Integer
Public SelBook As String
Public SelTax As String
Public gBranch As String, gYearcode As String

Private Sub CmbTax_Change()
    CmdGenerate.Enabled = True
End Sub

Private Sub Form_Load()
   ' nTfat = nTfat
    Server = "(LOCAL)"
    'Server = "(LOcal)"
    DTPStart.Value = Now
    DTPEnd.Value = Now
    nTfat = "nTfatSet"
    mConnTfat.Open ("Provider=SQLOLEDB.1;Uid=SA;Data Source=" & Server & ";Initial Catalog=" & nTfat & "")
    mRs.Open "Select Name From TfatBranch Where Code='HO'", mConnTfat, adOpenDynamic, adLockReadOnly
    CmbComp.Clear
    Do While mRs.EOF <> True
        CmbComp.AddItem mRs!Name
        mRs.MoveNext
    Loop
    mRs.Close
    CmbComp.Text = CmbComp.List(0)
    
    mRs.Open "select convert(varchar(10),startdate,103)+'-'+convert(varchar(10),lastdate,103) as period from tfatperd order by startdate Desc", mConnTfat, adOpenDynamic, adLockReadOnly
    CmbPeriod.Clear
    Do While mRs.EOF <> True
        CmbPeriod.AddItem mRs!Period
        mRs.MoveNext
    Loop
    mRs.Close
    CmbPeriod.Text = CmbPeriod.List(0)
    Dim mYear As String
    mYear = Mid(CmbPeriod, 7, 4)
    gYearcode = "0010104" + mYear
    
    Database = "Nature001"
    mConnData.Open ("Provider=SQLOLEDB.1;UID=SA;Data Source=" & Server & ";Initial Catalog=" & Database & " ")
'    nRs.Open "select distinct Cno from TDSChallan order by Cno", mConnData, adOpenDynamic, adLockReadOnly
'    CmbChallan.Clear
'    Do While nRs.EOF <> True
'        CmbChallan.AddItem nRs!Cno
'        nRs.MoveNext
'    Loops
'    nRs.Close
    
    Lblfromdate.Visible = False
    LblToDate.Visible = False
    DTPStart.Visible = False
    DTPEnd.Visible = False
    'mConnData.Close
  
End Sub
 
Public Function findvalue(ByVal xsqlstr As String)
    findvalue = ""
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open xsqlstr, mConnData, adOpenStatic, adLockReadOnly, adCmdText
    If rs.RecordCount > 0 Then findvalue = rs.Fields(0)
    rs.Close
End Function
Public Function findvalue1(ByVal xsqlstr As String)
    findvalue1 = ""
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open xsqlstr, mConnTfat, adOpenStatic, adLockReadOnly, adCmdText
    If rs.RecordCount > 0 Then findvalue1 = rs.Fields(0)
    rs.Close
End Function

Private Sub CmbComp_Change()
        'mRs.Open "Select Convert(Varchar,StartDate,105)+' - '+Convert(Varchar,LastDate ,105)+'-'+DatabaseName From TfatPerd Where Code='" & Mid(CmbComp.Text, 1, 3) & "' Order by PerdCode", mConnTfat, adOpenDynamic, adLockReadOnly
        mRs.Open "Select Convert(Varchar,StartDate,105)+' - '+Convert(Varchar,LastDate ,105) From TfatPerd Where Code='" & Mid(CmbComp.Text, 1, 3) & "' Order by Startdate", mConnTfat, adOpenDynamic, adLockReadOnly
        CmbPeriod.Clear
        Do While mRs.EOF <> True
            CmbPeriod.AddItem mRs.Fields(0)
            mRs.MoveNext
        Loop
        mRs.Close
End Sub
Private Sub CmdGenerate_Click()
    
   gBranch = findvalue1("select code from tfatbranch where name='" + CmbComp.Text + "'")
    
    If OBJAnnexure = True And CmbChallan.Text = "" Then
        MsgBox "Dear User, Please Enter Challan No.", vbOKOnly + vbInformation, "TDS Register..."
        Exit Sub
    Else
        If OBJAnnexure.Value = True Then
            Call ANNEXURE
        ElseIf OBJForm26Q.Value = True Then
            Call Form26Q
        End If
    End If
        Unload Me
        mConnData.Close
End Sub

Sub ANNEXURE()
                      
            Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            Set OExcel = CreateObject("Excel.Application")
            'OExcel.Visible = True
            Set oBook = OExcel.Workbooks.Add
            'Add data to cells of the first worksheet in the new workbook
            Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            'oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            
            oSheet.Range("A1:O1").Select
            Selection.Merge
            oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(1, 1).Formula = "ANNEXURE - DEDUCTEE WISE BREAK-UP OF TDS"
            oSheet.Rows.Cells(1, 1).Font.Bold = True
            
            oSheet.Range("A2:O2").Select
            Selection.Merge
            oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(2, 1).Formula = "(Please use separate annexure for each line item in the table at S.No.4 of main Form 26Q))"
            oSheet.Range("A3:O3").Select
            Selection.Merge
            oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(3, 1).Formula = "Note : 'Write A' ''lower deductio'' or ''no deduction'' is on account of a certifivate under section 197."
            oSheet.Range("A4:O4").Select
            Selection.Merge
            oSheet.Rows.Cells(4, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(4, 1).Formula = "'Write B' if no deduction is on account of declaration under section 192A."
                       
            oSheet.Rows.Cells(5, 1).Formula = "Sr.No."
            oSheet.Rows.Cells(5, 2).Formula = "Deductee Code (01)"
            oSheet.Rows.Cells(5, 3).Formula = "PAN of the deductee"
            oSheet.Rows.Cells(5, 4).Formula = "Name of Deductee"
            oSheet.Rows.Cells(5, 5).Formula = "Date of Payment/Credit"
            oSheet.Rows.Cells(5, 6).Formula = "Amount paid/Credited Rs."
            oSheet.Rows.Cells(5, 7).Formula = "Paid by book entry or otherwise"
            oSheet.Rows.Cells(5, 8).Formula = "TDS"
            oSheet.Rows.Cells(5, 9).Formula = "Surcharge"
            oSheet.Rows.Cells(5, 10).Formula = "Education Cess"
            oSheet.Rows.Cells(5, 11).Formula = "Total Tax deducted(421+422+423)"
            oSheet.Rows.Cells(5, 12).Formula = "Total Tax deposited"
            oSheet.Rows.Cells(5, 13).Formula = "date of Deduction"
            oSheet.Rows.Cells(5, 14).Formula = "Rate of which deducted"
            oSheet.Rows.Cells(5, 15).Formula = "Reason for non deduction lowers"
            
            oSheet.Rows.Cells(6, 1).Formula = (414)
            oSheet.Rows.Cells(6, 2).Formula = (415)
            oSheet.Rows.Cells(6, 3).Formula = (416)
            oSheet.Rows.Cells(6, 4).Formula = (417)
            oSheet.Rows.Cells(6, 5).Formula = (418)
            oSheet.Rows.Cells(6, 6).Formula = (419)
            oSheet.Rows.Cells(6, 7).Formula = (420)
            oSheet.Rows.Cells(6, 8).Formula = (421)
            oSheet.Rows.Cells(6, 9).Formula = (422)
            oSheet.Rows.Cells(6, 10).Formula = (423)
            oSheet.Rows.Cells(6, 11).Formula = (424)
            oSheet.Rows.Cells(6, 12).Formula = (425)
            oSheet.Rows.Cells(6, 13).Formula = (426)
            oSheet.Rows.Cells(6, 14).Formula = (427)
            oSheet.Rows.Cells(6, 15).Formula = (428)
        
            
            oSheet.Columns.Cells(5, 1).ColumnWidth = 6
            oSheet.Columns.Cells(5, 2).ColumnWidth = 7
            oSheet.Columns.Cells(5, 3).ColumnWidth = 15
            oSheet.Columns.Cells(5, 4).ColumnWidth = 25
            oSheet.Columns.Cells(5, 5).ColumnWidth = 10
            oSheet.Columns.Cells(5, 9).ColumnWidth = 10
            oSheet.Columns.Cells(5, 10).ColumnWidth = 12
            oSheet.Columns.Cells(5, 11).ColumnWidth = 12
            oSheet.Columns.Cells(5, 12).ColumnWidth = 12
            oSheet.Columns.Cells(5, 13).ColumnWidth = 15
            
            oSheet.Rows.Cells(5, 1).Select
            ActiveCell.RowHeight = 70
            oSheet.Range("A1:O6").Font.Bold = True
            oSheet.Range("A1:O5").WrapText = True
            oSheet.Range("A1:o6").HorizontalAlignment = xlCenter
            oSheet.Range("A1:O6").VerticalAlignment = xlCenter
            oSheet.Range("A1:O6").Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Range("A1:O6").Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Range("A1:O6").Borders(xlRight).LineStyle = xlContinuous
            oSheet.Range("A1:O6").Borders(xlTop).LineStyle = xlContinuous
        
'            sqlstring = "select '' as Serial,TP.TdsCode as DCode,(select Top 1 PanNo from Address where code=TP.Party) as Pan,"
'            sqlstring = sqlstring + " (select name from master where code=TP.Party) as Party,TC.DocDate as DateofPayment,TP.TDSAble as AmountPaid,'' as Paidby,TP.TDSAmt as TDS,"
'            sqlstring = sqlstring + " TP.TDSSUrCharge as SurCharges,TP.TDSSheCessAmt as EduCess,(TP.TDSAmt+TP.TDSSUrCharge+TP.TDSSheCessAmt) as TotalTaxDeduct,'' as TotalTax,"
'            sqlstring = sqlstring + " TP.DocDate as DateofDeduction,TP.TDSTAx as TDSTAX,'' as Reason from TDSPayments TP "
'            sqlstring = sqlstring + " Left outer Join TDSChallan TC on TP.Cno=TC.ChallanNumber"
'            sqlstring = sqlstring + " Where TC.ChallanNumber = '" + CmbChallan.Text + "'"
            ' add by pankaj 18-01-13
            
'            sqlstring = "select '' as Serial,TP.TdsCode as DCode,(select Top 1 PanNo from Address where code=TP.Party) as Pan,"
'            sqlstring = sqlstring + " (select name from master where code=TP.Party) as Party,TC.DocDate as DateofPayment,TP.TDSAble as AmountPaid,'' as Paidby,"
'            sqlstring = sqlstring + " TP.TDSAmt as TDS, TP.TDSSUrCharge as SurCharges,TP.TDSSheCessAmt as EduCess,(TP.TDSAmt+TP.TDSSUrCharge+TP.TDSSheCessAmt) as TotalTaxDeduct,"
'            sqlstring = sqlstring + " '' as TotalTax, TP.DocDate as DateofDeduction,TP.TDSTAx as TDSTAX,'' as Reason from TDSChallan TC  "
'            sqlstring = sqlstring + " inner Join TDSPayments TP on TC.Cno = TP.ChallanNumber and TC.Branch = TP.Branch"
'            sqlstring = sqlstring + " Where TC.Cno = '" + CmbChallan.Text + "' and TC.Branch='" + gBranch + "'"
                       
            ' add by pankaj on 11-5-13 for blnack dcode,paymentdate and tds cut % in deductee rate
            sqlstring = "select '' as Serial,'' as DCode,(select Top 1 PanNo from Address where code=TP.Party) as Pan,"
            sqlstring = sqlstring + " (select name from master where code=TP.Party) as Party,TP.DocDate as DateofPayment,TP.TDSAble as AmountPaid,'' as Paidby,"
            sqlstring = sqlstring + " TP.TDSAmt as TDS, TP.TDSSUrCharge as SurCharges,TP.TDSSheCessAmt as EduCess,(TP.TDSAmt+TP.TDSSUrCharge+TP.TDSSheCessAmt) as TotalTaxDeduct,"
            sqlstring = sqlstring + " '' as TotalTax, TP.DocDate as DateofDeduction,cast(TC.TAX as money) as TDSTAX,'' as Reason from TDSChallan TC  "
            sqlstring = sqlstring + " inner Join TDSPayments TP on TC.Cno = TP.ChallanNumber and TC.Branch = TP.Branch"
            sqlstring = sqlstring + " Where TC.Cno = '" + CmbChallan.Text + "' and TC.Branch='" + gBranch + "' and TC.Yearcode='" + gYearcode + "'"
                       
            Set mRs = Nothing
            mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer
            Dim mNetTotal As String, mtax As String, mAddTax As String, mTotal As String, mRows As String
            z = 0
            For Row = 0 To mRs.RecordCount - 1
                For Col = 0 To mRs.Fields.Count - 1
                    If Col = 0 Then
                        z = z + 1
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = z
                    ElseIf Col = 4 Or Col = 12 Then
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = Format(mRs.Fields(Col), "DD-MMM-yyyy")
                    ElseIf Col = 5 Or Col = 7 Or Col = 10 Or Col = 13 Then
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = Val(mRs.Fields(Col))
                    Else
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = mRs.Fields(Col)
                    End If
                    If Col = 5 Then
                        mNetTotal = Val(mNetTotal) + mRs.Fields(Col)
                    ElseIf Col = 7 Then
                        mtax = Val(mtax) + mRs.Fields(Col)
                    ElseIf Col = 10 Then
                        mAddTax = Val(mAddTax) + mRs.Fields(Col)
                    End If
                    
                Next
                mRs.MoveNext
                mRows = Row + 1
            Next
            mRs.Close
            
            oSheet.Rows.Cells(Row + 7, 6).Formula = mNetTotal
            oSheet.Rows.Cells(Row + 7, 8).Formula = mtax
            oSheet.Rows.Cells(Row + 7, 11).Formula = mAddTax
            
            oSheet.Rows.Cells(Row + 7, 6).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 8).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 11).Font.Bold = True
            
            oSheet.Rows.Cells(Row + 7, 1).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 2).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 3).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 4).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 5).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 6).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 7).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 8).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 9).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 10).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 11).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 12).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 13).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 14).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 7, 15).Borders(xlBottom).LineStyle = xlContinuous
            
            
            Unload Me
            OExcel.Visible = True
    
End Sub

Sub Form26Q()
                      
            Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            Set OExcel = CreateObject("Excel.Application")
            'OExcel.Visible = True
            Set oBook = OExcel.Workbooks.Add
            'Add data to cells of the first worksheet in the new workbook
            Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            'oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            
            oSheet.Range("A1:O1").Select
            Selection.Merge
            oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(1, 1).Formula = "FORM NO. 26 Q"
            oSheet.Range("A2:O2").Select
            Selection.Merge
            oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(2, 1).Formula = "[See sections 193, 194, 194A, 194BB, 194C, 194D, 194EE, 194F, 194G, 194H, 194-I, 194-J,194LA and rule 31A]"
            oSheet.Range("A3:O3").Select
            Selection.Merge
            oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(3, 1).Formula = "4. Details of tax deducted and paid to the credit of Central Government :"
            oSheet.Range("A4:O4").Select
            Selection.Merge
            oSheet.Rows.Cells(4, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(4, 1).Formula = "Note : (1) Indicate the type of deductor Government / Others."
            oSheet.Range("A5:O5").Select
            Selection.Merge
            oSheet.Rows.Cells(5, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(5, 1).Formula = "(2) Government deductor to give particulars of transfer vouchers, other deductore to give particulars of Challan No. regarding deposit in to bank."
            oSheet.Range("A6:O6").Select
            Selection.Merge
            oSheet.Rows.Cells(6, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(6, 1).Formula = "(3) Colunm is relevant only for Government deductors."
                       
            oSheet.Range("A1:O2").Font.Bold = True
            
            oSheet.Rows.Cells(7, 1).Formula = "Sr.No."
            oSheet.Rows.Cells(7, 2).Formula = "Section Code"
            oSheet.Rows.Cells(7, 3).Formula = "T.D.S. Rs."
            oSheet.Rows.Cells(7, 4).Formula = "Surcharge"
            oSheet.Rows.Cells(7, 5).Formula = "Edu. Cess"
            oSheet.Rows.Cells(7, 6).Formula = "Interest"
            oSheet.Rows.Cells(7, 7).Formula = "Others"
            oSheet.Rows.Cells(7, 8).Formula = "Total tax deposited Rs. (403+404+405+406)"
            oSheet.Rows.Cells(7, 9).Formula = "Cheque/DD No.(if any)"
            oSheet.Rows.Cells(7, 10).Formula = "BSR Code"
            oSheet.Rows.Cells(7, 11).Formula = "Date on which tax deposited"
            oSheet.Rows.Cells(7, 12).Formula = "Transfer Voucher/Challan Sr. No."
            oSheet.Rows.Cells(7, 13).Formula = "Whether TDS deposited by book"
            oSheet.Rows.Cells(7, 14).Formula = "Interest"
            oSheet.Rows.Cells(7, 15).Formula = "Others"
            
            oSheet.Rows.Cells(8, 1).Formula = (401)
            oSheet.Rows.Cells(8, 2).Formula = (402)
            oSheet.Rows.Cells(8, 3).Formula = (403)
            oSheet.Rows.Cells(8, 4).Formula = (404)
            oSheet.Rows.Cells(8, 5).Formula = (405)
            oSheet.Rows.Cells(8, 6).Formula = (406)
            oSheet.Rows.Cells(8, 7).Formula = (407)
            oSheet.Rows.Cells(8, 8).Formula = (408)
            oSheet.Rows.Cells(8, 9).Formula = (409)
            oSheet.Rows.Cells(8, 10).Formula = (410)
            oSheet.Rows.Cells(8, 11).Formula = (411)
            oSheet.Rows.Cells(8, 12).Formula = (412)
            oSheet.Rows.Cells(8, 13).Formula = (413)
            
            oSheet.Columns.Cells(7, 1).ColumnWidth = 6
            oSheet.Columns.Cells(7, 3).ColumnWidth = 12
            oSheet.Columns.Cells(7, 4).ColumnWidth = 12
            oSheet.Columns.Cells(7, 8).ColumnWidth = 15
            oSheet.Columns.Cells(7, 9).ColumnWidth = 12
            oSheet.Columns.Cells(7, 10).ColumnWidth = 10
            oSheet.Columns.Cells(7, 11).ColumnWidth = 15
            oSheet.Columns.Cells(7, 12).ColumnWidth = 15
            oSheet.Columns.Cells(7, 13).ColumnWidth = 15
            
            oSheet.Rows.Cells(7, 1).Select
            ActiveCell.RowHeight = 70
            oSheet.Range("A7:O8").Font.Bold = True
            oSheet.Range("A7:O8").WrapText = True
            oSheet.Range("A1:o8").HorizontalAlignment = xlCenter
            oSheet.Range("A1:O8").VerticalAlignment = xlCenter
            oSheet.Range("A1:O8").Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Range("A1:O8").Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Range("A1:O8").Borders(xlRight).LineStyle = xlContinuous
            oSheet.Range("A1:O8").Borders(xlTop).LineStyle = xlContinuous
            
'            sqlstring = "select '' as Serial,(select Sections from TDSMaster where code=TdsChallan.TdsCode) As Sections,TDSAmount as TDSAmt,SurChargeAmt as Surcharge,"
'            sqlstring = sqlstring + " SHECessAmt as EDuCess,Interest as Interest,OtherCharges as Other,(TDSAmount+SurChargeAmt+SHECessAmt+Interest) as Total,Cheque as Cheque,"
'            sqlstring = sqlstring + " isnull((select F005 from Addon@A where code=tdschallan.bankDepCode),'') as BSRcode,Docdate as DateofDiposite,Cno as ChallanNo,"
'            sqlstring = sqlstring + " (case when PayMode='E' then 'Yes' else 'No' end) as DepositeByBook,'' as Interest,'' as Others from TdsChallan"
'            sqlstring = sqlstring + " where Docdate Between '" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and '" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
'            sqlstring = sqlstring + " order by Docdate,Cno"

            sqlstring = "select '' as Serial,(select Sections from TDSMaster where code=TdsChallan.TdsCode) As Sections,TDSAmount as TDSAmt,SurChargeAmt as Surcharge,"
            sqlstring = sqlstring + " SHECessAmt as EDuCess,Interest as Interest,OtherCharges as Other,(TDSAmount+SurChargeAmt+SHECessAmt+Interest) as Total,Cheque as Cheque,"
            sqlstring = sqlstring + " isnull((select F005 from Addon@A where code=tdschallan.bankDepCode),'') as BSRcode,Docdate as DateofDiposite,Cno as ChallanNo,"
            sqlstring = sqlstring + " (case when PayMode='E' then 'Yes' else 'No' end) as DepositeByBook,'' as Interest,'' as Others from TdsChallan"
            sqlstring = sqlstring + " where tdsquarter='" + CmbChallan.Text + "' and branch='" + gBranch + "' and Yearcode='" + gYearcode + "'"
            sqlstring = sqlstring + " order by Docdate,Cno"
            
            Set mRs = Nothing
            mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer, mRows As Integer
            Dim TotTDS As String, TotSur As String, TotEdu As String, TotInt As String, TotOth As String, TotTotal As String
            
            z = 0
            For Row = 0 To mRs.RecordCount - 1
                For Col = 0 To mRs.Fields.Count - 1
                    If Col = 0 Then
                        z = z + 1
                        oSheet.Rows.Cells(Row + 9, Col + 1).Formula = z
                    ElseIf Col = 10 Then
                        oSheet.Rows.Cells(Row + 9, Col + 1).Formula = Format(mRs.Fields(Col), "DD-MMM-yyyy")
                    Else
                        oSheet.Rows.Cells(Row + 9, Col + 1).Formula = mRs.Fields(Col)
                    End If
                    If Col = 2 Then
                        TotTDS = Val(TotTDS) + mRs.Fields(Col)
                    ElseIf Col = 3 Then
                        TotSur = Val(TotSur) + mRs.Fields(Col)
                    ElseIf Col = 4 Then
                        TotEdu = Val(TotEdu) + mRs.Fields(Col)
                    ElseIf Col = 5 Then
                        TotInt = Val(TotInt) + mRs.Fields(Col)
                    ElseIf Col = 6 Then
                        TotOth = Val(TotOth) + mRs.Fields(Col)
                    ElseIf Col = 7 Then
                        TotTotal = Val(TotTotal) + mRs.Fields(Col)
                    End If
                    
                Next
                mRs.MoveNext
                mRows = Row + 1
            Next
            
            oSheet.Rows.Cells(Row + 9, 3).Formula = TotTDS
            oSheet.Rows.Cells(Row + 9, 4).Formula = TotSur
            oSheet.Rows.Cells(Row + 9, 5).Formula = TotEdu
            oSheet.Rows.Cells(Row + 9, 6).Formula = TotInt
            oSheet.Rows.Cells(Row + 9, 7).Formula = TotOth
            oSheet.Rows.Cells(Row + 9, 8).Formula = TotTotal
            
            oSheet.Rows.Cells(Row + 9, 3).Font.Bold = True
            oSheet.Rows.Cells(Row + 9, 4).Font.Bold = True
            oSheet.Rows.Cells(Row + 9, 5).Font.Bold = True
            oSheet.Rows.Cells(Row + 9, 6).Font.Bold = True
            oSheet.Rows.Cells(Row + 9, 7).Font.Bold = True
            oSheet.Rows.Cells(Row + 9, 8).Font.Bold = True
                        
            oSheet.Rows.Cells(Row + 9, 1).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 2).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 3).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 4).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 5).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 6).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 7).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 8).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 9).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 10).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 11).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 12).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 13).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 14).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(Row + 9, 15).Borders(xlBottom).LineStyle = xlContinuous
                       
            Unload Me
            OExcel.Visible = True
    
End Sub

Private Sub OBJAnnexure_Click()
    gBranch = findvalue1("Select code from TfatBranch where Name='" + CmbComp.Text + "'")
    If CmdGenerate.Enabled = False Then CmdGenerate.Enabled = True
    If lblchln.Visible = False Then lblchln.Visible = True
    If lblqrt.Visible = True Then lblqrt.Visible = False
    nRs.Open "select distinct Cno from TDSChallan where Branch='" + gBranch + "' and Yearcode='" + gYearcode + "' order by Cno", mConnData, adOpenDynamic, adLockReadOnly
    CmbChallan.Clear
    
    Do While nRs.EOF <> True
        CmbChallan.AddItem nRs!Cno
        nRs.MoveNext
    Loop
    nRs.Close
    
End Sub

Private Sub OBJForm26Q_Click()
    If CmdGenerate.Enabled = False Then CmdGenerate.Enabled = True
    If lblchln.Visible = True Then lblchln.Visible = False
    If lblqrt.Visible = False Then lblqrt.Visible = True
    gBranch = findvalue1("select code from tfatbranch where name='" + CmbComp.Text + "'")
    nRs.Open "select distinct tdsquarter from tdschallan where branch='" + gBranch + "' and Yearcode='" + gYearcode + "' order by tdsquarter", mConnData, adOpenDynamic, adLockReadOnly
    CmbChallan.Clear
    Do While nRs.EOF <> True
        CmbChallan.AddItem nRs!TDSQuarter
        nRs.MoveNext
    Loop
    nRs.Close
End Sub
