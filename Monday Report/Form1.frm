VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Begin VB.Form frmStockVal 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3795
   ClientLeft      =   120
   ClientTop       =   510
   ClientWidth     =   4455
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   Picture         =   "Form1.frx":0ECA
   ScaleHeight     =   3795
   ScaleWidth      =   4455
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CmbOption 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "Form1.frx":101CA
      Left            =   1440
      List            =   "Form1.frx":101D7
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   8640
      Width           =   1215
   End
   Begin VB.TextBox TxtDataBase 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   7
      Top             =   -1200
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox TxtServer 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   6
      Top             =   -1560
      Visible         =   0   'False
      Width           =   1815
   End
   Begin ProjetXPButton.XPButton CmdReport 
      Height          =   495
      Left            =   2280
      TabIndex        =   1
      Top             =   3000
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   873
      Caption         =   "&Generate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComCtl2.DTPicker EndDate 
      Height          =   375
      Left            =   2280
      TabIndex        =   0
      Top             =   2280
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      OLEDropMode     =   1
      Format          =   42139649
      CurrentDate     =   40157
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridstore 
      Height          =   1335
      Left            =   1560
      TabIndex        =   5
      Top             =   -3120
      Visible         =   0   'False
      Width           =   4095
      _ExtentX        =   7223
      _ExtentY        =   2355
      _Version        =   393216
      BackColorBkg    =   -2147483634
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSComCtl2.DTPicker FromDate 
      Height          =   375
      Left            =   2280
      TabIndex        =   12
      Top             =   1680
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      OLEDropMode     =   1
      Format          =   42139649
      CurrentDate     =   40157
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "From Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   10.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   13
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Option"
      Height          =   255
      Left            =   600
      TabIndex        =   11
      Top             =   8640
      Width           =   615
   End
   Begin VB.Image ImageSelect 
      Height          =   480
      Left            =   600
      Picture         =   "Form1.frx":101FE
      Top             =   8580
      Width           =   480
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Server"
      Height          =   255
      Left            =   7560
      TabIndex        =   9
      Top             =   -1560
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "DataBase"
      Height          =   255
      Left            =   7560
      TabIndex        =   8
      Top             =   -1200
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Script "
      Height          =   255
      Left            =   600
      TabIndex        =   4
      Top             =   -360
      Width           =   735
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Store"
      Height          =   255
      Left            =   600
      TabIndex        =   3
      Top             =   -3120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "AS ON DATE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   10.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   2
      Top             =   2280
      Width           =   1335
   End
   Begin VB.Image Image2 
      Height          =   450
      Left            =   2640
      Picture         =   "Form1.frx":11040
      Top             =   720
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   1110
      Left            =   0
      Picture         =   "Form1.frx":155F9
      Top             =   120
      Width           =   3360
   End
End
Attribute VB_Name = "frmStockVal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mGroup As String, mstore As String
    Dim mitemcode As String, i As Double
    Dim mbranch As String, myearcode As String
    Dim mrow As Double, mrowsel As Integer
    Dim mstdate As String, meddate As String
    Public cnt As New ADODB.Connection
    Public stSQL As String
    Public oExcel As New Application
    Public oBook As Workbook
    Public oSheet As Worksheet, Osheet2 As Worksheet
    Public rnStart As Range
    Public stADO As String, AddonRate As String
Public Function gridselectunselect(xgrid As MSHFlexGrid, xcmdbutton As XPButton, xcol As Integer, xpicture As Image)
    Dim i As Integer
    For i = xgrid.FixedRows To xgrid.Rows - 1
        xgrid.Col = xcol
        xgrid.Row = i
        If xcmdbutton.Caption = "&Select All" Then
            Set xgrid.CellPicture = xpicture.Picture
        Else
            Set xgrid.CellPicture = LoadPicture()
        End If
    Next
End Function

Private Sub CmbBranch_LostFocus()
    Dim rsstore As New ADODB.Recordset, mb As String
    rsstore.CursorLocation = adUseClient
    'mb = Mid(CmbBranch.Text, 1, InStr(1, CmbBranch.Text, "-") - 1)
    
'    rsstore.Open "select code,name from stores Where branch = '" + mb + "' group by code,name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
'    If rsstore.RecordCount > 0 Then
'        Set gridstore.DataSource = rsstore
'        gridstore.ColWidth(0) = 500
'        gridstore.ColWidth(1) = 0
'        gridstore.ColWidth(2) = 4000
'    End If
'    rsstore.Close
'    cmdstoreselect_Click
End Sub

 
Private Sub CmdReport_Click()
    Dim oExcel As Object
    Dim oBook As Object
    Dim ActiveSheet As Object
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mval As Double, mqty As Double, mtotval As Double
    Dim msqlstr As String, mtotqty As Double, mxqty As Double, mDay As Integer, mdaydiff As Integer
    Dim mtot(7) As Currency
    Set oExcel = CreateObject("Excel.Application")
    oExcel.Visible = True
    Set oBook = oExcel.Workbooks.Add
    Set oSheet = oBook.Worksheets(1)
    mstdate = Format(FromDate.Value, "dd-mmm-yyyy")
    meddate = Format(EndDate.Value, "dd-mmm-yyyy")
    Reportgenerate
End Sub


Private Sub Form_Load()
    EndDate.Value = Date
    FromDate.Value = Date
End Sub
 
Private Function Reportgenerate()
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mVal1 As Double, mval As Double, mqty As Double, mtotval As Double, mtotval1 As Double
    Dim msqlstr As String, mtotqty As Double
    Dim mtotalPurchase As Double, mtotalIPX As Double
    Dim mGrandTotal As Double
    
    If findvalue("select name from sysobjects where name='tempstock'") <> "" Then cnnData.Execute "drop table tempstock"
    If findvalue("select name from sysobjects where name='temppurch'") <> "" Then cnnData.Execute "drop table temppurch"
    mrow = 2
    oSheet.Cells(mrow, 1) = "Suraj Limited - Ahmedabad"
    oSheet.Cells.Font.Size = 14
    oSheet.Cells.Font.Bold = True
    oSheet.Range("A1:D1").Borders(xlEdgeBottom).Weight = xlThick
    oSheet.Range("A2:D2").Borders(xlEdgeBottom).Weight = xlThick
    oSheet.Range("D2:D38").Borders(xlRight).Weight = xlThick
    oSheet.Range("C2:C38").Borders(xlRight).Weight = xlThick
    oSheet.Range("D11:D11").Borders(xlEdgeBottom).Weight = xlThick
    oSheet.Range("D12:D12").Borders(xlEdgeBottom).Weight = xlThick
    
    oSheet.Range("D15:D15").Borders(xlEdgeBottom).Weight = xlThick
    oSheet.Range("D16:D16").Borders(xlEdgeBottom).Weight = xlThick
    
    oSheet.Range("D27:D27").Borders(xlEdgeBottom).Weight = xlThick
    oSheet.Range("D28:D28").Borders(xlEdgeBottom).Weight = xlThick
    
    oSheet.Range("D37:D37").Borders(xlEdgeBottom).Weight = xlThick
    oSheet.Range("D38:D38").Borders(xlEdgeBottom).Weight = xlThick
    
    oSheet.Cells(mrow, 3) = "Date :- "
    oSheet.Cells(mrow, 4) = Format(EndDate.Value, "DD/MM/YYYY")
    oSheet.Cells.Font.Size = 14
    oSheet.Cells.Font.Bold = True
    
    
    oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
    oSheet.Rows.Cells(1, 1).VerticalAlignment = xlCenter
    
    mrow = mrow + 3
    
    oSheet.Cells(mrow, 1) = "Total outstanding"
    oSheet.Cells(mrow, 1).ColumnWidth = 20.22
    oSheet.Cells.Font.Size = 14
    oSheet.Cells.Font.Bold = True
    Dim mstr As String
    mstr = "Select Ledger.Code,isnull((select Opening From lastYearBal Where Branch='HO' And Code = Ledger.Code And Yearcode = '00100000000'),0) + " _
          & " SUM(Debit-Credit) as P into tempstock from Ledger Where Branch ='HO' And Code In (Select Code From Master Where Grp = '000001021' And Hide <> 1) And DocDate <= '" + Format(meddate, "DD-MMM-YYYY") + "'" _
          & " And Left(Authorise,1) = 'A' Group by Ledger.Code "
    
    
    cnnData.Execute mstr
    
    mstr = "Select Ledger.Code,isnull((select Opening From lastYearBal Where Branch='HO' And Code = Ledger.Code And Yearcode = '00100000000'),0) + " _
          & " SUM(Debit-Credit) as P into temppurch from Ledger Where Branch ='HO' And Code In (Select Code From Master Where Grp in  ('000001020') And Hide <> 1) And DocDate <= '" + Format(meddate, "DD-MMM-YYYY") + "'" _
          & "  And Left(Authorise,1) = 'A' Group by Ledger.Code "
    
    Dim mAbc As New ADODB.Recordset
    cnnData.Execute mstr
    
    mrow = mrow + 3
    
    oSheet.Cells(mrow, 1) = "A"
    oSheet.Cells(mrow, 2) = "Domestic Debtors"
    oSheet.Cells(mrow, 2).ColumnWidth = 28.33
    oSheet.Cells(mrow, 3) = Round(Val(findvalue("Select Sum(P) From Temppurch where P>0")), 0)
    
    mrow = mrow + 2
    'oSheet.Cells(mrow, 1) = "A"
    oSheet.Cells(mrow, 2) = "Export Debtors"
    oSheet.Cells(mrow, 3) = Round(Val(findvalue("Select Sum(P) From TempStock where P>0")), 0)
    oSheet.Cells(mrow, 3).ColumnWidth = 15.78
    
    mrow = mrow + 2
    oSheet.Cells(mrow, 4) = "=Round(Sum(C8:C10),0)"
    'oSheet.Cells(mrow, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 4).ColumnWidth = 24.89
    
    mrow = mrow + 2
    oSheet.Cells(mrow, 2) = "Less - Advance "
    oSheet.Cells(mrow, 4) = Round(Val(findvalue("Select Sum(abs(P)) From TempStock where P<0")) + Val(findvalue("Select Sum(abs(P)) From Temppurch where P<0")), 0)
    
    mrow = mrow + 2
    oSheet.Cells(mrow, 2) = "Total - A"
    oSheet.Cells(mrow, 4) = "=Round(sum(D12-D14),0)"
    
    mrow = mrow + 2
    
    
    'Order details
    If findvalue("select name from sysobjects where name='tempstockRM'") <> "" Then cnnData.Execute "drop table tempstockRM"
    If findvalue("select name from sysobjects where name='tempstockCAP'") <> "" Then cnnData.Execute "drop table tempstockCAP"
    If findvalue("select name from sysobjects where name='tempstockGEN'") <> "" Then cnnData.Execute "drop table tempstockGEN"
    If findvalue("select name from sysobjects where name='tempstockGRN'") <> "" Then cnnData.Execute "drop table tempstockGRN"
    
    Dim mRMType As String, mCAPTYPE As String, mGENType As String
    
    mRMType = ReadFile(App.Path + "\RmType.inf", "")
    mGENType = ReadFile(App.Path + "\GenType.inf", "")
    mCAPTYPE = ReadFile(App.Path + "\CapitalType.inf", "")
    
    
    mstr = "Select  Sum(Pending*Rate) as PendingOAAmt" _
         & "    into tempstockRM FROM Ordersstk Inner Join ItemMaster on Itemmaster.Code = Ordersstk.Code" _
         & "    Where Branch = 'HO' And Cancflag= 0 and closeflag=0 and pending > 0 And Docdate>='01-Apr-2013' And DocDate <='" + Format(meddate, "DD-MMM-YYYY") + "'" _
         & "    And Ordersstk.Type IN (" + mRMType + ")"
 
    cnnData.Execute mstr
    
    mstr = "Select  Sum(Pending*Rate) as PendingOAAmt" _
         & "    into tempstockCAP FROM Ordersstk Inner Join ItemMaster on Itemmaster.Code = Ordersstk.Code" _
         & "    Where Branch = 'HO' And Cancflag= 0 and closeflag=0 and pending > 0 And Docdate>='01-Apr-2013' And DocDate <='" + Format(meddate, "DD-MMM-YYYY") + "'" _
         & "    And Ordersstk.Type IN (" + mCAPTYPE + ")  And left(Itemmaster.GroupTree,6) = '000005'"
 
    cnnData.Execute mstr
     
    mstr = "Select  Sum(Pending*Rate) as PendingOAAmt" _
         & "    into tempstockGEN FROM Ordersstk Inner Join ItemMaster on Itemmaster.Code = Ordersstk.Code" _
         & "    Where Branch = 'HO' And Cancflag= 0 and closeflag=0 and pending > 0 And Docdate>='01-Apr-2013' And DocDate <='" + Format(meddate, "DD-MMM-YYYY") + "'" _
         & "    And Ordersstk.Type IN (" + mGENType + ") And left(Itemmaster.GroupTree,6) <> '000005'"
 
    cnnData.Execute mstr
     
    oSheet.Cells(mrow, 1) = "Pending Purchase Order (Thol Plant )"
    mrow = mrow + 2
    oSheet.Cells(mrow, 1) = "B"
    oSheet.Cells(mrow, 2) = "Raw Material"
    oSheet.Cells(mrow, 3) = Round(Val(findvalue("Select PendingOAAmt From TempstockRM")), 0)
    
   ' mstr = "Select  Sum(Amt) as PendingGRNAmt" _
   '      & "    into tempstockGRN FROM Stock Inner Join ItemMaster on Itemmaster.Code = Stock.Code" _
   '      & "    Where Branch = 'HO' And   DocDate <='" + Format(meddate, "DD-MMM-YYYY") + "'" _
   '      & "    And Stock.SubType ='IC' And left(Stock.Authorise,1) ='N' and Stock.Type in ('GRM','GSM') "
 
    mstr = " Select sum(Amt) as PendingGRNAmt into TempStockGRN From Stock Where Branch = 'HO' And Subtype ='IC' And left(Authorise,1)='N'" _
        & " and Ordnumber in " _
        & " (Select YearCode+TYPE+Prefix+Sno+Srl From Ordersstk Where Ordersstk.Branch = 'HO' and " _
        & " Ordersstk.docdate Between '" + Format(mstdate, "DD-MMM-YYYY") + "' And '" + Format(meddate, "DD-MMM-YYYY") + "' And Ordersstk.closeflag=0 And Ordersstk.cancflag=0 And Ordersstk.Code ='SSPS' " _
        & "  And Ordersstk.Subtype ='OP' And Ordersstk.Type in ('PDI','PDW','SII','SIR','SDR')) "
    cnnData.Execute mstr
     
    
    mrow = mrow + 2
    oSheet.Cells(mrow, 2) = "Raw Material Transit Amt"
    oSheet.Cells(mrow, 3) = Round(Val(findvalue("Select isnull(PendingGRNAmt,0) From tempstockGRN")), 0)
    
    
    mrow = mrow + 2
    oSheet.Cells(mrow, 2) = "General Consumable"
    oSheet.Cells(mrow, 3) = Round(Val(findvalue("Select PendingOAAmt From TempstockGEN")), 0)
    mrow = mrow + 2
    oSheet.Cells(mrow, 2) = "Capital PO"
    oSheet.Cells(mrow, 3) = Round(Val(findvalue("Select PendingOAAmt From TempstockCAP")), 0)
    mrow = mrow + 2
    oSheet.Cells(mrow, 2) = "Total - B"
    oSheet.Cells(mrow, 4) = "=Round(Sum(C20+C22+C24+C26),0)"
    
    
    'CHNDRADA
    
    mrow = mrow + 2
    
    
    'Order details
    
    If findvalue("select name from sysobjects where name='tempstockRM'") <> "" Then cnnData.Execute "drop table tempstockRM"
    If findvalue("select name from sysobjects where name='tempstockCAP'") <> "" Then cnnData.Execute "drop table tempstockCAP"
    If findvalue("select name from sysobjects where name='tempstockGEN'") <> "" Then cnnData.Execute "drop table tempstockGEN"
    'Dim mRMType As String, mCAPTYPE As String, mGENType As String
    
    mRMType = ReadFile(App.Path + "\RmTypeC.inf", "")
    mGENType = ReadFile(App.Path + "\GenTypeC.inf", "")
    mCAPTYPE = ReadFile(App.Path + "\CapitalTypeC.inf", "")
    
    mstr = "Select  Sum(Pending*Rate) as PendingOAAmt" _
         & "    into tempstockRM FROM Ordersstk Inner Join ItemMaster on Itemmaster.Code = Ordersstk.Code" _
         & "    Where Branch = 'SLCHND' And Cancflag= 0 and closeflag=0 and pending > 0 And Docdate>='01-Apr-2013' And DocDate <='" + Format(meddate, "DD-MMM-YYYY") + "'" _
         & "    And Ordersstk.Type IN (" + mRMType + ")"
 
    cnnData.Execute mstr
    
    mstr = "Select  Sum(Pending*Rate) as PendingOAAmt" _
         & "    into tempstockCAP FROM Ordersstk Inner Join ItemMaster on Itemmaster.Code = Ordersstk.Code" _
         & "    Where Branch = 'SLCHND' And Cancflag= 0 and closeflag=0 and pending > 0 And Docdate>='01-Apr-2013' And DocDate <='" + Format(meddate, "DD-MMM-YYYY") + "'" _
         & "    And Ordersstk.Type IN (" + mCAPTYPE + ")  And left(Itemmaster.GroupTree,6) = '000005'"
 
    cnnData.Execute mstr
     
    mstr = "Select  Sum(Pending*Rate) as PendingOAAmt" _
         & "    into tempstockGEN FROM Ordersstk Inner Join ItemMaster on Itemmaster.Code = Ordersstk.Code" _
         & "    Where Branch = 'SLCHND' And Cancflag= 0 and closeflag=0 and pending > 0 And Docdate>='01-Apr-2013' And DocDate <='" + Format(meddate, "DD-MMM-YYYY") + "'" _
         & "    And Ordersstk.Type IN (" + mGENType + ") And left(Itemmaster.GroupTree,6) <> '000005'"
 
    cnnData.Execute mstr
    
    

   ' cnnData.Execute mstr
     
    oSheet.Cells(mrow, 1) = "Pending Purchase Order (Suraj Metal Plant)"

    mrow = mrow + 2
    oSheet.Cells(mrow, 1) = "C"
    oSheet.Cells(mrow, 2) = "Raw Material"
    oSheet.Cells(mrow, 3) = Val(findvalue("Select isnull(PendingOAAmt,0) From TempstockRM"))
    
    mrow = mrow + 2
    oSheet.Cells(mrow, 2) = "General Consumable"
    oSheet.Cells(mrow, 3) = Val(findvalue("Select isnull(PendingOAAmt,0) From TempstockGEN"))
    mrow = mrow + 2
    oSheet.Cells(mrow, 2) = "Capital PO"
    oSheet.Cells(mrow, 3) = Val(findvalue("Select isnull(PendingOAAmt,0) From TempstockCAP"))
    mrow = mrow + 2
    oSheet.Cells(mrow, 2) = "Total - C"
    
    oSheet.Cells(mrow, 4) = "=ROUND(SUM(C32+C34+C36),0)"
    
    
    mrow = mrow + 2
    oSheet.Cells(mrow, 3) = "Total  A+B+C"
    oSheet.Cells(mrow, 4) = "=ROUND(SUM(D16+D28+D38),0)"
    
    
    
    oSheet.Range("A39:D39").Borders(xlEdgeBottom).Weight = xlThick
    oSheet.Range("A40:D40").Borders(xlEdgeBottom).Weight = xlThick
    
    
    MsgBox "Report generated", vbOKOnly + vbInformation
    Unload frmStockVal
End Function


 
Public Function ReadFile(xPath As String, ByVal xFile As String) As String
    ReadFile = ""
    Dim MyChar
    MyChar = ""
    'On Error GoTo mfilenotfound
    Open xPath + xFile For Input As #1 ' Open file.
    Do While Not EOF(1)   ' Loop until end of file.
        MyChar = Input(1, #1)   ' Get one character.
        ReadFile = ReadFile + MyChar
        Debug.Print MyChar
    Loop
    Close #1   ' Close file.

'mfilenotfound:
'    ReadFile = ""
'        If Dir(xPath + xFile, vbHidden) = "" Then Exit Function
'    Open xPath + xFile For Input As #1
'    On Error Resume Next    ' to avoid input past eof error
'    Input #1, ReadFile
'    On Error GoTo 0
'    Close #1

End Function

