VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Begin VB.Form frmStockVal 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4455
   ClientLeft      =   120
   ClientTop       =   510
   ClientWidth     =   6690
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
   ScaleHeight     =   4455
   ScaleWidth      =   6690
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox CmbOption 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "Form1.frx":101CA
      Left            =   1440
      List            =   "Form1.frx":101D7
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   8640
      Width           =   1215
   End
   Begin VB.TextBox TxtDataBase 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   11
      Top             =   -1200
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox TxtServer 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   10
      Top             =   -1560
      Visible         =   0   'False
      Width           =   1815
   End
   Begin ProjetXPButton.XPButton CmdReport 
      Height          =   495
      Left            =   3720
      TabIndex        =   9
      Top             =   3600
      Width           =   1935
      _ExtentX        =   3413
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
   Begin MSComCtl2.DTPicker StartDate 
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Top             =   2400
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   39780353
      CurrentDate     =   40157
   End
   Begin VB.ComboBox CmbBranch 
      Height          =   315
      Left            =   1560
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   1920
      Width           =   4215
   End
   Begin MSComCtl2.DTPicker EndDate 
      Height          =   375
      Left            =   4560
      TabIndex        =   3
      Top             =   2400
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   39780353
      CurrentDate     =   40157
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridstore 
      Height          =   1335
      Left            =   1560
      TabIndex        =   8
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
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Option"
      Height          =   255
      Left            =   600
      TabIndex        =   15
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
      TabIndex        =   13
      Top             =   -1560
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "DataBase"
      Height          =   255
      Left            =   7560
      TabIndex        =   12
      Top             =   -1200
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Script "
      Height          =   255
      Left            =   600
      TabIndex        =   7
      Top             =   -360
      Width           =   735
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Store"
      Height          =   255
      Left            =   600
      TabIndex        =   6
      Top             =   -3120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "End Date"
      Height          =   255
      Left            =   3600
      TabIndex        =   5
      Top             =   2400
      Width           =   735
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Start Date"
      Height          =   255
      Left            =   600
      TabIndex        =   4
      Top             =   2400
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Branch"
      Height          =   255
      Left            =   600
      TabIndex        =   1
      Top             =   1920
      Width           =   735
   End
   Begin VB.Image Image2 
      Height          =   450
      Left            =   3360
      Picture         =   "Form1.frx":11040
      Top             =   240
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   1110
      Left            =   0
      Picture         =   "Form1.frx":155F9
      Top             =   240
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
    mb = Mid(CmbBranch.Text, 1, InStr(1, CmbBranch.Text, "-") - 1)
    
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
    Dim msqlstr As String, mtotqty As Double, mxqty As Double, mday As Integer, mdaydiff As Integer
    Dim mtot(7) As Currency
    Set oExcel = CreateObject("Excel.Application")
    oExcel.Visible = True
    Set oBook = oExcel.Workbooks.Add
    Set oSheet = oBook.Worksheets(1)
    mstdate = Format(StartDate.Value, "dd-mmm-yyyy")
    meddate = Format(EndDate.Value, "dd-mmm-yyyy")
    If DateValue(StartDate.Value) > DateValue(EndDate.Value) Then
        MsgBox "Starting date not accept greater then ending date", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbBranch.Text = "" Then
        MsgBox "No branch selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    mbranch = Mid(CmbBranch.Text, 1, InStr(1, CmbBranch.Text, "-") - 1)
    reportgenerate
End Sub


Private Sub Form_Load()
    'Call Main
    'TxtServer.Text = sname
    'TxtDataBase.Text = Nature + "001"
    'On Error GoTo err:
    'cnnData.Open "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" & TxtServer.Text & ";Initial Catalog=" & TxtDataBase.Text & ""
    'cnnData.Open "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" & gSQLServer & ";Initial Catalog=" & gNature001 & ""
    'cnnData.CommandTimeout = 1000
    
    'ActiveSheet.Rows.Clear
    StartDate.Value = Date
    EndDate.Value = Date
    
    'Me.Caption = "+ gDataBaseGen +"
    
    Dim rsgroup As New ADODB.Recordset
    rsgroup.CursorLocation = adUseClient
    Dim mGrp As String
    mGrp = findvalue("Select Code From Itemmaster Where Name = 'Metal'")
    
'    rsgroup.Open "select code,name from itemmaster where flag='L' And code not in (Select Code from Itemmaster i where GRP = '" + mGrp + "') order by name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
'    If rsgroup.RecordCount > 0 Then
'        Set gridgroup.DataSource = rsgroup
'        gridgroup.ColWidth(0) = 500
'        gridgroup.ColWidth(1) = 2000
'        gridgroup.ColWidth(2) = 4500
'    End If
'    rsgroup.Close
    
    Dim rscnn As New ADODB.Recordset
    rscnn.CursorLocation = adUseClient
    rscnn.Open "Select code+'-'+name as name from " + gDataBaseGen + ".dbo.tfatbranch where compcode = '001' order by code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rscnn.RecordCount > 0 Then
        CmbBranch.Clear
        Do Until rscnn.EOF
            CmbBranch.AddItem rscnn!Name
            rscnn.MoveNext
        Loop
    End If
    rscnn.Close
CmbBranch.ListIndex = 0
CmbBranch_LostFocus
'cmdstoreselect_Click
'cmdgroupselect_Click
End Sub
 
Private Function reportgenerate()
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mVal1 As Double, mval As Double, mqty As Double, mtotval As Double, mtotval1 As Double
    Dim msqlstr As String, mtotqty As Double
    Dim mtotalPurchase As Double, mtotalIPX As Double
    Dim mGrandTotal As Double
    
    If findvalue("select name from sysobjects where name='tempstock'") <> "" Then cnnData.Execute "drop table tempstock"
    If findvalue("select name from sysobjects where name='temppurch'") <> "" Then cnnData.Execute "drop table temppurch"
    mrow = 1
    If UCase(frmStockVal.Caption) = "TFATDEMO" Then
        oSheet.Cells(mrow, 1) = "SURAJ ENTERPRISE PVT LTD"
    ElseIf UCase(frmStockVal.Caption) = "TFATSIPL001" Then
        oSheet.Cells(mrow, 1) = "SURAJ IMPEX PVT LTD"
    ElseIf UCase(frmStockVal.Caption) = "TFATDSPL001" Then
        oSheet.Cells(mrow, 1) = "DINESH STAINLESS PVT LTD"
    ElseIf UCase(frmStockVal.Caption) = "TFATNMJ001" Then
        oSheet.Cells(mrow, 1) = "NISHA MAHESH JAIN"
    Else
        oSheet.Cells(mrow, 1) = ""
    End If
    mrow = mrow + 1
    oSheet.Cells(mrow, 5) = "From Date : " + Format(StartDate.Value, "DD/MM/YYYY") + " To Date : " + Format(EndDate.Value, "DD/MM/YYYY")
    oSheet.Range("A1:H1").Select
    Selection.Merge
    oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
    oSheet.Rows.Cells(1, 1).VerticalAlignment = xlCenter
    oSheet.Cells(1, 1).Font.Bold = True
    oSheet.Cells(1, 1).Font.Size = 12
    mrow = mrow + 2
     
    
    Dim mstr As String
    oSheet.Cells(mrow, 3) = "Purchase"
    oSheet.Cells(mrow, 3).Font.Bold = True
    oSheet.Cells(mrow, 3).Font.Size = 10
    
    oSheet.Range("C4:E4").Select
    Selection.Merge
    oSheet.Rows.Cells(4, 3).HorizontalAlignment = xlCenter
    oSheet.Rows.Cells(4, 3).VerticalAlignment = xlCenter
    
    oSheet.Cells(mrow, 6) = "Sales"
    oSheet.Cells(mrow, 6).Font.Bold = True
    oSheet.Cells(mrow, 6).Font.Size = 10
    
    oSheet.Range("F4:H4").Select
    Selection.Merge
    oSheet.Rows.Cells(4, 6).HorizontalAlignment = xlCenter
    oSheet.Rows.Cells(4, 6).VerticalAlignment = xlCenter
    
    mrow = mrow + 1
    oSheet.Cells(mrow, 1) = "Script Code"
    oSheet.Cells(mrow, 1).Font.Bold = True
    oSheet.Cells(mrow, 1).Font.Size = 10
    
    oSheet.Cells(mrow, 2) = "Script Name"
    oSheet.Cells(mrow, 2).Font.Bold = True
    oSheet.Cells(mrow, 2).Font.Size = 10
    
    oSheet.Cells(mrow, 3) = "Qty"
    oSheet.Cells(mrow, 3).Font.Bold = True
    oSheet.Cells(mrow, 3).Font.Size = 10
    oSheet.Cells(mrow, 4) = "Amt"
    oSheet.Cells(mrow, 4).Font.Bold = True
    oSheet.Cells(mrow, 4).Font.Size = 10
    
    oSheet.Cells(mrow, 5) = "Brokrage"
    oSheet.Cells(mrow, 5).Font.Bold = True
    oSheet.Cells(mrow, 5).Font.Size = 10
    
    oSheet.Cells(mrow, 6) = "Qty"
    oSheet.Cells(mrow, 6).Font.Bold = True
    oSheet.Cells(mrow, 6).Font.Size = 10
    
    oSheet.Cells(mrow, 7) = "Amt"
    oSheet.Cells(mrow, 7).Font.Bold = True
    oSheet.Cells(mrow, 7).Font.Size = 10
    
    oSheet.Cells(mrow, 8) = "Brokrage"
    oSheet.Cells(mrow, 8).Font.Bold = True
    oSheet.Cells(mrow, 8).Font.Size = 10
    
     mrow = mrow + 1
     mstr = " Select Stock.Code,ItemMaster.Name," _
              & " Cast(ABS(Sum(case when Stock.Qty>0 then Stock.Qty else 0 end)) as Decimal(15,3)) as Purch, " _
              & " Cast(ABS(Sum(case when Stock.Qty>0 then Stock.Amt else 0 end)) as Decimal(15,3)) as PurchAmt," _
              & " Cast(ABS(Sum(case when Stock.Qty>0 then Stock.NewRateLink  else 0 end)) as Decimal(15,3)) as PurchBrokrage, " _
              & " Cast(ABS(Sum(case when Stock.Qty<0 then Stock.Qty else 0 end)) as Decimal(12,0)) as Sales, " _
              & " Cast(ABS(Sum(case when Stock.Qty<0 then Stock.Amt else 0 end)) as Decimal(12,0)) as SalesAmt, " _
              & " Cast(ABS(Sum(case when Stock.Qty<0 then Stock.NewRateLink else 0 end)) as Decimal(15,3)) as SalesBrokrage " _
              & " From Stock Stock, ItemMaster ItemMaster, Stores Stores  Where ItemMaster.Code = Stock.Code  and Stock.Store = Stores.Code " _
              & " and Stock.DocDate between  '" + Format(StartDate.Value, "DD-MMM-YYYY") + "'  and  '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'   and Stock.Branch = '" + mbranch + "' And Left(Stock.Authorise,1) = 'A' And NotInStock = 0 " _
              & " and Stores.Branch = '" + mbranch + "' AND Stock.MainType IN ('PR','SL') AND ItemMaster.NonStock=0  GROUP BY stock.Code, ItemMaster.Name "
    
    Dim mrs As New ADODB.Recordset
    mrs.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
    
    If mrs.EOF <> True Then
        Do While mrs.EOF <> True
            oSheet.Cells(mrow, 1) = mrs!Code
            oSheet.Cells(mrow, 1).Font.Bold = False
            oSheet.Cells(mrow, 1).Font.Size = 10
            oSheet.Cells(mrow, 2) = mrs!Name
            oSheet.Cells(mrow, 2).Font.Bold = False
            oSheet.Cells(mrow, 2).Font.Size = 10
            oSheet.Cells(mrow, 3) = Val(mrs!Purch)
            oSheet.Cells(mrow, 3).Font.Bold = False
            oSheet.Cells(mrow, 3).Font.Size = 10
            oSheet.Cells(mrow, 4) = Val(mrs!PurchAmt)
            oSheet.Cells(mrow, 4).Font.Bold = False
            oSheet.Cells(mrow, 4).Font.Size = 10
    
            oSheet.Cells(mrow, 5) = Val(mrs!PurchBrokrage)
            oSheet.Cells(mrow, 5).Font.Bold = False
            oSheet.Cells(mrow, 5).Font.Size = 10
    
            oSheet.Cells(mrow, 6) = Val(mrs!Sales)
            oSheet.Cells(mrow, 6).Font.Bold = False
            oSheet.Cells(mrow, 6).Font.Size = 10
    
            oSheet.Cells(mrow, 7) = Val(mrs!SalesAmt)
            oSheet.Cells(mrow, 7).Font.Bold = False
            oSheet.Cells(mrow, 7).Font.Size = 10
    
            oSheet.Cells(mrow, 8) = Val(mrs!SalesBrokrage)
            oSheet.Cells(mrow, 8).Font.Bold = False
            oSheet.Cells(mrow, 8).Font.Size = 10
    
            mrow = mrow + 1
            mrs.MoveNext
        Loop
        
        oSheet.Cells(mrow, 1) = "TOTAL"
        oSheet.Cells(mrow, 1).Font.Bold = True
        oSheet.Cells(mrow, 1).Font.Size = 10
        oSheet.Cells(mrow, 3) = "=Sum(C6:C" & mrow - 1 & ")"
        oSheet.Cells(mrow, 3).Font.Bold = True
        oSheet.Cells(mrow, 3).Font.Size = 10
        oSheet.Cells(mrow, 4) = "=Sum(D6:D" & mrow - 1 & ")"
        oSheet.Cells(mrow, 4).Font.Bold = True
        oSheet.Cells(mrow, 4).Font.Size = 10
        oSheet.Cells(mrow, 5) = "=Sum(E6:E" & mrow - 1 & ")"
        oSheet.Cells(mrow, 5).Font.Bold = True
        oSheet.Cells(mrow, 5).Font.Size = 10
        oSheet.Cells(mrow, 6) = "=Sum(F6:F" & mrow - 1 & ")"
        oSheet.Cells(mrow, 6).Font.Bold = True
        oSheet.Cells(mrow, 6).Font.Size = 10
        oSheet.Cells(mrow, 7) = "=Sum(G6:G" & mrow - 1 & ")"
        oSheet.Cells(mrow, 7).Font.Bold = True
        oSheet.Cells(mrow, 7).Font.Size = 10
        oSheet.Cells(mrow, 8) = "=Sum(H6:H" & mrow - 1 & ")"
        oSheet.Cells(mrow, 8).Font.Bold = True
        oSheet.Cells(mrow, 8).Font.Size = 10
        
        MsgBox "Report generated", vbOKOnly + vbInformation
    Else
       MsgBox "No data found", vbOKOnly + vbInformation
    End If
    
End Function


 
