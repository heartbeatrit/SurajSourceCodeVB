VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2olds.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Begin VB.Form frmStockVal 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6240
   ClientLeft      =   120
   ClientTop       =   510
   ClientWidth     =   7410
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
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   Picture         =   "Form1.frx":0ECA
   ScaleHeight     =   6240
   ScaleWidth      =   7410
   StartUpPosition =   2  'CenterScreen
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridType 
      Height          =   2895
      Left            =   1800
      TabIndex        =   12
      Top             =   2280
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   5106
      _Version        =   393216
      RowHeightMin    =   350
      BackColorBkg    =   12648447
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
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
      Left            =   5640
      TabIndex        =   1
      Top             =   5400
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
      Left            =   4560
      TabIndex        =   0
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
      Format          =   102498305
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
   Begin MSComCtl2.DTPicker txtFromdate 
      Height          =   375
      Left            =   1800
      TabIndex        =   14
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
      Format          =   102498305
      CurrentDate     =   40157
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "To Date"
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
      Left            =   3480
      TabIndex        =   15
      Top             =   1680
      Width           =   975
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "TYPE"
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
      Left            =   360
      TabIndex        =   13
      Top             =   2160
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
      Left            =   360
      TabIndex        =   2
      Top             =   1680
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
    Dim mRow As Double, mrowsel As Integer
    Dim mStdate As String, meddate As String
    Public cnt As New ADODB.Connection
    Public stSQL As String
    Public oExcel As New Application
    Public oBook As Workbook
    Public oSheet As Worksheet, Osheet2 As Worksheet
    Public rnStart As Range
    Public stADO As String, AddonRate As String
    Dim mOAType As String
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
    'mstdate = Format(StartDate.Value, "dd-mmm-yyyy")
    meddate = Format(EndDate.Value, "dd-mmm-yyyy")
    reportgenerate
End Sub


Private Sub Form_Load()
    EndDate.Value = Date
    Dim mRMType As String
    mRMType = ReadFile(App.Path + "\TfatOAType.inf", "")
    Dim mType As String
    mType = mRMType
    Dim mRs As New ADODB.Recordset
    txtFromdate.Value = "01-Apr-2010"
    mRs.Open "Select Code+'-'+Name as BookName,Code From Doctypes Where Branch = 'HO' And Subtype = 'OS' and Left(Code,1) <>'%' Order BY Code", cnnData, adOpenStatic, adLockReadOnly
    If mRs.EOF <> True Then
        'Do While mRs.EOF <> True
            Set GridType.DataSource = mRs
        'Loop
    End If
    mRs.Close
    GridType.ColWidth(2) = 0
    GridType.ColWidth(1) = 3000
    GridType.ColWidth(0) = 500
    Dim i As Integer, mRow As Integer, mCol As Integer
    If mType <> "" Then
    For i = 1 To GridType.Rows - 1
        If InStr(1, mType, Trim(GridType.TextMatrix(i, 2))) <> 0 Then
            GridType.Col = 0
            GridType.Row = i
            Set GridType.CellPicture = ImageSelect.Picture
        Else
            GridType.Col = 0
            GridType.Row = i
            Set GridType.CellPicture = LoadPicture()
        End If
    Next
    End If
End Sub
 
Private Function reportgenerate()
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mVal1 As Double, mval As Double, mqty As Double, mtotval As Double, mtotval1 As Double
    Dim msqlstr As String, mtotqty As Double
    Dim mtotalPurchase As Double, mtotalIPX As Double
    Dim mGrandTotal As Double
    Dim mStdate As String
    mStdate = Format(txtFromdate.Value, "DD-MMM-YYYY")
    If findvalue("select name from sysobjects where name='tempstock'") <> "" Then cnnData.Execute "drop table tempstock"
    If findvalue("select name from sysobjects where name='temppurch'") <> "" Then cnnData.Execute "drop table temppurch"
    mRow = 2
    oSheet.Cells(mRow, 1) = "Suraj Limited - Ahmedabad"
    oSheet.Cells.Font.Size = 14
    oSheet.Cells.Font.Bold = True
    'oSheet.Range("A1:D1").Borders(xlEdgeBottom).Weight = xlThick
    'oSheet.Range("A2:D2").Borders(xlEdgeBottom).Weight = xlThick
    oSheet.Cells(mRow, 13) = "Date :- "
    oSheet.Cells(mRow, 14) = Format(EndDate.Value, "DD/MM/YYYY")
    oSheet.Cells.Font.Size = 12
    oSheet.Cells.Font.Bold = True
    
    
    oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
    oSheet.Rows.Cells(1, 1).VerticalAlignment = xlCenter
    
    mRow = mRow + 3
    
    
    'Order details
    If findvalue("select name from sysobjects where name='tempstockRM'") <> "" Then cnnData.Execute "drop table tempstockRM"
    If findvalue("select name from sysobjects where name='tempstockCAP'") <> "" Then cnnData.Execute "drop table tempstockCAP"
    If findvalue("select name from sysobjects where name='tempstockGEN'") <> "" Then cnnData.Execute "drop table tempstockGEN"
    Dim mRMType As String, mCAPTYPE As String, mGENType As String
    
    'mGENType = ReadFile(App.Path + "\GenType.inf", "")
    'mCAPTYPE = ReadFile(App.Path + "\CapitalType.inf", "")
    TypeCollect
    Dim mstr As String
    mstr = " Select cast(Year(Orders.DeliveryDate) as varchar)+' ' + datename(mm,Orders.DeliveryDate) as Descr," _
           & "  Ordersstk.Srl as OANo,Ordersstk.SNo as OASno,(Select Name From Master Where Code = Ordersstk.Party) as Party,Orders.docdate, " _
           & "  Orders.DeliveryDate,Orders.Revdate,Ordersstk.Code,Ordersstk.XOD,Ordersstk.XTHK,Ordersstk.XGRADE,Ordersstk.XLength,Ordersstk.XSPEC,Ordersstk.XWFI,Ordersstk.XRadius, " _
           & "  Sum(round(Ordersstk.Qty,0)) as Qty,Sum(Round(Pending,0)) as PendingQty,Sum(Round(Pending*Rate,0)) as PendingOAAmt " _
           & "    into tempstockrm FROM Ordersstk Inner join Orders On Ordersstk.Branch = Orders.branch And Ordersstk.YearCode = Orders.YearCode " _
           & "    And Ordersstk.Type = Orders.Type And Ordersstk.Prefix = Orders.Prefix And OrdersStk.Srl = Orders.Srl " _
           & "     Inner Join ItemMaster on Itemmaster.Code = Ordersstk.Code " _
           & "  Where Ordersstk.Branch = 'HO' And (Cancflag= 0 And closeflag=0)" _
           & "  And Ordersstk.DocDate Between '" + Format(mStdate, "DD-MMM-YYYY") + "' And '" + Format(meddate, "DD-MMM-YYYY") + "'" _
           & "    And Ordersstk.Type IN (" + mOAType + ") And Pending> 1 group By Ordersstk.Srl,Ordersstk.Code,Ordersstk.Sno,Ordersstk.Party,Itemmaster.Name,Orders.DeliveryDate,Orders.RevDate," _
           & " ordersstk.XOD , ordersstk.XTHK, ordersstk.XGRADE, ordersstk.XLength, ordersstk.XSPEC, ordersstk.XWFI, ordersstk.XRadius, Orders.DocDate " _
           & " Order by Orders.DeliveryDate,ordersstk.Srl,Ordersstk.Sno"
 
    cnnData.Execute mstr
    
    Dim mAbc As New ADODB.Recordset
    
    
            oSheet.Cells(mRow, 1) = "OA No"
            oSheet.Cells(mRow, 2) = "OA Sno"
            oSheet.Cells(mRow, 3) = "Party"
            oSheet.Cells(mRow, 4) = "Delivery Date"
            oSheet.Cells(mRow, 5) = "Code"
            oSheet.Cells(mRow, 6) = "OD"
            oSheet.Cells(mRow, 7) = "THK"
            oSheet.Cells(mRow, 8) = "GRADE"
            oSheet.Cells(mRow, 9) = "SPEC"
            oSheet.Cells(mRow, 10) = "LENGTH"
            oSheet.Cells(mRow, 11) = "WFI"
            oSheet.Cells(mRow, 12) = "Radius"
            
            oSheet.Cells(mRow, 13) = "OA Qty"
            oSheet.Cells(mRow, 14) = "Executed"
            oSheet.Cells(mRow, 15) = "Pending Qty"
            oSheet.Cells(mRow, 16) = "Pending Amt"
            
    mRow = mRow + 1
    Dim mDescr As String, mOANo As String, mOAtotal As Double, mGtotalAmt As Double, mOAqty As Double, mGtotalQty As Double, mPending As Double
    mAbc.Open "Select * From TempStockRM where PendingQty > 1 Order by Deliverydate,OANo,OASNo", cnnData, adOpenDynamic, adLockReadOnly
    If mAbc.EOF <> True Then
        Do While mAbc.EOF <> True
            If mDescr = "" Or mDescr <> mAbc!Descr Then
               If mDescr <> "" Then
                    mRow = mRow + 1
                    If mOANo <> "" Then
                        'mRow = mRow + 1
                        oSheet.Cells(mRow, 1) = "Sub Total :"
                        oSheet.Cells(mRow, 13) = Val(mOAqty)
                        oSheet.Cells(mRow, 14) = Val(Val(mOAqty) - Val(mPending))
                        oSheet.Cells(mRow, 15) = Val(mPending)
                        oSheet.Cells(mRow, 16) = Val(mOAtotal)
                        
                        oSheet.Cells(mRow, 1).Font.Size = "11"
                        oSheet.Cells(mRow, 13).Font.Size = "11"
                        oSheet.Cells(mRow, 14).Font.Size = "11"
                        oSheet.Cells(mRow, 15).Font.Size = "11"
                        oSheet.Cells(mRow, 16).Font.Size = "11"
                        oSheet.Cells(mRow, 1).Font.Bold = True
                        oSheet.Cells(mRow, 13).Font.Bold = True
                        oSheet.Cells(mRow, 14).Font.Bold = True
                        oSheet.Cells(mRow, 15).Font.Bold = True
                        oSheet.Cells(mRow, 16).Font.Bold = True
                        mOAtotal = 0
                        mOAqty = 0
                        mPending = 0
                        mRow = mRow + 1
                        End If
                    oSheet.Cells(mRow, 1) = "Total :"
                    oSheet.Cells(mRow, 13) = Val(findvalue("select SUM(Qty) from TempStockRM where descr = '" + mDescr + "'"))
                    oSheet.Cells(mRow, 14) = Val(findvalue("select SUM(Qty-PendingQty) from TempStockRM where descr = '" + mDescr + "'"))
                    oSheet.Cells(mRow, 15) = Val(findvalue("select SUM(PendingQty) from TempStockRM where descr = '" + mDescr + "'"))
                    oSheet.Cells(mRow, 16) = Val(findvalue("select SUM(PendingOAAmt) from TempStockRM where descr = '" + mDescr + "'"))
                    oSheet.Cells(mRow, 1).Font.Size = "11"
                    oSheet.Cells(mRow, 13).Font.Size = "11"
                    oSheet.Cells(mRow, 14).Font.Size = "11"
                    oSheet.Cells(mRow, 15).Font.Size = "11"
                    oSheet.Cells(mRow, 16).Font.Size = "11"
                    oSheet.Cells(mRow, 1).Font.Bold = True
                    oSheet.Cells(mRow, 13).Font.Bold = True
                    oSheet.Cells(mRow, 14).Font.Bold = True
                    oSheet.Cells(mRow, 15).Font.Bold = True
                    oSheet.Cells(mRow, 16).Font.Bold = True
                    mOANo = ""
                End If
                mRow = mRow + 1
                oSheet.Cells(mRow, 1) = mAbc!Descr
                oSheet.Cells(mRow, 1).Font.Bold = True
                oSheet.Cells(mRow, 1).Font.Size = "12"
                mDescr = mAbc!Descr
                mRow = mRow + 1
            Else
                mRow = mRow + 1
                oSheet.Cells(mRow, 1) = ""
                mDescr = mAbc!Descr
                oSheet.Cells(mRow, 1).Font.Bold = True
            End If
            If mOANo = "" Or mOANo <> mAbc!OANO Then
              If mOANo <> "" Then
                    'mRow = mRow + 1
                    oSheet.Cells(mRow, 1) = "Sub Total :"
                    oSheet.Cells(mRow, 13) = Val(mOAqty)
                    oSheet.Cells(mRow, 14) = Val(mOAqty - mPending)
                    oSheet.Cells(mRow, 15) = Val(mPending)
                    oSheet.Cells(mRow, 16) = Val(mOAtotal)
                    oSheet.Cells(mRow, 1).Font.Size = "11"
                    oSheet.Cells(mRow, 13).Font.Size = "11"
                    oSheet.Cells(mRow, 14).Font.Size = "11"
                    oSheet.Cells(mRow, 1).Font.Bold = True
                    oSheet.Cells(mRow, 13).Font.Bold = True
                    oSheet.Cells(mRow, 14).Font.Bold = True
                    mOAtotal = 0
                    mOAqty = 0
                    mPending = 0
                    mRow = mRow + 1
                End If
            Else
                  '  mOAtotal = 0
                  '  mOAqty = 0
            End If
            
            oSheet.Cells(mRow, 1) = mAbc!OANO
            oSheet.Cells(mRow, 1).Font.Bold = False
            oSheet.Cells(mRow, 2) = mAbc!OASNo
            oSheet.Cells(mRow, 2).Font.Bold = False
            oSheet.Cells(mRow, 3) = mAbc!Party
            oSheet.Cells(mRow, 4) = Format(mAbc!DeliveryDate, "DD-MMM-YYYY")
            oSheet.Cells(mRow, 5) = mAbc!Code
            oSheet.Cells(mRow, 6) = mAbc!xOd
            oSheet.Cells(mRow, 7) = mAbc!xthk
            oSheet.Cells(mRow, 8) = mAbc!xGrade
            oSheet.Cells(mRow, 9) = mAbc!xspec
            oSheet.Cells(mRow, 10) = mAbc!xlength
            oSheet.Cells(mRow, 11) = mAbc!xWFI
            oSheet.Cells(mRow, 12) = mAbc!xRadius
            oSheet.Cells(mRow, 13) = mAbc!qty
            oSheet.Cells(mRow, 14) = mAbc!qty - mAbc!PendingQty
            oSheet.Cells(mRow, 15) = mAbc!PendingQty
            oSheet.Cells(mRow, 16) = mAbc!PendingOAAmt
            
            oSheet.Cells(mRow, 3).Font.Size = "10"
            oSheet.Cells(mRow, 4).Font.Size = "10"
            oSheet.Cells(mRow, 5).Font.Size = "10"
            oSheet.Cells(mRow, 6).Font.Size = "10"
            oSheet.Cells(mRow, 7).Font.Size = "10"
            oSheet.Cells(mRow, 8).Font.Size = "10"
            oSheet.Cells(mRow, 9).Font.Size = "10"
            oSheet.Cells(mRow, 10).Font.Size = "10"
            oSheet.Cells(mRow, 11).Font.Size = "10"
            oSheet.Cells(mRow, 12).Font.Size = "10"
            oSheet.Cells(mRow, 13).Font.Size = "10"
            oSheet.Cells(mRow, 14).Font.Size = "10"
            oSheet.Cells(mRow, 15).Font.Size = "10"
            oSheet.Cells(mRow, 16).Font.Size = "10"
            oSheet.Cells(mRow, 1).Font.Size = "10"
            oSheet.Cells(mRow, 2).Font.Size = "10"
            oSheet.Cells(mRow, 3).Font.Bold = False
            oSheet.Cells(mRow, 4).Font.Bold = False
            oSheet.Cells(mRow, 5).Font.Bold = False
            oSheet.Cells(mRow, 6).Font.Bold = False
            oSheet.Cells(mRow, 7).Font.Bold = False
            oSheet.Cells(mRow, 8).Font.Bold = False
            oSheet.Cells(mRow, 9).Font.Bold = False
            oSheet.Cells(mRow, 10).Font.Bold = False
            oSheet.Cells(mRow, 11).Font.Bold = False
            oSheet.Cells(mRow, 12).Font.Bold = False
            oSheet.Cells(mRow, 13).Font.Bold = False
            oSheet.Cells(mRow, 14).Font.Bold = False
            oSheet.Cells(mRow, 15).Font.Bold = False
            oSheet.Cells(mRow, 16).Font.Bold = False
            
            mOAtotal = mOAtotal + Val(mAbc!PendingOAAmt)
            mOAqty = mOAqty + Val(mAbc!qty)
            mPending = mPending + Val(mAbc!PendingQty)
            
            mGtotalQty = mGtotalQty + Val(mOAqty)
            mGtotalAmt = mGtotalAmt + Val(mOAtotal)
            
            mOANo = mAbc!OANO
            'mRow = mRow + 1
            mAbc.MoveNext
        Loop
    End If
    mAbc.Close
             If mDescr <> "" Then
                    mRow = mRow + 1
                    If mOANo <> "" Then
                        'mRow = mRow + 1
                        oSheet.Cells(mRow, 1) = "Sub Total :"
                        oSheet.Cells(mRow, 13) = Val(mOAqty)
                        oSheet.Cells(mRow, 14) = Val(mOAqty - mPending)
                        oSheet.Cells(mRow, 15) = Val(mPending)
                        oSheet.Cells(mRow, 16) = Val(mOAtotal)
                        oSheet.Cells(mRow, 1).Font.Size = "11"
                        oSheet.Cells(mRow, 13).Font.Size = "11"
                        oSheet.Cells(mRow, 14).Font.Size = "11"
                        oSheet.Cells(mRow, 15).Font.Size = "11"
                        oSheet.Cells(mRow, 16).Font.Size = "11"
                        oSheet.Cells(mRow, 1).Font.Bold = True
                        oSheet.Cells(mRow, 13).Font.Bold = True
                        oSheet.Cells(mRow, 14).Font.Bold = True
                        oSheet.Cells(mRow, 15).Font.Bold = True
                        oSheet.Cells(mRow, 16).Font.Bold = True
                        mOAtotal = 0
                        mOAqty = 0
                        mRow = mRow + 1
                        End If
                    oSheet.Cells(mRow, 1) = "Total :"
                    oSheet.Cells(mRow, 13) = Val(findvalue("select SUM(Qty) from TempStockRM where descr = '" + mDescr + "'"))
                    oSheet.Cells(mRow, 14) = Val(findvalue("select SUM(Qty-PendingQty) from TempStockRM where descr = '" + mDescr + "'"))
                    oSheet.Cells(mRow, 15) = Val(findvalue("select SUM(PendingQty) from TempStockRM where descr = '" + mDescr + "'"))
                    oSheet.Cells(mRow, 16) = Val(findvalue("select SUM(PendingOAAmt) from TempStockRM where descr = '" + mDescr + "'"))
                    oSheet.Cells(mRow, 1).Font.Size = "11"
                    oSheet.Cells(mRow, 13).Font.Size = "11"
                    oSheet.Cells(mRow, 14).Font.Size = "11"
                    oSheet.Cells(mRow, 15).Font.Size = "11"
                    oSheet.Cells(mRow, 16).Font.Size = "11"
                    oSheet.Cells(mRow, 1).Font.Bold = True
                    oSheet.Cells(mRow, 13).Font.Bold = True
                    oSheet.Cells(mRow, 14).Font.Bold = True
                    oSheet.Cells(mRow, 15).Font.Bold = True
                    oSheet.Cells(mRow, 16).Font.Bold = True
                    mOANo = ""
            End If
                    mRow = mRow + 1
                    oSheet.Cells(mRow, 1) = "Grand Total :"
                    oSheet.Cells(mRow, 13) = Val(findvalue("select SUM(Qty) from TempStockRM"))
                    oSheet.Cells(mRow, 14) = Val(findvalue("select SUM(Qty-PendingQty) from TempStockRM"))
                    oSheet.Cells(mRow, 15) = Val(findvalue("select SUM(PendingQty) from TempStockRM"))
                    oSheet.Cells(mRow, 16) = Val(findvalue("select SUM(PendingOAAmt) from TempStockRM"))
                    oSheet.Cells(mRow, 1).Font.Size = "11"
                    oSheet.Cells(mRow, 13).Font.Size = "11"
                    oSheet.Cells(mRow, 14).Font.Size = "11"
                    oSheet.Cells(mRow, 15).Font.Size = "11"
                    oSheet.Cells(mRow, 16).Font.Size = "11"
                    oSheet.Cells(mRow, 1).Font.Bold = True
                    oSheet.Cells(mRow, 13).Font.Bold = True
                    oSheet.Cells(mRow, 14).Font.Bold = True
                    oSheet.Cells(mRow, 15).Font.Bold = True
                    oSheet.Cells(mRow, 16).Font.Bold = True
            
            oSheet.Range("A5:A" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("B5:B" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("C5:C" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("D5:D" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("E5:E" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("F5:F" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("G5:G" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("H5:H" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("I5:I" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("J5:J" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("K5:K" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("L5:L" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("M5:M" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("N5:N" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("O5:O" & mRow & "").Borders.LineStyle = xlContinuous
            oSheet.Range("P5:P" & mRow & "").Borders.LineStyle = xlContinuous
    oSheet.Columns.AutoFit
    oSheet.Cells(mRow, 1).ColumnWidth = 13.71
    MsgBox "Report generated", vbOKOnly + vbInformation
End Function


 
Public Function ReadFile(xPath As String, ByVal xFile As String) As String
    ReadFile = ""
    Dim MyChar
    MyChar = ""
    'On Error Resume Next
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

Private Sub GridType_DblClick()
    GridType.Row = GridType.RowSel
    GridType.Col = 0
    If GridType.CellPicture.Type = 0 Then
        Set GridType.CellPicture = ImageSelect.Picture
    Else
        Set GridType.CellPicture = LoadPicture()
    End If
End Sub
Private Function TypeCollect()
    Dim i As Integer
    mOAType = ""
    For i = 1 To GridType.Rows - 1
        GridType.Col = 0
        GridType.Row = i
        If GridType.CellPicture.Type <> 0 Then
            mOAType = mOAType + "'" + GridType.TextMatrix(i, 2) + "',"
        End If
    Next
    If mOAType <> "" Then mOAType = Mid(mOAType, 1, Len(mOAType) - 1)
End Function

