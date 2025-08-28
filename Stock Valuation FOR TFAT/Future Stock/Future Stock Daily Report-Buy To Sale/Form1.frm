VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmStockVal 
   Appearance      =   0  'Flat
   BackColor       =   &H80000003&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Future Stock "
   ClientHeight    =   7500
   ClientLeft      =   120
   ClientTop       =   510
   ClientWidth     =   6480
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
   ScaleHeight     =   7500
   ScaleWidth      =   6480
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtbuyper 
      Appearance      =   0  'Flat
      Height          =   375
      Left            =   1800
      TabIndex        =   30
      Top             =   6360
      Width           =   1095
   End
   Begin VB.OptionButton OptPShow 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      Caption         =   "(%) Show in Report"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   1800
      TabIndex        =   27
      Top             =   8160
      Width           =   1935
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridstore 
      Height          =   495
      Left            =   7320
      TabIndex        =   24
      Top             =   3120
      Visible         =   0   'False
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   873
      _Version        =   393216
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin ProjetXPButton.XPButton cmdstoreselect 
      Height          =   255
      Left            =   600
      TabIndex        =   23
      Top             =   8400
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   450
      Caption         =   "XPButton1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   120
      ScaleHeight     =   1185
      ScaleWidth      =   4185
      TabIndex        =   14
      Top             =   8400
      Visible         =   0   'False
      Width           =   4215
      Begin VB.OptionButton OptAbove5999 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Above 60.00"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2520
         TabIndex        =   22
         Top             =   840
         Width           =   1935
      End
      Begin VB.OptionButton Opt5999 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Up to 59.99"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2520
         TabIndex        =   21
         Top             =   480
         Width           =   1935
      End
      Begin VB.OptionButton Opt899 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "8.99"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2520
         TabIndex        =   20
         Top             =   120
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.OptionButton OptMax 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "410001 and Above"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   1560
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.OptionButton Opt410 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "310001 to 410000"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   1200
         Visible         =   0   'False
         Width           =   1935
      End
      Begin VB.OptionButton Opt310 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "Above 210000"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   840
         Width           =   1935
      End
      Begin VB.OptionButton Opt210 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "110001 to 210000"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   16
         Top             =   480
         Width           =   1935
      End
      Begin VB.OptionButton Opt110 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "0 to 110000"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   120
         Width           =   1935
      End
   End
   Begin VB.ComboBox CmbOption 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "Form1.frx":101CA
      Left            =   1440
      List            =   "Form1.frx":101D7
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   8640
      Width           =   1215
   End
   Begin VB.TextBox TxtDataBase 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   9
      Top             =   -1200
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox TxtServer 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   8
      Top             =   -1560
      Visible         =   0   'False
      Width           =   1815
   End
   Begin ProjetXPButton.XPButton CmdReport 
      Height          =   495
      Left            =   4080
      TabIndex        =   2
      Top             =   6840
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
      Left            =   1800
      TabIndex        =   0
      Top             =   2760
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
      Format          =   3932161
      CurrentDate     =   40157
   End
   Begin VB.ComboBox CmbBranch 
      Height          =   315
      Left            =   1800
      TabIndex        =   3
      Text            =   "Combo1"
      Top             =   2280
      Width           =   4215
   End
   Begin MSComCtl2.DTPicker EndDate 
      Height          =   375
      Left            =   4800
      TabIndex        =   1
      Top             =   2760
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
      Format          =   3932161
      CurrentDate     =   40157
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridgroup 
      Height          =   2655
      Left            =   1800
      TabIndex        =   25
      Top             =   3360
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   4683
      _Version        =   393216
      BackColorBkg    =   -2147483634
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Buy %"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   29
      Top             =   6360
      Width           =   1215
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Future - Buy to Sale Report"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   375
      Left            =   0
      TabIndex        =   28
      Top             =   1560
      Width           =   6375
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Product Group"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   26
      Top             =   3360
      Width           =   1575
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Option"
      Height          =   255
      Left            =   600
      TabIndex        =   13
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
      TabIndex        =   11
      Top             =   -1560
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "DataBase"
      Height          =   255
      Left            =   7560
      TabIndex        =   10
      Top             =   -1200
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Store"
      Height          =   255
      Left            =   600
      TabIndex        =   7
      Top             =   -3120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "End Date"
      Height          =   255
      Left            =   3840
      TabIndex        =   6
      Top             =   2760
      Width           =   735
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Start Date"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   2760
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Branch"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   2280
      Width           =   735
   End
   Begin VB.Image Image2 
      Height          =   450
      Left            =   3360
      Picture         =   "Form1.frx":11040
      Top             =   0
      Width           =   1800
   End
   Begin VB.Image Image1 
      Height          =   1110
      Left            =   0
      Picture         =   "Form1.frx":155F9
      Top             =   0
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
    Dim mbranch As String, mYearCode As String
    Dim mrow As Double, mrowsel As Integer
    Dim mstdate As String, meddate As String
    Public cnt As New ADODB.Connection
    Public stSQL As String
    Public oExcel As New Application
    Public oBook As workbook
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
    
    rsstore.Open "select code,name from stores Where branch = '" + mb + "' group by code,name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsstore.RecordCount > 0 Then
        Set gridstore.DataSource = rsstore
        gridstore.ColWidth(0) = 500
        gridstore.ColWidth(1) = 0
        gridstore.ColWidth(2) = 4000
    End If
    rsstore.Close
   ' cmdstoreselect_Click
End Sub

'Private Sub cmdgroupselect_Click()
'    gridselectunselect gridgroup, cmdgroupselect, 0, ImageSelect
'    If cmdgroupselect.Caption = "&Select All" Then
'        cmdgroupselect.Caption = "&Unselect All"
'    Else
'        cmdgroupselect.Caption = "&Select All"
'    End If
'End Sub

Private Sub CmdReport_Click()
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mval As Double, mqty As Double, mtotval As Double
    Dim msqlstr As String, mtotqty As Double, mxqty As Double, mday As Integer, mdaydiff As Integer
    Dim mtot(7) As Currency
    mstdate = Format(StartDate.Value, "dd-mmm-yyyy")
    meddate = Format(EndDate.Value, "dd-mmm-yyyy")
    'Excel.Sheets(1).Delete
    If DateValue(StartDate.Value) > DateValue(EndDate.Value) Then
        MsgBox "Starting date not accept greater then ending date", vbOKOnly + vbInformation
        Exit Sub
    End If
    If CmbBranch.Text = "" Then
        MsgBox "No branch selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    mbranch = Mid(CmbBranch.Text, 1, InStr(1, CmbBranch.Text, "-") - 1)
    groupcollect
    If mGroup = "" Then
        MsgBox "Dear User, No Product Group Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    storecollect
'    If mstore = "" Then
'        MsgBox "Dear User, No Store Selected", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    reportgenerate
End Sub
 
'Private Sub gridgroup_dblClick()
'    gridgroup.Row = gridgroup.RowSel
'    gridgroup.Col = 0
'    If gridgroup.CellPicture.Type = 0 Then
'        Set gridgroup.CellPicture = ImageSelect.Picture
'    Else
'        Set gridgroup.CellPicture = LoadPicture()
'    End If
'End Sub

'Private Sub gridstore_Click()
'    gridstore.Row = gridstore.RowSel
'    gridstore.Col = 0
'    If gridstore.CellPicture.Type = 0 Then
'        Set gridstore.CellPicture = ImageSelect.Picture
'    Else
'        Set gridstore.CellPicture = LoadPicture()
'    End If
'End Sub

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
    
    Dim rsgroup As New ADODB.Recordset
   ' Dim rsgroup As New ADODB.Recordset
    rsgroup.CursorLocation = adUseClient
    rsgroup.Open "select name+'-'+Code as Name from itemmaster where flag='G' order by 1", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsgroup.RecordCount > 0 Then
        gridgroup.Clear
         Set gridgroup.DataSource = rsgroup
    End If
    rsgroup.Close
    gridgroup.ColWidth(0) = 300
    gridgroup.ColWidth(1) = 2500
    
    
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
'    cmdstoreselect_Click
End Sub
Private Function groupcollect()
    mGroup = ""
    For i = 1 To gridgroup.Rows - 1
        gridgroup.Col = 0
        gridgroup.Row = i
        If gridgroup.CellPicture.Type <> 0 Then
           mGroup = mGroup + "'" + Right(gridgroup.TextMatrix(i, 1), 6) + "',"
        End If
    Next
   ' mGroup = "'" + Right(CmbGroup.Text, 6) + "'"
    If mGroup <> "" Then mGroup = Mid(mGroup, 1, Len(mGroup) - 1)
End Function

Private Function storecollect()
    mstore = ""
'    For i = 1 To gridstore.Rows - 1
'        gridstore.Col = 0
'        gridstore.Row = i
'        If gridstore.CellPicture.Type <> 0 Then
'            mstore = mstore + "'" + gridstore.TextMatrix(i, 1) + "',"
'        End If
'    Next
'    If mstore <> "" Then mstore = Mid(mstore, 1, Len(mstore) - 1)
        mstore = "'000001','100000','110000'"
End Function

Private Function reportgenerate()
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mVal1 As Double, mval As Double, mqty As Double, mtotval As Double, mtotval1 As Double
    Dim msqlstr As String, mtotqty As Double
    Dim mtotalPurchase As Double, mtotalIPX As Double
    Dim mGrandTotal As Double
    
    If findvalue("select name from sysobjects where name='tempstock'") <> "" Then cnnData.Execute "drop table tempstock"
    If findvalue("select name from sysobjects where name='tempstock1'") <> "" Then cnnData.Execute "drop table tempstock1"
    If findvalue("select name from sysobjects where name='temppurch'") <> "" Then cnnData.Execute "drop table temppurch"
    If findvalue("select name from sysobjects where name='PStock'") <> "" Then cnnData.Execute "drop table PStock"
    Dim mString As String
          
          If findvalue("Select isnull(Name,'') from sysobjects where Name = 'TmpStkval1'") <> "" Then
                cnnData.Execute "Drop table tmpstkval1"
          End If
          mString = " Create Table TmpStkVal1 (Code varchar(100),ExpDate varchar(10),BuyQty Money,BuyPer Money,BuyRate Money,Buyamt money," _
                    & " SQty Money,SRate Money,SAmt Money,Clos Money,GL Money,PL Money)"
          
          cnnData.Execute mString
          
'    msqlstr = "Select * into tempstock1 from (Select itemmaster.code," _
'            & " Itemmaster.Name as name, " _
'            & " abs(sum(Qty)) as REC, " _
'            & " Avg(Rate) as Value, " _
'            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull((select Sum(Qty) from Stock S  Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A' and Docdate<'" + mstdate + "'),0) + Isnull(sum(qty),0) as stock " _
'            & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and  docdate between '" + mstdate + "' and '" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
'            & " Where itemmaster.Grp in (" + mGroup + ")" _
'            & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"

     msqlstr = "Select * into tempstock1 from (Select itemmaster.code," _
                & " Itemmaster.Name as name, " _
                & " isnull(abs(sum(Qty)),0) as Rec, " _
                & " isnull(abs(Sum(Qty*Rate)),0) as Value, " _
                & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)" _
                & " + Isnull((select Sum(Qty) from Stock S Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A' and Docdate <'" + mstdate + "'),0)" _
                & " + Isnull(sum(qty),0) as stock " _
                & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and Docdate between '" + mstdate + "' and '" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
                & " Where itemmaster.Grp in (" + mGroup + ") " _
                & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"
   
   
    cnnData.CommandTimeout = 3000
    cnnData.Execute msqlstr
    
    msqlstr = "Update TempStock1 set Rec = Stock "
    cnnData.Execute msqlstr
    
    msqlstr = "Update TempStock1 set Rec = abs(Rec) "
    cnnData.Execute msqlstr
        
    msqlstr = "Select * into tempstock From tempstock1 where stock>0"
    cnnData.Execute msqlstr
    
    Dim mIRate As String, IPXRate As Double, PurchaseRate As Double, mAddonRate As Double
        Dim OldIpxrate As Double, OldPurchaserate As Double, OldAddonRate As Double
'
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select * into temppurch from (select type,prefix,srl,sno,subtype,code,abs(qty) as Qty,rate,NewRate,amt,docdate,touchvalue,TaxAmt,Addtax,Disc,DiscAmt from stock where  stock.Branch = '" + mbranch + "' and code in (select Code From Itemmaster i Where Grp in (" + mGroup + ")) and subtype in ('RP') And docdate<='" + meddate + "' and left(authorise,1)='A' and qty>0 and notinstock=0) as a"
'
'
'    'cnnData.Execute "Select * into temppurch from (Select yearcode,type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue from stock where code in (select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RS')  and docdate<='" + meddate + "' and left(authorise,1)='A' and qty< 0 and notinstock=0) as a"
    cnnData.Execute "Create Index TPurch_0 On TempPurch (type,prefix,sno,srl)"
'
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select type,prefix,srl,sno,subtype,code,abs(qty) as Qty,rate,amt,docdate,touchvalue,Left(chlnnumber,3) as CType,substring(chlnnumber,4,8) as CPrefix,substring(chlnnumber,12,5) as CSno,Right(chlnnumber,6) as CSrl Into PStock From Stock Where  stock.Branch = '" + mbranch + "' And stock.docdate<='" + meddate + "'  and Code in (select code from itemmaster  i where grp in (" + mGroup + "))"
    cnnData.Execute "Create Index PStock_0 On PStock (Ctype,Cprefix,Csno,Csrl)"
'
    cnnData.Execute "Alter Table Temppurch add PurRate varchar(1)"
    cnnData.Execute "Update TempPurch set PurRate=0"
'
    
    'Dim mIRate As String, IPXRate As Double, PurchaseRate As Double, mAddonRate As Double
    'Dim OldIpxrate As Double, OldPurchaserate As Double, OldAddonRate As Double
    Dim mQtyipx As Double
    rsstock.CursorLocation = adUseClient
    rsstock.Open "Select * from TempStock Order By Code", cnnData, adOpenDynamic, adLockReadOnly
    mrow = 2
           If rsstock.EOF <> True Then
                Do While rsstock.EOF <> True
                    'If Val(rsstock!Rec) <> 0 Then
                                mcode = rsstock!Code
                                mname = rsstock!Name
                                mqty = 0
                                mQtyipx = 0
                                mval = 0
                                mVal1 = 0
                                PurchaseRate = 0
                                OldPurchaserate = 0
                                OldIpxrate = 0
                                IPXRate = 0
                                AddonRate = 0
                                OldAddonRate = 0
                                'rspurch.Close
                                rspurch.Open "Select code,qty,rate,newrate,DiscAmt,amt,purrate,Subtype from Temppurch where code='" + mcode + "' order by  docdate desc,Touchvalue Desc,Srl desc , sno desc   ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
                                 'AddonRate = Val(findvalue("Select IsNull(aVG(NewRate),0) From ItOpen Where Branch = '" + mbranch + "' And code='" + mcode + "' And Notinstock =0 And Left(authorise,1) ='A'"))
                                If rspurch.RecordCount > 0 Then
                                        rspurch.MoveFirst
                                        Do Until rspurch.EOF
                                        'Modify by ritesh on 06-Feb-2013 for Care office
                                        If (mQtyipx + mqty + rspurch!Qty) <= rsstock!rec Then
                                                If Val(rspurch!Rate) <> 0 Then
                                                        If CmbOption.Text = "" Then
                                                            mval = mval + Round(rspurch!Qty * rspurch!Rate, 2)
                                                        ElseIf CmbOption.Text = "Cost Rate" Then
                                                            mval = mval + Round(rspurch!Qty * rspurch!NewRate, 2)
                                                        Else
                                                            mval = mval + Round(rspurch!Amt - rspurch!DiscAmt, 2)
                                                        End If
                                                    mqty = mqty + rspurch!Qty
                                                    If Val(PurchaseRate) = 0 And rspurch!Rate <> 0 Then
                                                        If CmbOption.Text = "" Then
                                                            PurchaseRate = rspurch!Rate
                                                        ElseIf CmbOption.Text = "Cost Rate" Then
                                                            PurchaseRate = rspurch!NewRate
                                                        Else
                                                            PurchaseRate = Round((rspurch!Qty * rspurch!Rate) - rspurch!DiscAmt, 3)
                                                        End If
                                                        OldPurchaserate = PurchaseRate
                                                    ElseIf Val(PurchaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurchaseRate) And rspurch!Rate <> 0 Then
                                                        If CmbOption.Text = "" Then
                                                            PurchaseRate = rspurch!Rate
                                                        ElseIf CmbOption.Text = "Cost Rate" Then
                                                            PurchaseRate = rspurch!NewRate
                                                        Else
                                                            PurchaseRate = Round(rspurch!Rate - rspurch!DiscAmt, 3)
                                                        End If
                                                        OldPurchaserate = PurchaseRate
                                                    ElseIf Val(PurchaseRate) <> 0 And Val(OldPurchaserate) = Val(PurchaseRate) And rspurch!Rate <> 0 Then
                                                        If CmbOption.Text = "" Then
                                                            PurchaseRate = rspurch!Rate
                                                        ElseIf CmbOption.Text = "Cost Rate" Then
                                                            PurchaseRate = rspurch!NewRate
                                                        Else
                                                            PurchaseRate = Round(rspurch!Rate - rspurch!DiscAmt, 3)
                                                        End If
                                                        OldPurchaserate = PurchaseRate
                                                    End If
                                                End If
                                                mIRate = rspurch!Purrate
                                            ElseIf (mQtyipx + mqty + rspurch!Qty) > rsstock!rec Then
                                                If Val(rspurch!Rate) <> 0 Then
                                                        If CmbOption.Text = "" Then
                                                            mval = mval + Round((rsstock!Stock - (mqty + mQtyipx)) * rspurch!Rate, 2)
                                                        ElseIf CmbOption.Text = "Cost Rate" Then
                                                            mval = mval + Round((rsstock!Stock - (mqty + mQtyipx)) * rspurch!NewRate, 2)
                                                        Else
                                                            mval = mval + Round(((rsstock!Stock - (mqty + mQtyipx)) * rspurch!Rate) - rspurch!DiscAmt, 2)
                                                        End If
                                                    
                                                    mqty = rsstock!rec - mQtyipx
                                                    If Val(PurchaseRate) = 0 And Val(rspurch!Rate) <> 0 Then
                                                        If CmbOption.Text = "" Then
                                                            PurchaseRate = rspurch!Rate
                                                        ElseIf CmbOption.Text = "Cost Rate" Then
                                                            PurchaseRate = rspurch!NewRate
                                                        Else
                                                            PurchaseRate = rspurch!Rate - rspurch!DiscAmt
                                                        End If
                                                        OldPurchaserate = PurchaseRate
                                                    ElseIf Val(PurchaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurchaseRate) Then
                                                        If CmbOption.Text = "" Then
                                                            PurchaseRate = rspurch!Rate
                                                        ElseIf CmbOption.Text = "Cost Rate" Then
                                                            PurchaseRate = rspurch!NewRate
                                                        Else
                                                            PurchaseRate = rspurch!Rate - rspurch!DiscAmt
                                                        End If
                                                        'PurChaseRate = rspurch!Rate
                                                        OldPurchaserate = PurchaseRate
                                                    ElseIf Val(PurchaseRate) <> 0 And Val(OldPurchaserate) = Val(PurchaseRate) And rspurch!Rate <> 0 Then
                                                        If CmbOption.Text = "" Then
                                                            PurchaseRate = rspurch!Rate
                                                        ElseIf CmbOption.Text = "Cost Rate" Then
                                                            PurchaseRate = rspurch!NewRate
                                                        Else
                                                            PurchaseRate = rspurch!Rate - rspurch!DiscAmt
                                                        End If
                                                        'PurChaseRate = rspurch!Rate
                                                        OldPurchaserate = PurchaseRate
                                                    End If
                                                End If
                                                mIRate = rspurch!Purrate
                                            End If
                                            If mqty + mQtyipx >= rsstock!rec Then rspurch.MoveLast
                                            rspurch.MoveNext
                                        Loop
                                End If
                                rspurch.Close
                             
                             mcode = rsstock!Code
                             'PurchaseRate = Round(Val(IIf(IsNull(rsstock!Value) = True, 0, rsstock!Value)), 2) / Val(rsstock!issue)
                             mqty = Val(rsstock!rec)
                             
                        PurchaseRate = Round(mval / mqty, 2)
                             
                        
                        mcode = rsstock!Code
                        'PurchaseRate = Round(Val(IIf(IsNull(rsstock!Value) = True, 0, rsstock!Value)), 2)
                        
                        mqty = IIf(IsNull(rsstock!rec) = True, 0, rsstock!rec)
                        
                        Dim mgrp As String, mSr As String
                        mgrp = findvalue("Select GRP from itemmaster where code = '" + mcode + "'")
                        Dim mRatecal As String, mQtycal As String, mOldgrp As String
                        Dim mValid As String, mValue As Double
                        Dim mLow As String, mHigh As String, mClose As Double, mExpDate As String
                        mLow = findvalue("Select Top 1 isnull(Low,0) From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' And EnteredBy='Future' Order By Docdate Desc")
                        mClose = Round(Val(findvalue("Select Top 1 isnull(Closing,0) From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' And EnteredBy='Future' Order By Docdate Desc")), 2)
                        mExpDate = findvalue("Select Top 1 isnull(ExpDate,'') From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' And EnteredBy='Future' Order By Docdate Desc")
                        
                        If Val(mLow) = 0 And Val(mHigh) = 0 And Val(mClose) = 0 Then
                            mClose = Val(findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "'  Order By Docdate Desc"))
                        End If
                        
                        Dim mBuyQty As Double, mBuyPer As Double, mBuyAmt As Double, mBuyRate As Double
                        Dim mGL As Double, mPL As Double
                        mBuyQty = mqty
                        mBuyPer = Val(txtbuyper.Text)
                        mBuyRate = Round(PurchaseRate * mBuyPer / 100, 2)
                        mBuyRate = Round(PurchaseRate + mBuyRate, 2)
                        mBuyAmt = mBuyQty * mBuyRate
                        
                        If Val(PurchaseRate) <> 0 Then
                            mPL = Round(Val((mClose - Val(PurchaseRate)) / PurchaseRate) * 100, 2)
                        End If
                        
                        mGL = Round(mqty * Val(mClose), 2) - Round(mqty * Val(PurchaseRate), 2)
                        mValue = Round(mqty * Val(PurchaseRate), 2)
                        
                        mString = "Insert into TmpStkVal1 (Code,ExpDate,BuyQty,BuyPer,BuyRate,BuyAmt,SQty,SRate,SAmt,Clos,GL,PL) Values " _
                                    & " ('" + mcode + "','" + mExpDate + "'," & mBuyQty & "," & mBuyPer & "," & Round(PurchaseRate, 2) & "," & Round(mValue, 2) & "," _
                                    & " " & mqty & "," & Round(mBuyRate, 2) & "," & Round(mBuyAmt, 2) & "," & Round(mClose, 2) & "," & mGL & "," & mPL & ")"
                        cnnData.Execute mString
                    'End If
                    rsstock.MoveNext
                Loop
            End If
            rsstock.Close
            
            
    FrmReport.Grid.Tag = "Future Stock Report"
    FrmReport.Grid.Cols = 16
    FrmReport.Grid.Clear
    FrmReport.Grid.Rows = 2
    
    FrmReport.Grid.Cols = 14
    Dim n As Integer
    For n = 1 To FrmReport.Grid.Cols - 1
        FrmReport.Grid.Col = n
        FrmReport.Grid.Row = 0
        FrmReport.Grid.CellFontBold = True
    Next
        
        rsstock.Open "Select Row_Number() Over (Order By Code) as SrNo,* From TmpStkVal1 ", cnnData, adOpenDynamic, adLockReadOnly
        If rsstock.EOF <> True Then
            Set FrmReport.Grid.DataSource = rsstock
        End If
        rsstock.Close
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        mrow = FrmReport.Grid.Rows - 1
        FrmReport.Grid.TextMatrix(mrow, 10) = Val(findvalue("Select isnull(sum(isnull(Samt,0)),0) from TmpStkVal1"))
        FrmReport.Grid.TextMatrix(mrow, 12) = findvalue("Select isnull(sum(isnull(GL,0)),0) from TmpStkVal1")
        FrmReport.Grid.TextMatrix(mrow, 13) = findvalue("Select isnull(sum(isnull(PL,0)),0) from TmpStkVal1")
        If FrmReport.Grid.TextMatrix(mrow, 12) <> 0 Then
           ' FrmReport.Grid.TextMatrix(mrow, 13) = Round(FrmReport.Grid.TextMatrix(mrow, 10) / FrmReport.Grid.TextMatrix(mrow, 12), 2)
        End If
    
    For n = 1 To FrmReport.Grid.Cols - 1
        FrmReport.Grid.Col = n
        FrmReport.Grid.Row = mrow
        FrmReport.Grid.CellFontBold = True
    Next
        
        FrmReport.Grid.ColWidth(0) = 0
    FrmReport.Grid.TextMatrix(0, 1) = "Sr.No."
    FrmReport.Grid.TextMatrix(0, 2) = "Symbol"
    FrmReport.Grid.TextMatrix(0, 3) = "Ser/Exp"
    FrmReport.Grid.TextMatrix(0, 4) = "Buy Qty"
    FrmReport.Grid.TextMatrix(0, 5) = "Sale Per"
    FrmReport.Grid.TextMatrix(0, 6) = "Buy Rate"
    FrmReport.Grid.TextMatrix(0, 7) = "Buy Value"
    FrmReport.Grid.TextMatrix(0, 8) = "Sell Qty"
    FrmReport.Grid.TextMatrix(0, 9) = "Sell Rate"
    FrmReport.Grid.TextMatrix(0, 10) = "Sell Value"
    FrmReport.Grid.TextMatrix(0, 11) = "Close"
    FrmReport.Grid.TextMatrix(0, 12) = "MTM G/L"
    FrmReport.Grid.TextMatrix(0, 13) = "P/L (%)"
    
            FrmReport.Height = Screen.Height
            FrmReport.Width = Screen.Width
            FrmReport.Grid.Height = FrmReport.Height - 1500
            FrmReport.Grid.Width = FrmReport.Width - 500
            FrmReport.Grid.Rows = mrow + 1
            FrmReport.Command1.Top = FrmReport.Grid.Height + 100
            FrmReport.Command2.Top = FrmReport.Grid.Height + 100
            FrmReport.CmdTxt.Top = FrmReport.Grid.Height + 100
            FrmReport.CmdDelete.Top = FrmReport.Grid.Height + 100
    
            FrmReport.Show
End Function



Private Sub gridgroup_Click()
    gridgroup.Row = gridgroup.RowSel
    gridgroup.Col = 0
    If gridgroup.CellPicture.Type = 0 Then
        Set gridgroup.CellPicture = ImageSelect.Picture
    Else
        Set gridgroup.CellPicture = LoadPicture()
    End If
End Sub
 

