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
   Begin VB.ComboBox CmbParty 
      Height          =   315
      Left            =   1560
      TabIndex        =   1
      Text            =   "Combo1"
      Top             =   2400
      Width           =   4935
   End
   Begin VB.ComboBox CmbOption 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "Form1.frx":101CA
      Left            =   1440
      List            =   "Form1.frx":101D7
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   8640
      Width           =   1215
   End
   Begin VB.TextBox TxtDataBase 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   12
      Top             =   -1200
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox TxtServer 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   11
      Top             =   -1560
      Visible         =   0   'False
      Width           =   1815
   End
   Begin ProjetXPButton.XPButton CmdReport 
      Height          =   495
      Left            =   4560
      TabIndex        =   4
      Top             =   3720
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
      Top             =   2880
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
      Format          =   152829953
      CurrentDate     =   40157
   End
   Begin VB.ComboBox CmbBranch 
      Height          =   315
      Left            =   1560
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   1920
      Width           =   4935
   End
   Begin MSComCtl2.DTPicker EndDate 
      Height          =   375
      Left            =   3960
      TabIndex        =   3
      Top             =   2880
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
      OLEDropMode     =   1
      Format          =   152829953
      CurrentDate     =   40157
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridstore 
      Height          =   1335
      Left            =   1560
      TabIndex        =   10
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
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Account"
      Height          =   255
      Left            =   600
      TabIndex        =   17
      Top             =   2400
      Width           =   735
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Option"
      Height          =   255
      Left            =   600
      TabIndex        =   16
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
      TabIndex        =   14
      Top             =   -1560
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "DataBase"
      Height          =   255
      Left            =   7560
      TabIndex        =   13
      Top             =   -1200
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Script "
      Height          =   255
      Left            =   600
      TabIndex        =   9
      Top             =   -360
      Width           =   735
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Store"
      Height          =   255
      Left            =   600
      TabIndex        =   8
      Top             =   -3120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "End Date"
      Height          =   255
      Left            =   3000
      TabIndex        =   7
      Top             =   2880
      Width           =   735
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Start Date"
      Height          =   255
      Left            =   600
      TabIndex        =   6
      Top             =   2880
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Branch"
      Height          =   255
      Left            =   600
      TabIndex        =   5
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
    Dim msqlstr As String, mtotqty As Double, mxqty As Double, mDay As Integer, mdaydiff As Integer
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
    
    rscnn.CursorLocation = adUseClient
    rscnn.Open "Select Name+'-'+Code as name from Master where Flag ='L' And intRate<>0 Order BY Name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rscnn.RecordCount > 0 Then
        CmbParty.Clear
        Do Until rscnn.EOF
            CmbParty.AddItem rscnn!Name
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
    'TFATSILLP
    ElseIf UCase(frmStockVal.Caption) = "TFATSILLP" Then
        oSheet.Cells(mrow, 1) = "SURAJ IMPEX LLP"
    End If
    
    mrow = mrow + 1
    
    oSheet.Cells(mrow, 1) = "From Date : " + Format(StartDate.Value, "DD/MM/YYYY") + " To Date : " + Format(EndDate.Value, "DD/MM/YYYY")
    Dim mOp As String, Inrate As String, mDays As String
    Inrate = findvalue("Select IntRate From Master Where code = '" + Right(CmbParty.Text, 9) + "'")
    
    
    oSheet.Range("A1:L1").MergeCells = True
    'Selection.Merge
    
    oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
    oSheet.Rows.Cells(1, 1).VerticalAlignment = xlCenter
    
    oSheet.Range("A5:M5").Font.Bold = True
    oSheet.Range("A5:M5").Font.Size = 10
    
    oSheet.Cells(1, 1).Font.Bold = True
    oSheet.Cells(1, 1).Font.Size = 12
    
    mrow = mrow + 1
    
    oSheet.Cells(mrow, 1) = Mid(CmbParty.Text, 1, InStr(1, CmbParty.Text, "-") - 1)
    
    mrow = mrow + 1
    
    oSheet.Cells(mrow, 1) = "Int. Rate : " + CStr(Inrate) + "%"
    
    mrow = mrow + 2
    
    oSheet.Cells(mrow, 1) = "Type"
    oSheet.Cells(mrow, 2) = "Voucher No."
    oSheet.Cells(mrow, 3) = "Cheque No."
    oSheet.Cells(mrow, 4) = "Date"
    oSheet.Cells(mrow, 5) = "Perticulars"
    oSheet.Cells(mrow, 6) = "Debit"
    oSheet.Cells(mrow, 7) = "Credit"
    oSheet.Cells(mrow, 8) = "Balance"
    oSheet.Cells(mrow, 9) = "Int Rate"
    oSheet.Cells(mrow, 10) = "Days"
    oSheet.Cells(mrow, 11) = "Intrest Dr"
    oSheet.Cells(mrow, 12) = "Intrest Cr"
    'oSheet.Cells(mrow, 13) = "Cheque No."
    oSheet.Cells(mrow, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 4).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 5).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 6).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 7).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 8).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 9).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 10).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 11).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 12).Borders.LineStyle = xlContinuous
    'oSheet.Cells(mrow, 13).Borders.LineStyle = xlContinuous
                    
    
'
'    oSheet.Cells(mrow, 12).Font.Bold = True
    
    mrow = mrow + 1
    Dim mstr As String
    oSheet.Cells(mrow, 5) = "Opening Balance"
    oSheet.Cells(mrow, 4) = Format(DateAdd("d", -1, StartDate.Value), "DD-MM-YYYY")
    
    
    mOp = findvalue("Select Opening From Master Where code = '" + Right(CmbParty.Text, 9) + "'")
    mOp = Val(mOp) + findvalue("Select isnull(Sum(Debit-Credit),0) From Ledger Where Branch ='" + mbranch + "' and Code ='" + Right(CmbParty.Text, 9) + "' and Docdate<'" + Format(StartDate.Value, "DD-MMM-YYYY") + "' And Left(Authorise,1)='A'")
    oSheet.Cells(mrow, 6) = IIf(Val(mOp) > 0, mOp, 0)
    oSheet.Cells(mrow, 7) = IIf(Val(mOp) < 0, Abs(mOp), 0)
    oSheet.Cells(mrow, 9) = Inrate
    Dim mYear As String
    mYear = Year(StartDate.Value)
    Dim mDay As String
    'oSheet.Cells(mrow, 10) = findvalue("Select DATEDIFF(DAY,DATEADD(YEAR," & Val(mYear) & "-1900,0),DATEADD(YEAR," & Val(mYear) & "-1900+1,0))")
    mDay = DateDiff("d", oSheet.Cells(mrow, 4).Value, EndDate.Value)
    
    oSheet.Cells(mrow, 10) = DateDiff("d", oSheet.Cells(mrow, 4).Value, EndDate.Value)
    Dim mDrInt As String, mCrInt As String
    
    mDrInt = Val((Val(Abs(oSheet.Cells(mrow, 6).Value)) * Val(Inrate)) / 100)
    mDrInt = Round(Val(mDrInt) / Val(365), 3)
    mDrInt = Round(Val(mDrInt) * Val(oSheet.Cells(mrow, 10)), 3)
    
    mCrInt = Val((Val(oSheet.Cells(mrow, 7).Value) * Val(Inrate)) / 100)
    mCrInt = Round(Val(mCrInt) / Val(365), 3)
    mCrInt = Round(Val(mCrInt) * Val(oSheet.Cells(mrow, 10)), 3)
    
    'oSheet.Cells(mrow, 12) = Abs(mDrInt)
    'oSheet.Cells(mrow, 11) = Abs(mCrInt)
    oSheet.Cells(mrow, 12) = "=ROUND(((F" & mrow & "*" & Inrate & "/100)/365)*J" & mrow & ",3)"
    oSheet.Cells(mrow, 11) = "=ROUND(((G" & mrow & "*" & Inrate & "/100)/365)*J" & mrow & ",3)"
    
    oSheet.Cells(mrow, 8) = mOp
    
    oSheet.Cells(mrow, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 4).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 5).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 6).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 7).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 8).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 9).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 10).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 11).Borders.LineStyle = xlContinuous
    oSheet.Cells(mrow, 12).Borders.LineStyle = xlContinuous
   ' oSheet.Cells(mrow, 13).Borders.LineStyle = xlContinuous
                    
    
    
    mrow = mrow + 1
    mstr = "Select  (select name from master where code = ledger.Altcode) as Altcode1,* From Ledger  Where Code ='" + Right(CmbParty.Text, 9) + "' And DocDate between  '" + Format(StartDate.Value, "DD-MMM-YYYY") + "'  and " _
            & " '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'   and Ledger.Branch = '" + mbranch + "' And Left(Ledger.Authorise,1) = 'A' Order By Docdate " _

    
    Dim mrs As New ADODB.Recordset
    mrs.Open mstr, cnnData, adOpenDynamic, adLockReadOnly
    
    If mrs.EOF <> True Then
        Do While mrs.EOF <> True
            oSheet.Cells(mrow, 1) = CStr(mrs!Type)
            oSheet.Cells(mrow, 2) = mrs!Srl
            oSheet.Cells(mrow, 3) = mrs!cheque
            oSheet.Cells(mrow, 4) = Format(mrs!Docdate, "DD-MMM-YYYY")
            oSheet.Cells(mrow, 5) = mrs!AltCode1
            oSheet.Cells(mrow, 6) = Val(mrs!Debit)
            oSheet.Cells(mrow, 7) = Val(Abs(mrs!Credit))
            oSheet.Cells(mrow, 8) = Val(Val(oSheet.Cells(mrow - 1, 8)) + Val(mrs!Debit)) - Val(mrs!Credit)
    
'            mrs.MoveNext
'
'            If mrs.EOF = True Then
             oSheet.Cells(mrow, 10) = DateDiff("d", Format(oSheet.Cells(mrow, 4), "DD/MM/YYYY"), Format(EndDate.Value, "DD/MM/YYYY"))
'            Else
'                oSheet.Cells(mrow, 10) = DateDiff("d", Format(oSheet.Cells(mrow, 4), "DD/MM/YYYY"), Format(mrs!Docdate, "DD/MM/YYYY"))
'            End If
            
           ' mrs.MovePrevious
            
            oSheet.Cells(mrow, 9) = Val(Inrate)
            'mDrInt = Val(Round((Round(Val(oSheet.Cells(mrow, 6).Value), 3) * Val(Inrate)) / 100, 3))
            
            'mDrInt = Round(Val(mDrInt) / Val(mDay - 1), 3)
            'mDrInt = Round(Val(mDrInt) / Val(365), 3)
            'mDrInt = Round(Val(mDrInt) * Round(Val(oSheet.Cells(mrow, 10)), 3), 3)
            
            'mCrInt = Round(Val((Round(Val(oSheet.Cells(mrow, 7).Value), 3) * Val(Inrate)) / 100), 3)
            
            'mCrInt = Round(Val(mCrInt) / Val(mDay - 1), 3)
            'mCrInt = Round(Val(mCrInt) / Val(365), 3)
            'mCrInt = Round(Val(mCrInt) * Round(Val(oSheet.Cells(mrow, 10)), 3), 3)
            
            'oSheet.Cells(mrow, 11) = mDrInt
            oSheet.Cells(mrow, 12) = "=ROUND(((F" & mrow & "*" & Inrate & "/100)/365)*J" & mrow & ",3)"
            oSheet.Cells(mrow, 11) = "=ROUND(((G" & mrow & "*" & Inrate & "/100)/365)*J" & mrow & ",3)"
            'oSheet.Cells(mrow, 13) = mrs!cheque
            
            oSheet.Cells(mrow, 1).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 2).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 3).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 4).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 5).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 6).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 7).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 8).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 9).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 10).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 11).Borders.LineStyle = xlContinuous
            oSheet.Cells(mrow, 12).Borders.LineStyle = xlContinuous
           ' oSheet.Cells(mrow, 13).Borders.LineStyle = xlContinuous
                        
            mrow = mrow + 1
            mrs.MoveNext
        Loop
      Else
    End If
       ' mrow = mrow + 1
        oSheet.Cells(mrow, 11) = "=Sum(K4:K" & mrow - 1 & ")"
        'oSheet.Cells(mrow, 12) = "=Sum(L4:L" & mrow - 1 & ")"
        oSheet.Cells(mrow, 5) = "Total "
        oSheet.Cells(mrow, 12) = "=Sum(L4:L" & mrow - 1 & ")"
        oSheet.Cells(mrow, 6) = "=Sum(F4:F" & mrow - 1 & ")"
        oSheet.Cells(mrow, 7) = "=Sum(G4:G" & mrow - 1 & ")"
        
        oSheet.Cells(mrow, 5).Font.Bold = True
        oSheet.Cells(mrow, 6).Font.Bold = True
        oSheet.Cells(mrow, 7).Font.Bold = True
        oSheet.Cells(mrow, 12).Font.Bold = True
        
        
        
        mOp = oSheet.Cells(mrow - 1, 8)
        mrow = mrow + 1
        oSheet.Cells(mrow, 5) = "Closing Balance"
        
        oSheet.Cells(mrow, 6) = IIf(Val(mOp) > 0, mOp, 0)
        oSheet.Cells(mrow, 7) = IIf(Val(mOp) < 0, Abs(mOp), 0)
        oSheet.Range("A" & mrow & ":J" & mrow & "").Font.Bold = True
        oSheet.Range("A" & mrow & ":J" & mrow & "").Font.Size = 11
        
        oSheet.Cells(mrow, 8) = "Net Int. "
        oSheet.Cells(mrow, 10) = "=Sum(K" & mrow - 1 & "-L" & mrow - 1 & ")"
        
        
        oSheet.Cells(mrow, 4).ColumnWidth = 10
        oSheet.Cells(mrow, 5).ColumnWidth = 26
        oSheet.Cells(mrow, 6).ColumnWidth = 9.86
        oSheet.Cells(mrow, 7).ColumnWidth = 9.86
        oSheet.Cells(mrow, 8).ColumnWidth = 9.86
        oSheet.Cells(mrow, 9).ColumnWidth = 9.86
        oSheet.Cells(mrow, 10).ColumnWidth = 9.86
        oSheet.Cells(mrow, 11).ColumnWidth = 9.86
        oSheet.Cells(mrow, 12).ColumnWidth = 9.86
        oSheet.Cells(mrow, 13).ColumnWidth = 10.14
        oSheet.Columns("I").Hidden = True
        'oSheet.Columns("J").Hidden = True
        'oSheet.Columns("K").Hidden = True
        'oSheet.Columns("L").Hidden = True
        oSheet.Protect ("abc")
        MsgBox "Report generated", vbOKOnly + vbInformation
End Function


 
