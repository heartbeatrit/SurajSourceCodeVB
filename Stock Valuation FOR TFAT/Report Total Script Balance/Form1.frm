VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Begin VB.Form frmStockVal 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Report Total Script"
   ClientHeight    =   8400
   ClientLeft      =   120
   ClientTop       =   510
   ClientWidth     =   14085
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
   ScaleHeight     =   8400
   ScaleWidth      =   14085
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   375
      Left            =   1680
      TabIndex        =   22
      Top             =   7560
      Width           =   2895
      Begin VB.OptionButton OptClose 
         BackColor       =   &H00C0E0FF&
         Caption         =   "On Close Price"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1440
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   0
         Width           =   1455
      End
      Begin VB.OptionButton OptLow 
         BackColor       =   &H00C0E0FF&
         Caption         =   "On Low Price"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   0
         Width           =   1455
      End
   End
   Begin VB.TextBox TxtSearch 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2400
      TabIndex        =   20
      Top             =   6480
      Width           =   3135
   End
   Begin VB.OptionButton optInAnyWord 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Any Where"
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
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   19
      Tag             =   "MM"
      Top             =   6480
      Width           =   1215
   End
   Begin VB.OptionButton optInWholeWord 
      BackColor       =   &H00E0E0E0&
      Caption         =   "By First Character"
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
      Left            =   5640
      Style           =   1  'Graphical
      TabIndex        =   18
      Tag             =   "MM"
      Top             =   6480
      Value           =   -1  'True
      Width           =   1575
   End
   Begin VB.ComboBox CmbOption 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "Form1.frx":101CA
      Left            =   1440
      List            =   "Form1.frx":101D7
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   8640
      Width           =   1215
   End
   Begin VB.TextBox TxtDataBase 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   13
      Top             =   -1200
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox TxtServer 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   12
      Top             =   -1560
      Visible         =   0   'False
      Width           =   1815
   End
   Begin ProjetXPButton.XPButton cmdgroupselect 
      Height          =   375
      Left            =   7320
      TabIndex        =   11
      Top             =   6960
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
      Caption         =   "&Select All"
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
   Begin ProjetXPButton.XPButton CmdReport 
      Height          =   735
      Left            =   5160
      TabIndex        =   10
      Top             =   7440
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   1296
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridgroup 
      Height          =   3375
      Left            =   1560
      TabIndex        =   8
      Top             =   3000
      Width           =   6975
      _ExtentX        =   12303
      _ExtentY        =   5953
      _Version        =   393216
      RowHeightMin    =   350
      BackColorBkg    =   -2147483634
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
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
      Format          =   162856961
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
      Format          =   162856961
      CurrentDate     =   40157
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridstoreold 
      Height          =   1335
      Left            =   1560
      TabIndex        =   9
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridstore 
      Height          =   3255
      Left            =   8760
      TabIndex        =   25
      Top             =   3000
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   5741
      _Version        =   393216
      BackColorBkg    =   -2147483634
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin ProjetXPButton.XPButton cmdstoreselect 
      Height          =   375
      Left            =   12720
      TabIndex        =   26
      Top             =   6480
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      Caption         =   "&Select All"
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
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Store Selection"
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
      Left            =   8760
      TabIndex        =   27
      Top             =   2640
      Width           =   1575
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Search"
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   2
      Left            =   1560
      TabIndex        =   21
      Top             =   6480
      Width           =   630
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Option"
      Height          =   255
      Left            =   600
      TabIndex        =   17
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
      TabIndex        =   15
      Top             =   -1560
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "DataBase"
      Height          =   255
      Left            =   7560
      TabIndex        =   14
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
      Top             =   3000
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
    
    rsstore.Open "select code,name from stores Where branch = '" + mb + "' and Name not in ('CE','PE','FO') group by code,name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsstore.RecordCount > 0 Then
        Set gridstore.DataSource = rsstore
        gridstore.ColWidth(0) = 500
        gridstore.ColWidth(1) = 0
        gridstore.ColWidth(2) = 4000
    End If
    rsstore.Close
    cmdstoreselect_Click
End Sub

Private Sub cmdgroupselect_Click()
    gridselectunselect gridgroup, cmdgroupselect, 0, ImageSelect
    If cmdgroupselect.Caption = "&Select All" Then
        cmdgroupselect.Caption = "&Unselect All"
    Else
        cmdgroupselect.Caption = "&Select All"
    End If
End Sub

Private Sub CmdReport_Click()
    If OptClose.Value = False And OptLow.Value = False Then
        MsgBox "Please select On Low or On Close option ", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim oExcel As Object
    'Dim oBook As Object
    Dim ActiveSheet As Object
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mval As Double, mqty As Double, mtotval As Double
    Dim msqlstr As String, mtotqty As Double, mxqty As Double, mday As Integer, mdaydiff As Integer
    Dim mtot(7) As Currency
    Set oExcel = CreateObject("Excel.Application")
    oExcel.Visible = True
    'Set oBook = oExcel.Workbooks.Add
    'Add data to cells of the first worksheet in the new workbook
    Set oBook = oExcel.Workbooks.Add
    Set oSheet = oBook.Worksheets(1)
    'mstdate = Format(StartDate.Value, "mm/dd/yyyy")
    'meddate = Format(EndDate.Value, "mm/dd/yyyy")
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
    If mstore = "" Then
        MsgBox "Dear User, No Store Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    reportgenerate
End Sub

Private Sub cmdstoreselect_Click()
    gridselectunselect gridstore, cmdstoreselect, 0, ImageSelect
    If cmdstoreselect.Caption = "&Select All" Then
        cmdstoreselect.Caption = "&Unselect All"
    Else
        cmdstoreselect.Caption = "&Select All"
    End If
End Sub

Private Sub gridgroup_dblClick()
    gridgroup.Row = gridgroup.RowSel
    gridgroup.Col = 0
    If gridgroup.CellPicture.Type = 0 Then
        Set gridgroup.CellPicture = ImageSelect.Picture
    Else
        Set gridgroup.CellPicture = LoadPicture()
    End If
End Sub

Private Sub gridstore_Click()
    gridstore.Row = gridstore.RowSel
    gridstore.Col = 0
    If gridstore.CellPicture.Type = 0 Then
        Set gridstore.CellPicture = ImageSelect.Picture
    Else
        Set gridstore.CellPicture = LoadPicture()
    End If
End Sub

Private Sub Form_Load()
    StartDate.Value = Date
    EndDate.Value = Date
    
    Dim rsgroup As New ADODB.Recordset
    rsgroup.CursorLocation = adUseClient
    rsgroup.Open "Select i.Code,i.Name as [BSE Name],P.F013 as [Company Name] from itemmaster  i Left Join Addon@P P On i.Code = P.Code where i.flag='L' order by i.name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsgroup.RecordCount > 0 Then
        Set gridgroup.DataSource = rsgroup
        gridgroup.ColWidth(0) = 500
        gridgroup.ColWidth(1) = 1000
        gridgroup.ColWidth(2) = 3000
        gridgroup.ColWidth(3) = 3000
    End If
    rsgroup.Close
    
    Dim rsstore As New ADODB.Recordset
    rsstore.CursorLocation = adUseClient
    rsstore.Open "select code,name from stores Where Branch = 'HO0000' and Name not in ('CE','PE','FO') group by code,name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsstore.RecordCount > 0 Then
        Set gridstore.DataSource = rsstore
        gridstore.ColWidth(0) = 500
        gridstore.ColWidth(1) = 0
        gridstore.ColWidth(2) = 4000
    End If
    rsstore.Close
    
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
End Sub
Private Function groupcollect()
    mGroup = ""
    For i = 1 To gridgroup.Rows - 1
        gridgroup.Col = 0
        gridgroup.Row = i
        If gridgroup.CellPicture.Type <> 0 Then
           mGroup = mGroup + "'" + gridgroup.TextMatrix(i, 1) + "',"
        End If
    Next
    If mGroup <> "" Then mGroup = Mid(mGroup, 1, Len(mGroup) - 1)
End Function

Private Function storecollect()
    mstore = ""
    For i = 1 To gridstore.Rows - 1
        gridstore.Col = 0
        gridstore.Row = i
        If gridstore.CellPicture.Type <> 0 Then
            mstore = mstore + "'" + gridstore.TextMatrix(i, 1) + "',"
        End If
    Next
    If mstore <> "" Then mstore = Mid(mstore, 1, Len(mstore) - 1)
End Function
Public Function ReadFile1(ByVal xFile As String) As String
    If Dir(xFile, vbHidden) = "" Then Exit Function
    ReadFile1 = ""
    Dim MyChar
    MyChar = ""
    On Error Resume Next ' Ignore errors temporarily
    Open xFile For Input As #1  ' Try to open the file.
    If Err <> 0 Then
        ' File is already open or another error occurred.
        ' You can handle this situation here, such as closing the file if necessary.
        Close #1 ' Close the file, if it's open.
    Else
        ' No error, the file is open now.
        On Error GoTo 0 ' Reset error handling
        Do While Not EOF(1)   ' Loop until end of file.
            MyChar = Input(1, #1)   ' Get one character.
            ReadFile1 = ReadFile1 + MyChar
        Loop
        Close #1   ' Close the file.
    End If
End Function
Private Function reportgenerate()
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mVal1 As Double, mval As Double, mqty As Double, mtotval As Double, mtotval1 As Double
    Dim msqlstr As String, mtotqty As Double
    Dim mtotalPurchase As Double, mtotalIPX As Double
    Dim mGrandTotal As Double
    
    oSheet.Cells(1, 1).Font.Bold = True
    If InStr(1, UCase(gNature001), "DEMO") <> 0 Then
        oSheet.Cells(1, 1).Cells = "Investment and Bank Balance SEPL "
    ElseIf InStr(1, UCase(gNature001), "NMJ") <> 0 Then
        oSheet.Cells(1, 1).Cells = "Investment and Bank Balance NMJ "
    ElseIf InStr(1, UCase(gNature001), "LLP") <> 0 Then
        oSheet.Cells(1, 1).Cells = "Investment and Bank Balance LLP "
    ElseIf InStr(1, UCase(gNature001), "NMJ") <> 0 Then
        oSheet.Cells(1, 1).Cells = "Investment and Bank Balance NMJ "
    ElseIf InStr(1, UCase(gNature001), "031") <> 0 Then
        oSheet.Cells(1, 1).Cells = "Investment and Bank Balance SURAJ SONS"
    Else
         Dim msql As String
        msql = ReadFile1(App.Path + "\COMPANYNAME.txt")
        oSheet.Cells(1, 1).Cells = msql
    End If
    oSheet.Cells(1, 3).Cells = "Date : " + Format(EndDate.Value, "DD/MM/YYYY")
    oSheet.Cells(1, 1).Font.Bold = True
    oSheet.Cells(2, 1).Font.Bold = True
    oSheet.Cells(2, 2).Font.Bold = True
    oSheet.Cells(2, 3).Font.Bold = True
    oSheet.Cells(2, 1) = "SCRIPT"
    oSheet.Cells(2, 2) = "NOS OF SCRIPT"
    oSheet.Cells(2, 3) = "TOTAL AMOUNT"
    
        oSheet.Cells(2, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(2, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(2, 3).Borders.LineStyle = xlContinuous
        oSheet.Cells(3, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(3, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(3, 3).Borders.LineStyle = xlContinuous
    
    
    If findvalue("select name from sysobjects where name='tempstock'") <> "" Then cnnData.Execute "drop table tempstock"
    If findvalue("select name from sysobjects where name='temppurch'") <> "" Then cnnData.Execute "drop table temppurch"
    If findvalue("select name from sysobjects where name='PStock'") <> "" Then cnnData.Execute "drop table PStock"
    
    Dim mString As String
          If findvalue("Select isnull(Name,'') from sysobjects where Name = 'TmpStkval'") <> "" Then
                cnnData.Execute "Drop table tmpstkval"
          End If
          mString = " Create Table TmpStkVal (RepName varchar(254),Grp varchar(254),Code varchar(100),Name varchar(254),Sprice Money,SAmt Money," _
                    & " Qty Money,FifoRate Money ,FifoValue Money,Low Money,Clos Money,Per Money,Div Money)"
          cnnData.Execute mString
    
    
    msqlstr = "select * into tempstock from (select itemmaster.code," _
            & " Itemmaster.Name as name, " _
            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)  as opening, " _
            & " Isnull((select Top 1 FifoRate from ItemDetail Where Branch ='" + mbranch + "' And Code =itemmaster.Code),0) as OpeningRate, " _
            & " sum(case when stock.docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
            & " abs(sum(case when stock.docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
            & " from Itemmaster " _
            & " Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
            & " Where itemmaster.Code in (" + mGroup + ") " _
            & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"

    cnnData.CommandTimeout = 3000
    cnnData.Execute msqlstr
    
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select * into temppurch from (select type,prefix,srl,sno,subtype,code,qty,rate,NewRate,amt,docdate,touchvalue,TaxAmt,Addtax,Disc,DiscAmt from stock where  stock.Branch = '" + mbranch + "' and code in (" + mGroup + ") and  Stock.store in (" + mstore + ") and subtype in ('RP','IC','IA') And docdate<='" + meddate + "' and left(authorise,1)='A' and qty>0 and notinstock=0) as a"
    
    
    'cnnData.Execute "Select * into temppurch from (Select yearcode,type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue from stock where code in (select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA')  and docdate<='" + meddate + "' and left(authorise,1)='A' and qty> 0 and notinstock=0) as a"
    cnnData.Execute "Create Index TPurch_0 On TempPurch (type,prefix,sno,srl)"
    
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue,Left(chlnnumber,3) as CType,substring(chlnnumber,4,8) as CPrefix,substring(chlnnumber,12,5) as CSno,Right(chlnnumber,6) as CSrl Into PStock From Stock Where  stock.Branch = '" + mbranch + "' and  Stock.store in (" + mstore + ") And stock.docdate<='" + meddate + "'  and Code in (" + mGroup + ")  and  Stock.store in (" + mstore + ") "
    cnnData.Execute "Create Index PStock_0 On PStock (Ctype,Cprefix,Csno,Csrl)"
    
    cnnData.Execute "Alter Table Temppurch add PurRate varchar(1)"
    cnnData.Execute "Update TempPurch set PurRate=0"
   ' cnnData.Execute "Update TempPurch set Rate=IsNull((Select top 1 rate from Pstock where Code = TempPurch.Code Order BY Docdate Desc),0),PurRate=1 "
    
    mrow = 5
    Dim mSr As String
    mSr = 1
    Dim mIRate As String, mQtyIPX As Double, IPXRate As Double, PurChaseRate As Double, mAddonRate As Double
    Dim OldIpxrate As Double, OldPurchaserate As Double, OldAddonRate As Double
    Dim mF013 As String
    rsstock.CursorLocation = adUseClient
    'rsstock.Open "Select * from Tempstock Where Code in ('R904021K32') and stock<>0 Order by name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    Dim mExpiry As String
    rsstock.Open "Select isnull((Select F013 From Addon@P Where Code = TempStock.Code),'') as F013,* from Tempstock Where stock>0 Order by (select grp from Itemmaster i Where code = tempstock.code) ,Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    
    If rsstock.RecordCount > 0 Then
        rsstock.MoveFirst
        Do Until rsstock.EOF
            If rsstock!STOCK <> 0 Then
                mcode = rsstock!Code
                mname = rsstock!Name
                mF013 = rsstock!F013
                'mExpiry = IIf(IsNull(rsstock!Expiry) = True, "", rsstock!Expiry)
                           
                mqty = 0
                mQtyIPX = 0
                mval = 0
                mVal1 = 0
                PurChaseRate = 0
                OldPurchaserate = 0
                OldIpxrate = 0
                IPXRate = 0
                AddonRate = 0
                OldAddonRate = 0
                rspurch.CursorLocation = adUseClient
                'rspurch.Open "Select code,qty,rate,newrate,DiscAmt,amt,purrate,Subtype from Temppurch where code='" + mcode + "' order by  docdate desc,Touchvalue,Srl Desc,sno DESC", cnnData, adOpenStatic, adLockReadOnly, adCmdText
                rspurch.Open "Select code,qty,rate,newrate,DiscAmt,amt,purrate,Subtype from Temppurch where code='" + mcode + "'  order by  docdate desc, sno desc", cnnData, adOpenStatic, adLockReadOnly, adCmdText
             '   AddonRate = Val(findvalue("Select IsNull(aVG(NewRate),0) From ItOpen Where Branch = '" + mbranch + "' And code='" + mcode + "' And Notinstock =0 And Left(authorise,1) ='A'"))
            If rspurch.RecordCount > 0 Then
                    rspurch.MoveFirst
                    Do Until rspurch.EOF
                    'Modify by ritesh on 06-Feb-2013 for Care office
                    If (mQtyIPX + mqty + rspurch!Qty) <= rsstock!STOCK Then
                            If Val(rspurch!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round(rspurch!Qty * rspurch!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round(rspurch!Qty * rspurch!NewRate, 2)
                                    Else
                                        mval = mval + Round(rspurch!Amt - rspurch!DiscAmt, 2)
                                    End If
                                mqty = mqty + rspurch!Qty
                                If Val(PurChaseRate) = 0 And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = Round((rspurch!Qty * rspurch!Rate) - rspurch!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = Round(rspurch!Rate - rspurch!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = Round(rspurch!Rate - rspurch!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = rspurch!Purrate
                        ElseIf (mQtyIPX + mqty + rspurch!Qty) > rsstock!STOCK Then
                            If Val(rspurch!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!STOCK - (mqty + mQtyIPX)) * rspurch!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!STOCK - (mqty + mQtyIPX)) * rspurch!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!STOCK - (mqty + mQtyIPX)) * rspurch!Rate) - rspurch!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!STOCK - mQtyIPX
                                If Val(PurChaseRate) = 0 And Val(rspurch!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = rspurch!Rate - rspurch!DiscAmt
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = rspurch!Rate - rspurch!DiscAmt
                                    End If
                                    'PurChaseRate = rspurch!Rate
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = rspurch!Rate - rspurch!DiscAmt
                                    End If
                                    'PurChaseRate = rspurch!Rate
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = rspurch!Purrate
                        End If
                        If mqty + mQtyIPX >= rsstock!STOCK Then rspurch.MoveLast
                        rspurch.MoveNext
                    Loop
            Else
                Dim Rspurch1 As New ADODB.Recordset
                Rspurch1.CursorLocation = adUseClient
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,sno desc", cnnData, adOpenStatic, adLockReadOnly, adCmdText
                mqty = 0
                mQtyIPX = 0
                mval = 0
                mVal1 = 0
                PurChaseRate = 0
                OldPurchaserate = 0
                OldIpxrate = 0
                IPXRate = 0
                AddonRate = 0
                OldAddonRate = 0
                If Rspurch1.RecordCount > 0 Then
                    Rspurch1.MoveFirst
                    Do Until Rspurch1.EOF
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!STOCK Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round(Rspurch1!Qty * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round(Rspurch1!Qty * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(Rspurch1!Rate - Rspurch1!DiscAmt, 2)
                                    End If
                                mqty = mqty + Rspurch1!Qty
                                If Val(PurChaseRate) = 0 And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round((Rspurch1!Qty * Rspurch1!Rate) - Rspurch1!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = Rspurch1!Purrate
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!STOCK Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!STOCK - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!STOCK - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!STOCK - (mqty + mQtyIPX)) * Rspurch1!Rate) - Rspurch1!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!STOCK - mQtyIPX
                                If Val(PurChaseRate) = 0 And Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Rspurch1!Rate - Rspurch1!DiscAmt
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Rspurch1!Rate - Rspurch1!DiscAmt
                                    End If
                                    'PurChaseRate = rsPurch1!Rate
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Rspurch1!Rate - Rspurch1!DiscAmt
                                    End If
                                    'PurChaseRate = rsPurch1!Rate
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = Rspurch1!Purrate
                        End If
                        If mqty + mQtyIPX >= rsstock!STOCK Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                End If
                Rspurch1.Close
            End If
            rspurch.Close
            If mqty < rsstock!STOCK Then
                Rspurch1.CursorLocation = adUseClient
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,sno desc", cnnData, adOpenStatic, adLockReadOnly, adCmdText
                If Rspurch1.RecordCount > 0 Then
                    Rspurch1.MoveFirst
                    Do Until Rspurch1.EOF
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!STOCK Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round(Rspurch1!Qty * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round(Rspurch1!Qty * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(Rspurch1!Amt - Rspurch1!DiscAmt, 2)
                                    End If
                                mqty = mqty + Rspurch1!Qty
                                If Val(PurChaseRate) = 0 And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round((Rspurch1!Qty * Rspurch1!Rate) - Rspurch1!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = Rspurch1!Purrate
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!STOCK Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!STOCK - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!STOCK - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!STOCK - (mqty + mQtyIPX)) * Rspurch1!Amt) - Rspurch1!DiscAmt, 2)
                                    End If
                                mqty = rsstock!STOCK - mQtyIPX
                                If Val(PurChaseRate) = 0 And Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Rspurch1!Rate - Rspurch1!DiscAmt
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Rspurch1!Rate - Rspurch1!DiscAmt
                                    End If
                                    'PurChaseRate = rsPurch1!Rate
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Rspurch1!Rate - Rspurch1!DiscAmt
                                    End If
                                    'PurChaseRate = rsPurch1!Rate
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = Rspurch1!Purrate
                        End If
                        If mqty + mQtyIPX >= rsstock!STOCK Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                End If
             Rspurch1.Close
           
            End If
            
'            If rsstock!Stock < 0 Then
'                    Dim rsPurch4 As New ADODB.Recordset
'                    rsPurch4.CursorLocation = adUseClient
'                    rsPurch4.Open "Select Stock.code,Stock.Qty as qty,Stock.rate as rate,Stock.newrate,Stock.Qty*Rate as amt,0 as purrate,Stock.Subtype,F005  from Stock Inner Join Addon@D On Stock.Branch = Addon@D.branch and stock.Type=addon@D.Type and Stock.prefix = addon@D.PRefix and Stock.Sno = Addon@D.Sno And Stock.Srl = Addon@D.Srl  where Stock.Branch = '" + mbranch + "' and F005 = '" + mExpiry + "' And stock.code='" + mcode + "' And  stock.SubType='RS' and stock.Store in ('110002')  order by  stock.docdate desc,stock.sno desc ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
'                    If rsPurch4.RecordCount > 0 Then
'                        mqty = 0
'                        mQtyIPX = 0
'                        mval = 0
'                        mVal1 = 0
'                        PurChaseRate = 0
'                        OldPurchaserate = 0
'                        OldIpxrate = 0
'                        IPXRate = 0
'                        AddonRate = 0
'                        OldAddonRate = 0
'                        Do While rsPurch4.EOF <> True
'                        Dim mstk As String
'                        mstk = Abs(rsstock!Stock)
'                        If Abs(mqty) < Abs(rsstock!Stock) Then
'                            mqty = mqty + Abs(rsPurch4!Qty)
'                            mval = mval + Round(((Abs(mqty) + Abs(mQtyIPX))) * rsPurch4!Rate, 2)
'                        Else
'                            mqty = Abs(rsPurch4!Qty)
'                            mval = mval + Round((mstk - (Abs(mqty) + Abs(mQtyIPX))) * rsPurch4!Rate, 2)
'                        End If
'                            rsPurch4.MoveNext
'                        Loop
'                        mqty = mqty * -1
'                        mval = mval * -1
'                    End If
'                    rsPurch4.Close
'
'            End If
            If Val(mval) <> 0 And Val(mqty) <> 0 Then
                PurChaseRate = Round(mval / mqty, 2)
            End If
           
           ' PurChaseRate = Round(mval / mqty, 2)
                       
                Dim mgrp As String
                mgrp = findvalue("Select GRP from itemmaster where code = '" + mcode + "'")
                Dim mRatecal As String, mQtycal As String, mOldgrp As String
                Dim mValid As String
                Dim mLow As String, mHigh As String, mClose As String
                
                mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  Order By Docdate Desc")
                mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  Order By Docdate Desc")
                mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
            
                              
                mValid = 0
                If OptLow.Value = True Then
                    If Val(mLow) = 0 Then
                        mValid = 0
                    Else
                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mLow)) / PurChaseRate) * 100, 2)
                    End If
                    
                Else
                    If Val(mClose) <> 0 Then
                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mClose)) / PurChaseRate) * 100, 2)
                    Else
                        mValid = 0
                    End If
                End If
                
              'If Val(mqty) < 0 Then
              'Else
                mValid = mValid * -1
              'End If
              'mValid = mValid * -1
           
           
           'FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
           Dim mGrpName As String
            
            mGrpName = findvalue("Select name From Itemmaster where code ='" + mgrp + "'")
            Dim mRepVal As String
            mRepVal = "False"
            If Val(mValid) <= 0 Then
                   If Val(mValid) <= 0 Then
                              mString = "Insert into TmpStkVal  values ('MINUS SCRIPT','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                              & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                              cnnData.Execute mString
                   End If
            Else
                              mString = "Insert into TmpStkVal  values ('PLUS SCRIPT','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                              & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0)"
                              cnnData.Execute mString
            End If
        End If
              rsstock.MoveNext
        Loop
    End If
    rsstock.Close
    
    
    mString = "Select Count(Code) as Nos,Sum(FiFoValue) as Amt From TmpStkVal Where RepName = 'PLUS SCRIPT'"
    rsstock.Open mString, cnnData, adOpenDynamic, adLockReadOnly
    If rsstock.EOF <> True Then
        oSheet.Cells(3, 1) = "PLUS SCRIPT"
        oSheet.Cells(3, 2) = rsstock.Fields(0)
        oSheet.Cells(3, 3) = rsstock.Fields(1)
        oSheet.Cells(3, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(3, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(3, 3).Borders.LineStyle = xlContinuous
        oSheet.Cells(4, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(4, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(4, 3).Borders.LineStyle = xlContinuous
    End If
    rsstock.Close
    
    mString = "Select Count(Code) as Nos,Sum(FiFoValue) as Amt From TmpStkVal Where RepName = 'MINUS SCRIPT'"
    rsstock.Open mString, cnnData, adOpenDynamic, adLockReadOnly
    If rsstock.EOF <> True Then
        oSheet.Cells(5, 1) = "MINUS SCRIPT"
        oSheet.Cells(5, 2) = rsstock.Fields(0)
        oSheet.Cells(5, 3) = rsstock.Fields(1)
        oSheet.Cells(5, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(5, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(5, 3).Borders.LineStyle = xlContinuous
        oSheet.Cells(6, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(6, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(6, 3).Borders.LineStyle = xlContinuous
    End If
    rsstock.Close
    
    oSheet.Cells(7, 1) = "TOTAL SCRIPT"
    oSheet.Cells(7, 2) = Val(oSheet.Cells(3, 2)) + Val(oSheet.Cells(5, 2))
    oSheet.Cells(7, 3) = Val(oSheet.Cells(3, 3)) + Val(oSheet.Cells(5, 3))
    oSheet.Cells(7, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(7, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(8, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(8, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(8, 3).Borders.LineStyle = xlContinuous
    
    oSheet.Cells(9, 2) = "TRADEBULL BALANCE"
        oSheet.Cells(9, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(9, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(9, 3).Borders.LineStyle = xlContinuous
        oSheet.Cells(10, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(10, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(10, 3).Borders.LineStyle = xlContinuous
    
    Dim mOp As String
    mOp = Val(findvalue("Select isnull(Opening,0) From Master Where Name = 'Tradebulls Securities Pvt. Limited'"))
    mOp = Val(mOp) + findvalue("Select isnull(sum(Debit-Credit),0) From Ledger Where Code in (Select Code From Master Where name = 'Tradebulls Securities Pvt. Limited') And left(Authorise,1) ='A' And Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "'")
    oSheet.Cells(9, 3) = Val(mOp)
    
    
    oSheet.Cells(10, 2) = "ALB STOCK BROKING PVT. LTD."
    oSheet.Cells(10, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(10, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(10, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(11, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(11, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(11, 3).Borders.LineStyle = xlContinuous
    
    mOp = Val(findvalue("Select isnull(Opening,0) From Master Where Name = 'ALB STOCK BROKING PVT. LTD.'"))
    mOp = Val(mOp) + findvalue("Select isnull(sum(Debit-Credit),0) From Ledger Where Code in (Select Code From Master Where name = 'ALB STOCK BROKING PVT. LTD.') And left(Authorise,1) ='A' And Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "'")
    
    oSheet.Cells(10, 3) = Val(mOp)
    
    
    
    
    oSheet.Cells(11, 2) = "Reliance Securities Ltd."
    oSheet.Cells(11, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(11, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(11, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(12, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(12, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(12, 3).Borders.LineStyle = xlContinuous
    
    mOp = Val(findvalue("Select isnull(Opening,0) From Master Where Name = 'Reliance Securities Ltd.'"))
    mOp = Val(mOp) + findvalue("Select isnull(sum(Debit-Credit),0) From Ledger Where Code in (Select Code From Master Where name = 'Reliance Securities Ltd.') And left(Authorise,1) ='A' And Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "'")
    
    oSheet.Cells(11, 3) = Val(mOp)
    
    
    
    'oSheet.Cells(11, 2) = "MONARCH BALANCE"
    
     oSheet.Cells(13, 2) = "BANK BALANCE"
        oSheet.Cells(13, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(13, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(13, 3).Borders.LineStyle = xlContinuous
        oSheet.Cells(14, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(14, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(14, 3).Borders.LineStyle = xlContinuous
    
 'If InStr(gNature001, "031") <> 0 Then
 'mOp = Val(findvalue("Select isnull(Opening,0) From Master Where Name = 'Punjab National Bank'"))
 'mOp = Val(mOp) + findvalue("Select isnull(sum(Debit-Credit),0) From Ledger Where Code in (Select Code From Master Where name = 'Punjab National Bank') And left(Authorise,1) ='A' And Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "'")
 
 'change as per requirement on date 22122022
  'Else
    mOp = Val(findvalue("Select isnull(Opening,0) From Master Where Name = 'HDFC Bank'"))
    mOp = Val(mOp) + findvalue("Select isnull(sum(Debit-Credit),0) From Ledger Where Code in (Select Code From Master Where name = 'HDFC Bank') And left(Authorise,1) ='A' And Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "'")
   ' End If
    oSheet.Cells(13, 3) = Val(mOp)
    
    oSheet.Cells(15, 2).Font.Bold = True
    oSheet.Cells(15, 2) = "NET"
    oSheet.Cells(15, 3).Font.Bold = True
    
    oSheet.Cells(15, 3) = Val(oSheet.Cells(7, 3).Value) + Val(oSheet.Cells(10, 3).Value) + Val(oSheet.Cells(9, 3).Value) + Val(oSheet.Cells(11, 3).Value) + Val(oSheet.Cells(13, 3).Value)
    oSheet.Cells(15, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(15, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(15, 3).Borders.LineStyle = xlContinuous
    oSheet.Cells(16, 1).Borders.LineStyle = xlContinuous
    oSheet.Cells(16, 2).Borders.LineStyle = xlContinuous
    oSheet.Cells(16, 3).Borders.LineStyle = xlContinuous
    
    'New Added as per requirement on date 22/12/2022
   ' mOp = Val(findvalue("Select isnull(Opening,0) From TFATSILLP.dbo.Master Where Name = 'HDFC Bank'"))
   ' mOp = Val(mOp) + findvalue("Select isnull(sum(Debit-Credit),0) From TFATSILLP.dbo.Ledger Where Code in (Select Code From TFATSILLP.dbo.Master Where name = 'HDFC Bank') And left(Authorise,1) ='A' And Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "'")


'If InStr(1, UCase(gNature001), "DEMO") <> 0 Then
'    oSheet.Cells(15, 2).Font.Bold = True
'    oSheet.Cells(15, 2) = "BANK BALANCE"
'    oSheet.Cells(15, 3).Font.Bold = True
'    oSheet.Cells(15, 3) = mOp
'End If
        
        oSheet.Cells(16, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(16, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(16, 3).Borders.LineStyle = xlContinuous
        oSheet.Cells(17, 1).Borders.LineStyle = xlContinuous
        oSheet.Cells(17, 2).Borders.LineStyle = xlContinuous
        oSheet.Cells(17, 3).Borders.LineStyle = xlContinuous
    
    
    oSheet.Cells(19, 3).Font.Bold = True
    oSheet.Cells(20, 3).Font.Bold = True
    oSheet.Cells(20, 3) = "SIGNED BY "
    oSheet.Cells(19, 3) = "__________"
    oSheet.Columns.AutoFit
    
    oBook.Worksheets.Add
    Set oSheet = oBook.Worksheets(1)
    
    oSheet.Cells(4, 2).Font.Bold = True
    oSheet.Cells(4, 3).Font.Bold = True
    oSheet.Cells(4, 4).Font.Bold = True
    oSheet.Cells(4, 5).Font.Bold = True
    oSheet.Cells(4, 6).Font.Bold = True
    oSheet.Cells(4, 7).Font.Bold = True
    oSheet.Cells(4, 8).Font.Bold = True
    oSheet.Cells(4, 9).Font.Bold = True
    oSheet.Cells(4, 10).Font.Bold = True
    oSheet.Cells(4, 11).Font.Bold = True
    oSheet.Cells(4, 12).Font.Bold = True
    oSheet.Cells(4, 13).Font.Bold = True
    oSheet.Cells(4, 14).Font.Bold = True
    oSheet.Cells(4, 15).Font.Bold = True
    oSheet.Cells(4, 16).Font.Bold = True
    oSheet.Cells(4, 17).Font.Bold = True
    
    oSheet.Cells(4, 1) = "Script Code"
    oSheet.Cells(4, 2) = "Company Name"
   ' oSheet.Cells(4, 3) = "Script Code"
    oSheet.Cells(4, 3) = "Qty"
    oSheet.Cells(4, 4) = "FIFO Rate"
    oSheet.Cells(4, 5) = "FIFO Value"
    oSheet.Cells(4, 6) = "(%)"
    oSheet.Cells(4, 7) = "Low"
    oSheet.Cells(4, 8) = "High"
    oSheet.Cells(4, 9) = "Closing"
    
    Dim mRec As New ADODB.Recordset
    Dim x As Integer
    x = 5
    mRec.Open "Select Code,Name,Qty,FifoRate,Fifovalue,Per,Low,0,Clos From TmpStkval", cnnData, adOpenDynamic, adLockReadOnly
    If mRec.EOF <> True Then
        Do While mRec.EOF <> True
            oSheet.Cells(x, 1) = mRec.Fields(0)
            oSheet.Cells(x, 2) = mRec.Fields(1)
            oSheet.Cells(x, 3) = mRec.Fields(2)
            oSheet.Cells(x, 4) = mRec.Fields(3)
            oSheet.Cells(x, 5) = mRec.Fields(4)
            oSheet.Cells(x, 6) = mRec.Fields(5)
            oSheet.Cells(x, 7) = mRec.Fields(6)
            oSheet.Cells(x, 8) = mRec.Fields(7)
            oSheet.Cells(x, 9) = mRec.Fields(8)
            x = x + 1
            mRec.MoveNext
        Loop
    End If
    mRec.Close
    MsgBox "Report generated", vbOKOnly + vbInformation
    Unload Me
End Function


Private Sub OptClose_Click()
  If OptClose.Value = True Then
        OptLow.Value = False
    Else
        OptClose.Value = False
    End If
End Sub

Private Sub OptLow_zClick()
    If OptLow.Value = True Then
        OptClose.Value = False
    Else
        OptLow.Value = False
    End If
End Sub

Private Sub TxtSearch_Change()
       Dim mCol As Integer, mrow As Integer, i As Integer
    mCol = gridgroup.ColSel
    mrow = gridgroup.Row
    For i = gridgroup.FixedRows To gridgroup.Rows - 1
        If optInWholeWord.Value = True Then
            If Mid(UCase(gridgroup.TextMatrix(i, mCol)), 1, Len(TxtSearch.Text)) = UCase(TxtSearch.Text) Then
                gridgroup.Row = i
                gridgroup.Col = mCol
                gridgroup.TopRow = i
                gridgroup.SetFocus
                Exit For
            End If
        Else
            If InStr(UCase(gridgroup.TextMatrix(i, mCol)), UCase(TxtSearch.Text)) <> 0 Then
                gridgroup.Row = i
                gridgroup.Col = mCol
                gridgroup.TopRow = i
                gridgroup.SetFocus
                Exit For
            End If
        End If
    Next
    TxtSearch.SetFocus

End Sub
