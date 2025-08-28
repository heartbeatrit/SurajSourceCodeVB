VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Begin VB.Form frmStockVal 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Stock Valuation"
   ClientHeight    =   8385
   ClientLeft      =   120
   ClientTop       =   510
   ClientWidth     =   13740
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
   ScaleHeight     =   8385
   ScaleWidth      =   13740
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Frame1"
      Height          =   375
      Left            =   5040
      TabIndex        =   30
      Top             =   7560
      Width           =   2895
      Begin VB.OptionButton OptBuyToSell 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Buy To Sell"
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
         TabIndex        =   32
         Top             =   0
         Width           =   1455
      End
      Begin VB.OptionButton OptSellToBuy 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Sell To Buy"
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
         TabIndex        =   31
         Top             =   0
         Width           =   1455
      End
   End
   Begin VB.TextBox txtValue 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4680
      TabIndex        =   28
      Top             =   7080
      Width           =   1695
   End
   Begin VB.OptionButton OptPnL 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      Caption         =   "P and L Report"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1560
      TabIndex        =   26
      Top             =   7080
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   375
      Left            =   1680
      TabIndex        =   23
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
         TabIndex        =   25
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
         TabIndex        =   24
         Top             =   0
         Width           =   1455
      End
   End
   Begin VB.TextBox TxtSearch 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2400
      TabIndex        =   21
      Top             =   6480
      Width           =   3735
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
      Left            =   7800
      Style           =   1  'Graphical
      TabIndex        =   20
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
      Left            =   6240
      Style           =   1  'Graphical
      TabIndex        =   19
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
      TabIndex        =   17
      Top             =   8640
      Width           =   1215
   End
   Begin VB.TextBox TxtDataBase 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   14
      Top             =   -1200
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox TxtServer 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   13
      Top             =   -1560
      Visible         =   0   'False
      Width           =   1815
   End
   Begin ProjetXPButton.XPButton cmdgroupselect 
      Height          =   375
      Left            =   7920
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
      Height          =   615
      Left            =   11400
      TabIndex        =   10
      Top             =   7440
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   1085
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
      Top             =   2880
      Width           =   7455
      _ExtentX        =   13150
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
      Format          =   136577025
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
      Format          =   136577025
      CurrentDate     =   40157
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridstore 
      Height          =   3375
      Left            =   9360
      TabIndex        =   9
      Top             =   2895
      Width           =   4095
      _ExtentX        =   7223
      _ExtentY        =   5953
      _Version        =   393216
      BackColorBkg    =   -2147483634
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin ProjetXPButton.XPButton cmdstoreselect 
      Height          =   375
      Left            =   12360
      TabIndex        =   12
      Top             =   6360
      Visible         =   0   'False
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
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "FO"
      Height          =   255
      Left            =   5040
      TabIndex        =   29
      Top             =   960
      Width           =   735
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Value"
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
      Index           =   0
      Left            =   3720
      TabIndex        =   27
      Top             =   7080
      Width           =   510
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
      TabIndex        =   22
      Top             =   6480
      Width           =   630
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Option"
      Height          =   255
      Left            =   600
      TabIndex        =   18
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
      TabIndex        =   16
      Top             =   -1560
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "DataBase"
      Height          =   255
      Left            =   7560
      TabIndex        =   15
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
    
    rsstore.Open "select code,name from stores Where branch = '" + mb + "'  group by code,name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
    If OptBuyToSell.Value = False And OptSellToBuy.Value = False Then
        MsgBox "Please select On Buy To Sell or Sell to Buy option ", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim oExcel As Object
    Dim oBook As Object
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
    
     Dim rsstore As New ADODB.Recordset
    rsstore.CursorLocation = adUseClient
    rsstore.Open "select code,name from stores Where Branch = 'HO0000' and name ='FO' group by code,name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsstore.RecordCount > 0 Then
        Set gridstore.DataSource = rsstore
        gridstore.ColWidth(0) = 500
        gridstore.ColWidth(1) = 0
        gridstore.ColWidth(2) = 4000
    End If
    rsstore.Close
    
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
    
    Dim rscnn As New ADODB.Recordset
    rscnn.CursorLocation = adUseClient
    rscnn.Open "Select code+'-'+name as name from " + gDataBaseGen + ".dbo.tfatbranch where compcode in ('001','027') order by code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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

Private Function reportgenerate()
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mVal1 As Double, mval As Double, mqty As Double, mtotval As Double, mtotval1 As Double
    Dim msqlstr As String, mtotqty As Double
    Dim mtotalPurchase As Double, mtotalIPX As Double
    Dim mGrandTotal As Double
    oSheet.Cells(3, 1).Font.Bold = True
    If OptPnL.Value = True Then
        oSheet.Cells(3, 1) = "PROFOMA SHEET"
    Else
        oSheet.Cells(3, 1) = frmStockVal.Caption
    End If
    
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
    oSheet.Cells(4, 1) = "Sr No."
    oSheet.Cells(4, 1).Font.Bold = True
    
    oSheet.Cells(4, 2) = "Group Name"
    oSheet.Cells(4, 3) = "Symbol"
    oSheet.Cells(4, 4) = "Company Name"
    
    oSheet.Cells(4, 5) = "Expiry"
    oSheet.Cells(4, 6) = "Sales Qty"
    oSheet.Cells(4, 7) = "Qty"
    oSheet.Cells(4, 8) = "FIFO Rate"
    oSheet.Cells(4, 9) = "FIFO Value"
    oSheet.Cells(4, 10) = "(%)"
    oSheet.Cells(4, 11) = "Low"
    oSheet.Cells(4, 12) = "High"
    oSheet.Cells(4, 13) = "Closing"
    oSheet.Cells(4, 14) = ""
    oSheet.Cells(4, 15) = "Selling Value"
    oSheet.Cells(4, 16) = "Diff"
    oSheet.Cells(4, 17) = "Profit / Loss"
    oSheet.Cells(4, 18) = "Remarks"
    
    
    
    
    If findvalue("select name from sysobjects where name='tempstock'") <> "" Then cnnData.Execute "drop table tempstock"
    If findvalue("select name from sysobjects where name='temppurch'") <> "" Then cnnData.Execute "drop table temppurch"
    If findvalue("select name from sysobjects where name='PStock'") <> "" Then cnnData.Execute "drop table PStock"
    
    msqlstr = "select * into tempstock from (select itemmaster.code," _
            & " Itemmaster.Name as name, Addon@D.F005 as Expiry, " _
            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)  as opening, " _
            & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
            & " sum(case when stock.docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
            & " abs(sum(case when stock.docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
            & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
            & " Left Outer Join Addon@D On Stock.Branch = Addon@D.branch and stock.Type=addon@D.Type and Stock.prefix = addon@D.PRefix and Stock.Sno = Addon@D.Sno And Stock.Srl = Addon@D.Srl " _
            & " Where itemmaster.Code in (" + mGroup + ") and stock.store in (" + mstore + ") " _
            & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name,addon@D.F005) as a"

    cnnData.CommandTimeout = 3000
    cnnData.Execute msqlstr
    
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select * into temppurch from (select stock.type,stock.prefix,stock.srl,stock.sno,stock.subtype,stock.code,stock.qty,stock.rate,stock.NewRate,stock.amt,stock.docdate,stock.touchvalue,stock.TaxAmt,stock.Addtax,stock.Disc,stock.DiscAmt,isnull(F005,'') as Expiry from stock " _
    & " Left Outer Join Addon@D On Stock.Branch = Addon@D.branch and stock.Type=addon@D.Type and Stock.prefix = addon@D.PRefix and Stock.Sno = Addon@D.Sno And Stock.Srl = Addon@D.Srl where  stock.Branch = '" + mbranch + "' and  Stock.store in (" + mstore + ") and stock.code in (" + mGroup + ") and subtype in ('RP','IC','IA') And stock.docdate<='" + meddate + "' and left(stock.authorise,1)='A' and stock.qty>0 and stock.notinstock=0 ) as a"
    
    
    'cnnData.Execute "Select * into temppurch from (Select yearcode,type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue from stock where code in (select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA')  and docdate<='" + meddate + "' and left(authorise,1)='A' and qty> 0 and notinstock=0) as a"
    cnnData.Execute "Create Index TPurch_0 On TempPurch (type,prefix,sno,srl)"
    
'    cnnData.CommandTimeout = 3000
'    cnnData.Execute "Select type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue,Left(chlnnumber,3) as CType,substring(chlnnumber,4,8) as CPrefix,substring(chlnnumber,12,5) as CSno,Right(chlnnumber,6) as CSrl Into PStock From Stock Where  stock.Branch = '" + mbranch + "' and  Stock.store in (" + mstore + ") And stock.docdate<='" + meddate + "'  and Code in (" + mGroup + ")"
'    cnnData.Execute "Create Index PStock_0 On PStock (Ctype,Cprefix,Csno,Csrl)"

    cnnData.Execute "Alter Table Temppurch add PurRate varchar(1)"
    cnnData.Execute "Update TempPurch set PurRate=0"
   ' cnnData.Execute "Update TempPurch set Rate=IsNull((Select top 1 rate from Pstock where Code = TempPurch.Code Order BY Docdate Desc),0),PurRate=1 "
    
    mrow = 5
    Dim mSr As String
    mSr = 1
    Dim mIRate As String, mQtyIPX As Double, IPXRate As Double, PurChaseRate As Double, mAddonRate As Double
    Dim OldIpxrate As Double, OldPurchaserate As Double, OldAddonRate As Double
    Dim mF013 As String
    Dim mExpiry As String
    rsstock.CursorLocation = adUseClient
    'rsstock.Open "Select * from Tempstock Where Code in ('R904021K32') and stock<>0 Order by name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    
    If OptBuyToSell.Value = True Then
        rsstock.Open "Select isnull((Select F013 From Addon@P Where Code = TempStock.Code),'') as F013,* from Tempstock Where stock>0 Order by (select grp from Itemmaster i Where code = tempstock.code) ,Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    Else
        rsstock.Open "Select isnull((Select F013 From Addon@P Where Code = TempStock.Code),'') as F013,* from Tempstock Where stock<0 Order by (select grp from Itemmaster i Where code = tempstock.code) ,Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    End If
    
    
    If rsstock.RecordCount > 0 Then
        rsstock.MoveFirst
        Do Until rsstock.EOF
            If rsstock!stock <> 0 Then
                mcode = rsstock!Code
                mname = rsstock!Name
                mF013 = rsstock!F013
                mExpiry = IIf(IsNull(rsstock!expiry) = True, "", rsstock!expiry)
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
                rspurch.Open "Select code,qty,rate,newrate,DiscAmt,amt,purrate,Subtype from Temppurch where code='" + mcode + "' and Expiry='" + mExpiry + "' order by  docdate desc,Sno desc", cnnData, adOpenStatic, adLockReadOnly, adCmdText
             '   AddonRate = Val(findvalue("Select IsNull(aVG(NewRate),0) From ItOpen Where Branch = '" + mbranch + "' And code='" + mcode + "' And Notinstock =0 And Left(authorise,1) ='A'"))
            If rspurch.RecordCount > 0 Then
                    rspurch.MoveFirst
                    Do Until rspurch.EOF
                    'Modify by ritesh on 06-Feb-2013 for Care office
                    If (mQtyIPX + mqty + rspurch!Qty) <= rsstock!stock Then
                            If Val(rspurch!Rate) <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        mval = mval + Round(rspurch!Qty * rspurch!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round(rspurch!Qty * rspurch!NewRate, 2)
                                    Else
                                        mval = mval + Round(rspurch!Amt - rspurch!DiscAmt, 2)
                                    End If
                                mqty = mqty + rspurch!Qty
                                If Val(PurChaseRate) = 0 And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = Round((rspurch!Qty * rspurch!Rate) - rspurch!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = Round(rspurch!Rate - rspurch!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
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
                        ElseIf (mQtyIPX + mqty + rspurch!Qty) > rsstock!stock Then
                            If Val(rspurch!Rate) <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * rspurch!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * rspurch!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!stock - (mqty + mQtyIPX)) * rspurch!Rate) - rspurch!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!stock - mQtyIPX
                                If Val(PurChaseRate) = 0 And Val(rspurch!Rate) <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = rspurch!Rate - rspurch!DiscAmt
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = rspurch!Rate - rspurch!DiscAmt
                                    End If
                                    'PurChaseRate = rspurch!Rate
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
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
                        If mqty + mQtyIPX >= rsstock!stock Then rspurch.MoveLast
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
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        mval = mval + Round(Rspurch1!Qty * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round(Rspurch1!Qty * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(Rspurch1!Rate - Rspurch1!DiscAmt, 2)
                                    End If
                                mqty = mqty + Rspurch1!Qty
                                If Val(PurChaseRate) = 0 And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round((Rspurch1!Qty * Rspurch1!Rate) - Rspurch1!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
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
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Rate) - Rspurch1!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!stock - mQtyIPX
                                If Val(PurChaseRate) = 0 And Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Rspurch1!Rate - Rspurch1!DiscAmt
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Rspurch1!Rate - Rspurch1!DiscAmt
                                    End If
                                    'PurChaseRate = rsPurch1!Rate
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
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
                        If mqty + mQtyIPX >= rsstock!stock Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                
                End If
                Rspurch1.Close
            End If
            rspurch.Close
            If mqty < rsstock!stock Then
                Rspurch1.CursorLocation = adUseClient
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,sno desc ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
                If Rspurch1.RecordCount > 0 Then
                    Rspurch1.MoveFirst
                    Do Until Rspurch1.EOF
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        mval = mval + Round(Rspurch1!Qty * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round(Rspurch1!Qty * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(Rspurch1!Amt - Rspurch1!DiscAmt, 2)
                                    End If
                                mqty = mqty + Rspurch1!Qty
                                If Val(PurChaseRate) = 0 And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round((Rspurch1!Qty * Rspurch1!Rate) - Rspurch1!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 2)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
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
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Amt) - Rspurch1!DiscAmt, 2)
                                    End If
                                mqty = rsstock!stock - mQtyIPX
                                If Val(PurChaseRate) = 0 And Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Rspurch1!Rate - Rspurch1!DiscAmt
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) Then
                                    If CmbOption.Text = "Normal" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Rspurch1!Rate - Rspurch1!DiscAmt
                                    End If
                                    'PurChaseRate = rsPurch1!Rate
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "Normal" Then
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
                        If mqty + mQtyIPX >= rsstock!stock Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                    
                End If
                Rspurch1.Close
            End If
            
            If rsstock!stock < 0 Then
                    Dim rsPurch4 As New ADODB.Recordset
                    rsPurch4.CursorLocation = adUseClient
                    rsPurch4.Open "Select Stock.code,Stock.Qty as qty,Stock.rate as rate,Stock.newrate,Stock.Qty*Rate as amt,0 as purrate,Stock.Subtype,F005  from Stock Inner Join Addon@D On Stock.Branch = Addon@D.branch and stock.Type=addon@D.Type and Stock.prefix = addon@D.PRefix and Stock.Sno = Addon@D.Sno And Stock.Srl = Addon@D.Srl  where Stock.Branch = '" + mbranch + "' and F005 = '" + mExpiry + "' And stock.code='" + mcode + "' And  stock.SubType='RS' and stock.Store in (" + mstore + ")  order by  stock.docdate desc,stock.sno desc ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
                    If rsPurch4.RecordCount > 0 Then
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
                        Do While rsPurch4.EOF <> True
                        Dim mstk As String
                        mstk = Abs(rsstock!stock)
                        mcode = mcode
                        If Abs(mqty) + Abs(rsPurch4!Qty) <= Abs(rsstock!stock) Then
                                mqty = mqty + Abs(rsPurch4!Qty)
                                mval = mval + Round(((Abs(rsPurch4!Qty) + Abs(mQtyIPX))) * rsPurch4!Rate, 2)
                            Else
                                'mqty = Abs(rsPurch4!Qty)
                                'mval = mval + Round((mstk - (Abs(rsPurch4!Qty) + Abs(mQtyIPX))) * rsPurch4!Rate, 2)
                            End If
                            
                            rsPurch4.MoveNext
                        Loop
                        mqty = mqty * -1
                        mval = mval * -1
                    End If
                    rsPurch4.Close
                
            End If
            
            If Val(mval) <> 0 And Val(mqty) <> 0 Then
                PurChaseRate = Round(mval / mqty, 2)
            End If
                
                Dim mgrp As String
                mgrp = findvalue("Select GRP from itemmaster where code = '" + mcode + "'")
                Dim mRatecal As String, mQtycal As String, mOldgrp As String
          
          If Val(mval) >= Val(txtValue.Text) And Val(txtValue.Text) <> 0 Then
                oSheet.Cells(mrow, 1) = mSr
                oSheet.Cells(mrow, 2) = findvalue("Select Name From Itemmaster I Where Code in (Select GRP FROM ITEMMASTER WHERE CODE = '" + rsstock!Code + "')")
                oSheet.Cells(mrow, 3) = mcode
                oSheet.Cells(mrow, 4) = findvalue("Select f013 from addon@P Where code ='" + mcode + "'")
                
                'oSheet.Cells(mrow, 5) = Format(Round(PurChaseRate + (PurChaseRate * Val(3) / 100), 0), "############0")
                'oSheet.Cells(mrow, 6) = Format(Round((mval - 20000), 0), "############0")
                oSheet.Cells(mrow, 5) = mExpiry
                'oSheet.Cells(mrow, 6) = Format(Round((mval - 20000), 0), "############0")
                
                oSheet.Cells(mrow, 7) = Format(Round(mqty, 2), "############0.00")
                
                Dim mLow As String, mHigh As String, mClose As String
                
                If InStr(1, mstore, "110002") <> 0 Then
                 Dim mExpDate As String
                mExpDate = Left(mExpiry, 2) + "-" + Mid(mExpiry, 3, 3) + "-" + Right(mExpiry, 4)
               
                mLow = findvalue("Select Top 1 Low From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' AND EnteredBy='Future' and OptionType='XX' and expdate ='" + mExpDate + "' Order By Docdate Desc,ExpDate")
                mHigh = findvalue("Select Top 1 High From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='Future' and OptionType='XX' and expdate ='" + mExpDate + "'  Order By Docdate Desc,ExpDate")
                mClose = findvalue("Select Top 1 Closing From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' AND EnteredBy='Future' and OptionType='XX'  and expdate ='" + mExpDate + "' Order By Docdate Desc,ExpDate")
                Else
                    mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "' and Docdate<='" + Format(mstdate, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                    mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "'  and Docdate<='" + Format(mstdate, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                    mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "' and Docdate<='" + Format(mstdate, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                End If
                        
                        If mqty <> 0 Then
                                oSheet.Cells(mrow, 8) = Format(Round(PurChaseRate, 2), "############0.00")
                                oSheet.Cells(mrow, 9) = Format(mval, "###############0.00")
                                mtotval = mtotval + mval
                        End If
                mSr = mSr + 1
                
                oSheet.Cells(mrow, 11) = Format(Round(Val(mLow), 2), "############0.00")
                oSheet.Cells(mrow, 12) = Format(Round(Val(mHigh), 2), "############0.00")
                oSheet.Cells(mrow, 13) = Format(Round(Val(mClose), 2), "############0.00")
                oSheet.Cells(mrow, 15) = Format(Round(Val(mqty) * Val(mClose), 2), "############0.00")
                oSheet.Cells(mrow, 16) = Format(Val(mClose) - Val(PurChaseRate), "############0.00")
                oSheet.Cells(mrow, 17) = Val(oSheet.Cells(mrow, 15).Value) - Val(oSheet.Cells(mrow, 9).Value)
                oSheet.Cells(mrow, 18) = ""
                ''(~Col{4}-~Col{14})/~Col{4}*100
                Dim a As String
                If OptLow.Value = True Then
                 '   If Val(PurChaseRate) <> 0 Then a = Round((Val(PurChaseRate - Val(mLow)) / (PurChaseRate) * 100), 2)
                    oSheet.Cells(mrow, 10).Formula = "=Round(Sum(((K" & mrow & "-H" & mrow & ")*100)/H" & mrow & "),2)"
                ElseIf OptClose.Value = True Then
                 '   If Val(PurChaseRate) <> 0 Then a = Round((Val(PurChaseRate - Val(mClose)) / (PurChaseRate) * 100), 2)
                    oSheet.Cells(mrow, 10).Formula = "=Round(Sum(((M" & mrow & "-H" & mrow & ")*100)/H" & mrow & "),2)"
                End If
                mOldgrp = mgrp
                
                If mQtyIPX <> 0 Then
                            If Val(IPXRate) <> 0 Then
                                If Val(mVal1) = 0 Then mVal1 = Val(mQtyIPX) * Val(IPXRate)
                                mtotval1 = mtotval1 + mVal1
                            End If
                            If Val(PurChaseRate) <> 0 Or Val(IPXRate) <> 0 Then
                                mGrandTotal = mGrandTotal + mval + mVal1
                            Else
                                mGrandTotal = mGrandTotal + mval + mVal1
                            End If
                        oSheet.Cells(mrow, 13) = Val(mClose)
                End If
                mtotqty = mtotqty + rsstock!stock
                mtotalPurchase = mtotalPurchase + mqty
                mtotalIPX = mtotalIPX + mQtyIPX
                If Val(mqty + mQtyIPX) <> Val(rsstock!stock) Then
                End If
                mrow = mrow + 1
        ElseIf Val(txtValue.Text) = 0 Then
                oSheet.Cells(mrow, 2) = findvalue("Select Name From Itemmaster I Where Code in (Select GRP FROM ITEMMASTER WHERE CODE = '" + rsstock!Code + "')")
                oSheet.Cells(mrow, 1) = mSr
                'oSheet.Cells(mrow, 4) = mname
                oSheet.Cells(mrow, 3) = mcode
                oSheet.Cells(mrow, 4) = findvalue("Select f013 from addon@P Where code ='" + mcode + "'")
                'oSheet.Cells(mrow, 4) = mcode
                'oSheet.Cells(mrow, 5) = Format(Round(PurChaseRate + (PurChaseRate * Val(3) / 100), 0), "############0")
                oSheet.Cells(mrow, 5) = mExpiry
                
                oSheet.Cells(mrow, 6) = Format(Round((mval - 20000), 0), "############0")
                oSheet.Cells(mrow, 7) = Format(Round(mqty, 2), "############0.00")
               ' Dim mLow As String, mHigh As String, mClose As String
                If InStr(1, mstore, "110002") <> 0 Then
                    mExpDate = Left(mExpiry, 2) + "-" + Mid(mExpiry, 3, 3) + "-" + Right(mExpiry, 4)
                    mLow = findvalue("Select Top 1 Low From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' AND EnteredBy='Future' and OptionType='XX'  and expdate ='" + mExpDate + "' Order By Docdate Desc,ExpDate")
                    mHigh = findvalue("Select Top 1 High From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='Future' and OptionType='XX'  and expdate ='" + mExpDate + "' Order By Docdate Desc,ExpDate")
                    mClose = findvalue("Select Top 1 Closing From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' AND EnteredBy='Future' and OptionType='XX' and expdate ='" + mExpDate + "' Order By Docdate Desc,ExpDate")
                Else
                    mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "'  and Docdate<='" + Format(mstdate, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                    mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "'  and Docdate<='" + Format(mstdate, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                    mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "'  and Docdate<='" + Format(mstdate, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                End If
                        If mqty <> 0 Then
                                oSheet.Cells(mrow, 8) = Format(Round(PurChaseRate, 2), "############0.00")
                                oSheet.Cells(mrow, 9) = Format(mval, "###############0.00")
                                mtotval = mtotval + mval
                        End If
                mSr = mSr + 1
                
                oSheet.Cells(mrow, 11) = Format(Round(Val(mLow), 2), "############0.00")
                oSheet.Cells(mrow, 12) = Format(Round(Val(mHigh), 2), "############0.00")
                oSheet.Cells(mrow, 13) = Format(Round(Val(mClose), 2), "############0.00")
                
                oSheet.Cells(mrow, 15) = Format(Round(Val(mqty) * Val(mClose), 2), "############0.00")
                oSheet.Cells(mrow, 16) = Format(Val(mClose) - Val(PurChaseRate), "############0.00")
                oSheet.Cells(mrow, 17) = Val(oSheet.Cells(mrow, 15).Value) - Val(oSheet.Cells(mrow, 9).Value)
                oSheet.Cells(mrow, 18) = ""
                ''(~Col{4}-~Col{14})/~Col{4}*100
                'Dim a As String
                If OptLow.Value = True Then
                 '   If Val(PurChaseRate) <> 0 Then a = Round((Val(PurChaseRate - Val(mLow)) / (PurChaseRate) * 100), 2)
                    oSheet.Cells(mrow, 10).Formula = "=Round(Sum(((K" & mrow & "-H" & mrow & ")*100)/H" & mrow & "),2)"
                ElseIf OptClose.Value = True Then
                 '   If Val(PurChaseRate) <> 0 Then a = Round((Val(PurChaseRate - Val(mClose)) / (PurChaseRate) * 100), 2)
                    oSheet.Cells(mrow, 10).Formula = "=Round(Sum(((M" & mrow & "-H" & mrow & ")*100)/H" & mrow & "),2)"
                End If
                mOldgrp = mgrp
                
                If mQtyIPX <> 0 Then
                        If Val(IPXRate) <> 0 Then
                                If Val(mVal1) = 0 Then mVal1 = Val(mQtyIPX) * Val(IPXRate)
                                mtotval1 = mtotval1 + mVal1
                        End If
                        If Val(PurChaseRate) <> 0 Or Val(IPXRate) <> 0 Then
                            mGrandTotal = mGrandTotal + mval + mVal1
                        Else
                            mGrandTotal = mGrandTotal + mval + mVal1
                        End If
                        oSheet.Cells(mrow, 13) = Val(mClose)
                End If
                mtotqty = mtotqty + rsstock!stock
                mtotalPurchase = mtotalPurchase + mqty
                mtotalIPX = mtotalIPX + mQtyIPX
                If Val(mqty + mQtyIPX) <> Val(rsstock!stock) Then
                End If
                mrow = mrow + 1
        End If
        End If
            rsstock.MoveNext
        Loop
        mrow = mrow + 1
        oSheet.Cells(mrow, 7) = Format(mtotqty, "#################0.00")
        oSheet.Cells(mrow, 9) = Format(mtotval, "################0.00")
    End If
    rsstock.Close
    
    'If OptPnL.Value = True Then
       ' oSheet.Columns(5).EntireColumn.Hidden = True
        oSheet.Columns(6).EntireColumn.Hidden = True
      '  oSheet.Columns(10).EntireColumn.Hidden = True
        oSheet.Columns(11).EntireColumn.Hidden = True
        oSheet.Columns(12).EntireColumn.Hidden = True
        oSheet.Columns(14).EntireColumn.Hidden = True
        oSheet.Columns(15).EntireColumn.Hidden = True
        oSheet.Columns(16).EntireColumn.Hidden = True
        oSheet.Columns(17).EntireColumn.Hidden = True
                
        oSheet.UsedRange.Font.Size = 14
    'End If
    MsgBox "Report generated", vbOKOnly + vbInformation
  '  cnnData.Close
   ' Unload Me
End Function


Private Sub OptClose_Click()
  If OptClose.Value = True Then
        OptLow.Value = False
    Else
        OptClose.Value = False
    End If
End Sub

Private Sub OptLow_Click()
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
