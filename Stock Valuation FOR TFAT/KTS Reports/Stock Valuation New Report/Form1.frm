VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmStockVal 
   Appearance      =   0  'Flat
   BackColor       =   &H80000003&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Stock Valuation SURAJ SONS"
   ClientHeight    =   9600
   ClientLeft      =   120
   ClientTop       =   510
   ClientWidth     =   13605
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
   ScaleHeight     =   9600
   ScaleWidth      =   13605
   StartUpPosition =   2  'CenterScreen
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
      Left            =   10800
      Style           =   1  'Graphical
      TabIndex        =   35
      Tag             =   "MM"
      Top             =   6480
      Value           =   -1  'True
      Width           =   1575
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
      Left            =   12360
      Style           =   1  'Graphical
      TabIndex        =   34
      Tag             =   "MM"
      Top             =   6480
      Width           =   1215
   End
   Begin VB.TextBox TxtSearch 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   7320
      TabIndex        =   31
      Top             =   6480
      Width           =   3375
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridstore 
      Height          =   2535
      Left            =   6480
      TabIndex        =   27
      Top             =   360
      Width           =   4455
      _ExtentX        =   7858
      _ExtentY        =   4471
      _Version        =   393216
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Frame Frame2 
      Caption         =   "Frame1"
      Height          =   375
      Left            =   3840
      TabIndex        =   24
      Top             =   12720
      Visible         =   0   'False
      Width           =   2895
      Begin VB.OptionButton OptMinus 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Minus"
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
         TabIndex        =   26
         Top             =   0
         Width           =   1455
      End
      Begin VB.OptionButton OptPlus 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Plus"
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
         Left            =   1560
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   0
         Width           =   1455
      End
   End
   Begin ProjetXPButton.XPButton cmdstoreselect 
      Height          =   375
      Left            =   11040
      TabIndex        =   23
      Top             =   2400
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   661
      Caption         =   "Select All"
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
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   120
      ScaleHeight     =   1185
      ScaleWidth      =   4185
      TabIndex        =   14
      Top             =   11160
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
         Top             =   3240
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
      Top             =   11160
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
      Left            =   6360
      TabIndex        =   2
      Top             =   8760
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   873
      Caption         =   "Generate Groupwise"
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
      Top             =   2160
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
      Format          =   157024257
      CurrentDate     =   40157
   End
   Begin VB.ComboBox CmbBranch 
      Height          =   315
      Left            =   1800
      TabIndex        =   3
      Text            =   "Combo1"
      Top             =   1680
      Width           =   4215
   End
   Begin MSComCtl2.DTPicker EndDate 
      Height          =   375
      Left            =   4800
      TabIndex        =   1
      Top             =   2160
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
      Format          =   157024257
      CurrentDate     =   40157
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridgroup 
      Height          =   2655
      Left            =   600
      TabIndex        =   28
      Top             =   6000
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   4683
      _Version        =   393216
      RowHeightMin    =   300
      BackColorBkg    =   -2147483634
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridItem 
      Height          =   3375
      Left            =   6480
      TabIndex        =   32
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
   Begin ProjetXPButton.XPButton cmdgroupselect 
      Height          =   375
      Left            =   12360
      TabIndex        =   36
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
   Begin ProjetXPButton.XPButton XPButton1 
      Height          =   495
      Left            =   10200
      TabIndex        =   37
      Top             =   7320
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
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridBroker 
      Height          =   3255
      Left            =   600
      TabIndex        =   38
      Top             =   2640
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   5741
      _Version        =   393216
      RowHeightMin    =   350
      BackColorBkg    =   -2147483634
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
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
      Left            =   6600
      TabIndex        =   33
      Top             =   6480
      Width           =   630
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Store"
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
      Left            =   6480
      TabIndex        =   30
      Top             =   0
      Width           =   1575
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
      Left            =   600
      TabIndex        =   29
      Top             =   12600
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Option"
      Height          =   255
      Left            =   600
      TabIndex        =   13
      Top             =   11040
      Width           =   615
   End
   Begin VB.Image ImageSelect 
      Height          =   480
      Left            =   600
      Picture         =   "Form1.frx":101FE
      Top             =   10860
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
      Top             =   2160
      Width           =   735
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Start Date"
      Height          =   255
      Left            =   600
      TabIndex        =   5
      Top             =   2160
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Branch"
      Height          =   255
      Left            =   600
      TabIndex        =   4
      Top             =   1680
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
    Dim mParty As String
    Dim mgroup As String, mstore As String
    Dim mitemcode As String, i As Double
    Dim mbranch As String, myearcode As String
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
    
    rsstore.Open "select code,name from stores Where branch = '" + mb + "' and name not in ('FO','CE','PE') group by code,name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
  gridselectunselect GridItem, cmdgroupselect, 0, ImageSelect
    If cmdgroupselect.Caption = "&Select All" Then
        cmdgroupselect.Caption = "&Unselect All"
    Else
        cmdgroupselect.Caption = "&Select All"
    End If
End Sub

Private Sub cmdstoreselect_Click()
    gridselectunselect gridstore, cmdstoreselect, 0, ImageSelect
    If cmdstoreselect.Caption = "&Select All" Then
        cmdstoreselect.Caption = "&Unselect All"
    Else
        cmdstoreselect.Caption = "&Select All"
    End If
End Sub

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
    If mgroup = "" Then
        MsgBox "Dear User, No Product Group Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    storecollect
    If mstore = "" Then
        MsgBox "Dear User, No Store Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
     BrokerCollect
    If mParty = "" Then
        MsgBox "Dear User, No Broker Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    reportgenerate
End Sub
 

Private Sub GridBroker_DblClick()
  GridBroker.Row = GridBroker.RowSel
    GridBroker.Col = 0
    If GridBroker.CellPicture.Type = 0 Then
        Set GridBroker.CellPicture = ImageSelect.Picture
    Else
        Set GridBroker.CellPicture = LoadPicture()
    End If

End Sub

Private Sub GridItem_dblClick()
  GridItem.Row = GridItem.RowSel
    GridItem.Col = 0
    If GridItem.CellPicture.Type = 0 Then
        Set GridItem.CellPicture = ImageSelect.Picture
    Else
        Set GridItem.CellPicture = LoadPicture()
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
    
    
   '  Dim rsgroup As New ADODB.Recordset
    rsgroup.CursorLocation = adUseClient
    rsgroup.Open "Select i.Code,i.Name as [BSE Name],P.F013 as [Company Name] from itemmaster  i Left Join Addon@P P On i.Code = P.Code where i.flag='L' order by i.Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsgroup.RecordCount > 0 Then
        Set GridItem.DataSource = rsgroup
        GridItem.ColWidth(0) = 500
        GridItem.ColWidth(1) = 1000
        GridItem.ColWidth(2) = 3000
        GridItem.ColWidth(3) = 3000
    End If
    rsgroup.Close
   
    
     Dim rsstore As New ADODB.Recordset
    rsstore.CursorLocation = adUseClient
    rsstore.Open "select code,name from stores Where Branch = 'HO0000' And name not in ('CE','PE','FO') group by code,name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsstore.RecordCount > 0 Then
        Set gridstore.DataSource = rsstore
        gridstore.ColWidth(0) = 500
        gridstore.ColWidth(1) = 0
        gridstore.ColWidth(2) = 4000
    End If
    rsstore.Close
    
    
    Dim rscnn As New ADODB.Recordset
    rscnn.CursorLocation = adUseClient
    rscnn.Open "Select code+'-'+name as name from " + gDataBaseGen + ".dbo.tfatbranch Where compcode = '001' order by code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rscnn.RecordCount > 0 Then
        CmbBranch.Clear
        Do Until rscnn.EOF
            CmbBranch.AddItem rscnn!Name
            rscnn.MoveNext
        Loop
    End If
    rscnn.Close
    
    Dim mGRp As String
    mGRp = ReadFile1(App.Path + "\Broker.Txt")
    If mGRp <> "" Then
    rsgroup.CursorLocation = adUseClient
    rsgroup.Open "Select i.Code,i.Name from Master i  Where Code in (" + mGRp + ") Order By Name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsgroup.RecordCount > 0 Then
        Set GridBroker.DataSource = rsgroup
        GridBroker.ColWidth(0) = 500
        GridBroker.ColWidth(1) = 1000
        GridBroker.ColWidth(2) = 3000
    End If
    rsgroup.Close
    End If
    CmbBranch.ListIndex = 0
    CmbBranch_LostFocus
   cmdstoreselect_Click
End Sub
Private Function groupcollect()
    mgroup = ""
    For i = 1 To gridgroup.Rows - 1
        gridgroup.Col = 0
        gridgroup.Row = i
        If gridgroup.CellPicture.Type <> 0 Then
           mgroup = mgroup + "'" + Right(gridgroup.TextMatrix(i, 1), 6) + "',"
        End If
    Next
   ' mGroup = "'" + Right(CmbGroup.Text, 6) + "'"
    If mgroup <> "" Then mgroup = Mid(mgroup, 1, Len(mgroup) - 1)
End Function
Private Function groupcollect1()
    mgroup = ""
    For i = 1 To GridItem.Rows - 1
        GridItem.Col = 0
        GridItem.Row = i
        If GridItem.CellPicture.Type <> 0 Then
           mgroup = mgroup + "'" + GridItem.TextMatrix(i, 1) + "',"
        End If
    Next
   ' mGroup = "'" + Right(CmbGroup.Text, 6) + "'"
    If mgroup <> "" Then mgroup = Mid(mgroup, 1, Len(mgroup) - 1)
End Function

Private Function BrokerCollect()
    mParty = ""
    For i = 1 To GridBroker.Rows - 1
        GridBroker.Col = 0
        GridBroker.Row = i
        If GridBroker.CellPicture.Type <> 0 Then
           mParty = mParty + "'" + GridBroker.TextMatrix(i, 1) + "',"
        End If
    Next
   ' mGroup = "'" + Right(CmbGroup.Text, 6) + "'"
    If mParty <> "" Then mParty = Mid(mParty, 1, Len(mParty) - 1)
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
    '    mstore = "'000001','100000','110000'"
End Function

Private Function reportgenerate()

    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mVal1 As Double, mval As Double, mqty As Double, mtotval As Double, mtotval1 As Double
    Dim msqlstr As String, mtotqty As Double
    Dim mtotalPurchase As Double, mtotalIPX As Double
    Dim mGrandTotal As Double
    FrmReport.Grid.Tag = "StockValueMinus110 law"
    FrmReport.Grid.Cols = 16
    FrmReport.Grid.Clear
    FrmReport.Grid.Rows = 2
    
    FrmReport.Grid.TextMatrix(0, 1) = "Sr.No."
    FrmReport.Grid.TextMatrix(0, 2) = "Group"
    FrmReport.Grid.TextMatrix(0, 3) = "Symbol"
    FrmReport.Grid.TextMatrix(0, 4) = "Company Name"
    FrmReport.Grid.TextMatrix(0, 5) = "Qty"
    FrmReport.Grid.TextMatrix(0, 6) = "FIFO Rate"
    FrmReport.Grid.TextMatrix(0, 7) = "FIFO Value"
    FrmReport.Grid.TextMatrix(0, 8) = "Close"
    FrmReport.Grid.TextMatrix(0, 9) = "Close Value"
    'FrmReport.Grid.TextMatrix(0, 10) = "Profit/Loss"
    'FrmReport.Grid.TextMatrix(0, 11) = "Diff"
    FrmReport.Grid.Cols = 20
    FrmReport.Grid.TextMatrix(0, 12) = "(%)"
    FrmReport.Grid.TextMatrix(0, 13) = "Last Buy Rate"
    FrmReport.Grid.TextMatrix(0, 14) = "Last Sell Rate"
    
    FrmReport.Grid.TextMatrix(0, 15) = "Remarks"
    FrmReport.Grid.TextMatrix(0, 16) = "Buy Qty"
    FrmReport.Grid.TextMatrix(0, 17) = "Buy Price"
    FrmReport.Grid.TextMatrix(0, 18) = "Sell Qty"
    FrmReport.Grid.TextMatrix(0, 19) = "Sell Price"
    
    FrmReport.Grid.Cols = 20
    'FrmReport.Grid.TextMatrix(0, 16) = "(%)"
    
    Dim n As Integer
    For n = 1 To FrmReport.Grid.Cols - 1
        FrmReport.Grid.Col = n
        FrmReport.Grid.Row = 0
        FrmReport.Grid.CellFontBold = True
    Next
'    oSheet.Cells(3, 1).Font.Bold = True
'    oSheet.Cells(3, 1) = frmStockVal.Caption
'    oSheet.Cells(4, 2).Font.Bold = True
'    oSheet.Cells(4, 3).Font.Bold = True
'    oSheet.Cells(4, 4).Font.Bold = True
'    oSheet.Cells(4, 5).Font.Bold = True
'    oSheet.Cells(4, 6).Font.Bold = True
'    oSheet.Cells(4, 7).Font.Bold = True
'    oSheet.Cells(4, 8).Font.Bold = True
'    oSheet.Cells(4, 9).Font.Bold = True
'    oSheet.Cells(4, 10).Font.Bold = True
'    oSheet.Cells(4, 11).Font.Bold = True
'    oSheet.Cells(4, 12).Font.Bold = True
'    oSheet.Cells(4, 1) = "Sr No."
'    oSheet.Cells(4, 1).Font.Bold = True
'    oSheet.Cells(4, 2) = "Script Name"
'    oSheet.Cells(4, 3) = "Script Code"
'    oSheet.Cells(4, 4) = "Sales Amt"
'    oSheet.Cells(4, 5) = "Sales Qty"
'    oSheet.Cells(4, 6) = "Qty"
'    oSheet.Cells(4, 7) = "FIFO Rate"
'    oSheet.Cells(4, 8) = "FIFO Value"
'    oSheet.Cells(4, 9) = "(%)"
'    oSheet.Cells(4, 10) = "Low"
'    oSheet.Cells(4, 11) = "High"
'    oSheet.Cells(4, 12) = "Closing"
'    oSheet.Cells(4, 13) = ""
    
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
          
          If cmdgroupselect.Caption = "&Unselect All" Then
                msqlstr = "select * into tempstock from (select itemmaster.code," _
                    & " Itemmaster.Name as name, " _
                    & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)  as opening, " _
                    & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
                    & " sum(case when docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
                    & " abs(sum(case when docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
                    & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
                    & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
                    & " Where itemmaster.Code in (select i.Code from itemmaster  i where i.flag='L' and i.grp in (" + mgroup + ") )   and Case when Stock.Subtype='IA' then isnull((Select code from master where name in (Select Top 1 ltrim(rtrim(F002)) From Addon@D Where Branch=stock.branch and type=stock.type and prefix=stock.prefix and srl=stock.srl and sno=stock.sno)),'') Else Stock.Party end in (" + mParty + ")" _
                    & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"
          
          Else
            If mParty <> "" Then
                msqlstr = "select * into tempstock from (select itemmaster.code," _
                    & " Itemmaster.Name as name, " _
                    & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)  as opening, " _
                    & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
                    & " sum(case when docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
                    & " abs(sum(case when docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
                    & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
                    & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A' " _
                    & " Where itemmaster.Grp in (" + mgroup + ")   and Case when Stock.Subtype='IA' then isnull((Select code from master where name in (Select Top 1 ltrim(rtrim(F002)) From Addon@D Where Branch=stock.branch and type=stock.type and prefix=stock.prefix and srl=stock.srl and sno=stock.sno)),'') Else Stock.Party end in (" + mParty + ")  " _
                    & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"
             Else
                msqlstr = "select * into tempstock from (select itemmaster.code," _
                    & " Itemmaster.Name as name, " _
                    & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)  as opening, " _
                    & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
                    & " sum(case when docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
                    & " abs(sum(case when docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
                    & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
                    & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
                    & " Where itemmaster.Grp in (" + mgroup + ")   and Case when Stock.Subtype='IA' then isnull((Select code from master where name in (Select Top 1 ltrim(rtrim(F002)) From Addon@D Where Branch=stock.branch and type=stock.type and prefix=stock.prefix and srl=stock.srl and sno=stock.sno)),'') Else Stock.Party end in (" + mParty + ")" _
                    & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"
             End If
            
            End If
    cnnData.CommandTimeout = 3000
    cnnData.Execute msqlstr
    
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select * into temppurch from (select type,prefix,srl,sno,subtype,code,qty,rate,NewRate,amt,docdate,touchvalue,TaxAmt,Addtax,Disc,DiscAmt from stock where  stock.Branch = '" + mbranch + "' and code in (Select Code From Itemmaster i where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA') And docdate<='" + meddate + "' and left(authorise,1)='A' and qty>0 and notinstock=0 and  Stock.store in (" + mstore + ")   and Case when Stock.Subtype='IA' then isnull((Select code from master where name in (Select Top 1 ltrim(rtrim(F002)) From Addon@D Where Branch=stock.branch and type=stock.type and prefix=stock.prefix and srl=stock.srl and sno=stock.sno)),'') Else Stock.Party end in (" + mParty + ")) as a"
    
    
    'cnnData.Execute "Select * into temppurch from (Select yearcode,type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue from stock where code in (select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA')  and docdate<='" + meddate + "' and left(authorise,1)='A' and qty> 0 and notinstock=0) as a"
    cnnData.Execute "Create Index TPurch_0 On TempPurch (type,prefix,sno,srl)"
    
'    cnnData.CommandTimeout = 3000
'    cnnData.Execute "Select type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue,Left(chlnnumber,3) as CType,substring(chlnnumber,4,8) as CPrefix,substring(chlnnumber,12,5) as CSno,Right(chlnnumber,6) as CSrl Into PStock From Stock Where  stock.Branch = '" + mbranch + "' and  Stock.store in (" + mstore + ") And stock.docdate<='" + meddate + "'  and Code in (select code from itemmaster  i where grp in (" + mgroup + "))"
'    cnnData.Execute "Create Index PStock_0 On PStock (Ctype,Cprefix,Csno,Csrl)"
    
    cnnData.Execute "Alter Table Temppurch add PurRate varchar(1)"
    cnnData.Execute "Update TempPurch set PurRate=0"
   ' cnnData.Execute "Update TempPurch set Rate=IsNull((Select top 1 rate from Pstock where Code = TempPurch.Code Order BY Docdate Desc),0),PurRate=1 "
    
    mrow = 5
    
    Dim mIRate As String, mQtyIPX As Double, IPXRate As Double, PurChaseRate As Double, mAddonRate As Double
    Dim OldIpxrate As Double, OldPurchaserate As Double, OldAddonRate As Double
    
    rsstock.CursorLocation = adUseClient
    'rsstock.Open "Select * from Tempstock Where Code in ('R904021K32') and stock<>0 Order by name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    mrow = 2
    rsstock.Open "Select * from Tempstock Where stock>0 Order by (select grp from Itemmaster i Where code = tempstock.code) ,Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsstock.RecordCount > 0 Then
        rsstock.MoveFirst
        Do Until rsstock.EOF
            If rsstock!Stock <> 0 Then
                mcode = rsstock!Code
                mname = rsstock!Name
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
'                If mcode = "533033" Then
'                MsgBox "ok"
'                End If
                rspurch.Open "Select code,qty,rate,newrate,DiscAmt,amt,purrate,Subtype from Temppurch where code='" + mcode + "' order by  docdate desc, sno desc   ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
             'AddonRate = Val(findvalue("Select IsNull(aVG(NewRate),0) From ItOpen Where Branch = '" + mbranch + "' And code='" + mcode + "' And Notinstock =0 And Left(authorise,1) ='A'"))
            If rspurch.RecordCount > 0 Then
                    rspurch.MoveFirst
                    Do Until rspurch.EOF
                    'Modify by ritesh on 06-Feb-2013 for Care office
                    If (mQtyIPX + mqty + rspurch!Qty) <= rsstock!Stock Then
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
                                        PurChaseRate = Round((rspurch!Qty * rspurch!Rate) - rspurch!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = Round(rspurch!Rate - rspurch!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = Round(rspurch!Rate - rspurch!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = rspurch!Purrate
                        ElseIf (mQtyIPX + mqty + rspurch!Qty) > rsstock!Stock Then
                            If Val(rspurch!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * rspurch!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * rspurch!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!Stock - (mqty + mQtyIPX)) * rspurch!Rate) - rspurch!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!Stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!Stock Then rspurch.MoveLast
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
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!Stock Then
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
                                        PurChaseRate = Round((Rspurch1!Qty * Rspurch1!Rate) - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = Rspurch1!Purrate
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!Stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!Rate) - Rspurch1!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!Stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!Stock Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                End If
                Rspurch1.Close
            End If
            rspurch.Close
            If mqty < rsstock!Stock Then
                Rspurch1.CursorLocation = adUseClient
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,touchvalue desc", cnnData, adOpenStatic, adLockReadOnly, adCmdText
                If Rspurch1.RecordCount > 0 Then
                    Rspurch1.MoveFirst
                    Do Until Rspurch1.EOF
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!Stock Then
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
                                        PurChaseRate = Round((Rspurch1!Qty * Rspurch1!Rate) - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = Rspurch1!Purrate
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!Stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!Amt) - Rspurch1!DiscAmt, 2)
                                    End If
                                mqty = rsstock!Stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!Stock Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                End If
             Rspurch1.Close
            End If
           If mqty <> 0 And mval <> 0 Then
           PurChaseRate = Round(mval / mqty, 2)
           End If
                Dim mGRp As String, mSr As String
        mGRp = findvalue("Select GRP from itemmaster where code = '" + mcode + "'")
                Dim mRatecal As String, mQtycal As String, mOldgrp As String
          Dim mValid As String
          Dim mLow As String, mHigh As String, mClose As String
                mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                
                mValid = 0
'                If OptLow.Value = True Then
'                    If Val(mLow) = 0 Then
'                        mValid = 0
'                    Else
'                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mLow)) / PurChaseRate) * 100, 2)
'                    End If
'
'                Else'
                    If Val(mClose) <> 0 Then
                       mValid = Round(Val((Round(PurChaseRate, 2) - Val(mClose)) / PurChaseRate) * 100, 2)
                    Else
                       mValid = 0
                    End If
'                End If
                mValid = mValid * -1
                
          FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
          Dim mGrpName As String
          mGrpName = findvalue("Select name From Itemmaster where code ='" + mGRp + "'")
          Dim mRepVal As String
          mRepVal = "False"
          
                If Val(mqty) > 0 Then
                    mString = "Insert into TmpStkVal  values ('','" + mGrpName + "','" + mcode + "','" + mname + "',0,0,  " _
                            & " " & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                            
                    cnnData.Execute mString
                End If
                       
            End If
        
            rsstock.MoveNext
        Loop
        
       '  mString = " Select Row_Number() Over (Order By Per) as SrNo,Grp,Name,Code," _
        '            & " Qty-1 as Qty,FifoRate,FifoValue,Clos,Round(((Qty-1)*Clos),2) as CloseValue,Round((((Qty-1)*Clos))-FifoValue,2) as Diff from  TmpStkVal Order BY Per"
       
        mString = "Select Row_Number() Over (Partition By Grp Order By Grp,Name) as SrNo,Grp,Code,Name,Qty as Qty,FifoRate,FifoValue,Clos,Round(((Qty)*Clos),2) as CloseValue, " _
                 & "    Round((((Qty)*Clos))-FifoValue,2) as Diff ,per From   TmpStkVal Order By Grp,Name " _

       
        Dim mRs As New ADODB.Recordset
        
        mRs.Open mString, cnnData, adOpenDynamic, adLockOptimistic
        mrow = 1
        FrmReport.Grid.Rows = 2
        'FrmReport
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        Dim mSprice As Double, mDiff As Double, mActDiff As Double
        mSprice = 0
        mDiff = 0
        mActDiff = 0
        Dim mTotalVal As Double, mTotalQty As Double, mTotalPer As Double
        Dim mCloseValTot As Double
        mCloseValTot = 0
        mGrpName = ""
        If mRs.EOF <> True Then
            Do While mRs.EOF <> True
                    If mGrpName <> "" And mGrpName = mRs!Grp Then
                        FrmReport.Grid.TextMatrix(mrow, 1) = mRs.Fields(0)
                        FrmReport.Grid.TextMatrix(mrow, 2) = mRs.Fields(1)
                        Dim mPCode As String
                        mPCode = mRs!Code
                        FrmReport.Grid.TextMatrix(mrow, 3) = mRs.Fields(2)
                        FrmReport.Grid.TextMatrix(mrow, 4) = CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                        FrmReport.Grid.Col = 4
                        FrmReport.Grid.Row = mrow
                        FrmReport.Grid.WordWrap = True
                        FrmReport.Grid.TextMatrix(mrow, 5) = mRs.Fields(4)
                        FrmReport.Grid.TextMatrix(mrow, 6) = mRs.Fields(5)
                        FrmReport.Grid.TextMatrix(mrow, 7) = mRs.Fields(6)
                        FrmReport.Grid.TextMatrix(mrow, 8) = mRs.Fields(7)
                        FrmReport.Grid.TextMatrix(mrow, 9) = mRs.Fields(8)
                        mDiff = mDiff + Val(mRs!Diff)
                        FrmReport.Grid.TextMatrix(mrow, 10) = Round(Val(mRs!Diff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 11) = Round(Val(mDiff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 12) = Round(Val(mRs!per), 2)
                        FrmReport.Grid.TextMatrix(mrow, 13) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RP' And Code = '" + mPCode + "' and Qty>0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,rate "))
                        FrmReport.Grid.TextMatrix(mrow, 14) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RS' And Code = '" + mPCode + "' and Qty<0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,rate "))
                        mCloseValTot = mCloseValTot + mRs!CloseValue
                        mTotalQty = mTotalQty + mRs!Qty
                        mTotalPer = mTotalPer + mRs!per
                        mTotalVal = mTotalVal + mRs!Fifovalue
                    ElseIf mGrpName <> "" And mGrpName <> mRs!Grp Then
                        'mrow = mrow + 1
                        'FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                        
                        
                        For n = 1 To FrmReport.Grid.Cols - 1
                            FrmReport.Grid.Col = n
                            FrmReport.Grid.Row = mrow
                            FrmReport.Grid.CellFontBold = True
                            FrmReport.Grid.CellBackColor = &H80000003
                            FrmReport.Grid.TextMatrix(mrow, 5) = mTotalQty
                            FrmReport.Grid.TextMatrix(mrow, 7) = mTotalVal
                            FrmReport.Grid.TextMatrix(mrow, 9) = mCloseValTot
                        Next
                        'FrmReport.Grid.TextMatrix(mrow, 12) = mTotalPer
                        
                        mrow = mrow + 1
                        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                        
                        For n = 1 To FrmReport.Grid.Cols - 1
                            FrmReport.Grid.Col = n
                            FrmReport.Grid.Row = mrow
                            FrmReport.Grid.CellFontBold = True
                            FrmReport.Grid.CellBackColor = &H80000003
                            FrmReport.Grid.TextMatrix(mrow, 1) = mRs!Grp
                        Next
        
                        mrow = mrow + 1
                        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        
                        
                        mTotalQty = mRs!Qty
                        mTotalPer = mRs!per
                        mTotalVal = mRs!Fifovalue
                        mCloseValTot = mRs!CloseValue
                        FrmReport.Grid.TextMatrix(mrow, 1) = mRs.Fields(0)
                        FrmReport.Grid.TextMatrix(mrow, 2) = mRs.Fields(1)
                        'Dim mPCode As String
                        mPCode = mRs!Code
                        FrmReport.Grid.TextMatrix(mrow, 3) = mRs.Fields(2)
                        FrmReport.Grid.TextMatrix(mrow, 4) = CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                        FrmReport.Grid.Col = 4
                        FrmReport.Grid.Row = mrow
                        FrmReport.Grid.WordWrap = True
                        FrmReport.Grid.TextMatrix(mrow, 5) = mRs.Fields(4)
                        FrmReport.Grid.TextMatrix(mrow, 6) = mRs.Fields(5)
                        FrmReport.Grid.TextMatrix(mrow, 7) = mRs.Fields(6)
                        FrmReport.Grid.TextMatrix(mrow, 8) = mRs.Fields(7)
                        FrmReport.Grid.TextMatrix(mrow, 9) = mRs.Fields(8)
                        mDiff = mDiff + Val(mRs!Diff)
                        FrmReport.Grid.TextMatrix(mrow, 10) = Round(Val(mRs!Diff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 11) = Round(Val(mDiff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 12) = Round(Val(mRs!per), 2)
                        FrmReport.Grid.TextMatrix(mrow, 13) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RP' And Code = '" + mPCode + "' and Qty>0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,Rate "))
                        FrmReport.Grid.TextMatrix(mrow, 14) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RS' And Code = '" + mPCode + "' and Qty<0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,rate "))
                    Else
                        'mrow = mrow + 1
                        'FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                        
'                        FrmReport.Grid.TextMatrix(mrow, 5) = mTotalQty
'                        FrmReport.Grid.TextMatrix(mrow, 7) = mTotalVal
'                        FrmReport.Grid.TextMatrix(mrow, 12) = mTotalPer
'
'                        mrow = mrow + 1
'                        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                        
                        For n = 1 To FrmReport.Grid.Cols - 1
                            FrmReport.Grid.Col = n
                            FrmReport.Grid.Row = mrow
                            FrmReport.Grid.CellFontBold = True
                            FrmReport.Grid.CellBackColor = &H80000003
                            FrmReport.Grid.TextMatrix(mrow, 1) = mRs!Grp
                        Next
        
                        
                        mrow = mrow + 1
                        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        
                        
                        mTotalQty = mRs!Qty
                        mTotalPer = mRs!per
                        mTotalVal = mRs!Fifovalue
                        mCloseValTot = mRs!CloseValue
                        FrmReport.Grid.TextMatrix(mrow, 1) = mRs.Fields(0)
                        FrmReport.Grid.TextMatrix(mrow, 2) = mRs.Fields(1)
                        'Dim mPCode As String
                        mPCode = mRs!Code
                        FrmReport.Grid.TextMatrix(mrow, 3) = mRs.Fields(2)
                        FrmReport.Grid.TextMatrix(mrow, 4) = CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                        FrmReport.Grid.Col = 4
                        FrmReport.Grid.Row = mrow
                        FrmReport.Grid.WordWrap = True
                        FrmReport.Grid.TextMatrix(mrow, 5) = mRs.Fields(4)
                        FrmReport.Grid.TextMatrix(mrow, 6) = mRs.Fields(5)
                        FrmReport.Grid.TextMatrix(mrow, 7) = mRs.Fields(6)
                        FrmReport.Grid.TextMatrix(mrow, 8) = mRs.Fields(7)
                        FrmReport.Grid.TextMatrix(mrow, 9) = mRs.Fields(8)
                        mDiff = mDiff + Val(mRs!Diff)
                        FrmReport.Grid.TextMatrix(mrow, 10) = Round(Val(mRs!Diff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 11) = Round(Val(mDiff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 12) = Round(Val(mRs!per), 2)
                        FrmReport.Grid.TextMatrix(mrow, 13) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RP' And Code = '" + mPCode + "' and Qty>0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,Rate "))
                        FrmReport.Grid.TextMatrix(mrow, 14) = ""
                        FrmReport.Grid.TextMatrix(mrow, 14) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RS' And Code = '" + mPCode + "' and Qty<0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,rate "))
                    End If
                    mGrpName = mRs!Grp
                    FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                    mrow = mrow + 1
                    mRs.MoveNext
            Loop
        Else
            FrmReport.Grid.Clear
        End If
        mRs.Close
        FrmReport.Grid.TextMatrix(mrow, 5) = mTotalQty
        FrmReport.Grid.TextMatrix(mrow, 7) = mTotalVal
        FrmReport.Grid.TextMatrix(mrow, 9) = mCloseValTot
        For n = 1 To FrmReport.Grid.Cols - 1
            FrmReport.Grid.Col = n
            FrmReport.Grid.Row = mrow
            FrmReport.Grid.CellBackColor = &H80000003
            FrmReport.Grid.CellFontBold = True
        Next
                        
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        mrow = mrow + 1
        FrmReport.Grid.TextMatrix(mrow, 1) = "TOTAL"
        FrmReport.Grid.TextMatrix(mrow, 5) = Format(Val(findvalue("Select isnull(sum(Qty),0) From tmpStkval")), "#################0.00")
        FrmReport.Grid.TextMatrix(mrow, 7) = Format(Val(findvalue("Select isnull(sum(Fifovalue),0) From tmpStkval")), "#################0.00")
        FrmReport.Grid.TextMatrix(mrow, 9) = Format(Val(findvalue("Select isnull(sum(Round(((Qty)*Clos),2)),0) From tmpStkval")), "#################0.00")
        FrmReport.Grid.TextMatrix(mrow, 11) = Format(Val(mDiff), "#################0.00")
        For n = 1 To FrmReport.Grid.Cols - 1
            FrmReport.Grid.Col = n
            FrmReport.Grid.Row = mrow
            FrmReport.Grid.CellBackColor = &H80000003
            FrmReport.Grid.CellFontBold = True
        Next
        Dim i As Integer
        
        For i = 1 To FrmReport.Grid.Rows - 1
            For n = 1 To FrmReport.Grid.Cols - 1
                FrmReport.Grid.Col = n
                FrmReport.Grid.Row = i
                FrmReport.Grid.CellAlignment = flexAlignLeftBottom
                FrmReport.Grid.CellAlignment = flexAlignLeftCenter
                FrmReport.Grid.CellAlignment = flexAlignLeftTop
            Next
        Next
    End If
    rsstock.Close
    MsgBox "Report generated", vbOKOnly + vbInformation
    Dim mCaption As String
    
    
    mCaption = mCaption + findvalue("Select isnull(Name,'') From Master Where code in (" + mParty + ")")
    
    FrmReport.Caption = "Report of : " + mCaption
    'StatusBar1.Panels(1).Text = "Please wait....."
    
    Dim mW As String
    
    mW = findvalue("Select Top 1 isnull(LEN(name),0) from TmpStkVal Order by LEN(name) desc")
    If mW = "0" Then mW = 25
    
    FrmReport.Grid.ColWidth(0) = 0
    FrmReport.Grid.ColWidth(1) = 1000
    FrmReport.Grid.ColWidth(2) = 1500
    FrmReport.Grid.Col = 2
    FrmReport.Grid.Row = 1
    If mW = "" Then
        FrmReport.Grid.ColWidth(3) = 1500
    Else
        FrmReport.Grid.ColWidth(3) = (Val(mW) * 100) - 400
    End If
    FrmReport.Grid.ColWidth(4) = 3000
    FrmReport.Grid.ColWidth(5) = 1000
    FrmReport.Grid.ColWidth(6) = 1000
    FrmReport.Grid.ColWidth(7) = 1000
    FrmReport.Grid.ColWidth(1) = 1200
    FrmReport.Grid.ColWidth(3) = 1000
    
    'FrmReport.Grid.ColWidth(2) = 0
    'FrmReport.Grid.ColWidth(8) = 0
    FrmReport.Grid.ColWidth(9) = 1000
    FrmReport.Grid.ColWidth(10) = 0
    FrmReport.Grid.ColWidth(11) = 0
    'FrmReport.Grid.ColWidth(12) = 1000
    On Error Resume Next
    
    FrmReport.Grid.ColWidth(15) = 900
    FrmReport.Grid.ColWidth(16) = 900
    FrmReport.Grid.ColWidth(17) = 900
    FrmReport.Grid.ColWidth(18) = 900
    'FrmReport.Grid.ColWidth(14) = 0
    
    
    FrmReport.Grid.Cols = 20
    FrmReport.Height = Screen.Height
    FrmReport.Width = Screen.Width
    FrmReport.Grid.Height = FrmReport.Height - 1500
    FrmReport.Grid.Width = FrmReport.Width - 500
    FrmReport.Grid.Rows = mrow + 1
    FrmReport.Command1.Top = FrmReport.Grid.Height + 100
    FrmReport.Command2.Top = FrmReport.Grid.Height + 100
    FrmReport.Show

End Function

Private Function reportgenerate1()
On Error Resume Next
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mVal1 As Double, mval As Double, mqty As Double, mtotval As Double, mtotval1 As Double
    Dim msqlstr As String, mtotqty As Double
    Dim mtotalPurchase As Double, mtotalIPX As Double
    Dim mGrandTotal As Double
    FrmReport.Grid.Tag = "StockValueMinus110 law"
    FrmReport.Grid.Cols = 16
    FrmReport.Grid.Clear
    FrmReport.Grid.Rows = 2
    
    FrmReport.Grid.TextMatrix(0, 1) = "Sr.No."
    FrmReport.Grid.TextMatrix(0, 2) = "Group"
    FrmReport.Grid.TextMatrix(0, 3) = "Symbol"
    FrmReport.Grid.TextMatrix(0, 4) = "Company Name"
    FrmReport.Grid.TextMatrix(0, 5) = "Qty"
    FrmReport.Grid.TextMatrix(0, 6) = "FIFO Rate"
    FrmReport.Grid.TextMatrix(0, 7) = "FIFO Value"
    FrmReport.Grid.TextMatrix(0, 8) = "Close"
    FrmReport.Grid.TextMatrix(0, 9) = "Close Value"
    'FrmReport.Grid.TextMatrix(0, 10) = "Profit/Loss"
    'FrmReport.Grid.TextMatrix(0, 11) = "Diff"
    FrmReport.Grid.Cols = 20
    FrmReport.Grid.TextMatrix(0, 12) = "(%)"
    FrmReport.Grid.TextMatrix(0, 13) = "Last Buy Rate"
    FrmReport.Grid.TextMatrix(0, 14) = "Last Sell Rate"
    
    FrmReport.Grid.TextMatrix(0, 15) = "Remarks"
    FrmReport.Grid.TextMatrix(0, 16) = "Buy Qty"
    FrmReport.Grid.TextMatrix(0, 17) = "Buy Price"
    FrmReport.Grid.TextMatrix(0, 18) = "Sell Qty"
    FrmReport.Grid.TextMatrix(0, 19) = "Sell Price"
    
    
    FrmReport.Grid.Cols = 20
    'FrmReport.Grid.TextMatrix(0, 16) = "(%)"
    
    Dim n As Integer
    For n = 1 To FrmReport.Grid.Cols - 1
        FrmReport.Grid.Col = n
        FrmReport.Grid.Row = 0
        FrmReport.Grid.CellFontBold = True
    Next
'    oSheet.Cells(3, 1).Font.Bold = True
'    oSheet.Cells(3, 1) = frmStockVal.Caption
'    oSheet.Cells(4, 2).Font.Bold = True
'    oSheet.Cells(4, 3).Font.Bold = True
'    oSheet.Cells(4, 4).Font.Bold = True
'    oSheet.Cells(4, 5).Font.Bold = True
'    oSheet.Cells(4, 6).Font.Bold = True
'    oSheet.Cells(4, 7).Font.Bold = True
'    oSheet.Cells(4, 8).Font.Bold = True
'    oSheet.Cells(4, 9).Font.Bold = True
'    oSheet.Cells(4, 10).Font.Bold = True
'    oSheet.Cells(4, 11).Font.Bold = True
'    oSheet.Cells(4, 12).Font.Bold = True
'    oSheet.Cells(4, 1) = "Sr No."
'    oSheet.Cells(4, 1).Font.Bold = True
'    oSheet.Cells(4, 2) = "Script Name"
'    oSheet.Cells(4, 3) = "Script Code"
'    oSheet.Cells(4, 4) = "Sales Amt"
'    oSheet.Cells(4, 5) = "Sales Qty"
'    oSheet.Cells(4, 6) = "Qty"
'    oSheet.Cells(4, 7) = "FIFO Rate"
'    oSheet.Cells(4, 8) = "FIFO Value"
'    oSheet.Cells(4, 9) = "(%)"
'    oSheet.Cells(4, 10) = "Low"
'    oSheet.Cells(4, 11) = "High"
'    oSheet.Cells(4, 12) = "Closing"
'    oSheet.Cells(4, 13) = ""
    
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
          
          If cmdgroupselect.Caption = "&Unselect All" Then
            msqlstr = "select * into tempstock from (select itemmaster.code," _
                & " Itemmaster.Name as name, " _
                & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)  as opening, " _
                & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
                & " sum(case when docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
                & " abs(sum(case when docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
                & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
                & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
                & " Where itemmaster.Code in (select i.Code from itemmaster  i where i.flag='L')  and Case when Stock.Subtype='IA' then isnull((Select code from master where name in (Select Top 1 ltrim(rtrim(F002)) From Addon@D Where Branch=stock.branch and type=stock.type and prefix=stock.prefix and srl=stock.srl and sno=stock.sno)),'') Else Stock.Party end in (" + mParty + ")   " _
                & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"
          
          Else
            If mParty <> "" Then
                msqlstr = "select * into tempstock from (select itemmaster.code," _
                    & " Itemmaster.Name as name, " _
                    & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)  as opening, " _
                    & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
                    & " sum(case when docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
                    & " abs(sum(case when docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
                    & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
                    & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A' " _
                    & " Where itemmaster.Code in (" + mgroup + ") and   Case when Stock.Subtype='IA' then isnull((Select code from master where name in (Select Top 1 ltrim(rtrim(F002)) From Addon@D Where Branch=stock.branch and type=stock.type and prefix=stock.prefix and srl=stock.srl and sno=stock.sno)),'') Else Stock.Party end in (" + mParty + ")     " _
                    & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"
             Else
                msqlstr = "select * into tempstock from (select itemmaster.code," _
                    & " Itemmaster.Name as name, " _
                    & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)  as opening, " _
                    & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
                    & " sum(case when docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
                    & " abs(sum(case when docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
                    & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
                    & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
                    & " Where itemmaster.Code in (" + mgroup + ")  and Case when Stock.Subtype='IA' then isnull((Select code from master where name in (Select Top 1 ltrim(rtrim(F002)) From Addon@D Where Branch=stock.branch and type=stock.type and prefix=stock.prefix and srl=stock.srl and sno=stock.sno)),'') Else Stock.Party end in (" + mParty + ")   " _
                    & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"
             End If
            
            End If
    cnnData.CommandTimeout = 3000
    cnnData.Execute msqlstr
    
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select * into temppurch from (select type,prefix,srl,sno,subtype,code,qty,rate,NewRate,amt,docdate,touchvalue,TaxAmt,Addtax,Disc,DiscAmt from stock where  stock.Branch = '" + mbranch + "' and code in (" + mgroup + ") and subtype in ('RP','IC','IA') And docdate<='" + meddate + "' and left(authorise,1)='A' and qty>0 and notinstock=0 and  Stock.store in (" + mstore + ")   and Case when Stock.Subtype='IA' then isnull((Select code from master where name in (Select Top 1 ltrim(rtrim(F002)) From Addon@D Where Branch=stock.branch and type=stock.type and prefix=stock.prefix and srl=stock.srl and sno=stock.sno)),'') Else Stock.Party end in (" + mParty + ")) as a"
    
    
    'cnnData.Execute "Select * into temppurch from (Select yearcode,type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue from stock where code in (select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA')  and docdate<='" + meddate + "' and left(authorise,1)='A' and qty> 0 and notinstock=0) as a"
    cnnData.Execute "Create Index TPurch_0 On TempPurch (type,prefix,sno,srl)"
    
'    cnnData.CommandTimeout = 3000
'    cnnData.Execute "Select type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue,Left(chlnnumber,3) as CType,substring(chlnnumber,4,8) as CPrefix,substring(chlnnumber,12,5) as CSno,Right(chlnnumber,6) as CSrl Into PStock From Stock Where  stock.Branch = '" + mbranch + "' and  Stock.store in (" + mstore + ") And stock.docdate<='" + meddate + "'  and Code in (select code from itemmaster  i where grp in (" + mgroup + "))"
'    cnnData.Execute "Create Index PStock_0 On PStock (Ctype,Cprefix,Csno,Csrl)"
    
    cnnData.Execute "Alter Table Temppurch add PurRate varchar(1)"
    cnnData.Execute "Update TempPurch set PurRate=0"
   ' cnnData.Execute "Update TempPurch set Rate=IsNull((Select top 1 rate from Pstock where Code = TempPurch.Code Order BY Docdate Desc),0),PurRate=1 "
    
    mrow = 5
    
    Dim mIRate As String, mQtyIPX As Double, IPXRate As Double, PurChaseRate As Double, mAddonRate As Double
    Dim OldIpxrate As Double, OldPurchaserate As Double, OldAddonRate As Double
    
    rsstock.CursorLocation = adUseClient
    'rsstock.Open "Select * from Tempstock Where Code in ('R904021K32') and stock<>0 Order by name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    mrow = 2
    rsstock.Open "Select * from Tempstock Where stock>0 Order by (select grp from Itemmaster i Where code = tempstock.code) ,Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsstock.RecordCount > 0 Then
        rsstock.MoveFirst
        Do Until rsstock.EOF
            If rsstock!Stock <> 0 Then
                mcode = rsstock!Code
                mname = rsstock!Name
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
'                If mcode = "533033" Then
'                MsgBox "ok"
'                End If
                rspurch.Open "Select code,qty,rate,newrate,DiscAmt,amt,purrate,Subtype from Temppurch where code='" + mcode + "' order by  docdate desc, sno desc   ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
             'AddonRate = Val(findvalue("Select IsNull(aVG(NewRate),0) From ItOpen Where Branch = '" + mbranch + "' And code='" + mcode + "' And Notinstock =0 And Left(authorise,1) ='A'"))
            If rspurch.RecordCount > 0 Then
                    rspurch.MoveFirst
                    Do Until rspurch.EOF
                    'Modify by ritesh on 06-Feb-2013 for Care office
                    If (mQtyIPX + mqty + rspurch!Qty) <= rsstock!Stock Then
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
                                        PurChaseRate = Round((rspurch!Qty * rspurch!Rate) - rspurch!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = Round(rspurch!Rate - rspurch!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And rspurch!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = rspurch!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = rspurch!NewRate
                                    Else
                                        PurChaseRate = Round(rspurch!Rate - rspurch!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = rspurch!Purrate
                        ElseIf (mQtyIPX + mqty + rspurch!Qty) > rsstock!Stock Then
                            If Val(rspurch!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * rspurch!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * rspurch!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!Stock - (mqty + mQtyIPX)) * rspurch!Rate) - rspurch!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!Stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!Stock Then rspurch.MoveLast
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
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!Stock Then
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
                                        PurChaseRate = Round((Rspurch1!Qty * Rspurch1!Rate) - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = Rspurch1!Purrate
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!Stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!Rate) - Rspurch1!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!Stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!Stock Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                End If
                Rspurch1.Close
            End If
            rspurch.Close
            If mqty < rsstock!Stock Then
                Rspurch1.CursorLocation = adUseClient
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,touchvalue desc", cnnData, adOpenStatic, adLockReadOnly, adCmdText
                If Rspurch1.RecordCount > 0 Then
                    Rspurch1.MoveFirst
                    Do Until Rspurch1.EOF
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!Stock Then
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
                                        PurChaseRate = Round((Rspurch1!Qty * Rspurch1!Rate) - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) <> Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                ElseIf Val(PurChaseRate) <> 0 And Val(OldPurchaserate) = Val(PurChaseRate) And Rspurch1!Rate <> 0 Then
                                    If CmbOption.Text = "" Then
                                        PurChaseRate = Rspurch1!Rate
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        PurChaseRate = Rspurch1!NewRate
                                    Else
                                        PurChaseRate = Round(Rspurch1!Rate - Rspurch1!DiscAmt, 3)
                                    End If
                                    OldPurchaserate = PurChaseRate
                                End If
                            End If
                            mIRate = Rspurch1!Purrate
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!Stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!Stock - (mqty + mQtyIPX)) * Rspurch1!Amt) - Rspurch1!DiscAmt, 2)
                                    End If
                                mqty = rsstock!Stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!Stock Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                End If
             Rspurch1.Close
            End If
           If mqty <> 0 And mval <> 0 Then
           PurChaseRate = Round(mval / mqty, 2)
           End If
                Dim mGRp As String, mSr As String
        mGRp = findvalue("Select GRP from itemmaster where code = '" + mcode + "'")
                Dim mRatecal As String, mQtycal As String, mOldgrp As String
          Dim mValid As String
          Dim mLow As String, mHigh As String, mClose As String
                mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                
                mValid = 0
'                If OptLow.Value = True Then
'                    If Val(mLow) = 0 Then
'                        mValid = 0
'                    Else
'                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mLow)) / PurChaseRate) * 100, 2)
'                    End If
'
'                Else'
                    If Val(mClose) <> 0 Then
                       mValid = Round(Val((Round(PurChaseRate, 2) - Val(mClose)) / PurChaseRate) * 100, 2)
                    Else
                       mValid = 0
                    End If
'                End If
                mValid = mValid * -1
                
          FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
          Dim mGrpName As String
          mGrpName = findvalue("Select name From Itemmaster where code ='" + mGRp + "'")
          Dim mRepVal As String
          mRepVal = "False"
          
                If Val(mqty) > 0 Then
                    mString = "Insert into TmpStkVal  values ('','" + mGrpName + "','" + mcode + "','" + mname + "',0,0,  " _
                            & " " & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                            
                    cnnData.Execute mString
                End If
                       
            End If
        
            rsstock.MoveNext
        Loop
        
       '  mString = " Select Row_Number() Over (Order By Per) as SrNo,Grp,Name,Code," _
        '            & " Qty-1 as Qty,FifoRate,FifoValue,Clos,Round(((Qty-1)*Clos),2) as CloseValue,Round((((Qty-1)*Clos))-FifoValue,2) as Diff from  TmpStkVal Order BY Per"
       
        mString = "Select Row_Number() Over (Partition By Grp Order By Grp,Name) as SrNo,Grp,Code,Name,Qty as Qty,FifoRate,FifoValue,Clos,Round(((Qty)*Clos),2) as CloseValue, " _
                 & "    Round((((Qty)*Clos))-FifoValue,2) as Diff ,per From   TmpStkVal Order By Grp,Name " _

       
        Dim mRs As New ADODB.Recordset
        
        mRs.Open mString, cnnData, adOpenDynamic, adLockOptimistic
        mrow = 1
        FrmReport.Grid.Rows = 2
        'FrmReport
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        Dim mSprice As Double, mDiff As Double, mActDiff As Double
        mSprice = 0
        mDiff = 0
        mActDiff = 0
        Dim mTotalVal As Double, mTotalQty As Double, mTotalPer As Double
        Dim mCloseValTot As Double
        mCloseValTot = 0
        mGrpName = ""
        If mRs.EOF <> True Then
            Do While mRs.EOF <> True
                    Dim mPCode As String
                        mPCode = mRs!Code
                        
                    If mGrpName <> "" And mGrpName = mRs!Grp Then
                        FrmReport.Grid.TextMatrix(mrow, 1) = mRs.Fields(0)
                        FrmReport.Grid.TextMatrix(mrow, 2) = mRs.Fields(1)
                        FrmReport.Grid.TextMatrix(mrow, 3) = mRs.Fields(2)
                        FrmReport.Grid.TextMatrix(mrow, 4) = CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                        FrmReport.Grid.Col = 4
                        FrmReport.Grid.Row = mrow
                        FrmReport.Grid.WordWrap = True
                        FrmReport.Grid.TextMatrix(mrow, 5) = mRs.Fields(4)
                        FrmReport.Grid.TextMatrix(mrow, 6) = mRs.Fields(5)
                        FrmReport.Grid.TextMatrix(mrow, 7) = mRs.Fields(6)
                        FrmReport.Grid.TextMatrix(mrow, 8) = mRs.Fields(7)
                        FrmReport.Grid.TextMatrix(mrow, 9) = mRs.Fields(8)
                        mDiff = mDiff + Val(mRs!Diff)
                        FrmReport.Grid.TextMatrix(mrow, 10) = Round(Val(mRs!Diff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 11) = Round(Val(mDiff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 12) = Round(Val(mRs!per), 2)
                        FrmReport.Grid.TextMatrix(mrow, 13) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RP' And Code = '" + mPCode + "' and Qty>0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,rate "))
                        FrmReport.Grid.TextMatrix(mrow, 14) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RS' And Code = '" + mPCode + "' and Qty<0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,rate "))
                        mCloseValTot = mCloseValTot + mRs!CloseValue
                        mTotalQty = mTotalQty + mRs!Qty
                        mTotalPer = mTotalPer + mRs!per
                        mTotalVal = mTotalVal + mRs!Fifovalue
                    ElseIf mGrpName <> "" And mGrpName <> mRs!Grp Then
                        'mrow = mrow + 1
                        'FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                        
                        
                        For n = 1 To FrmReport.Grid.Cols - 1
                            FrmReport.Grid.Col = n
                            FrmReport.Grid.Row = mrow
                            FrmReport.Grid.CellFontBold = True
                            FrmReport.Grid.CellBackColor = &H80000003
                            FrmReport.Grid.TextMatrix(mrow, 5) = mTotalQty
                            FrmReport.Grid.TextMatrix(mrow, 7) = mTotalVal
                            FrmReport.Grid.TextMatrix(mrow, 7) = mCloseValTot
                            
                        Next
                        'FrmReport.Grid.TextMatrix(mrow, 12) = mTotalPer
                        
                        mrow = mrow + 1
                        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                        
                        For n = 1 To FrmReport.Grid.Cols - 1
                            FrmReport.Grid.Col = n
                            FrmReport.Grid.Row = mrow
                            FrmReport.Grid.CellFontBold = True
                            FrmReport.Grid.CellBackColor = &H80000003
                            FrmReport.Grid.TextMatrix(mrow, 1) = mRs!Grp
                        Next
        
                        mrow = mrow + 1
                        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        
                        
                        mTotalQty = mRs!Qty
                        mTotalPer = mRs!per
                        mTotalVal = mRs!Fifovalue
                        mCloseValTot = mRs!CloseValue
                        FrmReport.Grid.TextMatrix(mrow, 1) = mRs.Fields(0)
                        FrmReport.Grid.TextMatrix(mrow, 2) = mRs.Fields(1)
                        'Dim mPCode As String
                        mPCode = mRs!Code
                        FrmReport.Grid.TextMatrix(mrow, 3) = mRs.Fields(2)
                        FrmReport.Grid.TextMatrix(mrow, 4) = CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                        FrmReport.Grid.Col = 4
                        FrmReport.Grid.Row = mrow
                        FrmReport.Grid.WordWrap = True
                        FrmReport.Grid.TextMatrix(mrow, 5) = mRs.Fields(4)
                        FrmReport.Grid.TextMatrix(mrow, 6) = mRs.Fields(5)
                        FrmReport.Grid.TextMatrix(mrow, 7) = mRs.Fields(6)
                        FrmReport.Grid.TextMatrix(mrow, 8) = mRs.Fields(7)
                        FrmReport.Grid.TextMatrix(mrow, 9) = mRs.Fields(8)
                        mDiff = mDiff + Val(mRs!Diff)
                        FrmReport.Grid.TextMatrix(mrow, 10) = Round(Val(mRs!Diff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 11) = Round(Val(mDiff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 12) = Round(Val(mRs!per), 2)
                        FrmReport.Grid.TextMatrix(mrow, 13) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RP' And Code = '" + mPCode + "' and Qty>0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,Rate "))
                        FrmReport.Grid.TextMatrix(mrow, 14) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RS' And Code = '" + mPCode + "' and Qty<0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,rate "))
                    Else
                        'mrow = mrow + 1
                        'FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                        
'                        FrmReport.Grid.TextMatrix(mrow, 5) = mTotalQty
'                        FrmReport.Grid.TextMatrix(mrow, 7) = mTotalVal
'                        FrmReport.Grid.TextMatrix(mrow, 12) = mTotalPer
'
'                        mrow = mrow + 1
'                        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                        
                        For n = 1 To FrmReport.Grid.Cols - 1
                            FrmReport.Grid.Col = n
                            FrmReport.Grid.Row = mrow
                            FrmReport.Grid.CellFontBold = True
                            FrmReport.Grid.CellBackColor = &H80000003
                            FrmReport.Grid.TextMatrix(mrow, 1) = mRs!Grp
                        Next
        
                        
                        mrow = mrow + 1
                        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        
                        
                        mTotalQty = mRs!Qty
                        mTotalPer = mRs!per
                        mTotalVal = mRs!Fifovalue
                        mCloseValTot = mRs!CloseValue
                        FrmReport.Grid.TextMatrix(mrow, 1) = mRs.Fields(0)
                        FrmReport.Grid.TextMatrix(mrow, 2) = mRs.Fields(1)
                        'Dim mPCode As String
                        mPCode = mRs!Code
                        FrmReport.Grid.TextMatrix(mrow, 3) = mRs.Fields(2)
                        FrmReport.Grid.TextMatrix(mrow, 4) = CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                        FrmReport.Grid.Col = 4
                        FrmReport.Grid.Row = mrow
                        FrmReport.Grid.WordWrap = True
                        FrmReport.Grid.TextMatrix(mrow, 5) = mRs.Fields(4)
                        FrmReport.Grid.TextMatrix(mrow, 6) = mRs.Fields(5)
                        FrmReport.Grid.TextMatrix(mrow, 7) = mRs.Fields(6)
                        FrmReport.Grid.TextMatrix(mrow, 8) = mRs.Fields(7)
                        FrmReport.Grid.TextMatrix(mrow, 9) = mRs.Fields(8)
                        mDiff = mDiff + Val(mRs!Diff)
                        FrmReport.Grid.TextMatrix(mrow, 10) = Round(Val(mRs!Diff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 11) = Round(Val(mDiff), 2)
                        FrmReport.Grid.TextMatrix(mrow, 12) = Round(Val(mRs!per), 2)
                        FrmReport.Grid.TextMatrix(mrow, 13) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RP' And Code = '" + mPCode + "' and Qty>0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,Rate "))
                        FrmReport.Grid.TextMatrix(mrow, 14) = Val(findvalue("Select Top 1 isnull(Rate,0) From Stock Where SubType='RS' And Code = '" + mPCode + "' and Qty<0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc,Touchvalue Desc,rate "))
                        'FrmReport.Grid.TextMatrix(mrow, 14) = ""
                        
                    End If
                    mGrpName = mRs!Grp
                    FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                    mrow = mrow + 1
                    mRs.MoveNext
            Loop
        Else
            FrmReport.Grid.Clear
        End If
        mRs.Close
        
    
        
        FrmReport.Grid.TextMatrix(mrow, 5) = mTotalQty
        FrmReport.Grid.TextMatrix(mrow, 7) = mTotalVal
        FrmReport.Grid.TextMatrix(mrow, 9) = mCloseValTot
        
       ' FrmReport.Grid.TextMatrix(mrow, 12) = mTotalPer
        For n = 1 To FrmReport.Grid.Cols - 1
            FrmReport.Grid.Col = n
            FrmReport.Grid.Row = mrow
            FrmReport.Grid.CellBackColor = &H80000003
            FrmReport.Grid.CellFontBold = True
        Next
                        
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        mrow = mrow + 1
        FrmReport.Grid.TextMatrix(mrow, 1) = "TOTAL"
        FrmReport.Grid.TextMatrix(mrow, 5) = Format(Val(findvalue("Select isnull(sum(Qty),0) From tmpStkval")), "#################0.00")
        FrmReport.Grid.TextMatrix(mrow, 7) = Format(Val(findvalue("Select isnull(sum(Fifovalue),0) From tmpStkval")), "#################0.00")
        FrmReport.Grid.TextMatrix(mrow, 9) = Format(Val(findvalue("Select isnull(sum(Round(((Qty)*Clos),2)),0) From tmpStkval")), "#################0.00")
        FrmReport.Grid.TextMatrix(mrow, 11) = Format(Val(mDiff), "#################0.00")
        For n = 1 To FrmReport.Grid.Cols - 1
            FrmReport.Grid.Col = n
            FrmReport.Grid.Row = mrow
            FrmReport.Grid.CellBackColor = &H80000003
            FrmReport.Grid.CellFontBold = True
        Next
        Dim i As Integer
        
        For i = 1 To FrmReport.Grid.Rows - 1
            For n = 1 To FrmReport.Grid.Cols - 1
                FrmReport.Grid.Col = n
                FrmReport.Grid.Row = i
                FrmReport.Grid.CellAlignment = flexAlignLeftBottom
                FrmReport.Grid.CellAlignment = flexAlignLeftCenter
                FrmReport.Grid.CellAlignment = flexAlignLeftTop
            Next
        Next
    End If
    rsstock.Close
    MsgBox "Report generated", vbOKOnly + vbInformation
    Dim mCaption As String
    
    
    mCaption = mCaption + findvalue("Select isnull(Name,'') From Master Where code in (" + mParty + ")")
    
    FrmReport.Caption = "Report of : " + mCaption
    'StatusBar1.Panels(1).Text = "Please wait....."
    
    Dim mW As String
    
    mW = findvalue("Select Top 1 isnull(LEN(name),0) from TmpStkVal Order by LEN(name) desc")
    If mW = "0" Then mW = 25
    
    FrmReport.Grid.ColWidth(0) = 0
    FrmReport.Grid.ColWidth(1) = 1000
    FrmReport.Grid.ColWidth(2) = 1500
    FrmReport.Grid.Col = 2
    FrmReport.Grid.Row = 1
    If mW = "" Then
        FrmReport.Grid.ColWidth(3) = 1500
    Else
        FrmReport.Grid.ColWidth(3) = (Val(mW) * 100) - 400
    End If
    FrmReport.Grid.ColWidth(4) = 3000
    FrmReport.Grid.ColWidth(5) = 1000
    FrmReport.Grid.ColWidth(6) = 1000
    FrmReport.Grid.ColWidth(7) = 1000
    FrmReport.Grid.ColWidth(1) = 1200
    FrmReport.Grid.ColWidth(3) = 1000
    
    'FrmReport.Grid.ColWidth(2) = 0
    'FrmReport.Grid.ColWidth(8) = 0
    FrmReport.Grid.ColWidth(9) = 1000
    FrmReport.Grid.ColWidth(10) = 0
    FrmReport.Grid.ColWidth(11) = 0
    'FrmReport.Grid.ColWidth(12) = 1000
    On Error Resume Next
    
    FrmReport.Grid.ColWidth(15) = 900
    FrmReport.Grid.ColWidth(16) = 900
    FrmReport.Grid.ColWidth(17) = 900
    FrmReport.Grid.ColWidth(18) = 900
    'FrmReport.Grid.ColWidth(14) = 0
    
    
    FrmReport.Grid.Cols = 20
    FrmReport.Height = Screen.Height
    FrmReport.Width = Screen.Width
    FrmReport.Grid.Height = FrmReport.Height - 1500
    FrmReport.Grid.Width = FrmReport.Width - 500
    FrmReport.Grid.Rows = mrow + 1
    FrmReport.Command1.Top = FrmReport.Grid.Height + 100
    FrmReport.Command2.Top = FrmReport.Grid.Height + 100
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
 

Private Sub TxtSearch_Change()
   Dim mCol As Integer, mrow As Integer, i As Integer
    mCol = GridItem.ColSel
    mrow = GridItem.Row
    For i = GridItem.FixedRows To GridItem.Rows - 1
        If optInWholeWord.Value = True Then
            If Mid(UCase(GridItem.TextMatrix(i, mCol)), 1, Len(TxtSearch.Text)) = UCase(TxtSearch.Text) Then
                GridItem.Row = i
                GridItem.Col = mCol
                GridItem.TopRow = i
                GridItem.SetFocus
                Exit For
            End If
        Else
            If InStr(UCase(GridItem.TextMatrix(i, mCol)), UCase(TxtSearch.Text)) <> 0 Then
                GridItem.Row = i
                GridItem.Col = mCol
                GridItem.TopRow = i
                GridItem.SetFocus
                Exit For
            End If
        End If
    Next
    TxtSearch.SetFocus
End Sub

Private Sub XPButton1_Click()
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
    groupcollect1
    If mgroup = "" Then
        MsgBox "Dear User, No Product Group Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    storecollect
    If mstore = "" Then
        MsgBox "Dear User, No Store Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    BrokerCollect
    If mParty = "" Then
        MsgBox "Dear User, No Broker Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    reportgenerate1

End Sub
