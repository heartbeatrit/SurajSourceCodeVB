VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmStockVal 
   Appearance      =   0  'Flat
   BackColor       =   &H80000003&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Stock Valuation"
   ClientHeight    =   9765
   ClientLeft      =   120
   ClientTop       =   510
   ClientWidth     =   7740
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
   ScaleHeight     =   9765
   ScaleWidth      =   7740
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox CHKNSC 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      Caption         =   "NSC"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   6480
      TabIndex        =   47
      Top             =   2640
      Width           =   975
   End
   Begin VB.TextBox txtPerTo 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   3000
      TabIndex        =   45
      Text            =   "4.99"
      Top             =   8400
      Width           =   615
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   375
      Left            =   4440
      TabIndex        =   42
      Top             =   8400
      Width           =   2895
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
         TabIndex        =   44
         Top             =   0
         Width           =   1455
      End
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
         TabIndex        =   43
         Top             =   0
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.TextBox txtPer 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   1800
      TabIndex        =   40
      Text            =   "4.99"
      Top             =   8400
      Width           =   615
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   1800
      ScaleHeight     =   465
      ScaleWidth      =   4185
      TabIndex        =   35
      Top             =   3240
      Width           =   4215
      Begin VB.OptionButton Opt0Less 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "0 AND LESS"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   38
         Top             =   120
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton Opt001 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "0.01 "
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1440
         TabIndex        =   37
         Top             =   1320
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.OptionButton Opt1Above 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "0.01 AND PLUS"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2520
         TabIndex        =   36
         Top             =   120
         Width           =   1575
      End
   End
   Begin VB.TextBox txtClosePer 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   4440
      TabIndex        =   33
      Top             =   7800
      Width           =   615
   End
   Begin VB.TextBox txtAmount 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1800
      TabIndex        =   31
      Top             =   7320
      Width           =   1095
   End
   Begin VB.ComboBox CmbGroup 
      Height          =   315
      Left            =   1800
      TabIndex        =   28
      Text            =   "Combo1"
      Top             =   2640
      Width           =   4215
   End
   Begin VB.TextBox txtQty 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1800
      TabIndex        =   25
      Top             =   7800
      Width           =   1095
   End
   Begin VB.TextBox txtSearch 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1800
      TabIndex        =   23
      Top             =   6720
      Width           =   3615
   End
   Begin VB.CheckBox chkClosing 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      Caption         =   "Closing Price"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   -120
      TabIndex        =   19
      Top             =   10200
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtBPer 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   4440
      TabIndex        =   3
      Top             =   7320
      Width           =   615
   End
   Begin VB.TextBox txtSPer 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   840
      TabIndex        =   2
      Top             =   10080
      Visible         =   0   'False
      Width           =   735
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   16
      Top             =   9390
      Width           =   7740
      _ExtentX        =   13653
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   4410
            MinWidth        =   4410
         EndProperty
      EndProperty
   End
   Begin VB.ComboBox CmbOption 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "Form1.frx":101CA
      Left            =   1440
      List            =   "Form1.frx":101D7
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   9480
      Width           =   1215
   End
   Begin VB.TextBox TxtDataBase 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   6480
      TabIndex        =   11
      Top             =   240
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
      Left            =   6240
      TabIndex        =   4
      Top             =   7320
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   873
      Caption         =   "&Generate Scriptwise"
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
      Top             =   2040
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
      Format          =   40828929
      CurrentDate     =   40157
   End
   Begin VB.ComboBox CmbBranch 
      Height          =   315
      Left            =   1800
      TabIndex        =   5
      Text            =   "Combo1"
      Top             =   1560
      Width           =   4215
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridstore 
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
   Begin MSComCtl2.DTPicker EndDate 
      Height          =   375
      Left            =   4800
      TabIndex        =   1
      Top             =   2040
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
      Format          =   40828929
      CurrentDate     =   40157
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridgroup 
      Height          =   2655
      Left            =   1800
      TabIndex        =   21
      Top             =   3960
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   4683
      _Version        =   393216
      RowHeightMin    =   300
      BackColorBkg    =   -2147483634
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin ProjetXPButton.XPButton cmdgroupselect 
      Height          =   375
      Left            =   5520
      TabIndex        =   29
      Top             =   6720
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
      Left            =   6240
      TabIndex        =   34
      Top             =   3240
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   873
      Caption         =   "&Generate Groupwise"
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
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "To"
      Height          =   195
      Left            =   2640
      TabIndex        =   46
      Top             =   8400
      Width           =   180
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Percentage"
      Height          =   195
      Left            =   480
      TabIndex        =   41
      Top             =   8400
      Width           =   825
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Options "
      Height          =   255
      Left            =   600
      TabIndex        =   39
      Top             =   3240
      Width           =   735
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Close Price (%)"
      Height          =   195
      Left            =   3120
      TabIndex        =   32
      Top             =   7920
      Width           =   1110
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Amount "
      Height          =   195
      Left            =   480
      TabIndex        =   30
      Top             =   7320
      Width           =   600
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Group"
      Height          =   255
      Left            =   600
      TabIndex        =   27
      Top             =   2640
      Width           =   855
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Qty"
      Height          =   195
      Left            =   480
      TabIndex        =   26
      Top             =   7920
      Width           =   270
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Search Text"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   480
      TabIndex        =   24
      Top             =   6720
      Width           =   1095
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Script"
      Height          =   255
      Left            =   600
      TabIndex        =   22
      Top             =   3960
      Width           =   855
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "End Date"
      Height          =   255
      Left            =   3840
      TabIndex        =   20
      Top             =   2040
      Width           =   735
   End
   Begin VB.Label lblbuyprice 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Buy Price (%)"
      Height          =   195
      Left            =   3120
      TabIndex        =   18
      Top             =   7320
      Width           =   990
   End
   Begin VB.Label lblsprice 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "S. Price (%)"
      Height          =   195
      Left            =   -360
      TabIndex        =   17
      Top             =   9600
      Visible         =   0   'False
      Width           =   870
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Option"
      Height          =   255
      Left            =   600
      TabIndex        =   15
      Top             =   9480
      Width           =   615
   End
   Begin VB.Image ImageSelect 
      Height          =   480
      Left            =   600
      Picture         =   "Form1.frx":101FE
      Top             =   9900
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
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Start Date"
      Height          =   255
      Left            =   600
      TabIndex        =   7
      Top             =   2040
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Branch"
      Height          =   255
      Left            =   600
      TabIndex        =   6
      Top             =   1560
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
    Dim mbranch As String, mYearCode As String
    Dim mRow As Double, mrowsel As Integer
    Dim mstdate As String, meddate As String
    Public cnt As New ADODB.Connection
    Public stSQL As String
    Public oExcel As New Application
    Public oBook As workbook
    Public oSheet As Worksheet, Osheet2 As Worksheet
    Public rnStart As Range
    Public stADO As String, AddonRate As String
    Public mColSel As Integer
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
    'cmdstoreselect_Click
End Sub

Private Sub CmbGroup_Click()
'    Dim rsgroup As New ADODB.Recordset
'    rsgroup.CursorLocation = adUseClient
'    rsgroup.Open "select name+'-'+Code as Name from itemmaster where Grp = '" + Right(CmbGroup.Text, 6) + "' And flag='L' order by 1", cnnData, adOpenStatic, adLockReadOnly, adCmdText
'    If rsgroup.RecordCount > 0 Then
'        gridgroup.Clear
'        Set gridgroup.DataSource = rsgroup
'    End If
'    rsgroup.Close
'    gridgroup.ColWidth(0) = 300
'    gridgroup.ColWidth(1) = 2500
End Sub

Private Sub CmbGroup_LostFocus()
'    Dim rsgroup As New ADODB.Recordset
'    rsgroup.CursorLocation = adUseClient
'    rsgroup.Open "select name+'-'+Code as Name from itemmaster where Grp = '" + Right(CmbGroup.Text, 6) + "' and  flag='L' order by 1", cnnData, adOpenStatic, adLockReadOnly, adCmdText
'    If rsgroup.RecordCount > 0 Then
'        gridgroup.Clear
'        Set gridgroup.DataSource = rsgroup
'    End If
'    rsgroup.Close
'    gridgroup.ColWidth(0) = 300
'    gridgroup.ColWidth(1) = 2500
End Sub

Private Sub cmdgroupselect_Click()
    gridselectunselect gridgroup, cmdgroupselect, 0, ImageSelect
    If cmdgroupselect.Caption = "&Select All" Then
        cmdgroupselect.Caption = "&Unselect All"
    Else
        cmdgroupselect.Caption = "&Select All"
    End If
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
'    If Val(txtAmount.Text) = 0 And IsNumeric(txtAmount.Text) = False Then
'        MsgBox "Please enter Amount", vbOKOnly + vbInformation
'        Exit Sub
'    End If
'    If Opt110.Value = False And Opt210.Value = False And Opt310.Value = False And Opt410.Value = False And OptMax.Value = False And Opt899.Value = False And Opt5999.Value = False And OptAbove5999.Value = False Then
'        MsgBox "Please select Option", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    StatusBar1.Panels(1).Text = "Please wait....."
    Dim oExcel As Object
    Dim oBook As Object
    Dim ActiveSheet As Object
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mval As Double, mqty As Double, mtotval As Double
    Dim msqlstr As String, mtotqty As Double, mxqty As Double, mday As Integer, mdaydiff As Integer
    Dim mtot(7) As Currency
    Set oExcel = CreateObject("Excel.Application")
    oExcel.Visible = True
'    'Set oBook = oExcel.Workbooks.Add
'    'Add data to cells of the first worksheet in the new workbook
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
'    If mstore = "" Then
'        MsgBox "Dear User, No Store Selected", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    reportgenerate
End Sub

'Private Sub cmdstoreselect_Click()
'    gridselectunselect gridstore, cmdstoreselect, 0, ImageSelect
'    If cmdstoreselect.Caption = "&Select All" Then
'        cmdstoreselect.Caption = "&Unselect All"
'    Else
'        cmdstoreselect.Caption = "&Select All"
'    End If
'End Sub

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
    TxtDataBase.Text = gNature001
    'On Error GoTo err:
    'cnnData.Open "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" & TxtServer.Text & ";Initial Catalog=" & TxtDataBase.Text & ""
    'cnnData.Open "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" & gSQLServer & ";Initial Catalog=" & gNature001 & ""
    'cnnData.CommandTimeout = 1000
    
    'ActiveSheet.Rows.Clear
    StartDate.Value = Date
    EndDate.Value = Date
    CmbGroup.Clear
        
    Dim rsgroup  As New ADODB.Recordset
    rsgroup.CursorLocation = adUseClient
    rsgroup.Open "select name+'-'+Code as Name from itemmaster where flag='G' order by 1", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsgroup.RecordCount > 0 Then
        Do While rsgroup.EOF <> True
            CmbGroup.AddItem rsgroup.Fields(0)
            rsgroup.MoveNext
        Loop
    End If
    rsgroup.Close
    gridgroup.Clear
    rsgroup.CursorLocation = adUseClient
    rsgroup.Open "select name+'-'+Code as Name from itemmaster where flag='L' order by Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsgroup.RecordCount > 0 Then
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
'cmdstoreselect_Click
End Sub
Private Function groupcollect()
    mGroup = ""
    For i = 1 To gridgroup.Rows - 1
        gridgroup.Col = 0
        gridgroup.Row = i
        If gridgroup.CellPicture.Type <> 0 Then
           mGroup = mGroup + "'" + Trim(Mid(gridgroup.TextMatrix(i, 1), InStr(1, gridgroup.TextMatrix(i, 1), "-") + 1, Len(gridgroup.TextMatrix(i, 1)))) + "',"
        End If
    Next
    'mGroup = "'" + Right(CmbGroup.Text, 6) + "'"
    If mGroup <> "" Then mGroup = Mid(mGroup, 1, Len(mGroup) - 1)
End Function
Private Function groupcollect1()
    mGroup = ""
'    For i = 1 To gridgroup.Rows - 1
'        gridgroup.Col = 0
'        gridgroup.Row = i
'        If gridgroup.CellPicture.Type <> 0 Then
'           mGroup = mGroup + "'" + Trim(Mid(gridgroup.TextMatrix(i, 1), InStr(1, gridgroup.TextMatrix(i, 1), "-") + 1, Len(gridgroup.TextMatrix(i, 1)))) + "',"
'        End If
'    Next
    mGroup = "'" + Right(CmbGroup.Text, 6) + "'"
    'If mGroup <> "" Then mGroup = Mid(mGroup, 1, Len(mGroup) - 1)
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
            & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
            & " sum(case when docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
            & " abs(sum(case when docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
            & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
            & " Where itemmaster.Code in (" + mGroup + ") " _
            & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"

    cnnData.CommandTimeout = 3000
    cnnData.Execute msqlstr
    
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select * into temppurch from (select type,prefix,srl,sno,subtype,code,qty,rate,NewRate,amt,docdate,touchvalue,TaxAmt,Addtax,Disc,DiscAmt from stock where  stock.Branch = '" + mbranch + "' and code in (select Code From Itemmaster i Where Code in (" + mGroup + ")) and subtype in ('RP','IC','IA') And docdate<='" + meddate + "' and left(authorise,1)='A' and qty>0 and notinstock=0) as a"
    
    
    'cnnData.Execute "Select * into temppurch from (Select yearcode,type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue from stock where code in (select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA')  and docdate<='" + meddate + "' and left(authorise,1)='A' and qty> 0 and notinstock=0) as a"
    cnnData.Execute "Create Index TPurch_0 On TempPurch (type,prefix,sno,srl)"
    
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue,Left(chlnnumber,3) as CType,substring(chlnnumber,4,8) as CPrefix,substring(chlnnumber,12,5) as CSno,Right(chlnnumber,6) as CSrl Into PStock From Stock Where  stock.Branch = '" + mbranch + "' And stock.docdate<='" + meddate + "'  and Code in (select code from itemmaster  i where Code in (" + mGroup + "))"
    cnnData.Execute "Create Index PStock_0 On PStock (Ctype,Cprefix,Csno,Csrl)"
    
    cnnData.Execute "Alter Table Temppurch add PurRate varchar(1)"
    cnnData.Execute "Update TempPurch set PurRate=0"
   ' cnnData.Execute "Update TempPurch set Rate=IsNull((Select top 1 rate from Pstock where Code = TempPurch.Code Order BY Docdate Desc),0),PurRate=1 "
    
    mRow = 5
    
    Dim mIRate As String, mQtyIPX As Double, IPXRate As Double, PurChaseRate As Double, mAddonRate As Double
    Dim OldIpxrate As Double, OldPurchaserate As Double, OldAddonRate As Double
    
    rsstock.CursorLocation = adUseClient
    'rsstock.Open "Select * from Tempstock Where Code in ('R904021K32') and stock<>0 Order by name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    mRow = 2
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
                rspurch.Open "Select code,qty,rate,newrate,DiscAmt,amt,purrate,Subtype from Temppurch where code='" + mcode + "' order by  docdate desc,Touchvalue Desc,Srl desc , sno desc   ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,touchvalue", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,touchvalue", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
           
           PurChaseRate = Round(mval / mqty, 2)
           
          Dim mgrp As String, mSr As String
          mgrp = findvalue("Select GRP from itemmaster where code = '" + mcode + "'")
          Dim mRatecal As String, mQtycal As String, mOldgrp As String
          
          Dim mValid As String
          Dim mLow As String, mHigh As String, mClose As String
                mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                
'                mValid = 0
'                If OptLow.Value = True Then
'                    If Val(mLow) = 0 Then
'                        mValid = 0
'                    Else
'                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mLow)) / PurChaseRate) * 100, 2)
'                    End If
'
'                Else
                    If Val(mClose) <> 0 Then
                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mClose)) / PurChaseRate) * 100, 2)
                    Else
                        mValid = 0
                    End If
               ' End If
                mValid = mValid * -1
                
            FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
          Dim mGrpName As String
          
          mGrpName = findvalue("Select name From Itemmaster where code ='" + mgrp + "'")
          Dim mRepVal As String
          mRepVal = "False"
          'mval = mqty * PurChaseRate
          
          If Val(mValid) <= 0 Then
                    mRepVal = "False"
                  If Opt0Less.Value = True Then
                      If Val(txtPer.Text) <> 0 Then
                            If Val(mValid) >= Val(txtPerTo.Text * -1) And Val(mValid) <= Val(txtPer.Text * -1) And Val(mValid) <> 0 Then
                                mString = "Insert into TmpStkVal  values ('0 AND LESS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                                & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                                cnnData.Execute mString
                            End If
                      Else
                                mString = "Insert into TmpStkVal  values ('0 AND LESS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                                & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                                cnnData.Execute mString
                      End If
                  End If
          Else
                      mRepVal = "True"
                      If Opt1Above.Value = True Then
                            If Val(txtPer.Text) <> 0 Then
                                If Val(mValid) <= Val(txtPerTo.Text) And Val(mValid) >= Val(txtPer.Text) And Val(mValid) <> 0 Then
                                        mString = "Insert into TmpStkVal  values ('0.01 AND PLUS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                                           & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                                           cnnData.Execute mString
                                End If
                            Else
                                        mString = "Insert into TmpStkVal  values ('0.01 AND PLUS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                                           & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                                           cnnData.Execute mString
                            End If
                      End If
            End If
        End If
            rsstock.MoveNext
        Loop
        'cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate+(fifoRate*3/100),0)"
        cnnData.Execute "Alter Table TmpStkVal Add BuyPrice Money"
        cnnData.Execute "Alter Table TmpStkVal Add BuyPer Money"
        cnnData.Execute "Alter Table TmpStkVal Add SPer Money"
        cnnData.Execute "Alter Table TmpStkVal Add ClosePrice Money"
        cnnData.Execute "Alter Table TmpStkVal Add ClosePer Money"
        
        If Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
            cnnData.Execute "Update TmpStkVal Set BuyPrice = Round(FifoRate-(fifoRate*" & Val(txtBPer.Text) & "/100),0)"
            cnnData.Execute "Update TmpStkVal Set BuyPer = Round(" & Val(txtBPer.Text) & ",2)"
        End If
        
        If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
            cnnData.Execute "Update TmpStkVal Set ClosePrice = Round(Clos-(Clos*" & Val(txtClosePer.Text) & "/100),0)"
            cnnData.Execute "Update TmpStkVal Set ClosePer = Round(" & Val(txtClosePer.Text) & ",2)"
        End If
        
        
        
        If CHKNSC.Value = 0 Then
            If Val(txtAmount.Text) <> 0 And Val(txtQty.Text) = 0 Then
                If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & " from  TmpStkVal "
                ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & " from  TmpStkVal  "
                ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                    mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & " from  TmpStkVal Where closeprice<>0"
                Else
                    mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & " from  TmpStkVal "
                End If
            Else
                If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & txtQty.Text & " as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & txtQty.Text & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & " from  TmpStkVal "
                ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & " from  TmpStkVal  "
                ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                    mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & " from  TmpStkVal Where closeprice<>0"
                Else
                    mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & " from  TmpStkVal "
                End If
            End If
        Else
            If Val(txtAmount.Text) <> 0 And Val(txtQty.Text) = 0 Then
                If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0)*20/100 as Money),0),'','DAY','',''" _
                                & " from  TmpStkVal "
                ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0)*20/100 as Money),0),'','DAY','',''" _
                                & " from  TmpStkVal  "
                ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                    mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0)*20/100 as Money),0),'','DAY','',''" _
                                & " from  TmpStkVal Where closeprice<>0"
                Else
                    mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0)*20/100 as Money),0),'','DAY','',''" _
                                & " from  TmpStkVal "
                End If
            Else
                If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & txtQty.Text & " as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & txtQty.Text & " as Money),0)*20/100 as Money),0),'','DAY','',''" _
                                & " from  TmpStkVal "
                ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','DAY','',''" _
                                & " from  TmpStkVal  "
                ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                    mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','DAY','',''" _
                                & " from  TmpStkVal Where closeprice<>0"
                Else
                    mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','DAY','',''" _
                                & " from  TmpStkVal "
                End If
            End If
        End If
        
        
        
        Dim mRs As New ADODB.Recordset
        Open "C:\Order.txt" For Output As #1  'open file for input'
                   
        mRs.Open mString, cnnData, adOpenDynamic, adLockOptimistic
        If mRs.EOF <> True Then
            Do While mRs.EOF <> True
                    Print #1, mRs.Fields(0) + "," + mRs.Fields(1) + "," + mRs.Fields(2) + "," + mRs.Fields(3) + "," + mRs.Fields(4) + "," + mRs.Fields(5) + "," + mRs.Fields(6) + "," + mRs.Fields(7) + "," + mRs.Fields(8) + "," + mRs.Fields(9) + "," + CStr(Format(mRs.Fields(10), "########")) + "," + CStr(Format(mRs.Fields(11), "#######.00")) + "," + CStr(Format(mRs.Fields(12), "########")) + "," + CStr(mRs.Fields(13)) + "," + CStr(mRs.Fields(14)) + "," + CStr(mRs.Fields(15)) + "," + CStr(mRs.Fields(16)) + "," + Chr(13)
                    mRs.MoveNext
            Loop
        End If
        mRs.Close
           
           If UCase(TxtDataBase.Text) = "TFATDEMO" Then
                 oSheet.Rows.Cells(1, 1).Formula = "SURAJ ENTERPRSE PVT. LTD."
            ElseIf UCase(TxtDataBase.Text) = "TFATSSPL1" Then
                 oSheet.Rows.Cells(1, 1).Formula = "SURAJ STEELMET PVT. LTD."
            ElseIf UCase(TxtDataBase.Text) = "TFATSILLP" Then
                 oSheet.Rows.Cells(1, 1).Formula = "SURAJ IMPEX LLP"
            ElseIf UCase(TxtDataBase.Text) = "TFATDSPL001" Then
                 oSheet.Rows.Cells(1, 1).Formula = "DINESH STAINLESS PVT LTD"
            ElseIf UCase(TxtDataBase.Text) = "TFATNMJ001" Then
                 oSheet.Rows.Cells(1, 1).Formula = "NISHA MAHESH JAIN"
            End If
    
                oSheet.Cells(1, 18) = " Date : " + Format(EndDate.Value, "DD/MM/YYYY")
                mRow = 2
                    oSheet.Cells(mRow, 1) = ""
                    oSheet.Cells(mRow, 2) = ""
                    oSheet.Cells(mRow, 3) = "CODE"
                    oSheet.Cells(mRow, 4) = "NAME"
                    oSheet.Cells(mRow, 5) = ""
                    oSheet.Cells(mRow, 6) = ""
                    oSheet.Cells(mRow, 7) = ""
                    oSheet.Cells(mRow, 8) = ""
                    oSheet.Cells(mRow, 9) = ""
                    oSheet.Cells(mRow, 10) = ""
                    oSheet.Cells(mRow, 11) = ""
                    oSheet.Cells(mRow, 12) = "Qty"
                    oSheet.Cells(mRow, 13) = "Rate"
                    oSheet.Cells(mRow, 14) = ""
                    oSheet.Cells(mRow, 15) = "Value"
                    oSheet.Cells(mRow, 16) = ""
                    oSheet.Cells(mRow, 17) = ""
                    oSheet.Cells(mRow, 18) = ""
                    oSheet.Cells(mRow, 19) = "Close"
                    oSheet.Cells(mRow, 20) = "%"
                    
        mRow = 3
        
        
        If Val(txtAmount.Text) <> 0 And Val(txtQty.Text) = 0 Then
                If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & ",Clos," & txtSPer.Text & ",Per from  TmpStkVal "
                ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & ",Clos," & txtBPer.Text & ",Per from  TmpStkVal  "
                ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                    mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & ",Clos," & txtClosePer.Text & ",Per from  TmpStkVal Where closeprice<>0"
                Else
                    mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & ",Clos," & Val(txtClosePer.Text) & ",Per from  TmpStkVal "
                End If
        Else
                If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & ",Clos," & txtSPer.Text & ",Per from  TmpStkVal "
                ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                    mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & ",Clos," & txtBPer.Text & ",Per from  TmpStkVal  "
                ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                    mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & ",Clos," & txtClosePer.Text & ",Per from  TmpStkVal Where closeprice<>0"
                Else
                    mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Round(Cast(" & txtQty.Text & " as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & txtQty.Text & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                                & ",Clos," & txtClosePer.Text & ",Per from  TmpStkVal "
                End If
        End If
        mRs.Open mString, cnnData, adOpenDynamic, adLockOptimistic
        If mRs.EOF <> True Then
            Do While mRs.EOF <> True
                    oSheet.Cells(mRow, 1) = mRs.Fields(0)
                    oSheet.Cells(mRow, 2) = mRs.Fields(1)
                    oSheet.Cells(mRow, 3) = mRs.Fields(2)
                    oSheet.Cells(mRow, 4) = mRs.Fields(3)
                    oSheet.Cells(mRow, 5) = mRs.Fields(4)
                    oSheet.Cells(mRow, 6) = mRs.Fields(5)
                    oSheet.Cells(mRow, 7) = mRs.Fields(6)
                    oSheet.Cells(mRow, 8) = mRs.Fields(7)
                    oSheet.Cells(mRow, 9) = mRs.Fields(8)
                    oSheet.Cells(mRow, 10) = mRs.Fields(9)
                    oSheet.Cells(mRow, 11) = mRs.Fields(10)
                    oSheet.Cells(mRow, 12) = mRs.Fields(11)
                    oSheet.Cells(mRow, 13) = mRs.Fields(12)
                    oSheet.Cells(mRow, 14) = mRs.Fields(13)
                    oSheet.Cells(mRow, 15) = Val(mRs.Fields(11)) * Val(mRs.Fields(12))
                    oSheet.Cells(mRow, 16) = mRs.Fields(15)
                    oSheet.Cells(mRow, 17) = mRs.Fields(16)
                    oSheet.Cells(mRow, 18) = mRs.Fields(17)
                    oSheet.Cells(mRow, 19) = mRs.Fields(18)
                    oSheet.Cells(mRow, 20) = mRs.Fields(19)
                    oSheet.Cells(mRow, 21) = mRs.Fields(20)
                    mRow = mRow + 1
                    mRs.MoveNext
            Loop
        End If
        mRs.Close
        
        
    Else
             MsgBox "Data not found", vbOKOnly + vbError
             Open "C:\Order.txt" For Output As #1  'open file for input'
             Print #1, ""
    End If
    rsstock.Close
   ' oExcel.Visible = True
    Close #1
    Unload Me
    Unload FrmReport
    MsgBox "Report generated", vbOKOnly + vbInformation
End Function
Private Function reportgenerate1()
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mVal1 As Double, mval As Double, mqty As Double, mtotval As Double, mtotval1 As Double
    Dim msqlstr As String, mtotqty As Double
    Dim mtotalPurchase As Double, mtotalIPX As Double
    Dim mGrandTotal As Double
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
            & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
            & " sum(case when docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
            & " abs(sum(case when docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
            & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
            & " Where itemmaster.GRP in (" + mGroup + ") " _
            & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name) as a"

    cnnData.CommandTimeout = 3000
    cnnData.Execute msqlstr
    
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select * into temppurch from (select type,prefix,srl,sno,subtype,code,qty,rate,NewRate,amt,docdate,touchvalue,TaxAmt,Addtax,Disc,DiscAmt from stock where  stock.Branch = '" + mbranch + "' and code in (select Code From Itemmaster i Where GRP in (" + mGroup + ")) and subtype in ('RP','IC','IA') And docdate<='" + meddate + "' and left(authorise,1)='A' and qty>0 and notinstock=0) as a"
    
    
    'cnnData.Execute "Select * into temppurch from (Select yearcode,type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue from stock where code in (select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA')  and docdate<='" + meddate + "' and left(authorise,1)='A' and qty> 0 and notinstock=0) as a"
    cnnData.Execute "Create Index TPurch_0 On TempPurch (type,prefix,sno,srl)"
    
    cnnData.CommandTimeout = 3000
    cnnData.Execute "Select type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue,Left(chlnnumber,3) as CType,substring(chlnnumber,4,8) as CPrefix,substring(chlnnumber,12,5) as CSno,Right(chlnnumber,6) as CSrl Into PStock From Stock Where  stock.Branch = '" + mbranch + "' And stock.docdate<='" + meddate + "'  and Code in (select code from itemmaster  i where GRP in (" + mGroup + "))"
    cnnData.Execute "Create Index PStock_0 On PStock (Ctype,Cprefix,Csno,Csrl)"
    
    cnnData.Execute "Alter Table Temppurch add PurRate varchar(1)"
    cnnData.Execute "Update TempPurch set PurRate=0"
   ' cnnData.Execute "Update TempPurch set Rate=IsNull((Select top 1 rate from Pstock where Code = TempPurch.Code Order BY Docdate Desc),0),PurRate=1 "
    
    mRow = 5
    
    Dim mIRate As String, mQtyIPX As Double, IPXRate As Double, PurChaseRate As Double, mAddonRate As Double
    Dim OldIpxrate As Double, OldPurchaserate As Double, OldAddonRate As Double
    
    rsstock.CursorLocation = adUseClient
    'rsstock.Open "Select * from Tempstock Where Code in ('R904021K32') and stock<>0 Order by name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    mRow = 2
    rsstock.Open "Select * from Tempstock Where stock>0 Order by (select GRP from Itemmaster i Where code = tempstock.code) ,Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
                rspurch.Open "Select code,qty,rate,newrate,DiscAmt,amt,purrate,Subtype from Temppurch where code='" + mcode + "' order by  docdate desc,Touchvalue Desc,Srl desc , sno desc   ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,touchvalue", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,touchvalue", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
           
           PurChaseRate = Round(mval / mqty, 2)
           
                Dim mgrp As String, mSr As String
        mgrp = findvalue("Select GRP from itemmaster where code = '" + mcode + "'")
                Dim mRatecal As String, mQtycal As String, mOldgrp As String
          Dim mValid As String
          Dim mLow As String, mHigh As String, mClose As String
                mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order By Docdate Desc")
                
'                mValid = 0
'                If OptLow.Value = True Then
'                    If Val(mLow) = 0 Then
'                        mValid = 0
'                    Else
'                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mLow)) / PurChaseRate) * 100, 2)
'                    End If
'
'                Else
                    If Val(mClose) <> 0 Then
                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mClose)) / PurChaseRate) * 100, 2)
                    Else
                        mValid = 0
                    End If
               ' End If
                mValid = mValid * -1
                
            FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
          Dim mGrpName As String
          
          mGrpName = findvalue("Select name From Itemmaster where code ='" + mgrp + "'")
          Dim mRepVal As String
          mRepVal = "False"
            'If Val(txtQty.Text) > Val(mqty - 1) Then
            'Else
                If Val(mValid) <= 0 Then
                         mRepVal = "False"
                         If Opt0Less.Value = True Then
                            If Val(mValid) <= 0 Then
                                   If Val(txtPer.Text) <> 0 Then
                                        If Val(mValid) >= Val(txtPerTo.Text * -1) And Val(mValid) <= Val(txtPer.Text * -1) And Val(mValid) <> 0 Then
                                            mString = "Insert into TmpStkVal  values ('0 AND LESS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                                            & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                                            cnnData.Execute mString
                                        End If
                                   Else
                                            mString = "Insert into TmpStkVal  values ('0 AND LESS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                                            & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                                            cnnData.Execute mString
                                   End If
                            End If
                        End If
                Else
                          mRepVal = "True"
                            If Opt1Above.Value = True Then
                                If Val(mValid) > 0 Then
                                    If Val(txtPer.Text) <> 0 Then
                                        If Val(mValid) <= Val(txtPerTo.Text) And Val(mValid) >= Val(txtPer.Text) And Val(mValid) <> 0 Then
                                                mString = "Insert into TmpStkVal  values ('0.01 AND PLUS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                                              & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                                              cnnData.Execute mString
                                        End If
                                    Else
                                            mString = "Insert into TmpStkVal  values ('0.01 AND PLUS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                                          & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0 )"
                                          cnnData.Execute mString
                                    End If
                                End If
                            End If
                End If
            'End If
        End If
            rsstock.MoveNext
        Loop
        
        cnnData.Execute "Alter Table TmpStkVal Add BuyPrice Money"
        cnnData.Execute "Alter Table TmpStkVal Add BuyPer Money"
        cnnData.Execute "Alter Table TmpStkVal Add SPer Money"
        cnnData.Execute "Alter Table TmpStkVal Add ClosePrice Money"
        cnnData.Execute "Alter Table TmpStkVal Add ClosePer Money"
        
        If Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
            cnnData.Execute "Update TmpStkVal Set BuyPrice = Round(FifoRate-(fifoRate*" & Val(txtBPer.Text) & "/100),0)"
            cnnData.Execute "Update TmpStkVal Set BuyPer = Round(" & Val(txtBPer.Text) & ",2)"
        End If
        If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
            cnnData.Execute "Update TmpStkVal Set ClosePrice = Round(Clos-(Clos*" & Val(txtClosePer.Text) & "/100),0)"
            cnnData.Execute "Update TmpStkVal Set ClosePer = Round(" & Val(txtClosePer.Text) & ",2)"
        End If
        
     If CHKNSC.Value = 0 Then
        If Val(txtAmount.Text) <> 0 And Val(txtQty.Text) = 0 Then
            If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                            & " from  TmpStkVal "
            ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                            & " from  TmpStkVal  "
            ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                            & " from  TmpStkVal Where closeprice<>0"
            Else
                mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                            & " from  TmpStkVal "
            End If
        Else
            If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                            & " from  TmpStkVal "
            ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                            & " from  TmpStkVal  "
            ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                            & " from  TmpStkVal Where closeprice<>0"
            Else
                mString = " Select 'BSE','EQUITIES',Name,'','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                            & " from  TmpStkVal "
            End If
        End If
    Else
        If Val(txtAmount.Text) <> 0 And Val(txtQty.Text) = 0 Then
            If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0)*20/100 as Money),0),'','DAY','',''" _
                            & " from  TmpStkVal "
            ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0)*20/100 as Money),0),'','DAY','',''" _
                            & " from  TmpStkVal  "
            ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0)*20/100 as Money),0),'','DAY','',''" _
                            & " from  TmpStkVal Where closeprice<>0"
            Else
                mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0)*20/100 as Money),0),'','DAY','',''" _
                            & " from  TmpStkVal "
            End If
        Else
            If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','DAY','',''" _
                            & " from  TmpStkVal "
            ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','DAY','',''" _
                            & " from  TmpStkVal  "
            ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','DAY','',''" _
                            & " from  TmpStkVal Where closeprice<>0"
            Else
                mString = " Select 'NSE','EQUITIES',Name,'EQ','','','','Margin','BUY','RL',Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','DAY','',''" _
                            & " from  TmpStkVal "
            End If
        End If
     End If
        
        
        Dim mRs As New ADODB.Recordset
        Open "C:\Order.txt" For Output As #1  'open file for input'
                   
        mRs.Open mString, cnnData, adOpenDynamic, adLockOptimistic
        If mRs.EOF <> True Then
            Do While mRs.EOF <> True
                    Print #1, mRs.Fields(0) + "," + mRs.Fields(1) + "," + mRs.Fields(2) + "," + mRs.Fields(3) + "," + mRs.Fields(4) + "," + mRs.Fields(5) + "," + mRs.Fields(6) + "," + mRs.Fields(7) + "," + mRs.Fields(8) + "," + mRs.Fields(9) + "," + CStr(Format(mRs.Fields(10), "########")) + "," + CStr(Format(mRs.Fields(11), "#######.00")) + "," + CStr(Format(mRs.Fields(12), "########")) + "," + CStr(mRs.Fields(13)) + "," + CStr(mRs.Fields(14)) + "," + CStr(mRs.Fields(15)) + "," + CStr(mRs.Fields(16)) + "," + Chr(13)
                    mRs.MoveNext
            Loop
        End If
        mRs.Close
        
            If UCase(TxtDataBase.Text) = "TFATDEMO" Then
                 oSheet.Rows.Cells(1, 1).Formula = "SURAJ ENTERPRSE PVT. LTD."
            ElseIf UCase(TxtDataBase.Text) = "TFATSSPL1" Then
                 oSheet.Rows.Cells(1, 1).Formula = "SURAJ STEELMET PVT. LTD."
            ElseIf UCase(TxtDataBase.Text) = "TFATSILLP" Then
                 oSheet.Rows.Cells(1, 1).Formula = "SURAJ IMPEX LLP"
            ElseIf UCase(TxtDataBase.Text) = "TFATDSPL001" Then
                 oSheet.Rows.Cells(1, 1).Formula = "DINESH STAINLESS PVT LTD"
            ElseIf UCase(TxtDataBase.Text) = "TFATNMJ001" Then
                 oSheet.Rows.Cells(1, 1).Formula = "NISHA MAHESH JAIN"
            End If
    
                oSheet.Cells(1, 18) = " Date : " + Format(EndDate.Value, "DD/MM/YYYY")
                mRow = 2
                    oSheet.Cells(mRow, 1) = ""
                    oSheet.Cells(mRow, 2) = ""
                    oSheet.Cells(mRow, 3) = "CODE"
                    oSheet.Cells(mRow, 4) = "NAME"
                    oSheet.Cells(mRow, 5) = ""
                    oSheet.Cells(mRow, 6) = ""
                    oSheet.Cells(mRow, 7) = ""
                    oSheet.Cells(mRow, 8) = ""
                    oSheet.Cells(mRow, 9) = ""
                    oSheet.Cells(mRow, 10) = ""
                    oSheet.Cells(mRow, 11) = ""
                    oSheet.Cells(mRow, 12) = "Qty"
                    oSheet.Cells(mRow, 13) = "Rate"
                    oSheet.Cells(mRow, 14) = ""
                    oSheet.Cells(mRow, 15) = "Value"
                    oSheet.Cells(mRow, 16) = ""
                    oSheet.Cells(mRow, 17) = ""
                    oSheet.Cells(mRow, 18) = ""
                    oSheet.Cells(mRow, 19) = "Close"
                    oSheet.Cells(mRow, 20) = "%"
        mRow = 3
        
        If Val(txtAmount.Text) <> 0 And Val(txtQty.Text) = 0 Then
             If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                 mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Qty=Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Sprice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                             & ",Clos," & txtSPer.Text & ",Per from  TmpStkVal "
             ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                 mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Qty=Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/BuyPrice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                             & ",Clos," & txtBPer.Text & ",Per from  TmpStkVal  "
             ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                 mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Qty=Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Closeprice as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                             & ",Clos," & txtClosePer.Text & ",Per from  TmpStkVal Where closeprice<>0"
             Else
                 mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Qty=Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtAmount.Text) & "/Clos as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                             & ",Clos," & txtClosePer.Text & ",Per from  TmpStkVal "
             End If
        Else
             If Val(txtBPer.Text) = 0 And Val(txtSPer.Text) <> 0 And Val(txtClosePer.Text) = 0 Then
                 mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Qty=Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(sPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                             & ",Clos," & txtSPer.Text & ",Per from  TmpStkVal "
             ElseIf Val(txtBPer.Text) <> 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) = 0 Then
                 mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Qty=Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(BuyPrice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                             & ",Clos," & txtBPer.Text & ",Per from  TmpStkVal  "
             ElseIf Val(txtBPer.Text) = 0 And Val(txtSPer.Text) = 0 And Val(txtClosePer.Text) <> 0 Then
                 mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Qty=Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(closeprice as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                             & ",Clos," & txtClosePer.Text & ",Per from  TmpStkVal Where closeprice<>0"
             Else
                 mString = " Select 'BSE','EQUITIES',Code,Name,'','','','','Margin','BUY','RL',Qty=Round(Cast(" & Val(txtQty.Text) & " as Money),0),Round(Cast(Clos as MOney),2),Round(cast(Round(Cast(" & Val(txtQty.Text) & " as Money),0)*20/100 as Money),0),'','EOSESS','',''" _
                             & ",Clos," & txtClosePer.Text & ",Per from  TmpStkVal "
             End If
        End If

        mRs.Open mString, cnnData, adOpenDynamic, adLockOptimistic
        If mRs.EOF <> True Then
            Do While mRs.EOF <> True
                    oSheet.Cells(mRow, 1) = mRs.Fields(0)
                    oSheet.Cells(mRow, 2) = mRs.Fields(1)
                    oSheet.Cells(mRow, 3) = mRs.Fields(2)
                    oSheet.Cells(mRow, 4) = mRs.Fields(3)
                    oSheet.Cells(mRow, 5) = mRs.Fields(4)
                    oSheet.Cells(mRow, 6) = mRs.Fields(5)
                    oSheet.Cells(mRow, 7) = mRs.Fields(6)
                    oSheet.Cells(mRow, 8) = mRs.Fields(7)
                    oSheet.Cells(mRow, 9) = mRs.Fields(8)
                    oSheet.Cells(mRow, 10) = mRs.Fields(9)
                    oSheet.Cells(mRow, 11) = mRs.Fields(10)
                    oSheet.Cells(mRow, 12) = mRs!Qty
                    oSheet.Cells(mRow, 13) = mRs.Fields(12)
                    oSheet.Cells(mRow, 14) = mRs.Fields(13)
                    oSheet.Cells(mRow, 15) = Val(mRs!Qty) * Val(mRs.Fields(12))
                    oSheet.Cells(mRow, 16) = mRs.Fields(15)
                    oSheet.Cells(mRow, 17) = mRs.Fields(16)
                    oSheet.Cells(mRow, 18) = mRs.Fields(17)
                    oSheet.Cells(mRow, 19) = mRs.Fields(18)
                    oSheet.Cells(mRow, 20) = mRs.Fields(19)
                       
                    mRow = mRow + 1
                   
                    mRs.MoveNext
            Loop
        End If
        mRs.Close
    Else
             MsgBox "Data not found", vbOKOnly + vbError
             Open "C:\Order.txt" For Output As #1  'open file for input'
             Print #1, ""
    End If
    rsstock.Close
    Close #1
    Unload Me
    Unload FrmReport
    MsgBox "Report generated", vbOKOnly + vbInformation
End Function

Private Sub gridgroup_dblClick()
    gridgroup.Row = gridgroup.RowSel
    gridgroup.Col = 0
    If gridgroup.CellPicture.Type = 0 Then
        Set gridgroup.CellPicture = ImageSelect.Picture
    Else
        Set gridgroup.CellPicture = LoadPicture()
    End If
End Sub

Private Sub txtSearch_Change()
    mColSel = gridgroup.ColSel
    mrowsel = gridgroup.RowSel
    For i = gridgroup.FixedRows To gridgroup.Rows - 1
        If InStr(UCase(gridgroup.TextMatrix(i, mColSel)), UCase(txtSearch.Text)) <> 0 Then
            gridgroup.Row = i
            gridgroup.Col = mColSel
            gridgroup.TopRow = i
            gridgroup.SetFocus
            Exit For
        End If
    Next
    txtSearch.SetFocus
End Sub
'Public Function gridselectunselect(xgrid As MSHFlexGrid, xcmdbutton As XPButton, xcol As Integer, xpicture As Image)
'    Dim i As Integer
'    For i = xgrid.FixedRows To xgrid.Rows - 1
'        xgrid.Col = xcol
'        xgrid.Row = i
'        If xcmdbutton.Caption = "&Select All" Then
'            Set xgrid.CellPicture = xpicture.Picture
'        Else
'            Set xgrid.CellPicture = LoadPicture()
'        End If
'    Next
'End Function

Private Sub XPButton1_Click()
'    If Val(txtAmount.Text) = 0 And Val(txtQty.Text) = 0 Then
'        MsgBox "Please enter Amount or Qty", vbOKOnly + vbInformation
'        Exit Sub
'    End If
'    If Opt110.Value = False And Opt210.Value = False And Opt310.Value = False And Opt410.Value = False And OptMax.Value = False And Opt899.Value = False And Opt5999.Value = False And OptAbove5999.Value = False Then
'        MsgBox "Please select Option", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    StatusBar1.Panels(1).Text = "Please wait....."
    Dim oExcel As Object
    Dim oBook As Object
    Dim ActiveSheet As Object
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mval As Double, mqty As Double, mtotval As Double
    Dim msqlstr As String, mtotqty As Double, mxqty As Double, mday As Integer, mdaydiff As Integer
    Dim mtot(7) As Currency
    Set oExcel = CreateObject("Excel.Application")
    oExcel.Visible = True
'    'Set oBook = oExcel.Workbooks.Add
'    'Add data to cells of the first worksheet in the new workbook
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
    groupcollect1
    If mGroup = "" Then
        MsgBox "Dear User, No Product Group Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    storecollect
'    If mstore = "" Then
'        MsgBox "Dear User, No Store Selected", vbOKOnly + vbInformation
'        Exit Sub
'    End If
    reportgenerate1

End Sub
