VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmStockVal 
   Appearance      =   0  'Flat
   BackColor       =   &H80000003&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Stock Valuation"
   ClientHeight    =   7020
   ClientLeft      =   120
   ClientTop       =   510
   ClientWidth     =   10065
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
   ScaleHeight     =   7020
   ScaleWidth      =   10065
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtExpiry 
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
      TabIndex        =   49
      Text            =   "29DEC2022"
      Top             =   5280
      Width           =   3615
   End
   Begin VB.Frame Frame3 
      Caption         =   "Frame1"
      Height          =   375
      Left            =   1800
      TabIndex        =   46
      Top             =   6360
      Width           =   2895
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
         TabIndex        =   48
         Top             =   0
         Width           =   1455
      End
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
         TabIndex        =   47
         Top             =   0
         Width           =   1455
      End
   End
   Begin VB.PictureBox PicPrice 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   1095
      Left            =   1800
      ScaleHeight     =   1065
      ScaleWidth      =   4185
      TabIndex        =   43
      Top             =   4080
      Width           =   4215
      Begin VB.CheckBox ChkSPrice 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "S Price Show"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   240
         TabIndex        =   7
         Top             =   720
         Width           =   1215
      End
      Begin VB.CheckBox ChkBuyPrice 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "Buy Price Show"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2520
         TabIndex        =   8
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox txtSPer 
         Appearance      =   0  'Flat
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
         Left            =   1080
         TabIndex        =   5
         Top             =   120
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtBPer 
         Appearance      =   0  'Flat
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
         Left            =   3360
         TabIndex        =   6
         Top             =   120
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblsprice 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "S. Price (%)"
         Height          =   195
         Left            =   120
         TabIndex        =   45
         Top             =   120
         Visible         =   0   'False
         Width           =   870
      End
      Begin VB.Label lblbuyprice 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Buy Price (%)"
         Height          =   195
         Left            =   2280
         TabIndex        =   44
         Top             =   120
         Visible         =   0   'False
         Width           =   990
      End
   End
   Begin VB.CheckBox chkSymbol 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      Caption         =   "Sybol Before Name"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   5160
      TabIndex        =   42
      Top             =   5880
      Value           =   1  'Checked
      Width           =   1815
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridstore 
      Height          =   2535
      Left            =   6360
      TabIndex        =   41
      Top             =   3000
      Width           =   3495
      _ExtentX        =   6165
      _ExtentY        =   4471
      _Version        =   393216
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   1800
      ScaleHeight     =   465
      ScaleWidth      =   4185
      TabIndex        =   40
      Top             =   3480
      Width           =   4215
      Begin VB.OptionButton Opt1Above 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "0.01 AND PLUS"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2520
         TabIndex        =   4
         Top             =   120
         Width           =   1575
      End
      Begin VB.OptionButton Opt001 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "0.01 "
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1440
         TabIndex        =   39
         Top             =   1320
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.OptionButton Opt0Less 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "0 AND LESS"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   120
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Frame1"
      Height          =   375
      Left            =   3840
      TabIndex        =   36
      Top             =   7560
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
         TabIndex        =   38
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
         TabIndex        =   37
         Top             =   0
         Width           =   1455
      End
   End
   Begin ProjetXPButton.XPButton cmdstoreselect 
      Height          =   255
      Left            =   8520
      TabIndex        =   34
      Top             =   5655
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      Caption         =   "Select All"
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
   Begin VB.ComboBox CmbGroup 
      Height          =   315
      Left            =   1800
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   3000
      Width           =   4215
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   1215
      Left            =   120
      ScaleHeight     =   1185
      ScaleWidth      =   4185
      TabIndex        =   25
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
         TabIndex        =   33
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
         TabIndex        =   32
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
         TabIndex        =   31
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
         TabIndex        =   30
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
         TabIndex        =   29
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
         TabIndex        =   28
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
         TabIndex        =   27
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
         TabIndex        =   26
         Top             =   120
         Width           =   1935
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   375
      Left            =   1800
      TabIndex        =   24
      Top             =   5760
      Width           =   2775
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
         Left            =   1320
         Style           =   1  'Graphical
         TabIndex        =   9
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
         Left            =   -120
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   0
         Width           =   1455
      End
   End
   Begin VB.ComboBox CmbOption 
      Appearance      =   0  'Flat
      Height          =   315
      ItemData        =   "Form1.frx":101CA
      Left            =   1440
      List            =   "Form1.frx":101D7
      Style           =   2  'Dropdown List
      TabIndex        =   22
      Top             =   8640
      Width           =   1215
   End
   Begin VB.TextBox TxtDataBase 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   19
      Top             =   -1200
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox TxtServer 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   8520
      TabIndex        =   18
      Top             =   -1560
      Visible         =   0   'False
      Width           =   1815
   End
   Begin ProjetXPButton.XPButton CmdReport 
      Height          =   495
      Left            =   7800
      TabIndex        =   10
      Top             =   6360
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
      Format          =   153616385
      CurrentDate     =   40157
   End
   Begin VB.ComboBox CmbBranch 
      Height          =   315
      Left            =   1800
      TabIndex        =   12
      Text            =   "Combo1"
      Top             =   1920
      Width           =   4215
   End
   Begin MSComCtl2.DTPicker EndDate 
      Height          =   375
      Left            =   4800
      TabIndex        =   1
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
      Format          =   153616385
      CurrentDate     =   40157
   End
   Begin VB.Label Label19 
      BackStyle       =   0  'Transparent
      Caption         =   "Expiry"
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
      Left            =   600
      TabIndex        =   50
      Top             =   5280
      Width           =   1095
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Options "
      Height          =   255
      Left            =   600
      TabIndex        =   35
      Top             =   3600
      Width           =   735
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Option"
      Height          =   255
      Left            =   600
      TabIndex        =   23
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
      TabIndex        =   21
      Top             =   -1560
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "DataBase"
      Height          =   255
      Left            =   7560
      TabIndex        =   20
      Top             =   -1200
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Script "
      Height          =   255
      Left            =   600
      TabIndex        =   17
      Top             =   3000
      Width           =   735
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Store"
      Height          =   255
      Left            =   600
      TabIndex        =   16
      Top             =   -3120
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "End Date"
      Height          =   255
      Left            =   3840
      TabIndex        =   15
      Top             =   2400
      Width           =   735
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Start Date"
      Height          =   255
      Left            =   600
      TabIndex        =   14
      Top             =   2400
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Branch"
      Height          =   255
      Left            =   600
      TabIndex        =   13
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
    Dim mgroup As String, mstore As String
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
    cmdstoreselect_Click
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
    If Opt1Above.Value = False Then
'        If Val(txtSPer.Text) = 0 Then
'            MsgBox "Please enter S. Price (%) ", vbOKOnly + vbInformation
'            Exit Sub
'        End If
'        If Val(txtBPer.Text) = 0 Then
'            MsgBox "Please enter Buy Price (%) ", vbOKOnly + vbInformation
'            Exit Sub
'        End If
    End If
    If OptClose.Value = False And OptLow.Value = False Then
        MsgBox "Please select On Low or On Close option ", vbOKOnly + vbInformation
        Exit Sub
    End If
    
'    If Opt110.Value = False And Opt210.Value = False And Opt310.Value = False And Opt410.Value = False And OptMax.Value = False And Opt899.Value = False And Opt5999.Value = False And OptAbove5999.Value = False Then
'        MsgBox "Please select Option", vbOKOnly + vbInformation
'        Exit Sub
'    End If
  '  StatusBar1.Panels(1).Text = "Please wait....."
'    Dim oExcel As Object
'    Dim oBook As Object
'    Dim ActiveSheet As Object
    Dim rsstock As New ADODB.Recordset, rspurch As New ADODB.Recordset, rsitem As New ADODB.Recordset
    Dim mcode As String, mname As String, mrate As Double, mval As Double, mqty As Double, mtotval As Double
    Dim msqlstr As String, mtotqty As Double, mxqty As Double, mday As Integer, mdaydiff As Integer
    Dim mtot(7) As Currency
'    Set oExcel = CreateObject("Excel.Application")
'    oExcel.Visible = True
'    'Set oBook = oExcel.Workbooks.Add
'    'Add data to cells of the first worksheet in the new workbook
'    Set oBook = oExcel.Workbooks.Add
'    Set oSheet = oBook.Worksheets(1)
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
    If mgroup = "" Then
        MsgBox "Dear User, No Product Group Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    storecollect
    If mstore = "" Then
        MsgBox "Dear User, No Store Selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If txtExpiry.Text = "" Or Trim(txtExpiry.Text) = "" Then
        reportgenerate1
    Else
        reportgenerate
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
    If Dir(App.Path + "\Price.Inf") <> "" Then
        PicPrice.Visible = False
    Else
        PicPrice.Visible = True
        
    End If
    If Dir(App.Path + "\Code.Inf") <> "" Then
        chkSymbol.Visible = False
    Else
        chkSymbol.Visible = True
    End If
    
    Dim rsgroup As New ADODB.Recordset
    rsgroup.CursorLocation = adUseClient
    rsgroup.Open "select name+'-'+Code as Name from itemmaster where flag='G' order by 1", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsgroup.RecordCount > 0 Then
        CmbGroup.Clear
        Do Until rsgroup.EOF
            CmbGroup.AddItem rsgroup!Name
            rsgroup.MoveNext
        Loop
    End If
    rsgroup.Close
    Dim rsstore As New ADODB.Recordset
    rsstore.CursorLocation = adUseClient
    rsstore.Open "select code,name from stores Where Branch = 'HO0000' group by code,name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    If rsstore.RecordCount > 0 Then
        Set gridstore.DataSource = rsstore
        gridstore.ColWidth(0) = 500
        gridstore.ColWidth(1) = 0
        gridstore.ColWidth(2) = 4000
    End If
    rsstore.Close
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
'    cmdstoreselect_Click
End Sub
Private Function groupcollect()
    mgroup = ""
'    For i = 1 To gridgroup.Rows - 1
'        gridgroup.Col = 0
'        gridgroup.Row = i
'        If gridgroup.CellPicture.Type <> 0 Then
'           mGroup = mGroup + "'" + gridgroup.TextMatrix(i, 1) + "',"
'        End If
'    Next
    mgroup = "'" + Right(CmbGroup.Text, 6) + "'"
    'If mGroup <> "" Then mGroup = Mid(mGroup, 1, Len(mGroup) - 1)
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
      '  mstore = "'000001','100000','110000'"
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
    
    If chkSymbol.Value = 1 Then
        FrmReport.Grid.TextMatrix(0, 4) = "Company Name"
        FrmReport.Grid.TextMatrix(0, 3) = "Symbol"
    Else
        FrmReport.Grid.TextMatrix(0, 3) = "Company Name"
        FrmReport.Grid.TextMatrix(0, 4) = "Symbol"
    End If
    FrmReport.Grid.TextMatrix(0, 5) = "S.(%)"
    FrmReport.Grid.TextMatrix(0, 6) = "S. Price"
    FrmReport.Grid.TextMatrix(0, 7) = "Buy (%)"
    FrmReport.Grid.TextMatrix(0, 8) = "Buy Price"
    FrmReport.Grid.TextMatrix(0, 9) = "Qty"
   ' FrmReport.Grid.TextMatrix(0, 10) = "S. Qty"
    
    FrmReport.Grid.TextMatrix(0, 11) = "Fifo "
    
    
    FrmReport.Grid.TextMatrix(0, 12) = "FIFO Rate"
    FrmReport.Grid.TextMatrix(0, 13) = "FIFO Value"
    FrmReport.Grid.TextMatrix(0, 14) = "Low"
    FrmReport.Grid.TextMatrix(0, 15) = "Close"
    FrmReport.Grid.Cols = 20
    FrmReport.Grid.TextMatrix(0, 16) = "(%)"
    FrmReport.Grid.TextMatrix(0, 17) = "P/L"
    FrmReport.Grid.TextMatrix(0, 2) = "Expiry"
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
                    & " Qty Money,FifoRate Money ,FifoValue Money,Low Money,Clos Money,Per Money,Div Money,Expiry varchar(100))"
          cnnData.Execute mString
          
    msqlstr = "select * into tempstock from (select itemmaster.code," _
            & " Itemmaster.Name as name,isnull(Addon@D.F005,'') as Expiry, " _
            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)  as opening, " _
            & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
            & " sum(case when stock.docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
            & " abs(sum(case when stock.docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
            & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
            & " Left Outer Join Addon@D On Stock.Branch = Addon@D.branch and stock.Type=addon@D.Type and Stock.prefix = addon@D.PRefix and Stock.Sno = Addon@D.Sno And Stock.Srl = Addon@D.Srl " _
            & " Where itemmaster.Grp in (" + mgroup + ") and Stock.store in (" + mstore + ") AND isnull(Addon@D.F005,'')='" + txtExpiry.Text + "' " _
            & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name,isnull(F005,'')) as a"

    cnnData.CommandTimeout = 3000
    cnnData.Execute msqlstr
    
    cnnData.CommandTimeout = 3000
    
    msqlstr = "Select * into temppurch from (select stock.type,stock.prefix,stock.srl,stock.sno,stock.subtype,stock.code,stock.qty,stock.rate,stock.NewRate,stock.amt,stock.docdate,stock.touchvalue,stock.TaxAmt,stock.Addtax,stock.Disc,stock.DiscAmt,isnull(F005,'') as Expiry from stock " _
    & " Left Outer Join Addon@D On Stock.Branch = Addon@D.branch and stock.Type=addon@D.Type and Stock.prefix = addon@D.PRefix and Stock.Sno = Addon@D.Sno And Stock.Srl = Addon@D.Srl where  stock.Branch = '" + mbranch + "' and  Stock.store in (" + mstore + ") and stock.code in (Select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA') And stock.docdate<='" + meddate + "' and left(stock.authorise,1)='A' and stock.qty>0 and stock.notinstock=0  AND isnull(Addon@D.F005,'')='" + txtExpiry.Text + "' ) as a"
    cnnData.Execute msqlstr
    
    'cnnData.Execute "Select * into temppurch from (Select yearcode,type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue from stock where code in (select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA')  and docdate<='" + meddate + "' and left(authorise,1)='A' and qty> 0 and notinstock=0) as a"
    cnnData.Execute "Create Index TPurch_0 On TempPurch (type,prefix,sno,srl)"
    
   ' cnnData.CommandTimeout = 3000
   ' cnnData.Execute "Select type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue,Left(chlnnumber,3) as CType,substring(chlnnumber,4,8) as CPrefix,substring(chlnnumber,12,5) as CSno,Right(chlnnumber,6) as CSrl Into PStock From Stock Where  stock.Branch = '" + mbranch + "' And stock.docdate<='" + meddate + "'  and   Stock.store in (" + mstore + ") And  Code in (select code from itemmaster  i where grp in (" + mgroup + "))"
   ' cnnData.Execute "Create Index PStock_0 On PStock (Ctype,Cprefix,Csno,Csrl)"
    
    cnnData.Execute "Alter Table Temppurch add PurRate varchar(1)"
    cnnData.Execute "Update TempPurch set PurRate=0"
   ' cnnData.Execute "Update TempPurch set Rate=IsNull((Select top 1 rate from Pstock where Code = TempPurch.Code Order BY Docdate Desc),0),PurRate=1 "
    
    mrow = 5
    
    Dim mIRate As String, mQtyIPX As Double, IPXRate As Double, PurChaseRate As Double, mAddonRate As Double
    Dim OldIpxrate As Double, OldPurchaserate As Double, OldAddonRate As Double
    Dim mExpiry As String
    rsstock.CursorLocation = adUseClient
    'rsstock.Open "Select * from Tempstock Where Code in ('R904021K32') and stock<>0 Order by name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    mrow = 2
    If OptBuyToSell.Value = True Then
        rsstock.Open "Select * from Tempstock Where stock>0 Order by (select grp from Itemmaster i Where code = tempstock.code) ,Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    Else
        rsstock.Open "Select * from Tempstock Where stock<0 Order by (select grp from Itemmaster i Where code = tempstock.code) ,Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    End If
    
    If rsstock.RecordCount > 0 Then
        rsstock.MoveFirst
        Do Until rsstock.EOF
            If rsstock!stock <> 0 Then
                mcode = rsstock!Code
                mname = rsstock!Name
                mExpiry = IIf(IsNull(rsstock!Expiry) = True, "", rsstock!Expiry)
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
                rspurch.Open "Select code,qty,rate,newrate,DiscAmt,amt,purrate,Subtype from Temppurch where code='" + mcode + "'  and Expiry='" + mExpiry + "'  order by  docdate desc, sno desc   ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
             'AddonRate = Val(findvalue("Select IsNull(aVG(NewRate),0) From ItOpen Where Branch = '" + mbranch + "' And code='" + mcode + "' And Notinstock =0 And Left(authorise,1) ='A'"))
            If rspurch.RecordCount > 0 Then
                    rspurch.MoveFirst
                    Do Until rspurch.EOF
                    'Modify by ritesh on 06-Feb-2013 for Care office
                    If (mQtyIPX + mqty + rspurch!Qty) <= rsstock!stock Then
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
                        ElseIf (mQtyIPX + mqty + rspurch!Qty) > rsstock!stock Then
                            If Val(rspurch!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * rspurch!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * rspurch!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!stock - (mqty + mQtyIPX)) * rspurch!Rate) - rspurch!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!stock Then rspurch.MoveLast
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
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!stock Then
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
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Rate) - Rspurch1!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!stock Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                End If
                Rspurch1.Close
            End If
            rspurch.Close
            If mqty < rsstock!stock Then
                Rspurch1.CursorLocation = adUseClient
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,touchvalue", cnnData, adOpenStatic, adLockReadOnly, adCmdText
                If Rspurch1.RecordCount > 0 Then
                    Rspurch1.MoveFirst
                    Do Until Rspurch1.EOF
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!stock Then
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
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Amt) - Rspurch1!DiscAmt, 2)
                                    End If
                                mqty = rsstock!stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!stock Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                End If
             Rspurch1.Close
            End If
           
            If rsstock!stock < 0 Then
                    Dim rsPurch4 As New ADODB.Recordset
                    rsPurch4.CursorLocation = adUseClient
                    rsPurch4.Open "Select Stock.code,Stock.Qty as qty,Stock.rate as rate,Stock.newrate,Stock.Qty*Rate as amt,0 as purrate,Stock.Subtype,F005  from Stock Inner Join Addon@D On Stock.Branch = Addon@D.branch and stock.Type=addon@D.Type and Stock.prefix = addon@D.PRefix and Stock.Sno = Addon@D.Sno And Stock.Srl = Addon@D.Srl  where Stock.Branch = '" + mbranch + "' and F005 = '" + mExpiry + "' And stock.code='" + mcode + "' And  stock.SubType='RS' and stock.Store in ('110002')  order by  stock.docdate desc,stock.sno desc ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
            Dim mgrp As String, mSr As String
            mgrp = findvalue("Select GRP from itemmaster where code = '" + mcode + "'")
            Dim mRatecal As String, mQtycal As String, mOldgrp As String
          Dim mValid As String
          Dim mLow As String, mHigh As String, mClose As String
              
              If InStr(1, mstore, "110002") <> 0 Then
                Dim mExpDate As String
                mExpDate = Left(txtExpiry.Text, 2) + "-" + Mid(txtExpiry.Text, 3, 3) + "-" + Right(txtExpiry.Text, 4)
                mLow = findvalue("Select Top 1 Low From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' AND EnteredBy='Future' and OptionType='' and expdate='" + mExpDate + "' Order By Docdate Desc,ExpDate")
                mHigh = findvalue("Select Top 1 High From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='Future' and OptionType='' and expdate='" + mExpDate + "'  Order By Docdate Desc,ExpDate")
                mClose = findvalue("Select Top 1 Closing From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' AND EnteredBy='Future' and OptionType=''  and expdate='" + mExpDate + "' Order By Docdate Desc,ExpDate")
              Else
                
                mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='NSC' Order By Docdate Desc")
                mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='NSC' Order By Docdate Desc")
                mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='NSC' Order By Docdate Desc")
                If IsNumeric(mcode) = True Then
                    mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='' Order By Docdate Desc")
                    mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='' Order By Docdate Desc")
                    mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='' Order By Docdate Desc")
                End If
              End If
              
                mValid = 0
                If OptLow.Value = True Then
                    If Val(mLow) = 0 Then
                        mValid = 0
                    Else
                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mLow)) / PurChaseRate) * 100, 2)
                    End If
                    
                Else
                    If Val(mClose) <> 0 And Val(PurChaseRate) <> 0 Then
                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mClose)) / PurChaseRate) * 100, 2)
                    Else
                        mValid = 0
                    End If
                End If
              If Val(mqty) < 0 Then
              Else
                mValid = mValid * -1
              End If
            FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
          Dim mGrpName As String
          
          mGrpName = findvalue("Select name From Itemmaster where code ='" + mgrp + "'")
          Dim mRepVal As String
          mRepVal = "False"
          'mval = mqty * PurChaseRate
          
          If Val(mValid) <= 0 Then
                   mRepVal = "False"
                   If Opt0Less.Value = True Then
                      If Val(mValid) <= 0 Then
                            mString = "Insert into TmpStkVal  values ('0 AND LESS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                            & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0,'" + mExpiry + "' )"
                            cnnData.Execute mString
                      End If
                  End If
                    
          Else
                    '8.99
                    mRepVal = "True"
                   
                      If Opt1Above.Value = True Then
                        If Val(mValid) > 0 Then
                              mString = "Insert into TmpStkVal  values ('0.01 AND PLUS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                            & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0,'" + mExpiry + "' )"
                            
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
        cnnData.Execute "Alter Table TmpStkVal Add Profit Money"
        
        cnnData.Execute "Update TmpStkVal Set BuyPrice = Round(FifoRate-(fifoRate*" & Val(txtBPer.Text) & "/100),2) Where Qty>0 "
        cnnData.Execute "Update TmpStkVal Set BuyPer = Round(" & Val(txtBPer.Text) & ",2)"
        cnnData.Execute "Update TmpStkVal Set SPer = Round(" & Val(txtSPer.Text) & ",2)"
        cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate+(fifoRate*" & Val(txtSPer.Text) & "/100),2) where Qty>0"
        
        cnnData.Execute "Update TmpStkVal Set BuyPrice = Round(FifoRate+(fifoRate*" & Val(txtBPer.Text) & "/100),2) Where Qty<0 "
        cnnData.Execute "Update TmpStkVal Set BuyPer = Round(" & Val(txtBPer.Text) & ",2)"
        cnnData.Execute "Update TmpStkVal Set SPer = Round(" & Val(txtSPer.Text) & ",2)"
        cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate-(fifoRate*" & Val(txtSPer.Text) & "/100),2) where Qty<0"
        
        cnnData.Execute "Update TmpStkVal Set Profit = Round((Clos-fifoRate)*Qty,2)"
        
        
'        If Opt1Above.Value = True Then
'            cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate+(fifoRate*3/100),0)"
'        Else
'            If Val(txtSPer.Text) <> 0 Then
'                cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate+(fifoRate*" & Val(txtSPer.Text) & "/100),0)"
'            Else
'                cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate+(fifoRate*3/100),0)"
'            End If
'        End If
'
'        mRepVal = mString
'        If Opt110.Value = False And Opt210.Value = False And Opt310.Value = False Then
'                 '   mString = " Select Row_number() Over( Order By Per) as SrNo,Grp,Name,Code,Sprice," _
'                '            & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per from  TmpStkVal Order BY Grp,Per "
'        Else
'            If InStr(1, CmbGroup.Text, "A-1 3% Long I") <> 0 Then
'                mString = " Select RepName,Row_number() Over(Order By repname,Per Desc) as SrNo,Grp,Name,Code,Sprice," _
'                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per from  TmpStkVal Order BY RepName,Grp,Per desc"
'            ElseIf InStr(1, CmbGroup.Text, "A T N A") <> 0 Then
'                mString = " Select RepName,Row_number() Over( Order By repname,Per Desc) as SrNo,Grp,Name,Code,Sprice," _
'                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per from  TmpStkVal Order BY RepName,Grp,Per desc"
'            Else
'                mString = " Select RepName,Row_number() Over( Order By repname,Per Desc) as SrNo,Grp,Name,Code,Sprice," _
'                            & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per from  TmpStkVal Order BY RepName,Grp,Per Desc "
'            End If
'        End If

        'If Opt5999.Value = False And OptAbove5999.Value = False Then
        
        
        
        
        If chkSymbol.Value = 1 Then
            If Opt1Above.Value = False Then
                  mString = " Select Row_Number() Over (Order By Per Desc)  as SrNo,Grp,Code,Name,Sper,Sprice,BuyPer,BuyPrice," _
                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per,Expiry from  TmpStkVal Order BY Per Desc"
            Else
                mString = " Select Row_Number() Over (Order By Per)  as SrNo,Grp,Name,Code,Sper,Sprice,BuyPer,BuyPrice," _
                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per,Expiry from  TmpStkVal Order BY Per  "
            End If
        
        Else
            If Opt1Above.Value = False Then
                  mString = " Select Row_Number() Over (Order By Per Desc)  as SrNo,Grp,Name,Code,Sper,Sprice,BuyPer,BuyPrice," _
                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per,Expiry from  TmpStkVal Order BY Per Desc"
            Else
                mString = " Select Row_Number() Over (Order By Per)  as SrNo,Grp,Name,Code,Sper,Sprice,BuyPer,BuyPrice," _
                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per,Expiry from  TmpStkVal Order BY Per  "
            End If
        End If
        Dim mRs As New ADODB.Recordset
        
        mRs.Open mString, cnnData, adOpenDynamic, adLockOptimistic
        mrow = 1
        FrmReport.Grid.Rows = 2
        FrmReport.Grid.Cols = 16
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        For n = 1 To FrmReport.Grid.Cols - 1
            FrmReport.Grid.CellFontBold = True
            FrmReport.Grid.CellBackColor = &H80000003
        Next
        Dim mRepName1 As String
        'mRow = mRow + 1
        
        If OptBuyToSell.Value = True Then
            FrmReport.Grid.TextMatrix(mrow, 1) = findvalue("Select top 1 repname from tmpstkval")
        Else
            FrmReport.Grid.TextMatrix(mrow, 1) = findvalue("Select top 1 repname from tmpstkval")
        End If
        If Dir(App.Path + "\Price.Inf") <> "" Then
'                FrmReport.Grid.TextMatrix(mrow, 11) = ""
'                FrmReport.Grid.TextMatrix(mrow, 12) = ""
'                FrmReport.Grid.TextMatrix(mrow, 6) = ""
'                FrmReport.Grid.TextMatrix(mrow, 8) = ""
'                FrmReport.Grid.TextMatrix(mrow, 7) = ""
'                FrmReport.Grid.TextMatrix(mrow, 5) = ""
        Else
            If Opt1Above.Value = False Then
                FrmReport.Grid.TextMatrix(mrow, 11) = CStr(Val(txtSPer.Text)) + " % S "
                If ChkSPrice.Value = 1 Then
                    FrmReport.Grid.TextMatrix(mrow, 6) = CStr(Val(txtSPer.Text)) + " % S "
                End If
                If ChkBuyPrice.Value = 1 Then
                    FrmReport.Grid.TextMatrix(mrow, 8) = CStr(Val(txtBPer.Text)) + " % B "
                End If
            Else
                FrmReport.Grid.TextMatrix(mrow, 11) = CStr(Val(txtSPer.Text)) + " % S "
                If ChkSPrice.Value = 1 Then
                    FrmReport.Grid.TextMatrix(mrow, 6) = CStr(Val(txtSPer.Text)) + " % S "
                End If
                If ChkBuyPrice.Value = 1 Then
                    FrmReport.Grid.TextMatrix(mrow, 8) = CStr(Val(txtBPer.Text)) + " % B "
                End If
            End If
        End If
                    For n = 1 To FrmReport.Grid.Cols - 1
                        FrmReport.Grid.Col = n
                        FrmReport.Grid.Row = mrow
                        FrmReport.Grid.CellBackColor = &H80000003
                        FrmReport.Grid.CellFontBold = True
                    Next
                    mrow = mrow + 1
                    FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        Dim mSprice As Double
        mSprice = 0
         Dim mTotalPL As Double
         mTotalPL = 0
        If mRs.EOF <> True Then
            Do While mRs.EOF <> True
'                If mRepName1 = "" Then
'                    FrmReport.Grid.TextMatrix(mRow, 1) = mRs.Fields(1)
'                    For n = 1 To FrmReport.Grid.Cols - 1
'                        FrmReport.Grid.Col = n
'                        FrmReport.Grid.Row = mRow
'                        FrmReport.Grid.CellBackColor = &H80000003
'                        FrmReport.Grid.CellFontBold = True
'                    Next
'                    mRow = mRow + 1
'                    FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
'                End If
'                If mRepName1 <> "" And mRepName1 <> mRs.Fields(1) Then
'                    FrmReport.Grid.TextMatrix(mRow, 10) = Format(Val(findvalue("Select isnull(sum(Fifovalue),0) From tmpStkval Where RepName ='" + mRepName1 + "'")), "#################0.00")
'                    For n = 1 To FrmReport.Grid.Cols - 1
'                        FrmReport.Grid.Col = n
'                        FrmReport.Grid.Row = mRow
'                        FrmReport.Grid.CellBackColor = &H80000003
'                        FrmReport.Grid.CellFontBold = True
'                    Next
'
'                    mRow = mRow + 1
'                    FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
'                    FrmReport.Grid.TextMatrix(mRow, 1) = mRs.Fields(1)
'                    For n = 1 To FrmReport.Grid.Cols - 1
'                        FrmReport.Grid.Col = n
'                        FrmReport.Grid.Row = mRow
'                        FrmReport.Grid.CellBackColor = &H80000003
'                        FrmReport.Grid.CellFontBold = True
'                    Next
'                    mRow = mRow + 1
'                    FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
'                    FrmReport.Grid.TextMatrix(mRow, 1) = mRs.Fields(0)
'                    FrmReport.Grid.TextMatrix(mRow, 2) = mRs.Fields(1)
'                    FrmReport.Grid.TextMatrix(mRow, 3) = mRs.Fields(2)
'                    FrmReport.Grid.TextMatrix(mRow, 4) = mRs.Fields(3)
'                    FrmReport.Grid.Col = 4
'                    FrmReport.Grid.Row = mRow
'                    FrmReport.Grid.WordWrap = True
'                    FrmReport.Grid.TextMatrix(mRow, 5) = mRs.Fields(4)
'                    FrmReport.Grid.TextMatrix(mRow, 6) = mRs.Fields(5)
'                    FrmReport.Grid.TextMatrix(mRow, 7) = mRs.Fields(6)
'                    FrmReport.Grid.TextMatrix(mRow, 8) = mRs.Fields(7)
'                    FrmReport.Grid.TextMatrix(mRow, 9) = mRs.Fields(8)
'                    FrmReport.Grid.TextMatrix(mRow, 10) = mRs.Fields(9)
'                    FrmReport.Grid.TextMatrix(mRow, 11) = mRs.Fields(10)
'                    FrmReport.Grid.TextMatrix(mRow, 12) = mRs.Fields(11)
'                    'FrmReport.Grid.TextMatrix(mRow, 13) = mRs.Fields(12)
'                Else
                    FrmReport.Grid.TextMatrix(mrow, 1) = mRs.Fields(0)
                    FrmReport.Grid.TextMatrix(mrow, 2) = mRs!Expiry
                    Dim mPCode As String
                    mPCode = mRs!Code
                    If chkSymbol.Value = 1 Then
                        FrmReport.Grid.TextMatrix(mrow, 3) = mRs!Code  'CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                        FrmReport.Grid.TextMatrix(mrow, 4) = CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                    Else
                        FrmReport.Grid.TextMatrix(mrow, 4) = mRs!Code
                        FrmReport.Grid.TextMatrix(mrow, 3) = CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                    End If
                    FrmReport.Grid.Col = 4
                    FrmReport.Grid.Row = mrow
                    FrmReport.Grid.WordWrap = True
                    
                    FrmReport.Grid.TextMatrix(mrow, 5) = mRs.Fields(4)
                    FrmReport.Grid.TextMatrix(mrow, 6) = mRs.Fields(5)
                    FrmReport.Grid.TextMatrix(mrow, 7) = mRs.Fields(6)
                    FrmReport.Grid.TextMatrix(mrow, 8) = IIf(IsNull(mRs.Fields(7)) = True, "", mRs.Fields(7))
                    FrmReport.Grid.TextMatrix(mrow, 9) = mRs.Fields(8)
                    FrmReport.Grid.TextMatrix(mrow, 10) = ""
                    
                    'FrmReport.Grid.TextMatrix(mrow, 11) = Val(mRs.Fields(10)) + Round(Val(mRs.Fields(10)) * 3 / 100, 2)
                    FrmReport.Grid.TextMatrix(mrow, 11) = Val(mRs.Fields(10)) + Round(Val(mRs.Fields(10)) * Val(txtSPer.Text) / 100, 2)
                    FrmReport.Grid.TextMatrix(mrow, 12) = mRs.Fields(10)
                    FrmReport.Grid.TextMatrix(mrow, 13) = mRs.Fields(11)
                    FrmReport.Grid.TextMatrix(mrow, 14) = mRs.Fields(12)
                    FrmReport.Grid.TextMatrix(mrow, 15) = mRs.Fields(13)
                   ' FrmReport.Grid.Cols = 18
                   FrmReport.Grid.Cols = 18
                    FrmReport.Grid.TextMatrix(mrow, 16) = mRs.Fields(14)
                  If mRs!Qty < 0 Then
                    FrmReport.Grid.TextMatrix(mrow, 17) = Round((Val(FrmReport.Grid.TextMatrix(mrow, 12)) - Val(FrmReport.Grid.TextMatrix(mrow, 15))) * Abs(Val(FrmReport.Grid.TextMatrix(mrow, 9))), 2)
                  Else
                    FrmReport.Grid.TextMatrix(mrow, 17) = Round((Val(FrmReport.Grid.TextMatrix(mrow, 15)) - Val(FrmReport.Grid.TextMatrix(mrow, 12))) * Abs(Val(FrmReport.Grid.TextMatrix(mrow, 9))), 2)
                  End If
                  '  FrmReport.Grid.TextMatrix(mrow, 18) = mRs!Expiry
                    mTotalPL = mTotalPL + Val(FrmReport.Grid.TextMatrix(mrow, 17))
                'End If
                mRepName1 = mRs.Fields(1)
                'mRepName1 = findvalue("Select Top 1 RepName from Tmpstkval")
                FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                mrow = mrow + 1
                mRs.MoveNext
            Loop
        Else
            FrmReport.Grid.Clear
        End If
        mRs.Close
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
         FrmReport.Grid.Cols = 20
'        'mRow = FrmReport.Grid.Rows + 1
'        FrmReport.Grid.TextMatrix(mRow, 9) = Format(Val(findvalue("Select isnull(sum(Fifovalue),0) From tmpStkval Where RepName ='" + mRepName1 + "'")), "#################0.00")
'        For n = 1 To FrmReport.Grid.Cols - 1
'                   FrmReport.Grid.Col = n
'                   FrmReport.Grid.Row = mRow
'                   FrmReport.Grid.CellBackColor = &H80000003
'                   FrmReport.Grid.CellFontBold = True
'        Next
'
'
'        mRow = mRow + 1
'        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                    
        FrmReport.Grid.TextMatrix(mrow, 1) = "TOTAL"
        FrmReport.Grid.TextMatrix(mrow, 13) = Format(Val(findvalue("Select isnull(sum(Case When Fifovalue<0 then Fifovalue*-1 else Fifovalue End),0) From tmpStkval")), "#################0.00")
        FrmReport.Grid.TextMatrix(mrow, 17) = Format(mTotalPL, "#################0.00")
        If mTotalPL <> 0 Then
        FrmReport.Grid.TextMatrix(mrow, 16) = Format(mTotalPL * 100 / FrmReport.Grid.TextMatrix(mrow, 13), "#################0.00")
        End If
        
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
                'FrmReport.Grid.CellBackColor = &H80000003
                'FrmReport.Grid.CellFontBold = True
                FrmReport.Grid.CellAlignment = flexAlignLeftBottom
                FrmReport.Grid.CellAlignment = flexAlignLeftCenter
                FrmReport.Grid.CellAlignment = flexAlignLeftTop
            Next
        Next
    End If
    rsstock.Close
    MsgBox "Report generated", vbOKOnly + vbInformation
    Dim mCaption As String
    
'    If Opt110.Value = True Then
'        mCaption = "0 to 110000 "
'    ElseIf Opt210.Value = True Then
'        mCaption = "110001 to 210000 "
'    ElseIf Opt310.Value = True Then
'        mCaption = "Above 210000 "
''    ElseIf Opt410.Value = True Then
''        mCaption = "310001 to 410000 "
'    ElseIf Opt899.Value = True Then
'        mCaption = "Up to 8.99"
'    ElseIf Opt5999.Value = True Then
'        mCaption = "Up to 59.99"
'    ElseIf OptAbove5999.Value = True Then
'        mCaption = "Above 59.99"
''    ElseIf OptMax.Value = True Then
''        mCaption = "Above 410001 "
'    End If
Dim mGrpName1 As String
mGrpName1 = findvalue("Select Top 1 Grp from TmpStkVal")
    
    If InStr(1, mstore, "110002") <> 0 Then
        If OptBuyToSell.Value = True Then
            mCaption = mGrpName1 + " BUY TO SELL"
        Else
            mCaption = mGrpName1 + " SELL TO BUY"
        End If
    Else
        mCaption = "Stock valuation FIFO"
    End If
    FrmReport.Caption = mCaption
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
'    If Opt1Above.Value = True Then
'        FrmReport.Grid.ColWidth(5) = 0
'        FrmReport.Grid.ColWidth(6) = 0
'        FrmReport.Grid.ColWidth(7) = 0
'        FrmReport.Grid.ColWidth(8) = 0
'        FrmReport.Grid.ColWidth(11) = 0
'    Else
        'FrmReport.Grid.ColWidth(5) = 0
        If ChkSPrice.Value = 1 Then
            FrmReport.Grid.ColWidth(6) = 1000
        Else
            FrmReport.Grid.ColWidth(6) = 0
        End If
        If ChkBuyPrice.Value = 1 Then
            FrmReport.Grid.ColWidth(8) = 900
        Else
            FrmReport.Grid.ColWidth(8) = 0
        End If
        FrmReport.Grid.ColWidth(7) = 0
        FrmReport.Grid.ColWidth(5) = 0
   ' End If
    FrmReport.Grid.ColWidth(9) = 1000
    FrmReport.Grid.ColWidth(10) = 0
    FrmReport.Grid.ColWidth(11) = 0
    FrmReport.Grid.ColWidth(12) = 1000
    FrmReport.Grid.ColWidth(14) = 0
    FrmReport.Grid.ColWidth(15) = 1000
    FrmReport.Grid.ColWidth(13) = 1200
    FrmReport.Grid.ColWidth(1) = 1200
    FrmReport.Grid.ColWidth(2) = 2000
    FrmReport.Grid.ColWidth(3) = 3000
    FrmReport.Grid.ColWidth(12) = 1400
    If chkSymbol.Value = 1 Then
        FrmReport.Grid.ColWidth(4) = 3000
        FrmReport.Grid.ColWidth(3) = 1000
    Else
        FrmReport.Grid.ColWidth(3) = 3000
        FrmReport.Grid.ColWidth(4) = 1000
    End If
    FrmReport.Grid.ColWidth(18) = 0
    On Error Resume Next
    FrmReport.Height = Screen.Height
    FrmReport.Width = Screen.Width
    FrmReport.Grid.Height = FrmReport.Height - 1500
    FrmReport.Grid.Width = FrmReport.Width - 500
    FrmReport.Grid.Rows = mrow + 1
    FrmReport.Command1.Top = FrmReport.Grid.Height + 100
    FrmReport.Command2.Top = FrmReport.Grid.Height + 100
    FrmReport.Grid.TextMatrix(0, 16) = "(%)"
    FrmReport.Grid.TextMatrix(0, 17) = "P/L"
   ' FrmReport.Grid.TextMatrix(0, 18) = "Expiry"
    If Opt1Above.Value = True Then
        FrmReport.Grid.ColWidth(11) = 0
    End If
    FrmReport.Show
   'cnnData.Close
   'Unload Me
End Function
Private Function reportgenerate1()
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
    
    If chkSymbol.Value = 1 Then
        FrmReport.Grid.TextMatrix(0, 4) = "Company Name"
        FrmReport.Grid.TextMatrix(0, 3) = "Symbol"
        FrmReport.Grid.ColWidth(4) = 3000
        FrmReport.Grid.ColWidth(3) = 1000
    Else
        FrmReport.Grid.TextMatrix(0, 3) = "Company Name"
        FrmReport.Grid.TextMatrix(0, 4) = "Symbol"
    End If
    
    FrmReport.Grid.TextMatrix(0, 5) = "S.(%)"
    FrmReport.Grid.TextMatrix(0, 6) = "S. Price"
    FrmReport.Grid.TextMatrix(0, 7) = "Buy (%)"
    FrmReport.Grid.TextMatrix(0, 8) = "Buy Price"
    FrmReport.Grid.TextMatrix(0, 9) = "Qty"
    FrmReport.Grid.TextMatrix(0, 10) = "S. Qty"
    
    FrmReport.Grid.TextMatrix(0, 11) = "Fifo "
    
    
    FrmReport.Grid.TextMatrix(0, 12) = "FIFO Rate"
    FrmReport.Grid.TextMatrix(0, 13) = "FIFO Value"
    FrmReport.Grid.TextMatrix(0, 14) = "Low"
    FrmReport.Grid.TextMatrix(0, 15) = "Close"
    
    FrmReport.Grid.Cols = 20
    
    
    FrmReport.Grid.ColWidth(0) = 0
    FrmReport.Grid.ColWidth(1) = 800
    FrmReport.Grid.ColWidth(2) = 1500
    FrmReport.Grid.ColWidth(9) = 1000
    FrmReport.Grid.ColWidth(10) = 1000
    FrmReport.Grid.ColWidth(12) = 800
    FrmReport.Grid.ColWidth(14) = 0
    FrmReport.Grid.ColWidth(15) = 1000
    FrmReport.Grid.ColWidth(16) = 900
    FrmReport.Grid.ColWidth(13) = 1200
   
    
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
                    & " Qty Money,FifoRate Money ,FifoValue Money,Low Money,Clos Money,Per Money,Div Money,Expiry varchar(100))"
          cnnData.Execute mString
          
    msqlstr = "select * into tempstock from (select itemmaster.code," _
            & " Itemmaster.Name as name,isnull(Addon@D.F005,'') as Expiry, " _
            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0)  as opening, " _
            & " Isnull((select Top 1 CostRate from ItOpen Where Branch ='" + mbranch + "' And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) as OpeningRate, " _
            & " sum(case when stock.docdate>='" + mstdate + "' and qty>0 then qty else 0 end) as receive, " _
            & " abs(sum(case when stock.docdate>='" + mstdate + "' and qty<0 then qty else 0 end)) as issue, " _
            & " Isnull((select Sum(OpQty) from ItOpen Where Branch = '" + mbranch + "'  And Code =itemmaster.Code And Notinstock = 0 And Left(authorise,1)='A'),0) + Isnull(sum(qty),0) as stock " _
            & " from Itemmaster Left Outer Join stock on Stock.Code = itemmaster.code And stock.Branch = '" + mbranch + "' and docdate<='" + meddate + "' and  Stock.store in (" + mstore + ") and notinstock=0 and left(stock.authorise,1)='A'" _
            & " Left Outer Join Addon@D On Stock.Branch = Addon@D.branch and stock.Type=addon@D.Type and Stock.prefix = addon@D.PRefix and Stock.Sno = Addon@D.Sno And Stock.Srl = Addon@D.Srl " _
            & " Where itemmaster.Grp in (" + mgroup + ") and Stock.store in (" + mstore + ") AND isnull(Addon@D.F005,'')='" + txtExpiry.Text + "' " _
            & " group by itemmaster.costrate,stock.code,itemmaster.code,Stock.Branch,itemmaster.name,isnull(F005,'')) as a"

    cnnData.CommandTimeout = 3000
    cnnData.Execute msqlstr
    
    cnnData.CommandTimeout = 3000
    
    msqlstr = "Select * into temppurch from (select stock.type,stock.prefix,stock.srl,stock.sno,stock.subtype,stock.code,stock.qty,stock.rate,stock.NewRate,stock.amt,stock.docdate,stock.touchvalue,stock.TaxAmt,stock.Addtax,stock.Disc,stock.DiscAmt,isnull(F005,'') as Expiry from stock " _
    & " Left Outer Join Addon@D On Stock.Branch = Addon@D.branch and stock.Type=addon@D.Type and Stock.prefix = addon@D.PRefix and Stock.Sno = Addon@D.Sno And Stock.Srl = Addon@D.Srl where  stock.Branch = '" + mbranch + "' and  Stock.store in (" + mstore + ") and stock.code in (Select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA') And stock.docdate<='" + meddate + "' and left(stock.authorise,1)='A' and stock.qty>0 and stock.notinstock=0  AND isnull(Addon@D.F005,'')='" + txtExpiry.Text + "' ) as a"
    cnnData.Execute msqlstr
    
    'cnnData.Execute "Select * into temppurch from (Select yearcode,type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue from stock where code in (select code from itemmaster where grp in (" + mgroup + ")) and subtype in ('RP','IC','IA')  and docdate<='" + meddate + "' and left(authorise,1)='A' and qty> 0 and notinstock=0) as a"
    cnnData.Execute "Create Index TPurch_0 On TempPurch (type,prefix,sno,srl)"
    
   ' cnnData.CommandTimeout = 3000
   ' cnnData.Execute "Select type,prefix,srl,sno,subtype,code,qty,rate,amt,docdate,touchvalue,Left(chlnnumber,3) as CType,substring(chlnnumber,4,8) as CPrefix,substring(chlnnumber,12,5) as CSno,Right(chlnnumber,6) as CSrl Into PStock From Stock Where  stock.Branch = '" + mbranch + "' And stock.docdate<='" + meddate + "'  and   Stock.store in (" + mstore + ") And  Code in (select code from itemmaster  i where grp in (" + mgroup + "))"
   ' cnnData.Execute "Create Index PStock_0 On PStock (Ctype,Cprefix,Csno,Csrl)"
    
    cnnData.Execute "Alter Table Temppurch add PurRate varchar(1)"
    cnnData.Execute "Update TempPurch set PurRate=0"
   ' cnnData.Execute "Update TempPurch set Rate=IsNull((Select top 1 rate from Pstock where Code = TempPurch.Code Order BY Docdate Desc),0),PurRate=1 "
    
    mrow = 5
    
    Dim mIRate As String, mQtyIPX As Double, IPXRate As Double, PurChaseRate As Double, mAddonRate As Double
    Dim OldIpxrate As Double, OldPurchaserate As Double, OldAddonRate As Double
    Dim mExpiry As String
    rsstock.CursorLocation = adUseClient
    'rsstock.Open "Select * from Tempstock Where Code in ('R904021K32') and stock<>0 Order by name", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    mrow = 2
    If OptBuyToSell.Value = True Then
        rsstock.Open "Select * from Tempstock Where stock>0 Order by (select grp from Itemmaster i Where code = tempstock.code) ,Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    Else
        rsstock.Open "Select * from Tempstock Where stock<0 Order by (select grp from Itemmaster i Where code = tempstock.code) ,Code", cnnData, adOpenStatic, adLockReadOnly, adCmdText
    End If
    
    If rsstock.RecordCount > 0 Then
        rsstock.MoveFirst
        Do Until rsstock.EOF
            If rsstock!stock <> 0 Then
                mcode = rsstock!Code
                mname = rsstock!Name
                mExpiry = IIf(IsNull(rsstock!Expiry) = True, "", rsstock!Expiry)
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
                rspurch.Open "Select code,qty,rate,newrate,DiscAmt,amt,purrate,Subtype from Temppurch where code='" + mcode + "'  and Expiry='" + mExpiry + "'  order by  docdate desc,sno desc   ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
             'AddonRate = Val(findvalue("Select IsNull(aVG(NewRate),0) From ItOpen Where Branch = '" + mbranch + "' And code='" + mcode + "' And Notinstock =0 And Left(authorise,1) ='A'"))
            If rspurch.RecordCount > 0 Then
                    rspurch.MoveFirst
                    Do Until rspurch.EOF
                    'Modify by ritesh on 06-Feb-2013 for Care office
                    If (mQtyIPX + mqty + rspurch!Qty) <= rsstock!stock Then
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
                        ElseIf (mQtyIPX + mqty + rspurch!Qty) > rsstock!stock Then
                            If Val(rspurch!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * rspurch!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * rspurch!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!stock - (mqty + mQtyIPX)) * rspurch!Rate) - rspurch!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!stock Then rspurch.MoveLast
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
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!stock Then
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
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Rate) - Rspurch1!DiscAmt, 2)
                                    End If
                                
                                mqty = rsstock!stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!stock Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                End If
                Rspurch1.Close
            End If
            rspurch.Close
            If mqty < rsstock!stock Then
                Rspurch1.CursorLocation = adUseClient
                Rspurch1.Open "Select code,OpQty as qty,oprate as rate,newrate,opvalue as amt,0 as purrate,Subtype from ItOpen where Branch = '" + mbranch + "' And code='" + mcode + "' And OpQty<>0  order by  docdate desc,touchvalue", cnnData, adOpenStatic, adLockReadOnly, adCmdText
                If Rspurch1.RecordCount > 0 Then
                    Rspurch1.MoveFirst
                    Do Until Rspurch1.EOF
                    If (mQtyIPX + mqty + Rspurch1!Qty) <= rsstock!stock Then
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
                        ElseIf (mQtyIPX + mqty + Rspurch1!Qty) > rsstock!stock Then
                            If Val(Rspurch1!Rate) <> 0 Then
                                    If CmbOption.Text = "" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Rate, 2)
                                    ElseIf CmbOption.Text = "Cost Rate" Then
                                        mval = mval + Round((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!NewRate, 2)
                                    Else
                                        mval = mval + Round(((rsstock!stock - (mqty + mQtyIPX)) * Rspurch1!Amt) - Rspurch1!DiscAmt, 2)
                                    End If
                                mqty = rsstock!stock - mQtyIPX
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
                        If mqty + mQtyIPX >= rsstock!stock Then Rspurch1.MoveLast
                        Rspurch1.MoveNext
                    Loop
                End If
             Rspurch1.Close
            End If
           
            If rsstock!stock < 0 Then
                    Dim rsPurch4 As New ADODB.Recordset
                    rsPurch4.CursorLocation = adUseClient
                    rsPurch4.Open "Select Stock.code,Stock.Qty as qty,Stock.rate as rate,Stock.newrate,Stock.Qty*Rate as amt,0 as purrate,Stock.Subtype,F005  from Stock Inner Join Addon@D On Stock.Branch = Addon@D.branch and stock.Type=addon@D.Type and Stock.prefix = addon@D.PRefix and Stock.Sno = Addon@D.Sno And Stock.Srl = Addon@D.Srl  where Stock.Branch = '" + mbranch + "' and F005 = '" + mExpiry + "' And stock.code='" + mcode + "' And  stock.SubType='RS' and stock.Store in ('110002')  order by  stock.docdate desc,stock.sno desc ", cnnData, adOpenStatic, adLockReadOnly, adCmdText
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
                        If Abs(mqty) < Abs(rsstock!stock) Then
                            mqty = mqty + Abs(rsPurch4!Qty)
                            mval = mval + Round(((Abs(mqty) + Abs(mQtyIPX))) * rsPurch4!Rate, 2)
                        Else
                            mqty = Abs(rsPurch4!Qty)
                            mval = mval + Round((mstk - (Abs(mqty) + Abs(mQtyIPX))) * rsPurch4!Rate, 2)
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
            Dim mgrp As String, mSr As String
            mgrp = findvalue("Select GRP from itemmaster where code = '" + mcode + "'")
            Dim mRatecal As String, mQtycal As String, mOldgrp As String
          Dim mValid As String
          Dim mLow As String, mHigh As String, mClose As String
              
              If InStr(1, mstore, "110002") <> 0 Then
                mLow = findvalue("Select Top 1 Low From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' AND EnteredBy='Future' and OptionType='XX' Order By Docdate Desc,ExpDate")
                mHigh = findvalue("Select Top 1 High From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='Future' and OptionType='XX'  Order By Docdate Desc,ExpDate")
                mClose = findvalue("Select Top 1 Closing From BhavCopyFO Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "' AND EnteredBy='Future' and OptionType='XX' Order By Docdate Desc,ExpDate")
              Else
                
                mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='NSC' Order By Docdate Desc")
                mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='NSC' Order By Docdate Desc")
                mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='NSC' Order By Docdate Desc")
                If IsNumeric(mcode) = True Then
                    mLow = findvalue("Select Top 1 Low From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='' Order By Docdate Desc")
                    mHigh = findvalue("Select Top 1 High From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='' Order By Docdate Desc")
                    mClose = findvalue("Select Top 1 Closing From BhavCopy Where ScrCode = '" + mcode + "' And Docdate = '" + Format(EndDate.Value, "DD-MMM-YYYY") + "'  AND EnteredBy='' Order By Docdate Desc")
                End If
              End If
              
                mValid = 0
                If OptLow.Value = True Then
                    If Val(mLow) = 0 Then
                        mValid = 0
                    Else
                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mLow)) / PurChaseRate) * 100, 2)
                    End If
                    
                Else
                    If Val(mClose) <> 0 And Val(PurChaseRate) <> 0 Then
                        mValid = Round(Val((Round(PurChaseRate, 2) - Val(mClose)) / PurChaseRate) * 100, 2)
                    Else
                        mValid = 0
                    End If
                End If
              If Val(mqty) < 0 Then
              Else
                mValid = mValid * -1
              End If
            FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
          Dim mGrpName As String
          
          mGrpName = findvalue("Select name From Itemmaster where code ='" + mgrp + "'")
          Dim mRepVal As String
          mRepVal = "False"
          'mval = mqty * PurChaseRate
          
          If Val(mValid) <= 0 Then
                   mRepVal = "False"
                   If Opt0Less.Value = True Then
                      If Val(mValid) <= 0 Then
                            mString = "Insert into TmpStkVal  values ('0 AND LESS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                            & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0,'" + mExpiry + "' )"
                            cnnData.Execute mString
                      End If
                  End If
                    
          Else
                    '8.99
                    mRepVal = "True"
                   
                      If Opt1Above.Value = True Then
                        If Val(mValid) > 0 Then
                              mString = "Insert into TmpStkVal  values ('0.01 AND PLUS','" + mGrpName + "','" + mcode + "','" + mname + "',0," & Round((mval - 20000), 0) & "," _
                            & "" & Round(mqty, 2) & "," & Round(PurChaseRate, 2) & "," & Round(mval, 2) & "," & Val(mLow) & "," & Val(mClose) & "," & mValid & ",0,'" + mExpiry + "' )"
                            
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
        cnnData.Execute "Alter Table TmpStkVal Add Profit Money"
        
        cnnData.Execute "Update TmpStkVal Set BuyPrice = Round(FifoRate-(fifoRate*" & Val(txtBPer.Text) & "/100),0) Where Qty>0 "
        cnnData.Execute "Update TmpStkVal Set BuyPer = Round(" & Val(txtBPer.Text) & ",2)"
        cnnData.Execute "Update TmpStkVal Set SPer = Round(" & Val(txtSPer.Text) & ",2)"
        cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate+(fifoRate*" & Val(txtSPer.Text) & "/100),0) where Qty>0"
        
        cnnData.Execute "Update TmpStkVal Set BuyPrice = Round(FifoRate+(fifoRate*" & Val(txtBPer.Text) & "/100),0) Where Qty<0 "
        cnnData.Execute "Update TmpStkVal Set BuyPer = Round(" & Val(txtBPer.Text) & ",2)"
        cnnData.Execute "Update TmpStkVal Set SPer = Round(" & Val(txtSPer.Text) & ",2)"
        cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate-(fifoRate*" & Val(txtSPer.Text) & "/100),0) where Qty<0"
        
        cnnData.Execute "Update TmpStkVal Set Profit = Round((Clos-fifoRate)*Qty,2)"
        
        
'        If Opt1Above.Value = True Then
'            cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate+(fifoRate*3/100),0)"
'        Else
'            If Val(txtSPer.Text) <> 0 Then
'                cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate+(fifoRate*" & Val(txtSPer.Text) & "/100),0)"
'            Else
'                cnnData.Execute "Update TmpStkVal Set SPrice = Round(FifoRate+(fifoRate*3/100),0)"
'            End If
'        End If
'
'        mRepVal = mString
'        If Opt110.Value = False And Opt210.Value = False And Opt310.Value = False Then
'                 '   mString = " Select Row_number() Over( Order By Per) as SrNo,Grp,Name,Code,Sprice," _
'                '            & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per from  TmpStkVal Order BY Grp,Per "
'        Else
'            If InStr(1, CmbGroup.Text, "A-1 3% Long I") <> 0 Then
'                mString = " Select RepName,Row_number() Over(Order By repname,Per Desc) as SrNo,Grp,Name,Code,Sprice," _
'                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per from  TmpStkVal Order BY RepName,Grp,Per desc"
'            ElseIf InStr(1, CmbGroup.Text, "A T N A") <> 0 Then
'                mString = " Select RepName,Row_number() Over( Order By repname,Per Desc) as SrNo,Grp,Name,Code,Sprice," _
'                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per from  TmpStkVal Order BY RepName,Grp,Per desc"
'            Else
'                mString = " Select RepName,Row_number() Over( Order By repname,Per Desc) as SrNo,Grp,Name,Code,Sprice," _
'                            & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per from  TmpStkVal Order BY RepName,Grp,Per Desc "
'            End If
'        End If

        'If Opt5999.Value = False And OptAbove5999.Value = False Then
        
        
        
        
        If chkSymbol.Value = 1 Then
            If Opt1Above.Value = False Then
                  mString = " Select Row_Number() Over (Order By Per Desc)  as SrNo,Grp,Code,Name,Sper,Sprice,BuyPer,BuyPrice," _
                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per,Expiry from  TmpStkVal Order BY Per Desc"
            Else
                mString = " Select Row_Number() Over (Order By Per)  as SrNo,Grp,Name,Code,Sper,Sprice,BuyPer,BuyPrice," _
                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per,Expiry from  TmpStkVal Order BY Per  "
            End If
        
        Else
            If Opt1Above.Value = False Then
                  mString = " Select Row_Number() Over (Order By Per Desc)  as SrNo,Grp,Name,Code,Sper,Sprice,BuyPer,BuyPrice," _
                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per,Expiry from  TmpStkVal Order BY Per Desc"
            Else
                mString = " Select Row_Number() Over (Order By Per)  as SrNo,Grp,Name,Code,Sper,Sprice,BuyPer,BuyPrice," _
                        & " Qty,Qty-1 as SQty,FifoRate,FifoValue,Low,Clos,Per,Expiry from  TmpStkVal Order BY Per  "
            End If
        End If
        Dim mRs As New ADODB.Recordset
        
        mRs.Open mString, cnnData, adOpenDynamic, adLockOptimistic
        mrow = 1
        FrmReport.Grid.Rows = 2
        FrmReport.Grid.Cols = 16
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        For n = 1 To FrmReport.Grid.Cols - 1
            FrmReport.Grid.CellFontBold = True
            FrmReport.Grid.CellBackColor = &H80000003
        Next
        Dim mRepName1 As String
        'mRow = mRow + 1
        
        If OptBuyToSell.Value = True Then
            FrmReport.Grid.TextMatrix(mrow, 1) = findvalue("Select top 1 repname from tmpstkval")
        Else
            FrmReport.Grid.TextMatrix(mrow, 1) = findvalue("Select top 1 repname from tmpstkval")
        End If
        If Dir(App.Path + "\Price.Inf") <> "" Then
'                FrmReport.Grid.TextMatrix(mrow, 11) = ""
'                FrmReport.Grid.TextMatrix(mrow, 12) = ""
'                FrmReport.Grid.TextMatrix(mrow, 6) = ""
'                FrmReport.Grid.TextMatrix(mrow, 8) = ""
'                FrmReport.Grid.TextMatrix(mrow, 7) = ""
'                FrmReport.Grid.TextMatrix(mrow, 5) = ""
        Else
            If Opt1Above.Value = False Then
                FrmReport.Grid.TextMatrix(mrow, 11) = CStr(Val(txtSPer.Text)) + " % S "
                If ChkSPrice.Value = 1 Then
                    FrmReport.Grid.TextMatrix(mrow, 6) = CStr(Val(txtSPer.Text)) + " % S "
                End If
                If ChkBuyPrice.Value = 1 Then
                    FrmReport.Grid.TextMatrix(mrow, 8) = CStr(Val(txtBPer.Text)) + " % B "
                End If
            Else
                FrmReport.Grid.TextMatrix(mrow, 11) = CStr(Val(txtSPer.Text)) + " % S "
                If ChkSPrice.Value = 1 Then
                    FrmReport.Grid.TextMatrix(mrow, 6) = CStr(Val(txtSPer.Text)) + " % S "
                End If
                If ChkBuyPrice.Value = 1 Then
                    FrmReport.Grid.TextMatrix(mrow, 8) = CStr(Val(txtBPer.Text)) + " % B "
                End If
            End If
        End If
                    For n = 1 To FrmReport.Grid.Cols - 1
                        FrmReport.Grid.Col = n
                        FrmReport.Grid.Row = mrow
                        FrmReport.Grid.CellBackColor = &H80000003
                        FrmReport.Grid.CellFontBold = True
                    Next
                    mrow = mrow + 1
                    FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
        Dim mSprice As Double
        mSprice = 0
         Dim mTotalPL As Double
         mTotalPL = 0
        If mRs.EOF <> True Then
            Do While mRs.EOF <> True
'                If mRepName1 = "" Then
'                    FrmReport.Grid.TextMatrix(mRow, 1) = mRs.Fields(1)
'                    For n = 1 To FrmReport.Grid.Cols - 1
'                        FrmReport.Grid.Col = n
'                        FrmReport.Grid.Row = mRow
'                        FrmReport.Grid.CellBackColor = &H80000003
'                        FrmReport.Grid.CellFontBold = True
'                    Next
'                    mRow = mRow + 1
'                    FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
'                End If
'                If mRepName1 <> "" And mRepName1 <> mRs.Fields(1) Then
'                    FrmReport.Grid.TextMatrix(mRow, 10) = Format(Val(findvalue("Select isnull(sum(Fifovalue),0) From tmpStkval Where RepName ='" + mRepName1 + "'")), "#################0.00")
'                    For n = 1 To FrmReport.Grid.Cols - 1
'                        FrmReport.Grid.Col = n
'                        FrmReport.Grid.Row = mRow
'                        FrmReport.Grid.CellBackColor = &H80000003
'                        FrmReport.Grid.CellFontBold = True
'                    Next
'
'                    mRow = mRow + 1
'                    FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
'                    FrmReport.Grid.TextMatrix(mRow, 1) = mRs.Fields(1)
'                    For n = 1 To FrmReport.Grid.Cols - 1
'                        FrmReport.Grid.Col = n
'                        FrmReport.Grid.Row = mRow
'                        FrmReport.Grid.CellBackColor = &H80000003
'                        FrmReport.Grid.CellFontBold = True
'                    Next
'                    mRow = mRow + 1
'                    FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
'                    FrmReport.Grid.TextMatrix(mRow, 1) = mRs.Fields(0)
'                    FrmReport.Grid.TextMatrix(mRow, 2) = mRs.Fields(1)
'                    FrmReport.Grid.TextMatrix(mRow, 3) = mRs.Fields(2)
'                    FrmReport.Grid.TextMatrix(mRow, 4) = mRs.Fields(3)
'                    FrmReport.Grid.Col = 4
'                    FrmReport.Grid.Row = mRow
'                    FrmReport.Grid.WordWrap = True
'                    FrmReport.Grid.TextMatrix(mRow, 5) = mRs.Fields(4)
'                    FrmReport.Grid.TextMatrix(mRow, 6) = mRs.Fields(5)
'                    FrmReport.Grid.TextMatrix(mRow, 7) = mRs.Fields(6)
'                    FrmReport.Grid.TextMatrix(mRow, 8) = mRs.Fields(7)
'                    FrmReport.Grid.TextMatrix(mRow, 9) = mRs.Fields(8)
'                    FrmReport.Grid.TextMatrix(mRow, 10) = mRs.Fields(9)
'                    FrmReport.Grid.TextMatrix(mRow, 11) = mRs.Fields(10)
'                    FrmReport.Grid.TextMatrix(mRow, 12) = mRs.Fields(11)
'                    'FrmReport.Grid.TextMatrix(mRow, 13) = mRs.Fields(12)
'                Else
                    FrmReport.Grid.TextMatrix(mrow, 1) = mRs.Fields(0)
                    FrmReport.Grid.TextMatrix(mrow, 2) = mRs.Fields(1)
                    Dim mPCode As String
                    mPCode = mRs!Code
                    If chkSymbol.Value = 1 Then
                        FrmReport.Grid.TextMatrix(mrow, 3) = mRs!Code  'CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                        FrmReport.Grid.TextMatrix(mrow, 4) = CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                    Else
                        FrmReport.Grid.TextMatrix(mrow, 4) = mRs!Code
                        FrmReport.Grid.TextMatrix(mrow, 3) = CStr(findvalue("Select isnull(F013,'') From Addon@P Where Code = '" + mPCode + "'"))
                    End If
                    FrmReport.Grid.Col = 4
                    FrmReport.Grid.Row = mrow
                    FrmReport.Grid.WordWrap = True
                    
                    FrmReport.Grid.TextMatrix(mrow, 5) = mRs.Fields(4)
                    FrmReport.Grid.TextMatrix(mrow, 6) = mRs.Fields(5)
                    FrmReport.Grid.TextMatrix(mrow, 7) = mRs.Fields(6)
                    FrmReport.Grid.TextMatrix(mrow, 8) = IIf(IsNull(mRs.Fields(7)) = True, "", mRs.Fields(7))
                    FrmReport.Grid.TextMatrix(mrow, 9) = mRs.Fields(8)
                    FrmReport.Grid.TextMatrix(mrow, 10) = mRs.Fields(9)
                    
                    'FrmReport.Grid.TextMatrix(mrow, 11) = Val(mRs.Fields(10)) + Round(Val(mRs.Fields(10)) * 3 / 100, 2)
                    FrmReport.Grid.TextMatrix(mrow, 11) = Val(mRs.Fields(10)) + Round(Val(mRs.Fields(10)) * Val(txtSPer.Text) / 100, 2)
                    FrmReport.Grid.TextMatrix(mrow, 12) = mRs.Fields(10)
                    FrmReport.Grid.TextMatrix(mrow, 13) = mRs.Fields(11)
                    FrmReport.Grid.TextMatrix(mrow, 14) = mRs.Fields(12)
                    FrmReport.Grid.TextMatrix(mrow, 15) = mRs.Fields(13)
                   ' FrmReport.Grid.Cols = 18
                   FrmReport.Grid.Cols = 20
                    FrmReport.Grid.TextMatrix(mrow, 16) = mRs.Fields(14)
                    If mRs!Qty < 0 Then
                        FrmReport.Grid.TextMatrix(mrow, 17) = Round((Val(FrmReport.Grid.TextMatrix(mrow, 12)) - Val(FrmReport.Grid.TextMatrix(mrow, 15))) * Abs(Val(FrmReport.Grid.TextMatrix(mrow, 9))), 2)
                    Else
                        FrmReport.Grid.TextMatrix(mrow, 17) = Round((Val(FrmReport.Grid.TextMatrix(mrow, 15)) - Val(FrmReport.Grid.TextMatrix(mrow, 12))) * Abs(Val(FrmReport.Grid.TextMatrix(mrow, 9))), 2)
                    End If
                    FrmReport.Grid.TextMatrix(mrow, 18) = mRs!Expiry
                    FrmReport.Grid.TextMatrix(mrow, 19) = Val(findvalue("Select Top 1 isnull(rate,0) From Stock Where SubType='RP' and Code = '" + mPCode + "' and Qty>0 and Docdate<='" + Format(EndDate.Value, "DD-MMM-YYYY") + "' Order by Docdate Desc"))
                    
                    
                    mTotalPL = mTotalPL + Val(FrmReport.Grid.TextMatrix(mrow, 17))
                'End If
                mRepName1 = mRs.Fields(1)
                'mRepName1 = findvalue("Select Top 1 RepName from Tmpstkval")
                FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                mrow = mrow + 1
                mRs.MoveNext
            Loop
        Else
            FrmReport.Grid.Clear
        End If
        mRs.Close
        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
         FrmReport.Grid.Cols = 20
'        'mRow = FrmReport.Grid.Rows + 1
'        FrmReport.Grid.TextMatrix(mRow, 9) = Format(Val(findvalue("Select isnull(sum(Fifovalue),0) From tmpStkval Where RepName ='" + mRepName1 + "'")), "#################0.00")
'        For n = 1 To FrmReport.Grid.Cols - 1
'                   FrmReport.Grid.Col = n
'                   FrmReport.Grid.Row = mRow
'                   FrmReport.Grid.CellBackColor = &H80000003
'                   FrmReport.Grid.CellFontBold = True
'        Next
'
'
'        mRow = mRow + 1
'        FrmReport.Grid.Rows = FrmReport.Grid.Rows + 1
                    
        FrmReport.Grid.TextMatrix(mrow, 1) = "TOTAL"
        FrmReport.Grid.TextMatrix(mrow, 13) = Format(Val(findvalue("Select isnull(sum(Case When Fifovalue<0 then Fifovalue*-1 else Fifovalue End),0) From tmpStkval")), "#################0.00")
        FrmReport.Grid.TextMatrix(mrow, 17) = Format(mTotalPL, "#################0.00")
        If mTotalPL <> 0 Then
        FrmReport.Grid.TextMatrix(mrow, 16) = Format(mTotalPL * 100 / FrmReport.Grid.TextMatrix(mrow, 13), "#################0.00")
        End If
        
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
                'FrmReport.Grid.CellBackColor = &H80000003
                'FrmReport.Grid.CellFontBold = True
                FrmReport.Grid.CellAlignment = flexAlignLeftBottom
                FrmReport.Grid.CellAlignment = flexAlignLeftCenter
                FrmReport.Grid.CellAlignment = flexAlignLeftTop
            Next
        Next
    End If
    rsstock.Close
    MsgBox "Report generated", vbOKOnly + vbInformation
    Dim mCaption As String
    
'    If Opt110.Value = True Then
'        mCaption = "0 to 110000 "
'    ElseIf Opt210.Value = True Then
'        mCaption = "110001 to 210000 "
'    ElseIf Opt310.Value = True Then
'        mCaption = "Above 210000 "
''    ElseIf Opt410.Value = True Then
''        mCaption = "310001 to 410000 "
'    ElseIf Opt899.Value = True Then
'        mCaption = "Up to 8.99"
'    ElseIf Opt5999.Value = True Then
'        mCaption = "Up to 59.99"
'    ElseIf OptAbove5999.Value = True Then
'        mCaption = "Above 59.99"
''    ElseIf OptMax.Value = True Then
''        mCaption = "Above 410001 "
'    End If
    mCaption = mGrpName
    If Opt0Less.Value = True Then
        mCaption = mCaption + " Less "
    Else
        mCaption = mCaption + " Plus "
    End If
    FrmReport.Caption = mCaption
    'StatusBar1.Panels(1).Text = "Please wait....."
    
    Dim mW As String
    
    mW = findvalue("Select Top 1 isnull(LEN(name),0) from TmpStkVal Order by LEN(name) desc")
    If mW = "0" Then mW = 25
    
    FrmReport.Grid.Col = 2
    FrmReport.Grid.Row = 1
    ' If Opt1Above.Value = True Then
'        FrmReport.Grid.ColWidth(5) = 0
'        FrmReport.Grid.ColWidth(6) = 0
'        FrmReport.Grid.ColWidth(7) = 0
'        FrmReport.Grid.ColWidth(8) = 0
'        FrmReport.Grid.ColWidth(11) = 0
'    Else
        'FrmReport.Grid.ColWidth(5) = 0
        If ChkSPrice.Value = 1 Then
            FrmReport.Grid.ColWidth(6) = 1000
        Else
            FrmReport.Grid.ColWidth(6) = 0
        End If
        If ChkBuyPrice.Value = 1 Then
            FrmReport.Grid.ColWidth(8) = 900
        Else
            FrmReport.Grid.ColWidth(8) = 0
        End If
        FrmReport.Grid.ColWidth(7) = 0
        FrmReport.Grid.ColWidth(5) = 0
   ' End If
    FrmReport.Grid.ColWidth(18) = 0
    FrmReport.Grid.ColWidth(19) = 1000
    FrmReport.Grid.ColWidth(11) = 0
    On Error Resume Next
    FrmReport.Height = Screen.Height
    FrmReport.Width = Screen.Width
    FrmReport.Grid.Height = FrmReport.Height - 1500
    FrmReport.Grid.Width = FrmReport.Width - 500
    FrmReport.Grid.Rows = mrow + 1
    FrmReport.Command1.Top = FrmReport.Grid.Height + 100
    FrmReport.Command2.Top = FrmReport.Grid.Height + 100
    FrmReport.Grid.TextMatrix(0, 16) = "(%)"
    FrmReport.Grid.TextMatrix(0, 17) = "P/L"
    FrmReport.Grid.TextMatrix(0, 18) = "Expiry"
    FrmReport.Grid.TextMatrix(0, 19) = "Last Buy Price"
    
    
    'frm
    If Opt1Above.Value = True Then
        FrmReport.Grid.ColWidth(11) = 0
    End If
    FrmReport.Show


End Function

Private Sub gridstore_Click()
    gridstore.Row = gridstore.RowSel
    gridstore.Col = 0
    If gridstore.CellPicture.Type = 0 Then
        Set gridstore.CellPicture = ImageSelect.Picture
    Else
        Set gridstore.CellPicture = LoadPicture()
    End If
End Sub

Private Sub Opt0Less_Click()
    If Opt0Less.Value = True Then
        lblsprice.Visible = True
        lblbuyprice.Visible = True
        txtSPer.Visible = True
        txtBPer.Visible = True
    End If
    If Dir(App.Path + "\Price.Inf") <> "" Then
        PicPrice.Visible = False
    Else
        PicPrice.Visible = True
        
    End If
 
End Sub

Private Sub Opt1Above_Click()
    If Opt1Above.Value = True Then
        lblsprice.Visible = True
        lblbuyprice.Visible = True
        txtSPer.Visible = True
        txtBPer.Visible = True
    End If
    If Dir(App.Path + "\Price.Inf") <> "" Then
        PicPrice.Visible = False
    Else
        PicPrice.Visible = True
        
    End If
 
End Sub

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
