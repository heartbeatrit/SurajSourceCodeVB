VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmOtherDed 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Other Deduction Update From Excel File"
   ClientHeight    =   8445
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   13980
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8445
   ScaleWidth      =   13980
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtExcelFile 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3960
      TabIndex        =   4
      ToolTipText     =   "Click here to fetch excel file"
      Top             =   240
      Width           =   4935
   End
   Begin VB.ComboBox dbcYr 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmOtherDed.frx":0000
      Left            =   1425
      List            =   "FrmOtherDed.frx":0070
      TabIndex        =   1
      Text            =   "Combo1"
      Top             =   720
      Width           =   1095
   End
   Begin VB.ComboBox dbcMonth 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      ItemData        =   "FrmOtherDed.frx":014C
      Left            =   1455
      List            =   "FrmOtherDed.frx":0174
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   795
   End
   Begin MSComDlg.CommonDialog cmdlExcel 
      Left            =   5280
      Top             =   8040
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Select Excel (xls) file "
      FileName        =   "*.xls"
      Filter          =   "*.xls"
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   6975
      Left            =   360
      TabIndex        =   6
      Top             =   1320
      Width           =   13455
      _ExtentX        =   23733
      _ExtentY        =   12303
      _Version        =   393216
      BackColor       =   16777215
      RowHeightMin    =   350
      BackColorFixed  =   15919837
      BackColorBkg    =   15919837
      GridColorFixed  =   0
      GridLinesFixed  =   1
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   12000
      TabIndex        =   7
      Top             =   240
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmOtherDed.frx":01B4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   3869086
   End
   Begin XButtons.XButton cmdRefresh 
      Height          =   465
      Left            =   9000
      TabIndex        =   8
      ToolTipText     =   "click (of F5) to Refresh Calculations after Selecting Employee "
      Top             =   240
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Update"
      Picture         =   "FrmOtherDed.frx":0706
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Reference Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   3869086
   End
   Begin ComctlLib.ProgressBar PB 
      Height          =   255
      Left            =   2760
      TabIndex        =   9
      Top             =   840
      Width           =   6135
      _ExtentX        =   10821
      _ExtentY        =   450
      _Version        =   327682
      Appearance      =   0
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Select File  "
      BeginProperty Font 
         Name            =   "Trebuchet MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2760
      TabIndex        =   5
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Year"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   31
      Left            =   360
      TabIndex        =   3
      Top             =   720
      Width           =   435
   End
   Begin VB.Label lblmonthly 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Month"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   0
      Left            =   375
      TabIndex        =   2
      Top             =   240
      Width           =   585
   End
End
Attribute VB_Name = "FrmOtherDed"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public mrs As New ADODB.Recordset
Dim oExcel As Excel.Application
Dim oBook As WorkBook
Dim oSheet As Worksheet

Private Sub CmdGenerate_Click()
    Dim mPath As String
    mPath = txtExcelFile.Text
End Sub

Private Sub cmdRefresh_Click()
    
    Dim mRows As Integer, mcol As Integer
    Set oExcel = CreateObject("Excel.Application")
    If txtExcelFile.Text <> "" Then
        Set oBook = oExcel.Workbooks.Open(txtExcelFile.Text)
    Else
        MsgBox " Please Select FilePath ", vbOKOnly
        oExcel.Quit
        Exit Sub
    End If
    Set oSheet = oExcel.Sheets(1)
    mRows = 2
    Dim x As Integer
    While oSheet.Rows.Cells(mRows, 1).Value <> ""
        x = x + 1
    mRows = mRows + 1
    Wend
    mRows = 3
    PB.Max = x
    PB.Value = 0
    Dim msql As String
    msql = "Select name from Sysobjects where name ='TOtherDed'"
    mrs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mrs.EOF <> True Then
        If mrs.Fields(0) <> "" Then
            Xmain.gsDbDbf.Execute "Delete From TOtherDed"
        End If
    Else
        Xmain.gsDbDbf.Execute "Select * into TOtherDed From OtherDed Where 1 =2 "
    End If
    mrs.Close
    
    While oSheet.Rows.Cells(mRows, 1).Value <> ""
        PB.Value = PB.Value + 1
        If FindValue("Select isnull(EMpid,'') From OtherDed Where Empid='" + CStr(oSheet.Rows.Cells(mRows, 1)) + "' and Mon='" + dbcMonth.Text + "' and Year='" + dbcYr.Text + "'") <> "" Then
            Xmain.gsDbDbf.Execute "Delete From OtherDed Where Empid='" + CStr(oSheet.Rows.Cells(mRows, 1)) + "' and Mon='" + dbcMonth.Text + "' and Year='" + dbcYr.Text + "'"
        End If
        Dim mstr As String
        mstr = "insert into TOtherDed Values ('HO0000','" + dbcMonth.Text + "','" + dbcYr.Text + "','" + CStr(oSheet.Rows.Cells(mRows, 1)) + "'," & Val(oSheet.Rows.Cells(mRows, 3)) & ")"
        Xmain.gsDbDbf.Execute mstr
        mRows = mRows + 1
    Wend
    MsgBox "Updated Successfully"
  '  Dim mrs As New ADODB.Recordset
    mstr = "Select Empid,(Select Name From Employee Where Empid=TOtherDed.EMpid) as Name,Food From TOtherDed"
    mrs.Open mstr, Xmain.gsDbDbf, adOpenKeyset, adLockOptimistic
    If mrs.EOF <> True Then
        Set GridData.DataSource = mrs
    End If
    mrs.Close
    GridData.ColWidth(0) = 0
End Sub

Private Sub cmdSave_Click()
Dim rsFind As New ADODB.Recordset
Dim msql As String
    msql = "Select count(*) from TOtherDed"
    mrs.Open msql, Xmain.gsDbDbf, adOpenKeyset, adLockReadOnly
    If mrs.EOF <> True Then
        Xmain.gsDbDbf.Execute "insert into OtherDed Select * from TOtherDed"
    Else
    End If
    mrs.Close
    MsgBox "Saved Successfully", vbOKOnly + vbInformation
    GridData.Clear
    GridData.Rows = 2
End Sub

Private Sub Form_Load()
    Me.Top = 500
 Dim rsFind As New ADODB.Recordset
        If FindValue("SELECT Distinct isnull(Table_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'OtherDed' ") = "" Then
              Xmain.gsDbDbf.Execute "Create Table OtherDed (Branch varchar(6),Mon varchar(10),Year varchar(10),Empid varchar(10),Food Money)"
        End If
End Sub

Private Sub txtExcelFile_Click()
   With cmdlExcel
        .InitDir = App.Path
        .ShowOpen
        txtExcelFile.Text = cmdlExcel.FileName
    End With
End Sub
