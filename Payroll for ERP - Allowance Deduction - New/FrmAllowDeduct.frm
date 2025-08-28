VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmAllowDeduct 
   BackColor       =   &H0085FAF1&
   Caption         =   "Employee Allowance Deduction Charges Setup"
   ClientHeight    =   7665
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12000
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   7665
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdImportFrom 
      Caption         =   "Import From"
      Height          =   375
      Left            =   360
      TabIndex        =   7
      Top             =   840
      Width           =   1455
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   5895
      Left            =   360
      TabIndex        =   6
      Top             =   1560
      Width           =   11295
      _ExtentX        =   19923
      _ExtentY        =   10398
      _Version        =   393216
      Cols            =   16
      FixedCols       =   0
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      Appearance      =   0
      FormatString    =   $"FrmAllowDeduct.frx":0000
      _NumberOfBands  =   1
      _Band(0).Cols   =   16
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H0029C2A8&
      Caption         =   "Type"
      ForeColor       =   &H80000008&
      Height          =   1095
      Left            =   9960
      TabIndex        =   3
      Top             =   120
      Width           =   1695
      Begin VB.OptionButton OptDeduct 
         BackColor       =   &H0029C2A8&
         Caption         =   "Deduct"
         Height          =   240
         Left            =   480
         TabIndex        =   5
         Top             =   720
         Width           =   975
      End
      Begin VB.OptionButton optAllow 
         BackColor       =   &H0029C2A8&
         Caption         =   "Allow"
         Height          =   240
         Left            =   480
         TabIndex        =   4
         Top             =   360
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin VB.ComboBox cmbCategory 
      Height          =   360
      Left            =   2160
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   840
      Width           =   6495
   End
   Begin VB.ComboBox cmbEmp 
      Height          =   360
      Left            =   2160
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   240
      Width           =   6495
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Employee"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   2055
   End
End
Attribute VB_Name = "FrmAllowDeduct"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim rsData As New ADODB.Recordset, mEmpId As String
    
Private Sub cmbEmp_Click()
    If cmbEmp.ListIndex = -1 Then Exit Sub
    mEmpId = cmbEmp.ItemData(cmbEmp.ListIndex)
    If mEmpId = "" Then Exit Sub
    
    Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
    
    'Fld  | Description | Equation | Amt | Current Value | Consider |  ESIC | PF | FPF | PT | TDS  | LWF  |  MISC Use | Type |  Code | Print
    GridRefresh
End Sub

Private Sub cmdImportFrom_Click()
    If CmbCategory.ListIndex = -1 Then Exit Sub
    Dim mCatg As String
    mCatg = Left(CmbCategory.ItemData(CmbCategory.ListIndex), 6)
End Sub
    
Private Sub Form_Activate()
    Me.BackColor = 8780529#
    Grid.BackColorFixed = 7995371#
End Sub

Private Sub Form_Load()
    ComboAdd CmbCategory, "Select Category,CateNo from EmpCategory Order by Category", "CateNo"
    ComboAdd cmbEmp, "Select Name,EmpID from Employee order by Name", "EmpID"
End Sub

Private Sub Grid_Click()
    Dim mFld As String, mRow As Integer
    mRow = Grid.RowSel
    mFld = Grid.TextMatrix(mRow, 0)
    If Left(mFld, 1) <> "V" Then Exit Sub
    
    'Fld|Description|Equation|Amt|Current Value|Consider|ESIC|PF|FPF|PT|TDS|LWF  |  MISC Use | Type |  Code | Print
    ' 0       1         2       3      4           5        6  7  8   9  10  11         12      13      14      15
    
    With FrmAllowEdit
        .lblFld.Caption = mFld
        .txtHead.Text = Grid.TextMatrix(mRow, 1)
        .txtEquation.Text = Grid.TextMatrix(mRow, 2)
        .OptAdd.Value = IIf(Grid.TextMatrix(mRow, 3) = "+", True, False)
        .OptNoAction.Value = IIf(Grid.TextMatrix(mRow, 3) <> "+", True, False)
        .txtCurrAmt.Text = Val(Grid.TextMatrix(mRow, 4))
        .chkToConsider.Value = IIf(Grid.TextMatrix(mRow, 5) = "True", 1, 0)
        .chkAppESIC.Value = IIf(Grid.TextMatrix(mRow, 6) = "True", 1, 0)
        .chkAppPF.Value = IIf(Grid.TextMatrix(mRow, 7) = "True", 1, 0)
        .chkAppFPF.Value = IIf(Grid.TextMatrix(mRow, 8) = "True", 1, 0)
        .chkAppPT.Value = IIf(Grid.TextMatrix(mRow, 9) = "True", 1, 0)
        .chkAppTDS.Value = IIf(Grid.TextMatrix(mRow, 10) = "True", 1, 0)
        .chkAppLWF.Value = IIf(Grid.TextMatrix(mRow, 11) = "True", 1, 0)
        'MiscUser     Grid.TextMatrix(mRow,12)
        'Type         Grid.TextMatrix(mRow,12)
        .lblFld.Tag = Grid.TextMatrix(mRow, 14)
        .chkToPrint.Value = IIf(Grid.TextMatrix(mRow, 15) = "True", 1, 0)
        
        .Show vbModal
        If .Tag <> "" Then
            .lblFld.Caption = mFld
            Grid.TextMatrix(mRow, 1) = .txtHead.Text
            Grid.TextMatrix(mRow, 2) = .txtEquation.Text
            Grid.TextMatrix(mRow, 3) = IIf(.OptAdd.Value = False, "", IIf(optAllow.Value = True, "+", "-"))
            Grid.TextMatrix(mRow, 4) = Val(.txtCurrAmt.Text)
            Grid.TextMatrix(mRow, 5) = .chkToConsider.Value
            Grid.TextMatrix(mRow, 6) = .chkAppESIC.Value
            Grid.TextMatrix(mRow, 7) = .chkAppPF.Value
            Grid.TextMatrix(mRow, 8) = .chkAppFPF.Value
            Grid.TextMatrix(mRow, 9) = .chkAppPT.Value
            Grid.TextMatrix(mRow, 10) = .chkAppTDS.Value
            Grid.TextMatrix(mRow, 11) = .chkAppLWF.Value
            'MiscUser     Grid.TextMatrix(mRow,12)
            'Type         Grid.TextMatrix(mRow,12)
            Grid.TextMatrix(mRow, 15) = .chkToPrint.Value
            
            rsData.CursorLocation = adUseClient
            rsData.Open "select  * From Empallowdeduct where Fld='" + mFld + "' And EmpID='" + mEmpId + "' and Type=" + IIf(optAllow.Value = True, "1", "0") + " Order by Fld", Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
            If rsData.EOF = False Then
                '"select  Fld ,Head,Equation,EqAmt,CurrVal,ToConsider,AppESIC,AppPF,AppFPF,AppPT,AppTDS,AppLWF,'' as MISCUse ,Type ,Code ,ToPrint From Empallowdeduct where EmpID='" + mEmpID + "' and Type=" + IIf(optAllow.Value = True, "1", "0") + " Order by Fld", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
                '          0     1      2      3      4       5         6        7     8      9     10     11         12        13   14     15
                rsData!Head = Grid.TextMatrix(mRow, 1)
                rsData!Equation = Grid.TextMatrix(mRow, 2)
                rsData!EqAmt = Grid.TextMatrix(mRow, 3)
                rsData!CurrVal = Val(Grid.TextMatrix(mRow, 4))
                rsData!ToConsider = Grid.TextMatrix(mRow, 5)
                rsData!AppEsic = Grid.TextMatrix(mRow, 6)
                rsData!AppPF = Grid.TextMatrix(mRow, 7)
                rsData!AppFPF = Grid.TextMatrix(mRow, 8)
                rsData!AppPT = Grid.TextMatrix(mRow, 9)
                rsData!AppTDS = Grid.TextMatrix(mRow, 10)
                rsData!AppLWF = Grid.TextMatrix(mRow, 11)
                'MiscUser     Grid.TextMatrix(mRow,12)
                'Type         Grid.TextMatrix(mRow,12)
                rsData!ToPrint = Grid.TextMatrix(mRow, 15)
                rsData.Update
            End If
            rsData.Close
        End If
    End With
    
    Unload FrmAllowEdit
    
    GridRefresh
End Sub

Private Sub GridRefresh()
    Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
    
    'Fld  | Description | Equation | Amt | Current Value | Consider |  ESIC | PF | FPF | PT | TDS  | LWF  |  MISC Use | Type |  Code | Print
    rsData.CursorLocation = adUseClient
    rsData.Open "select  Fld  ,Head,Equation,EqAmt,CurrVal,ToConsider ,AppESIC ,AppPF ,AppFPF ,AppPT ,AppTDS  ,AppLWF  ,'' as MISCUse ,Type ,Code ,ToPrint From Empallowdeduct where EmpID='" + mEmpId + "' and Type=" + IIf(optAllow.Value = True, "1", "0") + " Order by Fld", Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
    If rsData.EOF = False Then
        Set Grid.DataSource = rsData
        Grid.AddItem ""
    End If
    rsData.Close

End Sub

Private Sub optAllow_Click()
    cmbEmp.ListIndex = -1
    Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
End Sub

Private Sub OptDeduct_Click()
    cmbEmp.ListIndex = -1
    Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
End Sub

Private Sub OptDeduct_Validate(Cancel As Boolean)
    cmbEmp.ListIndex = -1
    Grid.Rows = 1: Grid.Rows = 2: Grid.FixedRows = 1
End Sub



