VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form frmNcrList 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Transaction Maintainence Centre"
   ClientHeight    =   8910
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11910
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8910
   ScaleWidth      =   11910
   ShowInTaskbar   =   0   'False
   Begin SSLProd.datecontrol dateto 
      Height          =   375
      Left            =   10080
      TabIndex        =   5
      Top             =   240
      Width           =   1695
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin SSLProd.datecontrol datefrom 
      Height          =   495
      Left            =   7680
      TabIndex        =   4
      Top             =   240
      Width           =   1695
      _ExtentX        =   2778
      _ExtentY        =   556
   End
   Begin VB.ListBox listtrtype 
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
      Height          =   6990
      Left            =   360
      TabIndex        =   3
      Top             =   720
      Width           =   4095
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid griddata 
      Height          =   7050
      Left            =   4560
      TabIndex        =   2
      Top             =   720
      Width           =   7095
      _ExtentX        =   12515
      _ExtentY        =   12435
      _Version        =   393216
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      MergeCells      =   1
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   660
      Left            =   6480
      TabIndex        =   6
      Top             =   8040
      Width           =   870
      _ExtentX        =   1535
      _ExtentY        =   1164
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "frmNCRList.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   527412
   End
   Begin XButtons.XButton CmdExit 
      Height          =   660
      Left            =   7440
      TabIndex        =   8
      Top             =   8040
      Width           =   870
      _ExtentX        =   1535
      _ExtentY        =   1164
      ForeColor       =   0
      Caption         =   "Exit"
      Picture         =   "frmNCRList.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   527412
   End
   Begin XButtons.XButton cmdreferesh 
      Height          =   465
      Left            =   4560
      TabIndex        =   9
      Top             =   120
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Refresh"
      Picture         =   "frmNCRList.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   527412
   End
   Begin XButtons.XButton cmdEdit 
      Height          =   660
      Left            =   5520
      TabIndex        =   10
      Top             =   8040
      Width           =   870
      _ExtentX        =   1535
      _ExtentY        =   1164
      ForeColor       =   0
      Caption         =   "&Edit"
      Picture         =   "frmNCRList.frx":0E86
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   527412
   End
   Begin XButtons.XButton cmdadd 
      Height          =   660
      Left            =   4560
      TabIndex        =   7
      Top             =   8040
      Width           =   870
      _ExtentX        =   1535
      _ExtentY        =   1164
      ForeColor       =   0
      Caption         =   "&Add"
      Picture         =   "frmNCRList.frx":3A20
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   527412
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "To"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9480
      TabIndex        =   1
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Date Range"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6120
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "frmNcrList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mYearCode As String
    Public mentryflag As String
    Public mtrcode As String
    Public mexciseas As Integer
    Dim msqlstr As String
    Dim msubtype As String
    Dim mMainType As String
    Dim mtype As String
    Dim mprefix As String
    Dim msrl As String
    Dim mSno As String
    Dim mRepCode As String
Private Sub cmdadd_Click()
    mtype = Mid(listtrtype.text, 1, InStr(1, listtrtype.text, "-") - 1)
    'If mtrcode = "GT" Then
        FrmNCR.mtype = mtype
        FrmNCR.mYearCode = gYearcode
        FrmNCR.mEntrymode = "Add"
        FrmNCR.Show
        frmNcrList.Hide
    'ElseIf mtrcode = "MP" Then
    '    frmmfg.mtype = mtype
    '    frmmfg.mYearCode = gYearcode
    '    frmmfg.Entrymode = "Add"
    '    frmmfg.Show
    'End If
End Sub
Private Sub cmdedit_Click()
    If mtype <> "" Or msrl <> "" Then
        'If msubtype = "GT" Then
        FrmNCR.mtype = mtype
        FrmNCR.mYearCode = gYearcode
        FrmNCR.mEntrymode = "Edit"
        FrmNCR.msrl = msrl
        FrmNCR.Show
    End If
End Sub
Private Sub cmdExit_Click()
    Unload Me
    Unload frmmain
End Sub

Private Sub cmdPrint_Click()
  If mtype <> "" Or msrl <> "" Then
        'If msubtype = "GT" Then
        FrmNCR.mtype = mtype
        FrmNCR.mYearCode = gYearcode
        FrmNCR.mEntrymode = "Print"
        FrmNCR.msrl = msrl
        FrmNCR.Picture5.Visible = True
        FrmNCR.Show
    End If
End Sub

Private Sub cmdreferesh_Click()
    GetData
End Sub

Private Sub dateto_LostFocus()
    If datefrom.mDocDate > dateto.mDocDate Then
        MsgBox "Please check Date to greater than Date From", vbOKOnly + vbInformation
        Exit Sub
    End If
End Sub

Private Sub Form_Activate()
    listtrtype.SetFocus
    listtrtype.Selected(0) = True
    griddata.Width = frmNcrList.Width - listtrtype.Width
    
End Sub

Private Sub Form_Load()
    'gBranch = "SLCHND"
    Call formsetting(frmNcrList)
    Call datefrom.getdate(Date)
    Call dateto.getdate(Date)
    dateto.periodcheck = ""
    datefrom.periodcheck = ""
    Call listboxaddfromdata(listtrtype, "Select 'NCR-NCR Entry' as type", "type")
    griddata.Rows = 2
    griddata.Cols = 8
    gridsetting
    
    
    If FindValue("Select isnull(name,'') From sysobjects where name = 'NCRProduct'") = "" Then
        Dim mStr As String
        mStr = "Create Table NCRProduct (Branch varchar(6),YearCode varchar(11),Type varchar(3),Srl varchar(50),NCRDate DateTime,Sno varchar(5),Descr varchar(100),Pcs Money)"
        CnnDatabase.Execute mStr
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'NCRMain'  And COLUMN_NAME ='FromSection'") = "" Then
        CnnDatabase.Execute "Alter Table NCRMain Add FromSection varchar(200)"
        CnnDatabase.Execute "Update NCRMain Set FromSection=''"
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'NCRMain'  And COLUMN_NAME ='SubType'") = "" Then
        CnnDatabase.Execute "Alter Table NCRMain Add SubType varchar(200)"
        CnnDatabase.Execute "Update NCRMain Set SubType=''"
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'NCRMain'  And COLUMN_NAME ='ToSection'") = "" Then
        CnnDatabase.Execute "Alter Table NCRMain Add ToSection varchar(200)"
        CnnDatabase.Execute "Update NCRMain Set ToSection=''"
    End If
    
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'NCRMain'  And COLUMN_NAME ='ToSection2'") = "" Then
        CnnDatabase.Execute "Alter Table NCRMain Add ToSection2 varchar(200)"
        CnnDatabase.Execute "Update NCRMain Set ToSection2=''"
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'NCRMain'  And COLUMN_NAME ='ToSection3'") = "" Then
        CnnDatabase.Execute "Alter Table NCRMain Add ToSection3 varchar(200)"
        CnnDatabase.Execute "Update NCRMain Set ToSection3=''"
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'NCRMain'  And COLUMN_NAME ='ToSection4'") = "" Then
        CnnDatabase.Execute "Alter Table NCRMain Add ToSection4 varchar(200)"
        CnnDatabase.Execute "Update NCRMain Set ToSection4=''"
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'NCRMain'  And COLUMN_NAME ='SrEmp'") = "" Then
        CnnDatabase.Execute "Alter Table NCRMain Add SrEmp varchar(200)"
        CnnDatabase.Execute "Update NCRMain Set SrEmp=''"
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'NCRMain'  And COLUMN_NAME ='CompType'") = "" Then
        CnnDatabase.Execute "Alter Table NCRMain Add CompType varchar(200)"
        CnnDatabase.Execute "Update NCRMain Set CompType=''"
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'NCRMain'  And COLUMN_NAME ='ProdType'") = "" Then
        CnnDatabase.Execute "Alter Table NCRMain Add ProdType varchar(200)"
        CnnDatabase.Execute "Update NCRMain Set ProdType=''"
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'NCRMain'  And COLUMN_NAME ='TotalPcs'") = "" Then
        CnnDatabase.Execute "Alter Table NCRMain Add TotalPcs Money"
        CnnDatabase.Execute "Update NCRMain Set TotalPcs =0"
    End If
    
    
    GetData
End Sub

Private Function GetData()
    Dim rstrtype As New ADODB.Recordset
    'rstrtype.CursorLocation = adUseClient
    'rstrtype.Open "select * from doctypes where code='" + mtype + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    'If rstrtype.EOF = False Then
    'msubtype = rstrtype.Fields("subtype")
   '     mMainType = rstrtype.Fields("Maintype")
   '     mexciseas = rstrtype.Fields("exciseas")
    'End If
    mtype = "NCR"
    gType = "NCR"
    Dim mEmpname   As String
    mEmpname = FindValue("Select EName+' ' + EFname+' ' + ESName from EMployee Where empid ='" + FrmPWD.gUser + "'")
    
        msqlstr = "Select Branch,YearCode,Type,Srl,Convert(Varchar(10),NCRDate,103) as NCRDate,FromDept,FromEmp,ToEmp,CompType as ComplaintType  from NCRMain"
        msqlstr = msqlstr + " where NCRMain.Branch='" + gBranch + "' and  NCRMain.type='" + mtype + "' and (NCRMain.NcrDate between '" + Format(datefrom.mDocDate, "mm/dd/yyyy") + "' and '" + Format(dateto.mDocDate, "mm/dd/yyyy") + "')"
        If FrmPWD.gUser = "000302" Or UCase(FrmPWD.gUser) = "SUPER" Then
        Else
            msqlstr = msqlstr + " And FromEmp like '" + mEmpname + "%' or ToEmp like '" + mEmpname + "%'"
        End If
        
        mRepCode = ""
    'If msqlstr <> "" Then Call griddataentrysetting(mRepCode, msqlstr, griddata)
    rstrtype.Open msqlstr, CnnDatabase, adOpenStatic, adLockOptimistic
    If rstrtype.EOF <> True Then
     Set griddata.DataSource = rstrtype
    Else
     Set griddata.DataSource = Nothing
     End If
     rstrtype.Close
     
End Function

Private Function gridsetting()
    With griddata
        .ColWidth(0) = 0
        .ColWidth(1) = 500
        .ColWidth(2) = 0
        .ColWidth(3) = 0
        .ColWidth(4) = 800
        .ColWidth(5) = 0
        .ColWidth(6) = 3000
        .ColWidth(7) = 3000
    End With
End Function

Private Sub griddata_Click()
    Dim mRow As Integer
    mRow = griddata.RowSel
    'mMainType = Mid(griddata.TextMatrix(mRow, 1), 1, 2)
    'msubtype = Mid(griddata.TextMatrix(mRow, 1), 3, 2)
    mtype = griddata.TextMatrix(mRow, 3)
    'mprefix = Right(griddata.TextMatrix(mRow, 1), 8)
    msrl = griddata.TextMatrix(mRow, 4)
    gYearcode = griddata.TextMatrix(mRow, 2)
    mYearCode = gYearcode
End Sub

Private Sub optall_Click()
    cmdreferesh_Click
End Sub

Private Sub optexecute_Click()
    cmdreferesh_Click
End Sub

Private Sub optpending_Click()
    cmdreferesh_Click
End Sub

Private Sub listtrtype_Click()
    mtype = Mid(listtrtype.text, 1, 3)
    If mtype <> "" Then GetData
    cmdadd.Enabled = True
    cmdedit.Enabled = True
End Sub
