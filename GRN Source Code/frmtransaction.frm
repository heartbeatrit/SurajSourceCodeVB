VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmtransaction 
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
   Begin nApplication.datecontrol dateto 
      Height          =   375
      Left            =   8280
      TabIndex        =   8
      Top             =   240
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   661
   End
   Begin nApplication.datecontrol datefrom 
      Height          =   375
      Left            =   5880
      TabIndex        =   7
      Top             =   240
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   661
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
      TabIndex        =   6
      Top             =   720
      Width           =   3615
   End
   Begin VB.CommandButton cmdreferesh 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Refresh"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   10320
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   240
      Width           =   1215
   End
   Begin VB.CommandButton cmdexit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "E&xit"
      DownPicture     =   "frmtransaction.frx":0000
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   6840
      Picture         =   "frmtransaction.frx":04E4
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Exit "
      Top             =   7920
      Width           =   855
   End
   Begin VB.CommandButton cmdedit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Edit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   5715
      Picture         =   "frmtransaction.frx":0A60
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   7920
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton cmdadd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Add"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   4560
      Picture         =   "frmtransaction.frx":151A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   7920
      Visible         =   0   'False
      Width           =   855
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid griddata 
      Height          =   7050
      Left            =   4080
      TabIndex        =   2
      Top             =   720
      Width           =   7575
      _ExtentX        =   13361
      _ExtentY        =   12435
      _Version        =   393216
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      FocusRect       =   2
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
      Left            =   7800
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
      Left            =   4320
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "frmtransaction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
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
    Dim mrepcode As String

Private Sub cmdadd_Click()
    mtype = Left(listtrtype.text, 3)
    If mentryflag = "purchasechallan" Then
        frmpurchase.msubtype = "IC"
        frmpurchase.mtype = mtype
        frmpurchase.Entrymode = "Add"
        frmpurchase.msubtype = msubtype
        frmpurchase.Caption = listtrtype.text + "    -  Add Mode"
        frmpurchase.Show
    End If
End Sub

Private Sub cmdedit_Click()
    frmpurchase.mtype = mtype
    frmpurchase.mprefix = mprefix
    frmpurchase.msrl = msrl
    frmpurchase.msubtype = msubtype
    frmpurchase.Entrymode = "Edit"
    frmpurchase.Show
End Sub

Private Sub cmdexit_Click()
    Unload frmtransaction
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
End Sub

Private Sub Form_Load()
    Call formsetting(frmtransaction)
    Call datefrom.getdate(Date)
    Call dateto.getdate(Date)
    dateto.periodcheck = ""
    datefrom.periodcheck = ""
    Dim mStr As String
    
    If UCase(gUser) = "SUPER" Then
        mStr = "Select Code+' '+Name From DocTypes where SubType='IC' And CharIndex(Code,'%')=0 And Branch='" + gBranch + "'"
    Else
        mStr = "Select Code+' '+Name From DocTypes where SubType='IC' And CharIndex(Code,'%')=0 And Branch='" + gBranch + "' And Code In (Select SubString(Descr,7,3) as Name From " + gnTfatSet + ".dbo.TfatUserOpt where Left(Descr,6)='%Type%' And Ids='" + gUser + "' And CharIndex('Y',xAdd+xEdit+xCess)<>0)"
    End If
    listboxaddfromdata listtrtype, mStr, "Name"
    
    griddata.Rows = 2
    griddata.Cols = 8
    gridsetting
    GetData
End Sub

Private Function GetData()
    Dim rstrtype As New ADODB.Recordset
    rstrtype.CursorLocation = adUseClient
    rstrtype.Open "select * from doctypes where code='" + mtype + "'  And branch = '" + gBranch + "' ", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rstrtype.EOF = False Then
        msubtype = rstrtype.Fields("subtype")
        mMainType = rstrtype.Fields("Maintype")
        mexciseas = rstrtype.Fields("exciseas")
    End If
    If mentryflag = "purchasechallan" Then
        msqlstr = " from purchase"
        msqlstr = msqlstr + " inner join master on master.code=purchase.code"
        msqlstr = msqlstr + " where purchase.type='" + mtype + "' And branch = '" + gBranch + "' and (purchase.docdate between '" + Format(datefrom.mDocDate, "mm/dd/yyyy") + "' and '" + Format(dateto.mDocDate, "mm/dd/yyyy") + "')"
        mrepcode = "ViewData-Purchase"
    End If
    If msqlstr <> "" Then Call griddataentrysetting(mrepcode, msqlstr, griddata)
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
    mtype = griddata.TextMatrix(mRow, 2)
    mprefix = griddata.TextMatrix(mRow, 5)
    msrl = griddata.TextMatrix(mRow, 3)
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
    If UCase(gUser) <> "SUPER" Then
        Dim mRight As String
        mRight = FindValue("Select (Case when xAdd='Y' then 'Y' else 'N' End)+(Case when xEdit='Y' then 'Y' else 'N' End) as Name From " + gnTfatSet + ".dbo.TfatUserOpt where Branch='" + gBranch + "' and Descr='%Type%" + mtype + "' And Ids='" + gUser + "'")
        cmdadd.Visible = IIf(Left(mRight, 1) = "Y", True, False)
        cmdedit.Visible = IIf(Right(mRight, 1) = "Y", True, False)
    Else
        cmdadd.Visible = True
        cmdedit.Visible = True
    End If
    If mtype <> "" Then GetData
End Sub

