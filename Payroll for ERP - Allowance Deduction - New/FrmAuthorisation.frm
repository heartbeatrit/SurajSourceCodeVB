VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmAuthorisation 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Authorisation"
   ClientHeight    =   6630
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   12195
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
   ScaleHeight     =   6630
   ScaleWidth      =   12195
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Interval        =   1500
      Left            =   5760
      Top             =   3720
   End
   Begin VB.TextBox txtQty 
      Height          =   360
      Left            =   2640
      TabIndex        =   19
      Top             =   960
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Frame Frame4 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   375
      Left            =   8760
      TabIndex        =   15
      Top             =   3720
      Visible         =   0   'False
      Width           =   2655
      Begin VB.CommandButton Command2 
         Caption         =   "Authorise"
         Height          =   375
         Left            =   0
         TabIndex        =   17
         Top             =   0
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Un-Authorise"
         Height          =   375
         Left            =   1320
         TabIndex        =   16
         Top             =   0
         Visible         =   0   'False
         Width           =   1335
      End
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "&Refresh"
      Height          =   375
      Left            =   9480
      TabIndex        =   14
      Top             =   240
      Width           =   1695
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "View Data"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   6120
      TabIndex        =   9
      Top             =   120
      Width           =   2895
      Begin VB.OptionButton optUnAuthorise 
         BackColor       =   &H00FFFFFF&
         Caption         =   "UnAuthorise"
         Height          =   255
         Left            =   1320
         TabIndex        =   11
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.OptionButton optAuthorise 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Authorise"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   735
      Left            =   240
      TabIndex        =   5
      Top             =   0
      Width           =   5655
      Begin MSComCtl2.DTPicker txtDateFrom 
         Height          =   375
         Left            =   1680
         TabIndex        =   6
         Top             =   240
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         Format          =   158466049
         CurrentDate     =   40985
      End
      Begin MSComCtl2.DTPicker txtDateTo 
         Height          =   375
         Left            =   3960
         TabIndex        =   7
         Top             =   240
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         Format          =   158466049
         CurrentDate     =   40985
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "To"
         Height          =   255
         Left            =   3480
         TabIndex        =   18
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Date Range  From"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   375
      Left            =   8760
      TabIndex        =   3
      Top             =   960
      Width           =   2655
      Begin VB.CommandButton cmdIndUnAuthorise 
         Caption         =   "Un-Authorise"
         Height          =   375
         Left            =   1320
         TabIndex        =   12
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdIndAuthorise 
         Caption         =   "Authorise"
         Height          =   375
         Left            =   0
         TabIndex        =   4
         Top             =   0
         Width           =   1335
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridIndent 
      Height          =   2055
      Left            =   240
      TabIndex        =   0
      Top             =   1440
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   3625
      _Version        =   393216
      Cols            =   11
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      Appearance      =   0
      FormatString    =   $"FrmAuthorisation.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   11
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridPayment 
      Height          =   2055
      Left            =   240
      TabIndex        =   13
      Top             =   4200
      Visible         =   0   'False
      Width           =   11175
      _ExtentX        =   19711
      _ExtentY        =   3625
      _Version        =   393216
      Cols            =   8
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      Appearance      =   0
      FormatString    =   $"FrmAuthorisation.frx":00C7
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   8
   End
   Begin VB.Label lbltime 
      Height          =   375
      Left            =   6240
      TabIndex        =   20
      Top             =   3720
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   16560
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Line Line1 
      Visible         =   0   'False
      X1              =   -1680
      X2              =   14880
      Y1              =   3600
      Y2              =   3600
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Payment Voucher"
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   3720
      Visible         =   0   'False
      Width           =   3375
   End
   Begin VB.Label lblindent 
      BackStyle       =   0  'Transparent
      Caption         =   "Indent"
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   1080
      Width           =   1335
   End
End
Attribute VB_Name = "FrmAuthorisation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim mType As String, mPrefix As String, mSrl As String, mSno As String, mOPt As String, mDateFrom As String, mDateto As String
    Dim mRow As Integer, mCol As Integer, mValueqty As String
    Dim mValue As String

Private Sub cmdIndAuthorise_Click()
        If GridIndent.Visible = False Then Exit Sub
        Dim mColumn As String, mQty As String, mSnoo As String, mPre As String, mType As String
        mRow = GridIndent.RowSel
        If mRow <> 0 Then
            mColumn = GridIndent.TextMatrix(mRow, 2)
            mQty = GridIndent.TextMatrix(mRow, 6)
            mSnoo = GridIndent.TextMatrix(mRow, 3)
            mPre = GridIndent.TextMatrix(mRow, 1)
            mType = GridIndent.TextMatrix(mRow, 0)
            'Xmain.gsDbDbf.Execute ("Update IndentStk set Authorise='A00',Qty='" + mQty + "',Zqty='" + mQty + "' where Srl='" + mColumn + "' and Sno='" + mSnoo + "' and Prefix='" + mPre + "'")
            Dim mQtyEqsn As String
            
            mQtyEqsn = FindValue("Select Isnull(Qty,0) from Indentstk Where Type = '" + mType + "' And Srl='" + mColumn + "' and Sno='" + mSnoo + "' and Prefix='" + mPre + "'")
            Xmain.gsDbDbf.Execute ("Update IndentStk set QtyEqsn='" + mQtyEqsn + "'  Where Type = '" + mType + "' And Srl='" + mColumn + "' and Sno='" + mSnoo + "' and Prefix='" + mPre + "'")
            Xmain.gsDbDbf.Execute ("Update IndentStk set Qty=" & mQty & ",Authorise='A00',Pending=" + mQty + " where Type = '" + mType + "' And Srl='" + mColumn + "' and Sno='" + mSnoo + "' and Prefix='" + mPre + "'")
            GridIndent.Visible = False
        Else
            MsgBox "Data Is Not Selected"
        End If
End Sub

Private Sub cmdIndUnAuthorise_Click()
    If GridIndent.Visible = False Then Exit Sub
    Dim mColumn As String, mQty As String, mSnoo As String, mPre As String
        mRow = GridIndent.RowSel
        If mRow <> 0 Then
            mColumn = GridIndent.TextMatrix(mRow, 2)
            mQty = GridIndent.TextMatrix(mRow, 6)
            mSnoo = GridIndent.TextMatrix(mRow, 3)
            mPre = GridIndent.TextMatrix(mRow, 1)
            'Xmain.gsDbDbf.Execute ("Update IndentStk set Authorise='A00',Qty='" + mQty + "',Zqty='" + mQty + "' where Srl='" + mColumn + "' and Sno='" + mSnoo + "' and Prefix='" + mPre + "'")
            Xmain.gsDbDbf.Execute ("Update IndentStk set Pending = Qty,Authorise='N00' where Srl='" + mColumn + "' and Sno='" + mSnoo + "' and Prefix='" + mPre + "'")
            GridIndent.Visible = False
        Else
            MsgBox "Data Is Not Selected"
        End If
End Sub

Private Sub cmdRefresh_Click()
    Dim rsData As New ADODB.Recordset, mstr As String
    Dim mFdate As String, mTDate As String
    
    
    'Type | Prefix   | Srl |Sno  | Item Code | Item Name     | Indent Qty | Indent By  | Indent To | AuthsIds
    
    'grid Fill data Of Bellow'
    
    mOPt = IIf(optAuthorise.Value = True, "A00", "N00")
    
    
    
    mDateFrom = MMddYY(txtDateFrom.Value)
    mDateto = MMddYY(txtDateTo.Value)
    
    mstr = " select Indentstk.Type,Indentstk.Prefix,Indentstk.Srl,Indentstk.Sno,Indentstk.Code As [Item Code],ItemMaster.Name as [Item Name]," _
        & " Indentstk.Qty As [Indent Qty],A.Name as [Indent To],B.Name As [Indent By]," _
        & " Indentstk.AuthIds,Indentstk.Narr from IndentStk inner join Itemmaster On IndentStk.code=ItemMaster.code" _
        & " inner join Stores as a On a.Code = IndentStk.Indto" _
        & " inner join Stores as b On b.Code = IndentStk.Store" _
        & " where IndentStk.Subtype = 'IP' And IndentStk.Authorise='" + mOPt + "' and " _
        & " Docdate>='" + mDateFrom + "' and Docdate<='" + mDateto + "'"
        
    OpenRsView rsData, , , , mstr
    
    If rsData.EOF = False Then
        '' if data is Find then show this value ''
        
        GridIndent.Visible = True
        lblindent.Visible = True
        cmdIndAuthorise.Visible = True
        cmdIndUnAuthorise.Visible = True
        Frame1.Visible = True
        Set GridIndent.DataSource = rsData
    Else
        MsgBox "Data Is null", vbOKOnly
        GridIndent.Visible = False
    End If
End Sub

Private Sub Form_Load()
    GridIndent.Visible = False
    lblindent.Visible = False
    cmdIndAuthorise.Visible = False
    cmdIndUnAuthorise.Visible = False
    Frame1.Visible = False
    txtDateFrom.Value = Now
    txtDateTo.Value = Now
End Sub

Private Sub GridIndent_Click()
    mRow = GridIndent.RowSel
    mCol = GridIndent.ColSel
    If mCol = 6 Then
        If mOPt = "N00" Then
            With GridIndent
                .Row = mRow: .Col = mCol
                txtQty.Move .Left + .CellLeft, .Top + .CellTop, .CellWidth, .CellHeight
                txtQty.Text = .TextMatrix(mRow, mCol)
                txtQty.Visible = True
                txtQty.SetFocus
                mValueqty = txtQty.Text
            End With
        End If
    End If
End Sub

Public Sub FillGrid()
    Dim mstr As String
    Dim rsData As New ADODB.Recordset
    
    mstr = " Select Indentstk.Type,Indentstk.Prefix,Indentstk.Srl,Indentstk.Sno,Indentstk.Code As [Item Code],ItemMaster.Name as [Item Name]," _
        & " Indentstk.Qty As [Indent Qty],A.Name as [Indent To],B.Name As [Indent By]," _
        & " Indentstk.AuthIds from IndentStk inner join Itemmaster On IndentStk.code=ItemMaster.code" _
        & " Inner join Stores as a On a.Code = IndentStk.Indto" _
        & " inner join Stores as b On b.Code = IndentStk.Store" _
        & " where IndentStk.Authorise='" + mOPt + "'"
        
    OpenRsView rsData, , , , mstr
    
    If rsData.RecordCount > 0 Then
        Set GridIndent.DataSource = rsData
    End If
        
End Sub

Private Sub txtQty_LostFocus()
    txtQty.Visible = False
    mValue = txtQty.Text
    fillvalueofgrid (mValue)
End Sub

Public Sub fillvalueofgrid(Value As String)
    If Value <> "" Then
        GridIndent.TextMatrix(mRow, 6) = Value
    End If
    '' Add The Msg For The Authorise the Indent By Ramesh 29-06-2012 ''
    
    MsgBox "Click The Authorise Button To Authorise", vbInformation + vbOKCancel
    cmdIndAuthorise.SetFocus
    
End Sub
