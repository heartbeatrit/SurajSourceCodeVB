VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmFind 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Find List"
   ClientHeight    =   5970
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11535
   ControlBox      =   0   'False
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5970
   ScaleWidth      =   11535
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TxtSearch 
      Height          =   375
      Left            =   1560
      TabIndex        =   3
      Top             =   120
      Visible         =   0   'False
      Width           =   3135
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   4575
      Left            =   240
      TabIndex        =   0
      Top             =   720
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   8070
      _Version        =   393216
      FixedCols       =   0
      RowHeightMin    =   400
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      ScrollTrack     =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   465
      Left            =   9120
      TabIndex        =   1
      Tag             =   "8"
      Top             =   5400
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "FrmFind.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   3607240
   End
   Begin XButtons.XButton cmdDiscard 
      Height          =   465
      Left            =   10200
      TabIndex        =   2
      Tag             =   "9"
      Top             =   5400
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Discard"
      Picture         =   "FrmFind.frx":03D2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   3607240
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Srl Search"
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   120
      Visible         =   0   'False
      Width           =   1095
   End
End
Attribute VB_Name = "FrmFind"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mRepCode As String, mMultiSelect As Boolean
    Dim mRow As Integer, mCol As Integer
    
Private Sub cmdaccept_Click()
    Me.Tag = ""
    
    mRow = Grid.RowSel
    mCol = Grid.ColSel
    mMultiSelect = False
    If mMultiSelect = False Then
        'If mRepCode = "QC" Then
            Me.Tag = Grid.TextMatrix(mRow, 0) + Grid.TextMatrix(mRow, 1)
        'End If
    Else
        If mRepCode = "QC" Then
            Dim i As Integer
            For i = Grid.FixedRows To Grid.Rows - 1
                Grid.Row = i
                Grid.Col = 0
                If Grid.CellBackColor = vbGreen Then
                    Me.Tag = Me.Tag + "'" + Grid.TextMatrix(i, 0) + Grid.TextMatrix(i, 1) + Grid.TextMatrix(i, 3) + Grid.TextMatrix(i, 2) + "',"
                End If
            Next
            If Me.Tag <> "" Then Me.Tag = Mid(Me.Tag, 1, Len(Me.Tag) - 1)
        End If
    End If
    Me.Hide
    'Unload Me
End Sub

Private Sub cmddiscard_Click()
    Me.Tag = ""
    Me.Hide
End Sub

Private Sub Form_Activate()
    Dim mStr As String, rsData As New ADODB.Recordset, mQcdone As String
    Dim mFrmdate As String, mToDate As String, mNotInStock As String
    If Me.Tag <> "" Then
            If Me.Tag = "RequisationShift" Then
                mStr = "Select Replace(convert(varchar(11),docdate,106),' ','-') as Date,Srl,Post,Plant,Shift,Department,Division,DyDivision,Section,Required,Pending,ReqBy,Remark From Requisation Where PENDING<>0 "
                If FrmShiftUpdate.ChkLocation.Value = 1 And FrmShiftUpdate.CmbLocation.Text <> "" Then
                    mStr = mStr + " And Plant = '" + FrmShiftUpdate.CmbLocation.Text + "' "
                End If
                If FrmShiftUpdate.ChkDept.Value = 1 And FrmShiftUpdate.CmbDepartment.Text <> "" Then
                    mStr = mStr + " And Department = '" + FrmShiftUpdate.CmbDepartment.Text + "' "
                End If
                If FrmShiftUpdate.ChkDivision.Value = 1 And FrmShiftUpdate.CmbDivision.Text <> "" Then
                    mStr = mStr + " And Division = '" + FrmShiftUpdate.CmbDivision.Text + "' "
                End If
                If FrmShiftUpdate.chkShift.Value = 1 And FrmShiftUpdate.CmbShift.Text <> "" Then
                    mStr = mStr + " And Shift = '" + FrmShiftUpdate.CmbShift.Text + "' "
                End If
            
            Else
                mStr = "Select Replace(convert(varchar(11),docdate,106),' ','-') as Date,Srl,Post,Plant,Shift,Department,Division,DyDivision,Section,Required,Pending,ReqBy,Remark From Requisation Where PENDING<>0"
            End If
            
            OpenRsView rsData, "", "", mStr, ""
            Grid.Clear
            If rsData.EOF = False Then
                With Grid
                    Set .DataSource = rsData
                    .ColWidth(0) = 1000
                    .ColWidth(1) = 1000
                    .ColWidth(2) = 1000 'Srl
                    .ColWidth(3) = 800  'Sno
                    .ColWidth(4) = 1200 'Docdate
                    .ColWidth(5) = 3000 'Party Name
                    .ColWidth(6) = 1500 'Product Code
                    .ColWidth(7) = 3000 'Party Name
                End With
            End If
            rsData.Close
        'End If
    End If
End Sub

Private Sub Grid_DblClick()
    'If mMultiSelect = False Then
         cmdaccept_Click
    'Else
'        mRow = Grid.RowSel
'        Dim i As Integer
'        For i = 0 To Grid.Cols - 1
'            Grid.Row = mRow
'            Grid.Col = i
'            If Grid.CellBackColor = vbGreen Then
'                Grid.CellBackColor = vbWhite
'            Else
'                Grid.CellBackColor = vbGreen
'            End If
'        Next
'    End If
'    'Unload Me
End Sub
Private Sub TxtSearch_Change()
Form_Activate
End Sub
Public Function OpenRsView(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, Optional ByVal xCond As String, Optional ByVal xSqlstr As String, Optional XFld As String = "")
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select " + IIf(XFld <> "", XFld, "*") + " from " + xdatabase + IIf(xCond <> "", " where " + xCond, "")), Xmain.gsDbDbf, adOpenStatic, adLockReadOnly, adCmdText
End Function

