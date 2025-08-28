VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.UserControl addon 
   BackColor       =   &H00C0FFFF&
   ClientHeight    =   5055
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7950
   ScaleHeight     =   5055
   ScaleWidth      =   7950
   Begin VB.ComboBox cmbaddon 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   840
      TabIndex        =   3
      Top             =   4440
      Visible         =   0   'False
      Width           =   2535
   End
   Begin VB.CommandButton cmddiscard 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Discard"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6600
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4440
      Width           =   975
   End
   Begin VB.CommandButton cmdaccept 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Accept"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   5520
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4440
      Width           =   975
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid gridaddon 
      Height          =   3855
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   6800
      _Version        =   393216
      RowHeightMin    =   400
      BackColorFixed  =   8454143
      BackColorBkg    =   12648447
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
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.Label lblheading 
      BackStyle       =   0  'Transparent
      Caption         =   "Addon Field"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   360
      TabIndex        =   4
      Top             =   120
      Width           =   7335
   End
   Begin VB.Shape Shape1 
      Height          =   5055
      Left            =   0
      Top             =   0
      Width           =   7935
   End
End
Attribute VB_Name = "addon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
    Public msubtype As String
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    Public mSno As String
    Public mItemCode As String
    Public Event addonaccept()
    Public Event addondiscard()
    
    Dim rsAddon As New ADODB.Recordset
    Dim msqlstr As String
    Dim mcurrdate As String
    Dim mRow As Integer
    Dim mtempaddon As String
    Dim entrymodep As String
    Dim i As Integer
    Dim mdatatype As String

Public Function GetData(xsubtype As String, xtype As String)
       mcurrdate = Format(FindValue("select getdate() as date"), "mm/dd/yyyy")
       rsAddon.CursorLocation = adUseClient
       rsAddon.Open "select * from addons where subtype='" + msubtype + "' and branch='" + gBranch + "' and effdate<='" + mcurrdate + "' and effdate2>='" + mcurrdate + "' and ApplFor like '%" + xtype + "%'  order by fld", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
       If rsAddon.EOF = False Then
          rsAddon.MoveFirst
          With gridaddon
               .Rows = 1
               .Cols = 6
               .TextMatrix(0, 1) = "Sno."
               .TextMatrix(0, 2) = "Heading"
               .TextMatrix(0, 3) = "Value"
               .TextMatrix(0, 4) = "Type"
               .TextMatrix(0, 5) = "Reqd."
               Do Until rsAddon.EOF
                  .Rows = .Rows + 1
                  mRow = .Rows - 1
                  .TextMatrix(mRow, 1) = rsAddon.Fields("fld")
                  .TextMatrix(mRow, 2) = rsAddon.Fields("head")
                  .TextMatrix(mRow, 3) = ""
                  .TextMatrix(mRow, 4) = rsAddon.Fields("FldType")
                  .TextMatrix(mRow, 5) = rsAddon.Fields("reqd")
                  rsAddon.MoveNext
               Loop
               .ColWidth(0) = 0
               .ColWidth(1) = 600
               .ColWidth(2) = 1500
               .ColWidth(4) = 0
               .ColWidth(5) = 0
               .ColWidth(3) = gridaddon.Width - 2200
               .FixedRows = 1
               .FixedCols = 2
          End With
       Else
          gridaddon.Visible = False
       End If
       rsAddon.Close
       If msubtype = "@D" Then
          mtempaddon = TempFileCreate("[addon@d]", "")
          lblheading.Caption = "Product Data-Entry Addon"
       End If
End Function

Private Sub cmbAddon_Click()
    gridaddon.TextMatrix(mRow, 3) = cmbAddon.Text
End Sub

Private Sub cmbaddon_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       cmbAddon_Click
       cmbAddon.Visible = False
    End If
End Sub
Private Sub cmbaddon_LostFocus()
        If gridaddon.TextMatrix(mRow, 4) = "S" Then
           If IsNumeric(cmbAddon.Text) = False Then
              MsgBox "Dear " + gUser + ", Only numeric data accept", vbOKOnly + vbInformation
              cmbAddon.Visible = True
              cmbAddon.SetFocus
              Exit Sub
           End If
        ElseIf gridaddon.TextMatrix(mRow, 4) = "D" Then
           If IsDate(cmbAddon.Text) = False Then
              MsgBox "Dear " + gUser + ", Only Date  data accept", vbOKOnly + vbInformation
              cmbAddon.Visible = True
              cmbAddon.SetFocus
              Exit Sub
           End If
        End If
        
        If gridaddon.TextMatrix(mRow, 5) = "Y" And Trim(gridaddon.TextMatrix(mRow, 3)) = "" Then
           If IsDate(cmbAddon.Text) = False Then
              MsgBox "Dear " + gUser + ", Blank data not allowed.", vbOKOnly + vbInformation
              cmbAddon.Visible = True
              cmbAddon.SetFocus
              Exit Sub
           End If
        End If
End Sub
Private Sub cmdaccept_Click()
    RaiseEvent addonaccept
End Sub

Private Sub cmddiscard_Click()
    RaiseEvent addondiscard
End Sub

Private Sub gridaddon_Click()
    If gridaddon.ColSel <> 3 Then Exit Sub
    mRow = gridaddon.RowSel
    Call comboboxaddfromdata(cmbAddon, "select dft from addons where subtype='" + msubtype + "' and fld='" + gridaddon.TextMatrix(mRow, 1) + "' order by fld", "dft")
    cmbAddon.Text = gridaddon.TextMatrix(mRow, 3)
    gridaddon.Row = mRow
    gridaddon.Col = 3
    cmbAddon.Top = gridaddon.Top + gridaddon.CellTop
    cmbAddon.Left = gridaddon.Left + gridaddon.CellLeft
    cmbAddon.Width = gridaddon.CellWidth
    cmbAddon.Visible = True
End Sub

Public Function variabledefine(xyearcode As String, xsubtype As String, xtype As String, xprefix As String, xsrl As String)
    msubtype = xsubtype
    mtype = xtype
    mprefix = xprefix
    msrl = xsrl
End Function

Public Function SaveData(xyearcode As String, xmaintype As String, xsubtype As String, xtype As String, xprefix As String, xsrl As String, xtouchvalue As Currency, xdocdate As String)
    rsAddon.CursorLocation = adUseClient
    rsAddon.Open "delete from addon" + msubtype + " where yearcode='" + xyearcode + "' and branch='" + gBranch + "' and type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    
    If msubtype = "@D" Then
        rsAddon.CursorLocation = adUseClient
        rsAddon.Open "update " + mtempaddon + " set yearcode='" + xyearcode + "',branch='" + gBranch + "',type='" + xtype + "',prefix='" + xprefix + "',srl='" + xsrl + "',docdate='" + Format(xdocdate, "mm/dd/yyyy") + "',touchvalue=" + Trim(Str(xtouchvalue)), CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
        
        rsAddon.CursorLocation = adUseClient
        rsAddon.Open "insert into addon" + msubtype + " select * from " + mtempaddon, CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        'Call nullvalueupdloop("select * from [addon@d] where yearcode='" + xYearCode + "' and branch='" + gbranch + "' and type='" + xtype + "' and prefix='" + xPrefix + "' and srl='" + xSrl + "'")
    Else
        rsAddon.CursorLocation = adUseClient
        rsAddon.Open "select * from addon" + msubtype + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        With rsAddon
            .AddNew
            NullValueChange rsAddon
            .Fields("yearcode") = xyearcode
            .Fields("type") = mtype
            .Fields("prefix") = mprefix
            .Fields("srl") = msrl
            .Fields("docdate") = xdocdate
            .Fields("authids") = gUser
            .Fields("authorise") = "A00"
            .Fields("hwserial") = gHWSerial
            .Fields("hwserial2") = gHWSerial2
            .Fields("enteredby") = gUser
            If gridaddon.Visible = True Then
                For i = 1 To gridaddon.Rows - 1
                    .Fields(gridaddon.TextMatrix(i, 1)) = IIf(gridaddon.TextMatrix(i, 3) <> "", gridaddon.TextMatrix(i, 3), "")
                Next
            End If
            .Update
        End With
        rsAddon.Close
    End If
End Function
Private Sub UserControl_Resize()
        UserControl.Height = Shape1.Height
        UserControl.Width = Shape1.Width
End Sub
Public Function GetFirstRow()
       If gridaddon.Visible = True Then
          gridaddon.Row = 1
          gridaddon.Col = 3
          gridaddon_Click
       End If
End Function
Public Function TempSaveData(xmaintype As String, xsubtype As String, xtype As String, xprefix As String, xsrl As String, xsno As String, xitemcode As String)
       If msubtype = "@D" Then
          rsAddon.CursorLocation = adUseClient
          rsAddon.Open "delete from " + mtempaddon + " where sno='" + xsno + "'", CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
          rsAddon.CursorLocation = adUseClient
          rsAddon.Open "select * from " + mtempaddon + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
          With rsAddon
               .AddNew
               NullValueChange rsAddon
               .Fields("yearcode") = gYearcode
               .Fields("branch") = gBranch
               .Fields("type") = xtype
               .Fields("prefix") = xprefix
               .Fields("srl") = xsrl
               .Fields("sno") = xsno
               .Fields("code") = xitemcode
               .Fields("authids") = gUser
               .Fields("authorise") = "A00"
               .Fields("hwserial") = gHWSerial
               .Fields("hwserial2") = gHWSerial2
               .Fields("enteredby") = gUser
               If gridaddon.Visible = True Then
                  For i = 1 To gridaddon.Rows - 1
                      .Fields(gridaddon.TextMatrix(i, 1)) = IIf(gridaddon.TextMatrix(i, 3) <> "", gridaddon.TextMatrix(i, 3), "")
                  Next
               End If
               .Update
          End With
          rsAddon.Close
       End If
End Function
Public Function deletetempfile()
       If mtempaddon <> "" Then
          rsAddon.CursorLocation = adUseClient
          rsAddon.Open "drop table " + mtempaddon, CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
       End If
End Function

Public Function blankrecordadd(xaddontype As String, xmaintype As String, xsubtype As String, xtype As String, xprefix As String, xsrl As String, xsno As String, xitemcode As String)
       If UCase(xaddontype) = "@D" Then
          rsAddon.CursorLocation = adUseClient
          rsAddon.Open "select * from " + mtempaddon + " where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
          With rsAddon
               .AddNew
               NullValueChange rsAddon
               .Fields("yearcode") = gYearcode
               .Fields("branch") = gBranch
               .Fields("type") = xtype
               .Fields("prefix") = xprefix
               .Fields("srl") = xsrl
               .Fields("sno") = xsno
               .Fields("code") = xitemcode
               .Fields("authids") = gUser
               .Fields("authorise") = "A00"
               .Fields("hwserial") = gHWSerial
               .Fields("hwserial2") = gHWSerial2
               .Fields("enteredby") = gUser
               .Update
          End With
          rsAddon.Close
       Else
          rsAddon.CursorLocation = adUseClient
          rsAddon.Open "select * from addon" + xsubtype + "  where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
          With rsAddon
               .AddNew
               NullValueChange rsAddon
               .Fields("yearcode") = gYearcode
               .Fields("branch") = gBranch
               .Fields("type") = xtype
               .Fields("prefix") = xprefix
               .Fields("srl") = xsrl
               .Fields("authids") = gUser
               .Fields("authorise") = "A00"
               .Fields("hwserial") = gHWSerial
               .Fields("hwserial2") = gHWSerial2
               .Fields("enteredby") = gUser
               .Update
          End With
          rsAddon.Close
       End If
End Function
Public Function GetDataEdit(xtype As String, xprefix As String, xsrl As String)
       rsAddon.CursorLocation = adUseClient
       rsAddon.Open "insert into " + mtempaddon + " select * from [addon@d] where type='" + xtype + "' and prefix='" + xprefix + "' and srl='" + xsrl + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
End Function
