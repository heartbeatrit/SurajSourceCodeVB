VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmIndentAuthorise 
   BackColor       =   &H00FFFFFF&
   Caption         =   "GRN Authorise"
   ClientHeight    =   6030
   ClientLeft      =   135
   ClientTop       =   420
   ClientWidth     =   10680
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   6030
   ScaleWidth      =   10680
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtValue 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFF00&
      BorderStyle     =   0  'None
      Height          =   360
      Left            =   3000
      TabIndex        =   13
      Top             =   2400
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton cmdGrnUnAuthorise 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&UnAuthorise"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7800
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   2400
      Width           =   1335
   End
   Begin VB.CommandButton cmdGrnAuthorise 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Authorise"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6480
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2400
      Width           =   1335
   End
   Begin VB.CommandButton cmdData 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Get Data"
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
      Left            =   6480
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1800
      Width           =   1695
   End
   Begin VB.TextBox txtQty 
      Height          =   360
      Left            =   1560
      TabIndex        =   12
      Top             =   2280
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Data Range"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   360
      TabIndex        =   9
      Top             =   120
      Width           =   5535
      Begin MSComCtl2.DTPicker txtDateFrom 
         Height          =   375
         Left            =   960
         TabIndex        =   1
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   91357185
         CurrentDate     =   40985
      End
      Begin MSComCtl2.DTPicker txtDateTo 
         Height          =   375
         Left            =   3360
         TabIndex        =   2
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         OLEDropMode     =   1
         Format          =   91357185
         CurrentDate     =   40985
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "From"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   240
         TabIndex        =   11
         Top             =   360
         Width           =   615
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "To"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2880
         TabIndex        =   10
         Top             =   360
         Width           =   255
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "View Data"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   360
      TabIndex        =   0
      Top             =   1440
      Width           =   5535
      Begin VB.OptionButton optUnAuthorise 
         BackColor       =   &H00FFFFFF&
         Caption         =   "UnAuthorise"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3000
         TabIndex        =   4
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.OptionButton optAuthorise 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Authorise"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1320
         TabIndex        =   3
         Top             =   240
         Width           =   1335
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GrdIndentAuth 
      Height          =   2775
      Left            =   120
      TabIndex        =   8
      Top             =   3120
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   4895
      _Version        =   393216
      Cols            =   11
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      Appearance      =   0
      FormatString    =   $"FrmIndentAuthorise.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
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
      _Band(0).Cols   =   11
   End
End
Attribute VB_Name = "FrmIndentAuthorise"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mRs As New ADODB.Recordset
Dim mStr As String
Dim mRow As Integer, mCol As Integer, mValueqty As String, mOPt As String
Private Sub cmdData_Click()
    On Error Resume Next
    Dim mdateFrom As String, mDateTo As String
    Dim mPrefix As String, mSrl As String, mType As String
    mdateFrom = Format(txtDateFrom.value, "DD-MMM-YYYY")
    mDateTo = Format(txtDateTo.value, "DD-MMM-YYYY")
    
    mOPt = IIf(optAuthorise.value = True, "A00", "N00")
    
    mStr = "Select P.Type,Master.name as Party,P.srl,S.Sno,Convert(Varchar,P.Docdate,103) as Docdate," _
           & "  Im.Code,Im.Name,S1.InvoiceQty,S1.AcceptedQty,S1.RejectedQty,S.AuthIds,P.Prefix,'' as Remark from Stock As S " _
           & "  inner Join Purchase as P On S.Prefix=P.Prefix and S.Type=P.Type  And " _
           & "  s.Srl = P.Srl And s.Branch = P.Branch " _
           & "  inner Join StockMore as S1 On S1.Prefix=S.Prefix and S1.Type=S.Type  And " _
           & "  S1.Sno = S.Sno And s1.Srl = S.Srl And S1.Branch = s.Branch " _
           & "  inner join ItemMaster As Im On S.Code=Im.code " _
           & "  inner join master On master.code = P.code And Master.Branch = P.Branch " _
           & "  inner Join OrdersStk as O On S.OrdNumber=O.type+o.Prefix+o.Sno+o.Srl " _
           & "  inner Join quotestk as q on o.QtnNumber= Q.type+Q.Prefix+Q.Sno+Q.Srl " _
           & "  inner join IndentStk As I On Q.IndNumber = i.Type+i.Prefix+i.Sno+i.Srl " _
           & "  where Im.QcReqd = 0 " _
           & " And i.AuthIds='" + gUser + "' And S.docdate Between '" + mdateFrom + "' And '" + mDateTo + "' And S.Authorise='" + mOPt + "' "
    
    OpenRsView mRs, , , , mStr
    If mRs.RecordCount > 0 Then
        GrdIndentAuth.Visible = True
        cmdGrnAuthorise.Visible = True
        cmdGrnUnAuthorise.Visible = True
        Set GrdIndentAuth.DataSource = mRs
        GrdIndentAuth.CellBackColor = vbWhite
        GrdIndentAuth.ColWidth(7) = 1300
        GrdIndentAuth.ColWidth(8) = 1300
        GrdIndentAuth.ColWidth(9) = 1300
        mRs.Close
    Else
        MsgBox "Data Is null", vbOKCancel + vbApplicationModal, "Indent Authorise"
        GrdIndentAuth.Visible = False
        cmdData.Visible = True
        mRs.Close
    End If
End Sub

Private Sub cmdGrnAuthorise_Click()
    'On Error Resume Next
    Dim mType As String, mPrefix As String, mSno As String, mSrl As String, i As Integer
        With GrdIndentAuth
           For i = 0 To .Rows - 1
                 .Row = i
                If .CellBackColor = vbGreen Then
                    mType = GrdIndentAuth.TextMatrix(.Row, 0)
                    mPrefix = GrdIndentAuth.TextMatrix(.Row, 11)
                    mSrl = GrdIndentAuth.TextMatrix(.Row, 2)
                    mSno = GrdIndentAuth.TextMatrix(.Row, 3)
                    
                Dim mQuery As String
                
                    mQuery = "Update stock set Narr='" + GrdIndentAuth.TextMatrix(.Row, 12) + "',Authorise='A00', Qty=" + CStr(Val(GrdIndentAuth.TextMatrix(.Row, 8))) + ",zQty=" + CStr(Val(GrdIndentAuth.TextMatrix(.Row, 8))) + ",NotInStock=0,QcDone=1,TouchValue=" + CStr(Format(Now, "yyyymmddhhmmss")) + "" _
                        & " where Type='" + mType + "' and Prefix='" + mPrefix + "'" _
                        & " and Srl='" + mSrl + "' and Sno='" + mSno + "' "
        
                    cnnDataBase.Execute mQuery
        
                    mQuery = "Update stockMore set Authorise='A00',RejectedQty=" + CStr(Val(GrdIndentAuth.TextMatrix(.Row, 9))) + ",AcceptedQty=" + CStr(Val(GrdIndentAuth.TextMatrix(.Row, 8))) + ",TouchValue =" + CStr(Format(Now, "yyyymmddhhmmss")) + " " _
                        & " where Type='" + mType + "' and Prefix='" + mPrefix + "'" _
                        & " and Srl='" + mSrl + "' and Sno='" + mSno + "'"
        
                    cnnDataBase.Execute mQuery
                
                    cnnDataBase.Execute ("Update Purchase set Authorise='A00' where Srl='" + mSrl + "' and Prefix='" + mPrefix + "' and Type ='" + mType + "'")
                    
                    
                    If Val(GrdIndentAuth.TextMatrix(.Row, 7)) <> 0 Or Val(GrdIndentAuth.TextMatrix(.Row, 9)) <> 0 Then
                    Dim mLink As String
                        mLink = mType + mPrefix + mSno + mSrl
                        
                        Dim mRejectedqty As Double, mRejstore As String
                        Dim msqlQry As String, mSqlqry1 As String, mmaxSrl As String
                        If FindValue("Select Type+Prefix+Sno+Srl From Stock Where Type = 'MYR' And Qtyeqsn = '" + mLink + "'") = "" Then
                            mmaxSrl = GetSnoIncrease("", 6, "Stock", "Srl", "Type='MYR'")
                        Else
                            Dim mDelLink As String
                            mDelLink = FindValue("Select Type+Prefix+Sno+Srl From Stock Where Type = 'MYR' And Qtyeqsn = '" + mLink + "'")
                            cnnDataBase.Execute "Delete From Stock Where Type+Prefix+Sno+Srl = '" + mDelLink + "'"
                            cnnDataBase.Execute "Delete From StockBatch Where Type+Prefix+Sno+Srl = '" + mDelLink + "'"
                            mmaxSrl = GetSnoIncrease("", 6, "Stock", "Srl", "Type='MYR'")
                        End If
                        mRejstore = FindValue("Select Code From Stores Where Code='110032'")
                        
                        mRejectedqty = Val(GrdIndentAuth.TextMatrix(.Row, 9))
                        'msqlQry = "Update Stockbatch Set qty=" + CStr(Val(Val(GrdIndentAuth.TextMatrix(.Row, 8)))) + " Where Batch='" + Grid.TextMatrix(i, 0) + "' And Srl='" + mSrl + "'"
                        'OpenRsAdd , , msqlQry
                        If mRejectedqty > 0 Then
                        'cnnDataBase.Execute msqlQry
                        Dim mTouchValue As String
                        mTouchValue = Format(Now, "yyyymmddhhmmss")
                        'Dim mSqlqry1 As String
                         mQuery = "Insert Into Stock (MainType,Store,subtype,TYpe,AuthIds,Authorise,Branch,Code,DocDate, " _
                            & " HWSerial,hwserial2,Prefix,QTY,Sno,Srl,TouchValue,EnteredBy,Narr,QtyEqsn) " _
                            & " Select MainTYpe='IV',Store='" + mRejstore + "',Subtype='GT',Type='MYR',AuthIds='" + gUser + "',Authorise='A00', " _
                            & " Branch='" + gBranch + "',Code='" + GrdIndentAuth.TextMatrix(.Row, 5) + "',Docdate='" + Format(GrdIndentAuth.TextMatrix(.Row, 4), "dd-mmm-yyyy") + "', " _
                            & " Hwserial='" + gHWSerial + "',hwserial2='" + gHWSerial + "',Prefix='" + mPrefix + "', " _
                            & " Qty=" & Val(GrdIndentAuth.TextMatrix(.Row, 9)) & ",Sno='" + mSno + "',Srl='" + mmaxSrl + "',Touchvalue=" + CStr(mTouchValue) + "," _
                            & " EnteredBy='" + gUser + "',Narr='" + GrdIndentAuth.TextMatrix(.Row, 12) + "','" + mLink + "'"
                        
                        cnnDataBase.Execute mQuery
                        mQuery = "Insert Into Stockbatch (MainType,Store,subtype,TYpe,AuthIds,Authorise,Branch,Code,DocDate," _
                            & " HWSerial,hwserial2,Prefix,QTY,Sno,Srl,TouchValue,EnteredBy,batch)" _
                            & " Select MainTYpe='IV',Store='" + mRejstore + "',Subtype='GT',Type='MYR',AuthIds='" + gUser + "',Authorise='A00'," _
                            & " Branch='" + gBranch + "',Code='" + GrdIndentAuth.TextMatrix(.Row, 5) + "',Docdate='" + Format(GrdIndentAuth.TextMatrix(.Row, 4), "dd-mmm-yyyy") + "'," _
                            & " Hwserial='" + gHWSerial + "',hwserial2='" + gHWSerial + "',Prefix='" + mPrefix + "'," _
                            & " Qty=" & Val(GrdIndentAuth.TextMatrix(.Row, 9)) & ",Sno='" + mSno + "',Srl='" + mmaxSrl + "',Touchvalue=" + CStr(mTouchValue) + "," _
                            & " EnteredBy='" + gUser + "',batch= ''"
                        
                        cnnDataBase.Execute mQuery
                        End If
                    End If
                    End If
            Next
        End With
        MsgBox "Selected GRN Authorised", vbOKOnly + vbInformation
        cmdData_Click
End Sub
Private Sub cmdGrnUnAuthorise_Click()
      Dim mType As String, mPrefix As String, mSno As String, mSrl As String, i As Integer
      On Error Resume Next
        With GrdIndentAuth
           
            For i = 0 To .Rows - 1
                 .Row = i
                If .CellBackColor = vbGreen Then
                    mType = GrdIndentAuth.TextMatrix(.Row, 0)
                    mPrefix = GrdIndentAuth.TextMatrix(.Row, 11)
                    mSrl = GrdIndentAuth.TextMatrix(.Row, 2)
                    mSno = GrdIndentAuth.TextMatrix(.Row, 3)
                    'cnnDataBase.Execute ("Update Stock set Authorise='N00' where Srl='" + mSrl + "' and Sno='" + mSno + "' and Prefix='" + mPrefix + "' and Type ='" + mType + "'")
                    'cnnDataBase.Execute ("Update Purchase set Authorise='N00' where Srl='" + mSrl + "' and Prefix='" + mPrefix + "' and Type ='" + mType + "'")
                    Dim mQuery As String
                
                    mQuery = "Update stock set Narr='" + GrdIndentAuth.TextMatrix(.Row, 12) + "',Authorise='N00', Qty=" + CStr(Val(GrdIndentAuth.TextMatrix(.Row, 8))) + ",NotInStock=1,QcDone=0,TouchValue=" + CStr(Format(Now, "yyyymmddhhmmss")) + "" _
                        & " where Type='" + mType + "' and Prefix='" + mPrefix + "'" _
                        & " and Srl='" + mSrl + "' and Sno='" + mSno + "' "
        
                    cnnDataBase.Execute mQuery
        
                    mQuery = "Update stockMore set Authorise='N00',RejectedQty=" + CStr(Val(GrdIndentAuth.TextMatrix(.Row, 9))) + ",AcceptedQty=" + CStr(Val(GrdIndentAuth.TextMatrix(.Row, 8))) + ",TouchValue =" + CStr(Format(Now, "yyyymmddhhmmss")) + " " _
                        & " where Type='" + mType + "' and Prefix='" + mPrefix + "'" _
                        & " and Srl='" + mSrl + "' and Sno='" + mSno + "'"
        
                    cnnDataBase.Execute mQuery
                    Dim mLink As String
                    mLink = mType + mPrefix + mSno + mSrl
                    cnnDataBase.Execute ("Update Purchase set Authorise='N00' where Srl='" + mSrl + "' and Prefix='" + mPrefix + "' and Type ='" + mType + "'")
                    Dim mDelLink As String
                    mDelLink = FindValue("Select Type+Prefix+Sno+Srl From Stock Where Type = 'MYR' And Qtyeqsn = '" + mLink + "'")
                    cnnDataBase.Execute "Delete From Stock Where Type+Prefix+Sno+Srl = '" + mDelLink + "'"
                    cnnDataBase.Execute "Delete From StockBatch Where Type+Prefix+Sno+Srl = '" + mDelLink + "'"
                End If
            Next
        End With
        MsgBox "Selected GRN UnAuthorised", vbOKOnly + vbInformation
        cmdData_Click
        GrdIndentAuth.CellBackColor = vbWhite
End Sub

Private Sub Form_Load()
    GrdIndentAuth.Visible = False
    txtDateFrom.value = Now
    txtDateTo.value = Now
    cmdGrnAuthorise.Visible = False
    cmdGrnUnAuthorise.Visible = False
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Unload FrmPassWord
    Unload Me
End Sub
Private Sub GrdIndentAuth_Click()
    If txtValue.Visible = True Then
        txtValue.Visible = False
        Exit Sub
    End If
    mCol = GrdIndentAuth.ColSel
    mRow = GrdIndentAuth.RowSel
    If mCol = 9 Or mCol = 12 Then
        GrdIndentAuth.Col = mCol
        GrdIndentAuth.Row = mRow
        txtValue.Move GrdIndentAuth.Left + GrdIndentAuth.CellLeft, GrdIndentAuth.Top + GrdIndentAuth.CellTop, GrdIndentAuth.CellWidth, GrdIndentAuth.CellHeight
        txtValue.Text = GrdIndentAuth.TextMatrix(mRow, mCol)
        txtValue.Visible = True
        txtValue.SetFocus
        On Error Resume Next
    End If
End Sub
Private Sub GrdIndentAuth_DblClick()
    On Error Resume Next
    Dim i As Integer
    mRow = GrdIndentAuth.RowSel
    mCol = GrdIndentAuth.ColSel
    With GrdIndentAuth
       .Row = .RowSel
            For i = 0 To (.Cols - 1)
                .Col = i
                If .CellBackColor = vbGreen Then
                    .CellBackColor = vbWhite
                Else
                    .CellBackColor = vbGreen
                End If
            Next
    End With
End Sub

Private Sub optAuthorise_Click()
    cmdGrnAuthorise.Enabled = False
    cmdGrnUnAuthorise.Enabled = True
End Sub

Private Sub optUnAuthorise_Click()
    cmdGrnUnAuthorise.Enabled = False
    cmdGrnAuthorise.Enabled = True
End Sub
Private Sub txtValue_Change()
    GrdIndentAuth.TextMatrix(mRow, mCol) = txtValue.Text
    If mCol = 9 Then
        GrdIndentAuth.TextMatrix(mRow, 8) = Val(Val(GrdIndentAuth.TextMatrix(mRow, 7)) - Val(GrdIndentAuth.TextMatrix(mRow, 9)))
    End If
    If Val(txtValue.Text) > GrdIndentAuth.TextMatrix(mRow, 7) And mCol <> 12 Then
        MsgBox "Rejected Qty not allowed more than Invoice Qty"
        txtValue.Text = 0
    End If
End Sub

Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
         GrdIndentAuth_Click
    End If
End Sub

