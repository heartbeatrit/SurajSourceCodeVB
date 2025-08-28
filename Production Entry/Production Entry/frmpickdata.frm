VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form frmpickdata 
   BackColor       =   &H00808080&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4965
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   10125
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmpickdata.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4965
   ScaleWidth      =   10125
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
      Left            =   3840
      TabIndex        =   5
      Top             =   4320
      Width           =   3015
   End
   Begin MSAdodcLib.Adodc rsRep 
      Height          =   330
      Left            =   7320
      Top             =   240
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridData 
      Height          =   3615
      Left            =   360
      TabIndex        =   0
      Top             =   600
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   6376
      _Version        =   393216
      RowHeightMin    =   350
      BackColorFixed  =   14737632
      BackColorBkg    =   16777215
      WordWrap        =   -1  'True
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   8640
      TabIndex        =   2
      Top             =   4320
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "frmpickdata.frx":000C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2690572
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   465
      Left            =   7530
      TabIndex        =   1
      Top             =   4320
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Accept"
      Picture         =   "frmpickdata.frx":0566
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2690572
   End
   Begin XButtons.XButton cmdSelectAll 
      Height          =   465
      Left            =   360
      TabIndex        =   4
      Top             =   4320
      Visible         =   0   'False
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Select All"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   2690572
   End
   Begin VB.Label Label1 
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
      Left            =   2520
      TabIndex        =   6
      Top             =   4320
      Width           =   1095
   End
   Begin VB.Label lblheading 
      BackStyle       =   0  'Transparent
      Caption         =   "Pick Data"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   12
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   360
      TabIndex        =   3
      Top             =   240
      Width           =   4335
   End
   Begin VB.Shape Shape1 
      BackStyle       =   1  'Opaque
      Height          =   4815
      Left            =   75
      Top             =   75
      Width           =   9975
   End
End
Attribute VB_Name = "frmpickdata"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Public mFormOpen As String
    Public mlinkdocno As String
    Public mPartycode As String
    Public mRepCode As String
    Public mRepStr As String
    Public mGridBase As Boolean
    Public mMultiSelect As Boolean
    Public mQty As Currency, mColSel As Integer, mBatch As Boolean, mqty2 As Currency, mDate As String
    Dim mRowSel As Integer, i As Integer

Private Sub cmdaccept_Click()
    mQty = 0
    If mMultiSelect = True Then
        mlinkdocno = ""
        For i = 1 To griddata.Rows - 1
            griddata.Row = i
            griddata.Col = 1
            If griddata.CellBackColor = vbGreen Then
                If Me.Tag = "ChildWorkOrder" Or Me.Tag = "WorkOrder" Or Me.Tag = "WorkOrder1" Or Me.Tag = "Ordersstk1" Then
                    If Me.Tag <> "WorkOrder1" And Me.Tag <> "Ordersstk1" Then
                        mlinkdocno = mlinkdocno + "'" + griddata.TextMatrix(i, 1) + "" + griddata.TextMatrix(i, 2) + "" + griddata.TextMatrix(i, 3) + "" + griddata.TextMatrix(i, 4) + "',"
                    ElseIf Me.Tag = "Ordersstk1" Then
                        mlinkdocno = mlinkdocno + "'" + griddata.TextMatrix(i, 1) + "" + griddata.TextMatrix(i, 2) + "" + griddata.TextMatrix(i, 3) + "" + griddata.TextMatrix(i, 4) + "" + griddata.TextMatrix(i, 5) + "',"
                    Else
                        mlinkdocno = mlinkdocno + "'" + griddata.TextMatrix(i, 1) + "" + griddata.TextMatrix(i, 2) + "" + griddata.TextMatrix(i, 3) + "" + griddata.TextMatrix(i, 6) + "" + griddata.TextMatrix(i, 4) + "',"
                    End If
                ElseIf Me.Tag = "UNGRN" Then
                    mlinkdocno = mlinkdocno + "'" + griddata.TextMatrix(i, 1) + "" + griddata.TextMatrix(i, 2) + "" + griddata.TextMatrix(i, 3) + "" + griddata.TextMatrix(i, 4) + "',"
                ElseIf Me.Tag = "SOrder" Then
                        'mlinkdocno = ""
                        mlinkdocno = mlinkdocno + "'" + griddata.TextMatrix(i, 1) + "" + griddata.TextMatrix(i, 2) + "" + griddata.TextMatrix(i, 3) + "" + griddata.TextMatrix(i, 5) + "" + griddata.TextMatrix(i, 4) + "',"
                Else
                    mlinkdocno = mlinkdocno + "'" + griddata.TextMatrix(i, 1) + "',"
                End If
            End If
        Next
        If mlinkdocno <> "" Then
            mlinkdocno = Mid(mlinkdocno, 1, Len(mlinkdocno) - 1)
        End If
    Else
        mRowSel = griddata.RowSel
        If Me.Tag = "WOProcess" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1)
        'ElseIf Me.Tag = "SOrder" Then
        '    mLinkDocno = GridData.TextMatrix(mRowSel, 1) + GridData.TextMatrix(mRowSel, 2) + GridData.TextMatrix(mRowSel, 3) + GridData.TextMatrix(mRowSel, 5) + GridData.TextMatrix(mRowSel, 4)
        ElseIf Me.Tag = "SOrder" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1) + griddata.TextMatrix(mRowSel, 2) + griddata.TextMatrix(mRowSel, 3) + griddata.TextMatrix(mRowSel, 4)
        ElseIf Me.Tag = "WorkOrder" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1) + griddata.TextMatrix(mRowSel, 2) + griddata.TextMatrix(mRowSel, 3) + griddata.TextMatrix(mRowSel, 4)
        ElseIf Me.Tag = "WorkOrder1" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1) + griddata.TextMatrix(mRowSel, 2) + griddata.TextMatrix(mRowSel, 3) + griddata.TextMatrix(mRowSel, 6) + griddata.TextMatrix(mRowSel, 4)
        ElseIf Me.Tag = "WorkOrderAddon" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1) + griddata.TextMatrix(mRowSel, 2) + griddata.TextMatrix(mRowSel, 3) + griddata.TextMatrix(mRowSel, 6) + griddata.TextMatrix(mRowSel, 4)
        ElseIf Me.Tag = "ChildWorkOrder" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1) + griddata.TextMatrix(mRowSel, 2) + griddata.TextMatrix(mRowSel, 3) + griddata.TextMatrix(mRowSel, 4)
        ElseIf Me.Tag = "Batch" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1)
            mQty = Val(griddata.TextMatrix(mRowSel, 2))
            mqty2 = Val(griddata.TextMatrix(mRowSel, 3))
            griddata.TopRow = griddata.Rows - 1
        ElseIf Me.Tag = "Indent" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1)
        ElseIf Me.Tag = "ParentBatch" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1) + griddata.TextMatrix(mRowSel, 2) + griddata.TextMatrix(mRowSel, 3) + griddata.TextMatrix(mRowSel, 5) + griddata.TextMatrix(mRowSel, 4)
        ElseIf Me.Tag = "IndentFetch" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1) + griddata.TextMatrix(mRowSel, 2) + griddata.TextMatrix(mRowSel, 3) + griddata.TextMatrix(mRowSel, 4)
        ElseIf Me.Tag = "Gatepass" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 1)
            mDate = griddata.TextMatrix(mRowSel, 2)
        ElseIf Me.Tag = "Advance License" Then
            mlinkdocno = griddata.TextMatrix(mRowSel, 2)
        Else
        
            mlinkdocno = griddata.TextMatrix(mRowSel, 1)
        End If
    End If
    mMultiSelect = True
    Me.Tag = mlinkdocno
    Me.Hide
    If gSubtype = "MP" Then
       frmmfg.txtWonumber.Locked = True
    End If
End Sub
Private Sub cmdcancel_Click()
    Unload frmpickdata
End Sub

Private Sub cmdSelectAll_Click()
    Dim x As Integer
    With griddata
        For i = .FixedRows To .Rows - 1
            .Row = i
            For x = 1 To .Cols - 1
                .Col = x
                If cmdSelectAll.Caption = "&Select All" Then
                    .CellBackColor = vbGreen
                Else
                    .CellBackColor = vbWhite
                End If
            Next
        Next
    End With
    If cmdSelectAll.Caption = "&Select All" Then
        cmdSelectAll.Caption = "&Unselect All"
    Else
        cmdSelectAll.Caption = "&Select All"
    End If
End Sub

Private Sub Form_Activate()
    pointerglass
    formcenter frmpickdata
    'mRepCode = ""
    If mRepCode = "" Then
        If Me.Tag = "Process" Then
            mRepStr = "select processcode from processmaster order by processcode"
            mRepCode = ""
        ElseIf Me.Tag = "SOrder" Then
            LblHeading.Caption = "Pick From Order"
            mRepCode = "PICKDATA - ORDER"
            If gSubtype <> "OC" Then
            mRepStr = " from OrdersStk as a" & _
                " inner join itemmaster on itemmaster.code=a.code" & _
                " where A.Branch ='" + gBranch + "' And a.subtype='OS' and a.Pending>0 and (a.CloseFlag=0 And a.CancFlag=0) And A.YearCode+A.Type+A.Prefix+A.sno+A.Srl not in (Select Distinct WoParent from WorkOrder Where Right(Type,1)<>'L' And WoParent<>'') " & _
                " And  A.Type<>'SOR' And A.Type<>'SOD'" & _
                " order by a.docDate,a.srl,a.Sno"
            
            End If
        ElseIf Me.Tag = "WorkOrder" Then
            If gSubtype = "IP" Then mMultiSelect = True
            LblHeading.Caption = "Pick From WorkOrder"
            mRepCode = "PICKDATA - WORKORDER"
            If mRepStr = "" Then
                mRepStr = " from WorkOrder as a" & _
                    " inner join itemmaster on itemmaster.code=a.code Where A.Branch ='" + gBranch + "'" & _
                    " order by a.docdate,a.type,a.srl"
            End If
        ElseIf Me.Tag = "WorkOrder1" Then
            If gSubtype = "IP" Or gSubtype = "MR" Then mMultiSelect = True
            LblHeading.Caption = "Pick From WorkOrder"
            mRepCode = "PICKDATA - WORKORDER"
           If gType = "SMM" Then
                mRepStr = " from workorderstk as a " & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " Inner Join WorkOrder b on A.Branch = B.Branch And A.YEarcode = B.YearCode And A.Type =B.Type And A.Prefix = B.Prefix And A.Srl = B.Srl And A.ProcessCode = B.Sno " & _
                    " Left Join Addon@D D on B.Branch = D.Branch And B.Yearcode = D.YearCode And B.Type =D.Type And B.Prefix = D.Prefix And B.Sno = D.Sno And B.Srl = D.Srl " & _
                    " Where A.Branch='" + gBranch + "' And  Left(A.Authorise,1) = 'A' And Right(A.Type,1)<>'L' And B.Pending <>0  and " & _
                    " a.yearcode+a.Type+a.Prefix+a.sno+ a.Srl not in (Select Wonumber from IndentStk Where branch=a.Branch and WONumber=a.Yearcode+a.type+a.prefix+a.srl) " & _
                    " " & _
                    " order by a.docdate,a.type,a.srl,a.Sno"
           Else
            mRepStr = " from WorkOrder as a" & _
                " inner join itemmaster on itemmaster.code=a.code" & _
                " Where A.Branch = '" + gBranch + "' And Left(a.Authorise,1)='A' And Right(A.Type,1)<>'L' And A.Pending <>0 and  " & _
                " a.Yearcode+a.type+a.prefix+a.sno+a.srl not in (Select WoNumber from IndentStk where branch=a.Branch and WONumber=a.yearcode+a.Type+a.Prefix+a.sno+a.Srl)" & _
                " order by a.docdate,a.type,a.srl,a.sno"
            End If
        ElseIf Me.Tag = "ChildWorkOrder" Then
            LblHeading.Caption = "Pick From WorkOrder"
            mRepCode = "PICKDATA - WORKORDER"
            mRepStr = " from WorkOrder as a" & _
                " inner join itemmaster on itemmaster.code=a.code" & _
                " Inner Join workorder W On W.Branch = A.Branch And W.YearCode+W.Type+W.Sno+W.Srl = A.WoParent " & _
                " Inner Join Ordersstk O on O.Branch = W.Branch And O.YearCode+O.Type+O.Prefix+O.sno+O.Srl = W.WoPArent " & _
                " Where A.Branch = '" + gBranch + "' And Cast(A.Pending as money) <> Cast(A.Qty as Money) And O.YearCode+O.Type+O.Prefix+O.Sno+O.Srl in (" + FrmSaleChalan.txtWOOrderNo.text + ") And " + IIf(gCompany = "SURAJ", " SubString(a.Type,3,1)='L'", "a.Type<>''") & _
                " order by a.Yearcode,a.srl,A.Sno"
                mMultiSelect = True
        ElseIf Me.Tag = "Batch" Then
            mRepCode = "PICKDATA - BATCH"
        ElseIf Me.Tag = "WasteTransfer" Then
            mRepCode = "WasteTransfer"
        ElseIf Me.Tag = "IndentFetch" Then
            mMultiSelect = False
            mRepCode = "IndentFetch"
        ElseIf Me.Tag = "ISSUEPICKUP" Then
            mMultiSelect = True
            'mRepCode = "IndentFetch"
        End If
    End If
    
    '9428600457
    If UCase(Mid(mRepStr, 1, 6)) <> "SELECT" Then
        Call griddataentrysetting(mRepCode, mRepStr, griddata)
    Else
      '  On Error Resume Next
        Dim rsRep As New ADODB.Recordset
        rsRep.CursorLocation = adUseClient
        rsRep.Open mRepStr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rsRep.EOF = False Then
            Set griddata.DataSource = rsRep
            gridheading
        End If
        rsRep.Close
    End If
    griddata.ColWidth(0) = 0
    pointerdefault
    If UCase(Me.Tag) = "BATCH" Then
        'GridData.ColWidth(6) = 3000
    End If
    
    If Me.Tag = "ParentBatch" Then
        With griddata
            'YearCode,Type,Prefix,Srl,SNo,DOcDate,ItemCode,ItemName,Batch,Qty,Pending
            .ColWidth(0) = 0
            .ColWidth(1) = 800
            .ColWidth(2) = 0
            .ColWidth(3) = 800
            .ColWidth(4) = 800
            .ColWidth(5) = 700
            .ColWidth(6) = 1200    'DocDate
            .ColWidth(7) = 1500
            .ColWidth(8) = 4000
            .ColWidth(9) = 1500   'Batch
            .ColWidth(9) = 1000
            .ColWidth(9) = 1000
        End With
    ElseIf Me.Tag = "WorkOrder" Then
        griddata.ColWidth(4) = 2500
    End If
    If UCase(Me.Tag) = "WOPROCESS" Then
        griddata.ColWidth(1) = 3000
    End If
    
    If mMultiSelect = True And UCase(Me.Tag) <> "BATCH" Then cmdSelectAll.Visible = True
End Sub

Private Sub griddata_Click()
    'Set GridData.Sort = MSHierarchicalFlexGridLib.flexSortGenericAscending
     GridSorting griddata
End Sub

Private Sub griddata_DblClick()
    If mMultiSelect = True Then
        With griddata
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
    Else
        cmdaccept_Click
    End If
End Sub

Private Function gridheading()
    With griddata
        If mRepCode = "PROCESSLIST" Then
            .ColWidth(0) = 0
            .ColWidth(1) = 2000
        ElseIf mRepCode = "IndentFetch" Then
            mRepStr = "Select I.YearCode,I.Type,I.Prefix,I.Sno,I.Srl,I.Sno,Convert(varchar(10),I.DocDate,103) as [Doc Date]" _
                & "I.Code as [Product COde],M.Name as [Product Name],I.xGrade as Grade,I.xOD as OD,I.xThk as Thickness,I.xLength as Length" _
                & " from IndentStk I "
            .ColWidth(0) = 0
            .ColWidth(1) = 500
            .ColWidth(2) = 0
            .ColWidth(3) = 0
            .ColWidth(4) = 900
            .ColWidth(5) = 1200
        End If
    End With
End Function

Private Sub txtSearch_Change()
    mColSel = griddata.ColSel
    mRowSel = griddata.RowSel
    For i = griddata.FixedRows To griddata.Rows - 1
        If InStr(UCase(griddata.TextMatrix(i, mColSel)), UCase(TxtSearch.text)) <> 0 Then
            griddata.Row = i
            griddata.Col = mColSel
            griddata.TopRow = i
            griddata.SetFocus
            Exit For
        End If
    Next
    TxtSearch.SetFocus
End Sub

Public Function GridSorting(Grid As MSHFlexGrid)
    If Grid.Row = 1 And Grid.RowSel = Grid.Rows - 1 Then
        Grid.Sort = MSHierarchicalFlexGridLib.SortSettings.flexSortGenericAscending
    End If
End Function


