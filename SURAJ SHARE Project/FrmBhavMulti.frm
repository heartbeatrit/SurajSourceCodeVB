VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Begin VB.Form FrmBhavMulti 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Bhav copy update"
   ClientHeight    =   6315
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11190
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6315
   ScaleWidth      =   11190
   WindowState     =   2  'Maximized
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridPerd 
      Height          =   4215
      Left            =   120
      TabIndex        =   9
      Top             =   1440
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   7435
      _Version        =   393216
      RowHeightMin    =   450
      AllowUserResizing=   1
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CheckBox chkF 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Future Bhavcopy"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   7680
      TabIndex        =   8
      Top             =   840
      Width           =   1935
   End
   Begin VB.CheckBox chkBSE 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "BSE Bhavcopy"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   7680
      TabIndex        =   7
      Top             =   480
      Width           =   1695
   End
   Begin VB.CheckBox chkNSE 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "NSE Bhavcopy"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   7680
      TabIndex        =   6
      Top             =   120
      Width           =   1695
   End
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   5
      Top             =   5940
      Width           =   11190
      _ExtentX        =   19738
      _ExtentY        =   661
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   4410
            MinWidth        =   4410
            TextSave        =   ""
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComCtl2.DTPicker DocDate 
      Height          =   375
      Left            =   960
      TabIndex        =   4
      Top             =   360
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Format          =   207814657
      CurrentDate     =   42390
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   600
      Top             =   1560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Select excel file"
      FileName        =   ".csv"
      Filter          =   ".csv"
   End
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
      Left            =   3840
      TabIndex        =   0
      ToolTipText     =   "Click here to fetch excel file"
      Top             =   360
      Width           =   3615
   End
   Begin XButtons.XButton cmdUpdate 
      Height          =   510
      Left            =   9840
      TabIndex        =   1
      Top             =   360
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   900
      ForeColor       =   0
      Caption         =   "&Update "
      Picture         =   "FrmBhavMulti.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   1182514
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Date "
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
      Left            =   120
      TabIndex        =   3
      Top             =   360
      Width           =   615
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Select File   :"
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
      Left            =   2520
      TabIndex        =   2
      Top             =   360
      Width           =   1335
   End
End
Attribute VB_Name = "FrmBhavMulti"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdUpdate_Click()
  If txtExcelFile.Text = "" Then Exit Sub
    Dim i As Double, rsItem As New ADODB.Recordset
    Dim WorkBook As New Excel.WorkBook, wSheet As New Excel.Worksheet, mMenu As String, mStr As String, mGrp As String, mGrp1 As String
    Excel.Application.Visible = True
    Set WorkBook = Excel.Workbooks.Open(txtExcelFile.Text)
    Set wSheet = WorkBook.ActiveSheet
    Dim y As Integer
    
    If chkNSE.Value = 1 Then
           For y = 1 To GridPerd.Rows - 1
            Dim mRow As Integer, mcol As Integer
            mRow = y
            mcol = 1
            GridPerd.Col = mcol
            GridPerd.Row = mRow
        If GridPerd.CellBackColor = vbGreen Then
    
            
            With wSheet
                For i = 2 To 6000
                    StatusBar1.Panels(1).Text = "Checking Row number : " + CStr(i)
                    If .Cells(i, 1) <> "" And UCase(.Cells(i, 9)) = "EQ" Then
                    
                      If Format(DocDate.Value, "DD-MMM-YYYY") = Format(.Cells(i, 9), "DD-MMM-YYYY") Then
                        
                        Dim mRs As New ADODB.Recordset
                        Dim mDataBase As String
                        mDataBase = GridPerd.TextMatrix(y, 1)
                        
                        If mDataBase <> "" Then
                        'mRs.Open "Select Distinct Databasename from  tfatperd where databasename in ('TFATDemo','TFATDSPL001','TFATNMJ001','TFATSILLP','TFATSSPL1') Order by 1", Xmain.gsDbSet, adOpenDynamic, adLockReadOnly
                        'If mRs.EOF <> True Then
                            'Do While mRs.EOF <> True
                                 'On Error Resume Next
                                'If FindValue("Select isnull(Name,'') From  " + mRs.Fields(0) + ".dbo.Sysobjects  Where name = 'BhavCopy'") <> "" Then
                                    DeleteData "" + mDataBase + ".dbo.BhavCopy", "SCRCode='" & .Cells(i, 8) & "' and Docdate = '" + Format(DocDate.Value, "DD-MMM-YYYY") + "' And EnteredBy = 'NSC'"
                                    OpenRsAdd rsItem, "" + mDataBase + ".dbo.BhavCopy"
                                    With rsItem
                                        rsItem.AddNew
                                        NullValueCheck rsItem
                                        !DocDate = Format(DocDate.Value, "DD-MMM-YYYY")
                                        !Scrcode = wSheet.Cells(i, 8)
                                        !Op = Val(wSheet.Cells(i, 15))
                                        !HIgh = Val(wSheet.Cells(i, 16))
                                        !Low = Val(wSheet.Cells(i, 17))
                                        !Closing = Val(wSheet.Cells(i, 18))
                                        !LastCl = Val(wSheet.Cells(i, 19))
                                        !PrevCl = Val(wSheet.Cells(i, 20))
                                        !NosTrade = Val(wSheet.Cells(i, 15))
                                        !Nosofshares = Val(wSheet.Cells(i, 27))
                                        !Netturn = Val(wSheet.Cells(i, 26))
                                        !EnteredBy = "NSC"
                                        .Update
                                        .Close
                                    End With
                        End If
                      End If         'End If
                             '   mRs.MoveNext
                            'Loop
                        'End If
                        'mRs.Close
                    Else
                        Exit For
                    End If
                Next
            End With
    End If
        Next
    
    
    ElseIf chkBSE.Value = 1 Then
        
      For y = 1 To GridPerd.Rows - 1
        
                 mRow = y
            mcol = 1
            GridPerd.Col = mcol
            GridPerd.Row = mRow
        If GridPerd.CellBackColor = vbGreen Then
   
        
        
        With wSheet
            For i = 2 To 6000
                StatusBar1.Panels(1).Text = "Checking Row number : " + CStr(i)
                If .Cells(i, 1) <> "" Then
                   ' Dim mRs As New ADODB.Recordset
                    'mRs.Open "Select Distinct Databasename from  tfatperd where databasename in ('TFATDemo','TFATDSPL001','TFATNMJ001','TFATSILLP','TFATSSPL1') Order by 1", Xmain.gsDbSet, adOpenDynamic, adLockReadOnly
                    'If mRs.EOF <> True Then
                        'Do While mRs.EOF <> True
                            ' On Error Resume Next
                         '   If FindValue("Select isnull(Name,'') From  " + mRs.Fields(0) + ".dbo.Sysobjects  Where name = 'BhavCopy'") <> "" Then
                          If Format(DocDate.Value, "DD-MMM-YYYY") = Format(.Cells(i, 9), "DD-MMM-YYYY") Then
                            
                            mDataBase = GridPerd.TextMatrix(y, 1)
                            If mDataBase <> "" Then
                                DeleteData "" + mDataBase + ".dbo.BhavCopy", "scrCode='" & .Cells(i, 6) & "' and Docdate = '" + Format(DocDate.Value, "DD-MMM-YYYY") + "' And EnteredBy <> 'NSC' and Enteredby <>'Future' "
                                '" + mRs.Fields(0) + ".dbo.
                                OpenRsAdd rsItem, "" + mDataBase + ".dbo.BhavCopy"
                                With rsItem
                                    rsItem.AddNew
                                    NullValueCheck rsItem
                                    !DocDate = Format(DocDate.Value, "DD-MMM-YYYY")
                                    !Scrcode = wSheet.Cells(i, 6)
                                    !Op = Val(wSheet.Cells(i, 15))
                                    !HIgh = Val(wSheet.Cells(i, 16))
                                    !Low = Val(wSheet.Cells(i, 17))
                                    !Closing = Val(wSheet.Cells(i, 18))
                                    !LastCl = Val(wSheet.Cells(i, 19))
                                    !PrevCl = Val(wSheet.Cells(i, 20))
                                    !NosTrade = Val(wSheet.Cells(i, 25))
                                    !Nosofshares = Val(wSheet.Cells(i, 27))
                                    !Netturn = Val(wSheet.Cells(i, 26))
                                    !EnteredBy = ""
                                    .Update
                                    .Close
                                End With
                            End If
                        End If
                            'mRs.MoveNext
                        'Loop
                    'End If
                    'mRs.Close
                Else
                    Exit For
                End If
            Next
        End With
   End If
       Next
    
    ElseIf chkF.Value = 1 Then
        For y = 1 To GridPerd.Rows - 1
        
                 mRow = y
            mcol = 1
            GridPerd.Col = mcol
            GridPerd.Row = mRow
        If GridPerd.CellBackColor = vbGreen Then
   
        
        
        With wSheet
            For i = 2 To 6000
                StatusBar1.Panels(1).Text = "Checking Row number : " + CStr(i)
                
                If .Cells(i, 2) <> "" Then
                   ' Dim mRs As New ADODB.Recordset
                    'mRs.Open "Select Distinct Databasename from  tfatperd where databasename in ('TFATDemo','TFATDSPL001','TFATNMJ001','TFATSILLP','TFATSSPL1') Order by 1", Xmain.gsDbSet, adOpenDynamic, adLockReadOnly
                    'If mRs.EOF <> True Then
                        'Do While mRs.EOF <> True
                            ' On Error Resume Next
                         '   If FindValue("Select isnull(Name,'') From  " + mRs.Fields(0) + ".dbo.Sysobjects  Where name = 'BhavCopy'") <> "" Then
                         If Format(DocDate.Value, "DD-MMM-YYYY") = Format(.Cells(i, 9), "DD-MMM-YYYY") Then
                             
                            mDataBase = GridPerd.TextMatrix(y, 1)
                            If mDataBase <> "" Then
                            
                                
                                Dim mExpDate As String
                                mExpDate = .Cells(i, 3)
                                Dim mScrCode As String
                                  If wSheet.Cells(i, 5) = "XX" Then
                                        mScrCode = Trim(wSheet.Cells(i, 2)) + "FUT"
                                    ElseIf wSheet.Cells(i, 5) = "CE" Then
                                        mScrCode = Trim(wSheet.Cells(i, 2)) + "CE"
                                    ElseIf wSheet.Cells(i, 5) = "PE" Then
                                        mScrCode = Trim(wSheet.Cells(i, 2)) + "PE"
                                    End If
                                   
                                DeleteData "" + mDataBase + ".dbo.BhavCopyFO", "scrCode='" & mScrCode & "' and Docdate = '" + Format(DocDate.Value, "DD-MMM-YYYY") + "' And EnteredBy = 'FUTURE' and ExpDate='" + Format(mExpDate, "DD-MMM-YYYY") + "' and StrikePrice='" + CStr(.Cells(i, 4)) + "'"
                                '" + mRs.Fields(0) + ".dbo.
                                OpenRsAdd rsItem, "" + mDataBase + ".dbo.BhavCopyFO"
                                With rsItem
                                    rsItem.AddNew
                                    NullValueCheck rsItem
                                    !DocDate = Format(DocDate.Value, "DD-MMM-YYYY")
                                    !Scrcode = mScrCode
                                    !Op = Val(wSheet.Cells(i, 6))
                                    !HIgh = Val(wSheet.Cells(i, 7))
                                    !Low = Val(wSheet.Cells(i, 8))
                                    !Closing = Val(wSheet.Cells(i, 9))
                                    !ExpDate = Format(wSheet.Cells(i, 3), "DD-MMM-YYYY")
                                    '!LastCl = Val(wSheet.Cells(i, 9))
                                    '!PrevCl = Val(wSheet.Cells(i, 10))
                                    '!NosTrade = Val(wSheet.Cells(i, 11))
                                    '!Nosofshares = Val(wSheet.Cells(i, 12))
                                    '!Netturn = Val(wSheet.Cells(i, 13))
                                    !EnteredBy = "Future"
                                    !StrikePrice = wSheet.Cells(i, 4)
                                    !OptionType = wSheet.Cells(i, 5)
                                    .Update
                                    .Close
                                End With
                            End If
                        End If
                            'mRs.MoveNext
                        'Loop
                    'End If
                    'mRs.Close
                Else
                    Exit For
                End If
            Next
        End With
   End If
        Next
    End If
    
    
    
    MsgBox "Updated", vbOKOnly + vbInformation
End Sub

Private Sub Form_Load()
       Dim mStr As String
    If FindValue("Select Name from sysobjects where name = 'BhavCopy'") = "" Then
        mStr = " Create Table BhavCopy" _
         & " (Docdate datetime,ScrCode varchar(100),Op Money,High Money,Low Money,Closing Money,LastCl MOney,PrevCl MOney,NosTrade Money ," _
         & " Nosofshares Money,Netturn Money)"
        Xmain.gsDbDbf.Execute mStr
     End If
    If FindValue("Select Name from sysobjects where name = 'BhavCopyFO'") = "" Then
        mStr = " Create Table BhavCopyFO " _
         & " (Docdate datetime,ScrCode varchar(100),Op Money,High Money,Low Money,Closing Money,LastCl MOney,PrevCl MOney,NosTrade Money ," _
         & " Nosofshares Money,Netturn Money,Touchvalue MOney,Recordkey varchar(10),EnteredBy varchar(100),Authorise varchar(3),AuthIds varchar(100),HWSerial varchar(10),HWserial2 varchar(10),ExpDate Datetime,StrikePrice varchar(50),OptionType varchar(10))"
        Xmain.gsDbDbf.Execute mStr
     End If
    If FindValue("SELECT Distinct isnull(Column_NAME,'') FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Bhavcopy' And Column_Name='EXPDate'") = "" Then
            Xmain.gsDbDbf.Execute "ALTER TABLE BhavCopy Add ExpDate datetime"
    End If
     
     DocDate.Value = Now
     
     
    Dim rsbranch As New ADODB.Recordset, i As Integer
    rsbranch.Open "Select Distinct Databasename,isnull((Select Top 1 Name From TfatComp Where Code=TfatPerd.Code),'') as Comp,Code from TfatPerd Order By 3", Xmain.gsDbSet, adOpenStatic, adLockReadOnly, adCmdText
    i = 1
    
    GridPerd.Rows = 2
    GridPerd.Cols = 2
   ' GridPerd.TextMatrix(0, 1) = "Year Start Date "
   ' GridPerd.TextMatrix(0, 2) = "Year End Date"
    GridPerd.TextMatrix(0, 1) = "Database Name "
    GridPerd.TextMatrix(0, 0) = "Company Name "
    If rsbranch.EOF = False Then
        rsbranch.MoveFirst
      '  mstr = rsbranch.Fields("name")
            Do Until rsbranch.EOF
               ' GridPerd.TextMatrix(i, 1) = Format(rsbranch!StartDate, "DD/MM/YYYY")
               ' GridPerd.TextMatrix(i, 2) = Format(rsbranch!LastDate, "DD/MM/YYYY")
                GridPerd.TextMatrix(i, 1) = rsbranch!DatabaseName
                GridPerd.TextMatrix(i, 0) = rsbranch.Fields(1)
                
                i = i + 1
                GridPerd.Rows = GridPerd.Rows + 1
                rsbranch.MoveNext
            Loop
    End If
    rsbranch.Close
    
End Sub

Private Sub GridPerd_DblClick()
    Dim mRow As Integer, mcol As Integer
    mRow = GridPerd.RowSel
    mcol = GridPerd.ColSel
    GridPerd.Col = mcol
    GridPerd.Row = mRow
    If GridPerd.CellBackColor = vbWhite Then
        GridPerd.CellBackColor = vbGreen
    Else
        GridPerd.CellBackColor = vbWhite
    End If
    
End Sub

Private Sub txtExcelFile_click()
    With CommonDialog1
        .InitDir = App.Path
        .ShowOpen
        txtExcelFile.Text = CommonDialog1.FileName
    End With
End Sub
Public Function OpenRsAdd(ByVal xDb As ADODB.Recordset, ByVal xTable As String, Optional ByVal xSqlstr As String = "")
    xDb.CursorLocation = adUseClient
    xDb.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xTable + " where 1=2"), Xmain.gsDbDbf, adOpenKeyset, adLockPessimistic, adCmdText
End Function
Public Function DeleteData(xTable As String, Optional xWhere As String)
    Xmain.gsDbDbf.Execute "Delete from " + xTable + IIf(Trim(xWhere) <> "", " Where " + xWhere, "")
End Function
Public Function TouchValueGet() As Currency
    Dim mStr As String
    TouchValueGet = Val(Format(FindValue("Select getdate()"), "YYYYMMDDHHMM"))
End Function

Public Function NullValueCheck(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        'Debug.Print CStr(xdatabase.Fields(i).Type) + "  " + xdatabase.Fields(i).Name
        If (xdatabase.Fields(i).Value = Empty Or IsNull(xdatabase.Fields(i).Value) = True) And InStr(UCase(xdatabase.Fields(i).Name), "KEY") = 0 Then
            If xdatabase.Fields(i).Type = 200 Then  'varchar
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 6 Then 'money
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 5 Then 'float
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 3 Then 'int
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 135 Then 'datetime
                xdatabase.Fields(i) = "01/01/1900"
            ElseIf xdatabase.Fields(i).Type = 131 Then 'numeric
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 201 Then 'text
                xdatabase.Fields(i) = ""
            ElseIf xdatabase.Fields(i).Type = 11 Then 'bit
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 2 Then 'smallint
                xdatabase.Fields(i) = 0
            ElseIf xdatabase.Fields(i).Type = 17 Then 'TinyInt
                xdatabase.Fields(i) = 0
            End If
        End If
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "HWSERIAL2" Then xdatabase.Fields(i).Value = gHWSERial
        If UCase(xdatabase.Fields(i).Name) = "AUTHIDS" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "AUTHORISE" Then xdatabase.Fields(i).Value = "A00"
        If UCase(xdatabase.Fields(i).Name) = "ENTEREDBY" Then xdatabase.Fields(i).Value = gUser
        If UCase(xdatabase.Fields(i).Name) = "BRANCH" Then xdatabase.Fields(i).Value = gBranch
        If UCase(xdatabase.Fields(i).Name) = "TOUCHVALUE" Then xdatabase.Fields(i).Value = TouchValueGet
    Next
End Function


