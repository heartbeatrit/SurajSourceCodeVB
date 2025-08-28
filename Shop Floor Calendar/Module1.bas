Attribute VB_Name = "Module1"
Option Explicit
    Public gUser As String
    Public gBranch As String
    Public gHWSerial As String
    Public gHWSerial2 As String
    Public gYearcode As String
    Public gNature001 As String
    Public gnTfatSet As String
    
    Public gMaintype As String
    Public gSubtype As String
    Public gType As String
    Public gCompcode As String
    Public gPerd As String
    Public gEntrymode As String
    Public gPrefix As String
    Public gSrl As String
    
    'Global variable from controlpara
    Public gsExciseDec As Integer
    Public mFilesno As Integer
    Public gCompany As String
    Public CnnDatabase As New ADODB.Connection
    Public yearstdate As String
    Public yeareddate As String
    Public gUserAdd As Boolean, gUserEdit As Boolean
    Public gUserId As String
    
Public Sub main()
    gBranch = Trim(Mid(Command(), 12, 6))
    gUser = Trim(Mid(Command(), 18, 10))
    gYearcode = Mid(Command(), 1, 11)
    
    gUser = "Super"
    gBranch = "RPLABD"
    gYearcode = "00101042010"
    
    CnnDatabase.Open "Provider=Microsoft.jet.oledb.4.0;" & "Data Source=" + App.Path + "\GeneralData.mdb"
    Dim rsmain As New ADODB.Recordset
    Dim mdatabase As String
    Dim msqlserver As String
    Dim msoftware As String
    rsmain.CursorLocation = adUseClient
    rsmain.Open "select * from sqlserver", CnnDatabase, adOpenKeyset, adLockPessimistic
    If rsmain.EOF = False Then
       mdatabase = rsmain.Fields("databasename")
       msqlserver = rsmain.Fields("servername")
       msoftware = rsmain.Fields("software")
       gBranch = rsmain.Fields("branch")
       gnTfatSet = rsmain.Fields("nTfatSet")
    End If
    rsmain.Close
    CnnDatabase.Close
    Dim mconnstr As String
    mconnstr = "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" + msqlserver + ";Initial Catalog=" + mdatabase
    CnnDatabase.ConnectionString = mconnstr
    CnnDatabase.Open
    CnnDatabase.CommandTimeout = 500
    yearstdate = "01/04/2008"
    yeareddate = "31/03/2009"

    
        
    If FindValue("select IsNull(xAdd,'') as xAdd from " + gnTfatSet + ".dbo.tfatuseropt where Ids='" + gUser + "' and Right(descr,3)='PPP' and xAdd='Y'") = "Y" Then
        gUserAdd = True
    Else
        gUserAdd = False
    End If
    
    If FindValue("select IsNull(xEdit,'') as xEdit from " + gnTfatSet + ".dbo.tfatuseropt where Ids='" + gUser + "' and Right(descr,3)='PPP' and xEdit='Y'") = "Y" Then
        gUserEdit = True
    Else
        gUserEdit = False
    End If
    
    If gUserAdd = False And UCase(gUser) <> "SUPER" Then Exit Sub
    
    FrmSchedule.Show
End Sub


Public Function comboboxaddfromdata(cmbdata As ComboBox, msqlstr As String, fldname As String)
    cmbdata.Clear
    Dim rscnn As New ADODB.Recordset
    rscnn.CursorLocation = adUseClient
    rscnn.Open msqlstr, CnnDatabase, adOpenKeyset, adLockReadOnly
    If rscnn.EOF = False Then
        rscnn.MoveFirst
        If fldname <> "" Then
            Do Until rscnn.EOF
                cmbdata.AddItem rscnn.Fields(fldname)
                rscnn.MoveNext
            Loop
        Else
            Do Until rscnn.EOF
                cmbdata.AddItem rscnn.Fields(0)
                rscnn.MoveNext
            Loop
        End If
    End If
    rscnn.Close
End Function

Public Function listboxaddfromdata(lstbox As ListBox, msqlstr As String, fldname As String)
    lstbox.Clear
    Dim rscnn As New ADODB.Recordset
    rscnn.CursorLocation = adUseClient
    rscnn.Open msqlstr, CnnDatabase, adOpenKeyset, adLockReadOnly
    If rscnn.EOF = False Then
        rscnn.MoveFirst
        Do Until rscnn.EOF
            lstbox.AddItem rscnn.Fields(fldname)
            rscnn.MoveNext
        Loop
    End If
    rscnn.Close
End Function

Public Function FindValue(ByVal msqlstr As String)
    Dim rs As New ADODB.Recordset
    FindValue = ""
    rs.CursorLocation = adUseClient
    rs.Open msqlstr, CnnDatabase, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then FindValue = rs.Fields(0)
    If IsNull(FindValue) = True Then FindValue = ""
    rs.Close
End Function

Public Function numtxt(keyvalue As Integer, keystring As TextBox)
    If Val(keystring.Text) = 0 Then keystring.Text = ""
    If keyvalue = 8 Then
        If keystring.Text <> "" Then
            If Len(keystring.Text) <= 1 Then
                keystring.Text = ""
            Else
                keystring.Text = Mid(keystring, 1, Len(keystring.Text) - 1)
                keystring.SelStart = Len(keystring.Text) + 1
            End If
        End If
    End If
    If keyvalue >= 48 And keyvalue <= 57 Then
        keyvalue = keyvalue
    Else
        If keyvalue = 46 Then
            keyvalue = keyvalue
        Else
            keyvalue = 0
        End If
    End If
End Function

Public Function numtxtnodec(keyvalue As Integer, keystring As TextBox)
    If Val(keystring.Text) = 0 Then keystring.Text = ""
    If keyvalue = 8 Then
        If keystring.Text <> "" Then
            If Len(keystring.Text) <= 1 Then
                keystring.Text = ""
            Else
                keystring.Text = Mid(keystring, 1, Len(keystring.Text) - 1)
                keystring.SelStart = Len(keystring.Text) + 1
            End If
        End If
    End If
    If keyvalue >= 48 And keyvalue <= 57 Then
        keyvalue = keyvalue
    Else
        keyvalue = 0
    End If
End Function

Public Function getprefix(ByVal mprefixstyle As String, ByVal mDocDate As String)
    getprefix = ""
    If mprefixstyle = "M" Then getprefix = "        "
End Function

Public Function FindSno(ByVal mSno As String)
    If (Val(mSno) + 1) > 9999 And (Val(mSno) + 1) < 100000 Then mSno = Trim(Str(Val(mSno) + 1))
    If (Val(mSno) + 1) > 999 And (Val(mSno) + 1) < 10000 Then mSno = "0" + Trim(Str(Val(mSno) + 1))
    If (Val(mSno) + 1) > 99 And (Val(mSno) + 1) < 1000 Then mSno = "00" + Trim(Str(Val(mSno) + 1))
    If (Val(mSno) + 1) > 9 And (Val(mSno) + 1) < 100 Then mSno = "000" + Trim(Str(Val(mSno) + 1))
    If (Val(mSno) + 1) < 10 Then mSno = "0000" + Trim(Str(Val(mSno) + 1))
    FindSno = mSno
End Function

Public Function unitconversionfind(xitemcode As String, xunit As String, lblunit1 As Label, txtfactor As TextBox, lbloperator As Label, txtqty1 As TextBox)
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open "select * from unitconversion where code='" + xitemcode + "' and unit1code<>'" + xunit + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.EOF = False Then
        lblunit1.Caption = rsFind.Fields("unit1code")
        txtfactor.Text = rsFind.Fields("factor1")
        lbloperator.Caption = rsFind.Fields("operator1")
        txtqty1.Visible = True
        
        lblunit1.Visible = True
        txtfactor.Visible = True
        lbloperator.Visible = True
    Else
        lblunit1.Visible = False
        txtfactor.Visible = False
        lbloperator.Visible = False
        txtqty1.Visible = False
    End If
    rsFind.Close
End Function

Public Function unitconversion(txtfactor As TextBox, lbloperator As Label, txtQty As TextBox, txtqty1 As TextBox, xqty As Integer, xunit1 As String, xunit2 As String)
    If xunit2 = "" Then Exit Function
    If xunit1 = xunit2 Then Exit Function
    If xqty = 1 Then
        If lbloperator.Caption = "/" Then txtQty.Text = Val(txtqty1.Text) * Val(txtfactor.Text)
        If lbloperator.Caption = "-" Then txtQty.Text = Val(txtqty1.Text) + Val(txtfactor.Text)
        If lbloperator.Caption = "+" Then txtQty.Text = Val(txtqty1.Text) - Val(txtfactor.Text)
        If lbloperator.Caption = "*" Then txtQty.Text = Val(txtqty1.Text) / Val(txtfactor.Text)
    Else
        If lbloperator.Caption = "*" Then txtqty1.Text = Val(txtQty.Text) * Val(txtfactor.Text)
        If lbloperator.Caption = "+" Then txtqty1.Text = Val(txtQty.Text) + Val(txtfactor.Text)
        If lbloperator.Caption = "-" Then txtqty1.Text = Val(txtQty.Text) - Val(txtfactor.Text)
        If lbloperator.Caption = "/" Then txtqty1.Text = Val(txtQty.Text) / Val(txtfactor.Text)
    End If
End Function

Public Function tempfilecreate(ByVal xbasetable As String, xSqlstr As String)
    tempfilecreate = ""
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
       tempfilecreate = Mid(rs.Fields("name"), 8, Len(rs.Fields("name")) - 1)
    End If
    rs.Close
    If tempfilecreate <> "" Then
        tempfilecreate = "TempOth" + Trim(Str(Val(tempfilecreate) + 1))
    Else
        tempfilecreate = "TempOth10001"
    End If
    rs.CursorLocation = adUseClient
    If tempfilecreate <> "" Then
        If xSqlstr = "" Then
            rs.Open "select * into " + tempfilecreate + " from " + xbasetable + " where 1=2", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        Else
            rs.Open "select * into " + tempfilecreate + " from " + xbasetable + " where " + xSqlstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        End If
    End If
End Function

Public Function tempfiledelete(ByVal xtable As String)
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "select name from sysobjects where name='" + xtable + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
        rs.Close
        rs.CursorLocation = adUseClient
        rs.Open "drop table " + xtable, CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    Else
        rs.Close
    End If
End Function

Public Function griddataentrysetting(xrepcode As String, xSqlstr As String, xgrid As MSHFlexGrid)
    xgrid.Cols = 2
    xgrid.Rows = 2
    xgrid.FixedCols = 1
    xgrid.FixedRows = 1
    
    Dim xrepstr As String
    Dim rsrep As New ADODB.Recordset
    Dim rsdata As New ADODB.Recordset
    Dim msortedon As String
    msortedon = FindValue("select sortedon from " + gnTfatSet + ".dbo.tfatsearch where code='" + xrepcode + "' and sno=0 order by sno")
    rsrep.CursorLocation = adUseClient
    rsrep.Open "select * from " + gnTfatSet + ".dbo.tfatsearch where code='" + xrepcode + "' and sno<>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsrep.EOF = False Then
        xrepstr = "select "
        rsrep.MoveFirst
        Do Until rsrep.EOF
            If Mid(rsrep.Fields("ColField"), 1, 1) = "~" Then
                xrepstr = xrepstr + " '' as rs" + Trim(Str(rsrep.Fields("sno"))) + ","
            Else
                If Trim(rsrep.Fields("ColField")) <> "" Then
                    xrepstr = xrepstr + rsrep.Fields("ColField") + "  as rs" + Trim(Str(rsrep.Fields("sno"))) + ","
                Else
                    xrepstr = xrepstr + "'' as rs" + Trim(Str(rsrep.Fields("sno"))) + ","
                End If
            End If
            rsrep.MoveNext
        Loop
          
        If xrepstr <> "" Then
            xrepstr = Mid(xrepstr, 1, Len(xrepstr) - 1)
            xrepstr = xrepstr + " " + xSqlstr
            rsrep.MoveFirst
            If Trim(msortedon) <> "" Then xrepstr = xrepstr + " order by " + msortedon
            rsdata.CursorLocation = adUseClient
            rsdata.Open xrepstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
            If rsdata.EOF = False Then
                Set xgrid.DataSource = rsdata
                rsrep.MoveFirst
                Dim mx As Integer
                mx = 1
                Do Until rsrep.EOF
                    xgrid.TextMatrix(0, Trim(Str(rsrep.Fields("sno")))) = rsrep.Fields("colhead")
                    If rsrep.Fields("ishidden") = True Then
                        xgrid.ColWidth(Trim(Str(rsrep.Fields("sno")))) = 0
                    Else
                        xgrid.ColWidth(Trim(Str(rsrep.Fields("sno")))) = rsrep.Fields("ColWidth")
                    End If
                    rsrep.MoveNext
                Loop
            Else
                Call griddataentryheadingset(xrepcode, xgrid)
            End If
            rsdata.Close
        End If
    End If
    rsrep.Close
    xgrid.FixedRows = 1
    xgrid.FixedCols = 1
    xgrid.ColWidth(0) = 0
End Function

Public Function griddataentryheadingset(xrepcode1 As String, xgrid1 As MSHFlexGrid)
    xgrid1.Cols = 2
    xgrid1.Rows = 2
    Dim xrepstr1 As String
    Dim rsrep1 As New ADODB.Recordset
    Dim rsdata1 As New ADODB.Recordset
    rsrep1.CursorLocation = adUseClient
    rsrep1.Open "select * from " + gnTfatSet + ".dbo.TfatSearch where code='" + xrepcode1 + "' and sno<>0 order by sno", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rsrep1.EOF = False Then
        xrepstr1 = "select "
        rsrep1.MoveFirst
        Dim mx1 As Integer
        Do Until rsrep1.EOF
            xgrid1.Cols = xgrid1.Cols + 1
            mx1 = xgrid1.Cols - 1
            xgrid1.TextMatrix(0, mx1) = rsrep1.Fields("colhead")
            xgrid1.ColWidth(mx1) = rsrep1.Fields("ColWidth")
            rsrep1.MoveNext
        Loop
    End If
    rsrep1.Close
    xgrid1.FixedRows = 1
    xgrid1.FixedCols = 1
    xgrid1.ColWidth(0) = 0
End Function

Public Function gridrowcolorgreen(gridrep As MSHFlexGrid, xrow As Integer)
    Dim i As Integer
    Dim x As Integer
    For x = 0 To gridrep.Cols - 1
        gridrep.Row = xrow
        gridrep.Col = x
        If gridrep.CellBackColor = vbGreen Then
            gridrep.CellBackColor = vbWhite
        Else
            gridrep.CellBackColor = vbGreen
        End If
    Next
End Function

Public Function controlparachecking()
       'Dim rscontrol As New ADODB.Recordset
       'rscontrol.CursorLocation = adUseClient
       'rscontrol.Open "select * from controlpara where branch='HO' order by memoryvar", cnndatabase, adOpenStatic, adLockReadOnly, adCmdText
       'If rscontrol.EOF = False Then
       '   For i = 1 To rscontrol.RecordCount
       '       gsExciseDec = rscontrol.Fields("gsExciseDec")
       '   Next
       'End If
       'rscontrol.Close
       gsExciseDec = Val(FindValue("select isnull(valu,0) from controlpara where branch='HO' and memoryvar='gsExciseDec'"))
End Function

Public Function tempfileallocation()
    tempfileallocation = ""
    Dim rs As New ADODB.Recordset
    Dim msqlstr As String
    rs.CursorLocation = adUseClient
    rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
        tempfileallocation = Mid(rs.Fields("name"), 8, Len(rs.Fields("name")) - 1)
    End If
    rs.Close
    If tempfileallocation <> "" Then
        tempfileallocation = "TempOth" + Trim(Str(Val(tempfileallocation) + 1))
    Else
        tempfileallocation = "TempOth10001"
    End If
    rs.CursorLocation = adUseClient
    rs.Open "SELECT Name From Allocations GROUP BY Name", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    msqlstr = "create table " + tempfileallocation + " ("
    If rs.EOF = False Then
        rs.MoveFirst
        Do Until rs.EOF
            msqlstr = msqlstr + rs.Fields("name") + " float(8),"
            rs.MoveNext
        Loop
    End If
    rs.Close
    If msqlstr <> "" Then msqlstr = Mid(msqlstr, 1, Len(msqlstr) - 1) + ",qty float(8),qty2 float(8),type varchar(3),prefix varchar(8),srl varchar(10),yearcode varchar(12),sno varchar(5))"
    If tempfileallocation <> "" And msqlstr <> "" Then
        rs.CursorLocation = adUseClient
        rs.Open msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    End If
End Function

Public Function deleteunusetemp()
    Dim rstempdt As New ADODB.Recordset
    Dim mcrdt As String
    rstempdt.CursorLocation = adUseClient
    rstempdt.Open "select dateadd(day, - 2, GETDATE()) as docdate", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    If rstempdt.EOF = False Then
        mcrdt = Format(rstempdt.Fields("docdate"), "mm/dd/yyyy")
    End If
    rstempdt.Close
    If mcrdt <> "" Then
        Dim rsTemp As New ADODB.Recordset
        rstempdt.CursorLocation = adUseClient
        rstempdt.Open "select name from sysobjects where substring(name,1,7)='TempOth' and crdate<='" + mcrdt + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
        If rstempdt.EOF = False Then
            Do Until rstempdt.EOF
                rsTemp.CursorLocation = adUseClient
                rsTemp.Open "drop table " + rstempdt.Fields("name"), CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
                rstempdt.MoveNext
            Loop
        End If
        rstempdt.Close
    End If
End Function

Public Function lastserialupdate(xyearcode As String, xType As String, xPrefix As String, xSrl As String, xtouchvalue As Currency, xauthorise As String, xauthids As String, xenteredby As String)
    Dim rslastsrl As New ADODB.Recordset
    rslastsrl.CursorLocation = adUseClient
    rslastsrl.Open "select * from lastserial where branch='" + gBranch + "' and yearcode='" + xyearcode + "' and type='" + xType + "' and prefix='" + xPrefix + "'", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
    If rslastsrl.EOF = False Then
        rslastsrl.Fields("srl") = xSrl
        rslastsrl.Fields("touchvalue") = xtouchvalue
        rslastsrl.Update
        rslastsrl.Close
    Else
        rslastsrl.Close
        rslastsrl.CursorLocation = adUseClient
        rslastsrl.Open "select * from lastserial where 1=2", CnnDatabase, adOpenKeyset, adLockPessimistic, adCmdText
        With rslastsrl
            .AddNew
            !Branch = gBranch
            !Type = xType
            !Prefix = xPrefix
            !Srl = xSrl
            !Locked = False
            !touchvalue = xtouchvalue
            !authorise = xauthorise
            !AuthIds = xauthids
            !YearCode = xyearcode
            !hwserial = gHWSerial
            !hwserial2 = gHWSerial2
            !enteredby = xenteredby
            .Update
        End With
        rslastsrl.Close
    End If
End Function

Public Function nullvaluechange(xdatabase As ADODB.Recordset)
    Dim i As Integer
    For i = 0 To xdatabase.Fields.Count - 1
        If xdatabase.Fields(i).Type = 200 Then 'varchar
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
        ElseIf xdatabase.Fields(i).Type = 17 Then 'tinyint
            xdatabase.Fields(i) = 0
        End If
    Next
End Function

Public Function GetStock(mCode As String, mStoreName As String, mStoreCode As String) As Double
    If mCode = "" Then Exit Function
    If mStoreCode = "" Then mStoreCode = FindValue("Select Code from Stores where Name='" + mStoreName + "' and Branch='" + gBranch + "'")
    GetStock = FindValue("Select IsNull(sum(Qty),0) from stock where Code='" + mCode + "' and Store='" + mStoreCode + "' And Left(Authorise,1)='A' And NotInStock=0")
End Function

Public Function DeleteData(xbasetable As String, xSqlstr As String, Optional xCond As String)
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    If xSqlstr = "" Then
        rs.Open "Delete from " + xbasetable + IIf(Trim(xCond) <> "", " Where " + xCond, ""), CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
    Else
        rs.Open xSqlstr, CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
    End If
End Function

Public Function pointerglass()
    Screen.MousePointer = vbHourglass
End Function

Public Function pointerdefault()
    Screen.MousePointer = vbDefault
End Function

Public Function transferintextfile(xcmd As String)
    mFilesno = mFilesno + 1
    Open "c:\testing" + Trim(Str(mFilesno)) + ".txt" For Output As #1 'open file for input'
    Print #1, xcmd
    Close #1
End Function

Public Function docnofillzero(xdocno As String, xnozero As Integer)
    If Len(xdocno) < xnozero Then
        docnofillzero = ""
        docnofillzero = xdocno
        Do While Len(docnofillzero) <> xnozero
            docnofillzero = "0" + docnofillzero
        Loop
    End If
End Function

Public Function OpenRsAdd(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, ByVal xSqlstr As String)
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xdatabase + " where 1=2"), CnnDatabase, adOpenDynamic, adLockOptimistic, adCmdText
End Function

Public Function OpenRsView(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, Optional ByVal xCond As String, Optional ByVal xSqlstr As String, Optional XFld As String = "")
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select " + IIf(XFld <> "", XFld, "*") + " from " + xdatabase + IIf(xCond <> "", " where " + xCond, "")), CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function OpenRsChange(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, ByVal xCond As String, Optional ByVal xSqlstr As String, Optional XFld As String = "")
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select " + IIf(XFld <> "", XFld, "*") + " from " + xdatabase + IIf(xCond <> "", " where " + xCond, "")), CnnDatabase, adOpenKeyset, adLockOptimistic, adCmdText
End Function

Public Function DropTable(ByVal xtable As String)
    CnnDatabase.Execute "Drop Table " + xtable
End Function

Public Function ReadFile(ByVal xFile As String) As String
    ReadFile = ""
    Dim MyChar
    MyChar = ""
    On Error GoTo mfilenotfound
    Open App.Path + xFile For Input As #1  ' Open file.
    Do While Not EOF(1)   ' Loop until end of file.
        MyChar = Input(1, #1)   ' Get one character.
        ReadFile = ReadFile + MyChar
    Loop
    Close #1   ' Close file.
mfilenotfound:
    ReadFile = ""
End Function

Public Function xFileExist(ByVal xFileName As String) As Boolean
    xFileExist = False
    Dim fso, f, s
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error GoTo mfilenotfound
    Set f = fso.GetFile(xFileName)
    s = f.Path & "<br>"
    s = s & "Created: " & f.DateCreated & "<br>"
    s = s & "Last Accessed: " & f.DateLastAccessed & "<br>"
    s = s & "Last Modified: " & f.DateLastModified
    If s <> "" Then xFileExist = True
mfilenotfound:
End Function

Public Function SplitValue(ByVal xSplitChar As String, ByVal xvalue As String)
    If Trim(xvalue) = "" Then Exit Function
    SplitValue = ""
    Dim mStr As String
    mStr = Trim(xvalue)
    If InStr(1, mStr, xSplitChar) <> 0 Then
        Do While mStr <> ""
            If InStr(1, mStr, xSplitChar) <> 0 Then
                SplitValue = SplitValue + "'" + Mid(mStr, 1, InStr(1, mStr, xSplitChar) - 1) + "',"
                mStr = Mid(mStr, InStr(1, mStr, xSplitChar) + 1, Len(mStr))
            Else
                If mStr <> "" Then
                    SplitValue = SplitValue + "'" + mStr + "',"
                    mStr = ""
                Else
                    mStr = ""
                End If
            End If
        Loop
    Else
        SplitValue = "'" + xvalue + "',"
    End If
    If SplitValue <> "" Then SplitValue = Mid(SplitValue, 1, Len(SplitValue) - 1)
End Function
    
Public Function TouchValueGet() As Currency
    Dim mTouchdate As String
    Dim mTouchvalue As String
    mTouchvalue = FindValue("Select GetDate()")
    mTouchdate = Format(mTouchvalue, "dd/mm/yyyy")
    mTouchvalue = Format(mTouchvalue, "hh:mm:ss")
    mTouchvalue = Mid(mTouchdate, 7, 4) + Mid(mTouchdate, 4, 2) + Mid(mTouchdate, 1, 2) + Mid(mTouchvalue, 1, 2) + Mid(mTouchvalue, 4, 2)
    TouchValueGet = Val(mTouchvalue)
End Function

Public Function GetNegStock(ByVal mNegStock As String)
    GetNegStock = ""
    If mNegStock = "R" Then
        If mNegStock = "R" Then GetNegStock = IIf(FindValue("Select Valu from ControlPara where MemoryVar='gpNegStock' and branch='" + gBranch + "'") = 1, "R", "")
        If mNegStock = "R" Then GetNegStock = IIf(FindValue("Select Valu from ControlPara where MemoryVar='gpNegWarn' and branch='" + gBranch + "'") = 1, "W", "R")
    End If
End Function

Public Function GetNegStockItem(ByVal mNegStock As String, ByVal mItemCode As String) As String
    GetNegStockItem = ""
    If mNegStock <> "" Then GetNegStockItem = IIf(FindValue("Select Availability from ItemMaster where Code='" + mItemCode + "'") = True, "Y", "")
End Function

Public Function Pad(mStr As String, mReplaceWith As String, mLength As Integer, Optional mFront As Boolean = True) As String
    mStr = Trim(mStr)
    If mFront = True Then
        If Len(mStr) < mLength Then mStr = Space(mLength - Len(mStr)) + mStr
    Else
        If Len(mStr) < mLength Then mStr = mStr + Space(mLength - Len(mStr))
    End If
    Pad = Replace(mStr, " ", mReplaceWith)
End Function

Public Function mmDDyyyy(mDate As String)
    mmDDyyyy = Format(mDate, "dd-mmm-yyyy")
End Function

Public Function DDmmyyyy(mDate As String)
    DDmmyyyy = Format(mDate, "dd/mm/yyyy")
End Function

Public Function FindStrFromInstr(mStr As String, mStr1 As String, mStr2 As String, Optional mExtraStr As String = "")
    FindStrFromInstr = ""
    If InStr(mStr, mStr1) <> 0 Then
        mStr = Mid(mStr, InStr(mStr, mStr1) + 1)
    End If
    If mStr2 <> "" Then
        If InStr(mStr, mStr2) <> 0 Then
            mStr = Mid(mStr, 1, InStr(mStr, mStr2) - 1)
            FindStrFromInstr = mStr
        End If
    Else
        FindStrFromInstr = mStr
    End If
    If mExtraStr <> "" Then FindStrFromInstr = mExtraStr + FindStrFromInstr
End Function

Public Function GridCellAlignment(Grid As MSHFlexGrid, mRow As Integer, mCol As Integer, mAlign As Integer)
    Grid.Row = mRow
    Grid.Col = mCol
    Grid.CellAlignment = mAlign
End Function

Public Function NumericText(keyvalue As Integer, keystring As TextBox, Optional mNegAccept As Boolean = False, Optional mDecimal As Boolean = True)
       If keyvalue = 8 Then
          If keystring.Text <> "" Then
             If Len(keystring.Text) <= 1 Then
                keystring.Text = ""
             Else
                keystring.Text = Mid(keystring, 1, Len(keystring.Text) - 1)
                keystring.SelStart = Len(keystring.Text) + 1
             End If
          End If
       End If
       If keyvalue >= 48 And keyvalue <= 57 Then
          keyvalue = keyvalue
       Else
          If keyvalue = 46 Then
             keyvalue = keyvalue
          ElseIf keyvalue = 189 Then
             keyvalue = keyvalue
          Else
             keyvalue = 0
          End If
       End If
End Function

