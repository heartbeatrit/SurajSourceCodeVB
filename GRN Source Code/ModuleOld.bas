Attribute VB_Name = "Module1"
Option Explicit
    Public gUser As String
    Public gbranch As String
    Public gHWSerial As String
    Public gHWSerial2 As String
    Public gYearCode As String
    Public gNature001 As String
    Public gnTfatSet As String
    Public gDataBaseGenStr As String
    Public xLib As New TfatStdLib
    Public ExcisePost As String
    'Global variable from controlpara
    Public gsExciseDec As Integer
    Public cnnDataBase As New ADODB.Connection
    Public gEntryMode As String, gSal As String, gCompany As String, gSubType As String, gType As String, gPrefix As String, gSrl As String
    
Public Function formsetting(mFormOpen As Form)
    Dim mfheight As Integer
    Dim mfwidth As Integer
    mfheight = frmmain.StatusBar1.Top
    mfwidth = frmmain.Width
    mFormOpen.Top = ((mfheight - mFormOpen.Height) / 2)
    mFormOpen.Left = ((mfwidth - mFormOpen.Width) / 2)
End Function

Public Function ComboDataSelect(mCombo As ComboBox, mStr As String)
    Dim i As Integer, mFind  As Boolean
    mFind = False
    For i = 0 To mCombo.ListCount - 1
        mCombo.ListIndex = i
        If mCombo.Text = mStr Then
            mFind = True
            Exit For
        End If
    Next
    If mFind = False Then mCombo.ListIndex = -1
End Function
Public Function nullvalueupd(msqlstr As String)
       Dim rstable As New ADODB.Recordset
       Dim mtotalfld As Integer
       rstable.CursorLocation = adUseClient
       rstable.Open msqlstr, cnnDataBase, adOpenKeyset, adLockPessimistic
       If rstable.EOF = False Then
          mtotalfld = rstable.Fields.Count
          Dim i As Integer
          For i = 0 To mtotalfld - 1
              If IsNull(rstable.Fields(i)) = True Then
                 If rstable.Fields(i).Type = 200 Then 'varchar
                    rstable.Fields(i) = ""
                 ElseIf rstable.Fields(i).Type = 6 Then 'money
                    rstable.Fields(i) = 0
                 ElseIf rstable.Fields(i).Type = 5 Then 'float
                    rstable.Fields(i) = 0
                 ElseIf rstable.Fields(i).Type = 3 Then 'int
                    rstable.Fields(i) = 0
                 ElseIf rstable.Fields(i).Type = 135 Then 'datetime
                    rstable.Fields(i) = "01/01/1900"
                 ElseIf rstable.Fields(i).Type = 131 Then 'numeric
                    rstable.Fields(i) = 0
                 ElseIf rstable.Fields(i).Type = 201 Then 'text
                    rstable.Fields(i) = ""
                 ElseIf rstable.Fields(i).Type = 11 Then 'bit
                    rstable.Fields(i) = 0
                 ElseIf rstable.Fields(i).Type = 2 Then 'smallint
                    rstable.Fields(i) = 0
                 ElseIf rstable.Fields(i).Type = 17 Then 'tinyint
                    rstable.Fields(i) = 0
                 End If
              End If
          Next
          rstable.Update
       End If
       rstable.Close
End Function
Public Function nullvalueupdloop(msqlstr As String)
       Dim rstable As New ADODB.Recordset
       Dim mtotalfld As Integer
       rstable.CursorLocation = adUseClient
       rstable.Open msqlstr, cnnDataBase, adOpenKeyset, adLockPessimistic
       If rstable.EOF = False Then
          Dim i As Integer
          mtotalfld = rstable.Fields.Count
          rstable.MoveFirst
          Do Until rstable.EOF
             For i = 0 To mtotalfld - 1
                 If IsNull(rstable.Fields(i)) = True Then
                    If rstable.Fields(i).Type = 200 Then 'varchar
                       rstable.Fields(i) = ""
                    ElseIf rstable.Fields(i).Type = 6 Then 'money
                       rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 5 Then 'float
                       rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 3 Then 'int
                       rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 135 Then 'datetime
                       rstable.Fields(i) = "01/01/1900"
                    ElseIf rstable.Fields(i).Type = 131 Then 'numeric
                       rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 201 Then 'text
                       rstable.Fields(i) = ""
                    ElseIf rstable.Fields(i).Type = 11 Then 'bit
                       rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 2 Then 'smallint
                       rstable.Fields(i) = 0
                    ElseIf rstable.Fields(i).Type = 17 Then 'tinyint
                       rstable.Fields(i) = 0
                    End If
                 End If
             Next
             rstable.Update
             rstable.MoveNext
          Loop
       End If
       rstable.Close
End Function
Private Function typechecking()
    'Name adatetime  Type  135
    'Name adecimal  Type  131
    'Name afloat  Type  5
    'Name aint  Type  3
    'Name amoney  Type  6
    'Name anchar  Type  130
    'Name antext  Type  203
    'Name anumeric  Type  131
    'Name anvarchar  Type  202
    'Name asmalldatetime  Type  135
    'Name asmallint  Type  2
    'Name asmallmoney  Type  6
    'Name atext  Type  201
End Function
Public Function finddocno(ByVal msqlstr As String)
        Dim rssrl As New ADODB.Recordset
        Dim msrl As String
        rssrl.CursorLocation = adUseClient
        rssrl.Open msqlstr, cnnDataBase, adOpenStatic, adLockReadOnly
        If rssrl.EOF = False Then msrl = rssrl.Fields("srl")
           'msrl = msrl + 1
        rssrl.Close
        If (Val(msrl) + 1) > 99999 And (Val(msrl) + 1) < 1000000 Then msrl = Trim(Str(Val(msrl) + 1))
        If (Val(msrl) + 1) > 9999 And (Val(msrl) + 1) < 100000 Then msrl = "0" + Trim(Str(Val(msrl) + 1))
        If (Val(msrl) + 1) > 999 And (Val(msrl) + 1) < 10000 Then msrl = "00" + Trim(Str(Val(msrl) + 1))
        If (Val(msrl) + 1) > 99 And (Val(msrl) + 1) < 1000 Then msrl = "000" + Trim(Str(Val(msrl) + 1))
        If (Val(msrl) + 1) > 9 And (Val(msrl) + 1) < 100 Then msrl = "0000" + Trim(Str(Val(msrl) + 1))
        If (Val(msrl) + 1) < 10 Then msrl = "00000" + Trim(Str(Val(msrl) + 1))
        finddocno = msrl
End Function
Public Function txtboxenablefalsetagwise(formopen As Form, mtag As String)
       Dim newcontrol As Object
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Enabled = False
              End If
           End If
       Next
End Function
Public Function txtboxvisiblefalsetagwise(formopen As Form, mtag As String)
       Dim newcontrol As Object
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Visible = False
              End If
           End If
       Next
End Function
Public Function txtboxvisibletruetagwise(formopen As Form, mtag As String)
       Dim newcontrol As Object
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Visible = True
              End If
           End If
       Next
End Function
Public Function txtboxenabletruetagwise(formopen As Form, mtag As String)
       Dim newcontrol As Object
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Enabled = True
              End If
           End If
       Next
End Function
Public Function lockcontroltagwise(formopen As Form, menable As Boolean, mtag As String)
       Dim newcontrol As Control
       If menable = False Then
          For Each newcontrol In formopen.Controls
              If (TypeOf newcontrol Is TextBox Or TypeOf newcontrol Is CommandButton Or TypeOf newcontrol Is MSHFlexGrid Or TypeOf newcontrol Is ComboBox Or TypeOf newcontrol Is OptionButton) And newcontrol.Tag = mtag Then
                 newcontrol.Enabled = False
              End If
              If TypeOf newcontrol Is MSHFlexGrid And newcontrol.Tag = mtag Then
                 newcontrol.Enabled = False
              End If
              If TypeOf newcontrol Is datecontrol And newcontrol.Tag = mtag Then
                 newcontrol.lockdate
              End If
          Next
       Else
          For Each newcontrol In formopen.Controls
              If (TypeOf newcontrol Is TextBox Or TypeOf newcontrol Is CommandButton Or TypeOf newcontrol Is MSHFlexGrid Or TypeOf newcontrol Is ComboBox Or TypeOf newcontrol Is OptionButton) And newcontrol.Tag = mtag Then
                 newcontrol.Enabled = True
              End If
              If TypeOf newcontrol Is MSHFlexGrid And newcontrol.Tag = mtag Then
                 newcontrol.Enabled = True
              End If
              If TypeOf newcontrol Is datecontrol And newcontrol.Tag = mtag Then
                 newcontrol.opendate
              End If
          Next
       End If
End Function
Public Function comboboxadd(cmbdata As ComboBox, rsData As ADODB.Recordset, fldname As String)
       If rsData.EOF = False Then
          rsData.MoveFirst
          cmbdata.Clear
          Do Until rsData.EOF
             cmbdata.AddItem rsData.Fields(fldname)
             rsData.MoveNext
          Loop
       End If
End Function
Public Function comboboxaddfromdata(cmbdata As ComboBox, msqlstr As String, fldname As String)
       cmbdata.Clear
       Dim rscnn As New ADODB.Recordset
       rscnn.CursorLocation = adUseClient
       rscnn.Open msqlstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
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
       rscnn.Open msqlstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
       If rscnn.EOF = False Then
          rscnn.MoveFirst
          Do Until rscnn.EOF
             lstbox.AddItem rscnn.Fields(0)
             rscnn.MoveNext
          Loop
       End If
       rscnn.Close
End Function
Public Function Findvalue(ByVal msqlstr As String, Optional ByVal mfldname As String = "")
       Dim rs As New ADODB.Recordset
       Findvalue = ""
       rs.CursorLocation = adUseClient
       cnnDataBase.CommandTimeout = 500
       rs.Open msqlstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
       If rs.EOF = False Then
          Findvalue = rs.Fields(0)
       End If
       rs.Close
End Function
Public Function txtboxtextblank(formopen As Form)
       Dim newcontrol As Control
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              newcontrol.Text = ""
           End If
       Next
End Function
Public Function txtboxtextblanktagwise(formopen As Form, mtag As String)
       Dim newcontrol As Control
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              newcontrol.Text = ""
           End If
       Next
End Function
Public Function findyearcode(ByVal mDocDate As String)
       If mDocDate >= "01/04/2008" And mDocDate < "31/03/2008" Then
          findyearcode = "00101042008"
       ElseIf mDocDate >= "01/04/2009" And mDocDate < "31/03/2010" Then
          findyearcode = "00101042009"
       ElseIf mDocDate >= "01/04/2010" And mDocDate < "31/03/2011" Then
          findyearcode = "00101042010"
       ElseIf mDocDate >= "01/04/2011" And mDocDate < "31/03/2012" Then
          findyearcode = "00101042011"
       ElseIf mDocDate >= "01/04/2012" And mDocDate < "31/03/2013" Then
          findyearcode = "00101042012"
       ElseIf mDocDate >= "01/04/2007" And mDocDate < "31/03/2008" Then
          findyearcode = "00101042007"
       End If
End Function
Public Function numtxt(keyvalue As Integer, keystring As TextBox)
       'If Val(keystring.Text) = 0 Then keystring.Text = ""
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
       If mprefixstyle = "M" Then
          getprefix = "        "
       End If
End Function
Public Function findsno(ByVal mSno As String)
       If (Val(mSno) + 1) > 9999 And (Val(mSno) + 1) < 100000 Then mSno = Trim(Str(Val(mSno) + 1))
       If (Val(mSno) + 1) > 999 And (Val(mSno) + 1) < 10000 Then mSno = "0" + Trim(Str(Val(mSno) + 1))
       If (Val(mSno) + 1) > 99 And (Val(mSno) + 1) < 1000 Then mSno = "00" + Trim(Str(Val(mSno) + 1))
       If (Val(mSno) + 1) > 9 And (Val(mSno) + 1) < 100 Then mSno = "000" + Trim(Str(Val(mSno) + 1))
       If (Val(mSno) + 1) < 10 Then mSno = "0000" + Trim(Str(Val(mSno) + 1))
       findsno = mSno
End Function
Public Function unitconversionfind(xitemcode As String, xUnit As String, lblunit1 As Label, txtfactor As TextBox, lbloperator As Label, txtqty1 As TextBox)
       Dim rsFind As New ADODB.Recordset
       rsFind.CursorLocation = adUseClient
       rsFind.Open "select * from unitconversion where code='" + xitemcode + "' and unit1code<>'" + xUnit + "'", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
       Dim Altunit As String
       Altunit = ""
       Altunit = Findvalue("Select isnull(SecondUnit,0) from itemmaster where code='" + xitemcode + "'")
        If rsFind.EOF = False Then
          lblunit1.Caption = rsFind.Fields("unit1code")
          txtfactor.Text = rsFind.Fields("factor1")
          lbloperator.Caption = rsFind.Fields("operator1")
            
            If Altunit = "False" Then
                txtqty1.Visible = False
                lblunit1.Visible = False
            Else
                txtqty1.Visible = True
                lblunit1.Visible = True
            End If
                txtfactor.Visible = True
                lbloperator.Visible = True
        Else
            If Altunit = "False" Then
                txtqty1.Visible = False
                lblunit1.Visible = False
            Else
                txtqty1.Visible = True
                lblunit1.Visible = True
            End If
                txtfactor.Visible = True
                lbloperator.Visible = True
        End If
        rsFind.Close
End Function

Public Function unitconversion(txtfactor As TextBox, lbloperator As Label, txtqty As TextBox, txtqty1 As TextBox, xqty As Integer, xunit1 As String, xUnit2 As String)
    If xUnit2 = "" Then Exit Function
    If xunit1 = xUnit2 Then Exit Function
    If xqty = 1 Then
        If Val(txtqty1.Text) <> 0 And Val(txtfactor.Text) <> 0 Then
            If lbloperator.Caption = "/" Then txtqty.Text = Val(txtqty1.Text) * Val(txtfactor.Text)
            If lbloperator.Caption = "-" Then txtqty.Text = Val(txtqty1.Text) + Val(txtfactor.Text)
            If lbloperator.Caption = "+" Then txtqty.Text = Val(txtqty1.Text) - Val(txtfactor.Text)
            If lbloperator.Caption = "*" Then txtqty.Text = Val(txtqty1.Text) / Val(txtfactor.Text)
        End If
    Else
        If Val(txtqty.Text) <> 0 And Val(txtfactor.Text) <> 0 Then
            If lbloperator.Caption = "*" Then txtqty1.Text = Val(txtqty.Text) * Val(txtfactor.Text)
            If lbloperator.Caption = "+" Then txtqty1.Text = Val(txtqty.Text) + Val(txtfactor.Text)
            If lbloperator.Caption = "-" Then txtqty1.Text = Val(txtqty.Text) - Val(txtfactor.Text)
            If lbloperator.Caption = "/" Then txtqty1.Text = Val(txtqty.Text) / Val(txtfactor.Text)
        End If
    End If
End Function
Public Function tempfilecreate(ByVal xbasetable As String, xSqlstr As String)
       tempfilecreate = ""
       Dim rs As New ADODB.Recordset
       rs.CursorLocation = adUseClient
       rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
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
             rs.Open "select * into " + tempfilecreate + " from " + xbasetable + " where 1=2", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
          Else
             rs.Open "select * into " + tempfilecreate + " from " + xbasetable + " where " + xSqlstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
          End If
       End If
End Function
Public Function tempfiledelete(ByVal xtable As String)
       Dim rs As New ADODB.Recordset
       rs.CursorLocation = adUseClient
       rs.Open "select name from sysobjects where name='" + xtable + "'", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
       If rs.EOF = False Then
          rs.Close
          rs.CursorLocation = adUseClient
          rs.Open "drop table " + xtable, cnnDataBase, adOpenKeyset, adLockPessimistic, adCmdText
       Else
          rs.Close
       End If
End Function
Public Function griddataentrysetting(xrepcode As String, xSqlstr As String, xGrid As MSHFlexGrid)
       xGrid.Cols = 2
       xGrid.Rows = 2
       xGrid.FixedCols = 1
       xGrid.FixedRows = 1
       
       Dim xrepstr As String
       Dim rsrep As New ADODB.Recordset
       Dim rsData As New ADODB.Recordset
       Dim mSortedOn As String
        
       mSortedOn = Findvalue("select sortedon from " + gnTfatSet + ".dbo.tfatsearch where code='" + xrepcode + "' and sno=0 order by sno", "sortedon")
       
       rsrep.CursorLocation = adUseClient
       rsrep.Open "select * from " + gnTfatSet + ".dbo.tfatsearch where code='" + xrepcode + "' and sno<>0 order by sno", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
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
             If Trim(mSortedOn) <> "" Then xrepstr = xrepstr + " order by " + mSortedOn
             rsData.CursorLocation = adUseClient
             rsData.Open xrepstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
             If rsData.EOF = False Then
                Set xGrid.DataSource = rsData
                rsrep.MoveFirst
                Dim mx As Integer
                mx = 1
                Do Until rsrep.EOF
                   xGrid.TextMatrix(0, Trim(Str(rsrep.Fields("sno")))) = rsrep.Fields("colhead")
                   xGrid.ColWidth(Trim(Str(rsrep.Fields("sno")))) = rsrep.Fields("ColWidth")
                   rsrep.MoveNext
                Loop
             Else
                Call griddataentryheadingset(xrepcode, xGrid)
             End If
             rsData.Close
          End If
       End If
       rsrep.Close
       xGrid.FixedRows = 1
       xGrid.FixedCols = 1
End Function
Public Function griddataentryheadingset(xrepcode1 As String, xgrid1 As MSHFlexGrid)
       xgrid1.Cols = 1
       xgrid1.Rows = 2
       Dim xrepstr1 As String
       Dim rsrep1 As New ADODB.Recordset
       Dim rsdata1 As New ADODB.Recordset
       rsrep1.CursorLocation = adUseClient
       rsrep1.Open "select * from " + gnTfatSet + ".dbo.TfatSearch where code='" + xrepcode1 + "' and sno<>0 order by sno", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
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
       'rscontrol.Open "select * from controlpara where branch='HO' order by memoryvar", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
       'If rscontrol.EOF = False Then
       '   For i = 1 To rscontrol.RecordCount
       '       gsExciseDec = rscontrol.Fields("gsExciseDec")
       '   Next
       'End If
       'rscontrol.Close
       'gsExciseDec = Findvalue("select valu from controlpara where branch='HO' and memoryvar='gsExciseDec'", "valu")
        gsExciseDec = 0
End Function
Public Function deleteunusetemp()
        Dim rstempdt As New ADODB.Recordset
        Dim mcrdt As String
        rstempdt.CursorLocation = adUseClient
        rstempdt.Open "select dateadd(day, - 2, GETDATE()) as docdate", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        If rstempdt.EOF = False Then
           mcrdt = Format(rstempdt.Fields("docdate"), "mm/dd/yyyy")
        End If
        rstempdt.Close
        If mcrdt <> "" Then
           Dim rstemp As New ADODB.Recordset
           rstempdt.CursorLocation = adUseClient
           rstempdt.Open "select name from sysobjects where substring(name,1,7)='TempOth' and crdate<='" + mcrdt + "'", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
           If rstempdt.EOF = False Then
              Do Until rstempdt.EOF
                 rstemp.CursorLocation = adUseClient
                 rstemp.Open "drop table " + rstempdt.Fields("name"), cnnDataBase, adOpenKeyset, adLockPessimistic, adCmdText
                 rstempdt.MoveNext
              Loop
           End If
           rstempdt.Close
        End If
End Function
Public Function lastserialupdate(xYearCode As String, xtype As String, xPrefix As String, xSrl As String, xtouchvalue As Currency, xauthorise As String, xauthids As String, xenteredby As String)
       Dim rslastsrl As New ADODB.Recordset
       rslastsrl.CursorLocation = adUseClient
       rslastsrl.Open "select * from lastserial where branch='" + gbranch + "' and yearcode='" + xYearCode + "' and type='" + xtype + "' and prefix='" + xPrefix + "'", cnnDataBase, adOpenKeyset, adLockPessimistic, adCmdText
       If rslastsrl.EOF = False Then
          rslastsrl.Fields("srl") = xSrl
          rslastsrl.Fields("touchvalue") = xtouchvalue
          rslastsrl.Update
          rslastsrl.Close
       Else
          rslastsrl.Close
          rslastsrl.CursorLocation = adUseClient
          rslastsrl.Open "select * from lastserial where 1=2", cnnDataBase, adOpenKeyset, adLockPessimistic, adCmdText
          With rslastsrl
               .AddNew
               .Fields("branch") = gbranch
               .Fields("type") = xtype
               .Fields("prefix") = xPrefix
               .Fields("srl") = xSrl
               .Fields("locked") = False
               .Fields("touchvalue") = xtouchvalue
               .Fields("authorise") = xauthorise
               .Fields("authids") = xauthids
               .Fields("yearcode") = xYearCode
               .Fields("hwserial") = gHWSerial
               .Fields("hwserial2") = gHWSerial2
               .Fields("enteredby") = xenteredby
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

Public Function NullValueRemove(xdata As ADODB.Recordset, Optional mentrymode As String)
    Dim i As Integer
    For i = 0 To xdata.Fields.Count - 1
        With xdata
            Debug.Print .Fields(i).Name
            Debug.Print .Fields(i).Type
            If IsNull(.Fields(i)) = True Then
            'If .Fields(i).Value = Null Then
                If .Fields(i).Type = 200 Or .Fields(i).Type = 129 Then 'varchar
                    xdata.Fields(i).Value = ""
                ElseIf .Fields(i).Type = 6 Then 'money
                    .Fields(i).Value = 0
                ElseIf .Fields(i).Type = 5 Then 'float
                    .Fields(i).Value = 0
                ElseIf .Fields(i).Type = 3 Then 'int
                    .Fields(i).Value = 0
                ElseIf .Fields(i).Type = 135 Then 'datetime
                    .Fields(i).Value = "01/01/1900"
                ElseIf .Fields(i).Type = 131 Then 'numeric
                    .Fields(i).Value = 0
                ElseIf .Fields(i).Type = 201 Then 'text
                    .Fields(i).Value = ""
                ElseIf .Fields(i).Type = 11 Then 'bit
                    .Fields(i).Value = 0
                ElseIf .Fields(i).Type = 2 Then 'smallint
                    .Fields(i).Value = 0
                ElseIf .Fields(i).Type = 17 Then 'TinyInt
                    .Fields(i).Value = 0
                End If
            End If
        End With
    Next
End Function


Public Function MMddYY(mDate As String) As String
    MMddYY = Format(mDate, "dd-mmm-yyyy")
End Function

Public Function CenterMe(mForm As Form)
    Dim mHeight As Integer, mWidth As Integer
    mHeight = frmmain.StatusBar1.Top
    mWidth = frmmain.Width
    mForm.Top = ((mHeight - mForm.Height) / 2)
    mForm.Left = ((mWidth - mForm.Width) / 2)
End Function


Public Function DeleteData(xbasetable As String, xSqlstr As String, Optional xCond As String)
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    If xSqlstr = "" Then
        rs.Open "Delete from " + xbasetable + IIf(Trim(xCond) <> "", " Where " + xCond, ""), cnnDataBase, adOpenKeyset, adLockOptimistic, adCmdText
    Else
        rs.Open xSqlstr, cnnDataBase, adOpenKeyset, adLockOptimistic, adCmdText
    End If
End Function


Public Function OpenRsAdd(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, ByVal xSqlstr As String)
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select * from " + xdatabase + " where 1=2"), cnnDataBase, adOpenDynamic, adLockOptimistic, adCmdText
End Function

Public Function OpenRsView(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, Optional ByVal xCond As String, Optional ByVal xSqlstr As String, Optional XFld As String = "")
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select " + IIf(XFld <> "", XFld, "*") + " from " + xdatabase + IIf(xCond <> "", " where " + xCond, "")), cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
End Function

Public Function OpenRsChange(ByVal xRs As ADODB.Recordset, ByVal xdatabase As String, ByVal xCond As String, Optional ByVal xSqlstr As String, Optional XFld As String = "")
    xRs.CursorLocation = adUseClient
    xRs.Open IIf(xSqlstr <> "", xSqlstr, "Select " + IIf(XFld <> "", XFld, "*") + " from " + xdatabase + IIf(xCond <> "", " where " + xCond, "")), cnnDataBase, adOpenKeyset, adLockOptimistic, adCmdText
End Function

Public Function DropTable(ByVal xtable As String)
    On Error Resume Next
    cnnDataBase.Execute "Drop Table " + xtable
End Function

Public Function GetTouchValue() As String
    Dim mTouch As String
    mTouch = Findvalue("select convert(varchar(10),getdate(),102) + convert(varchar(5),getdate(),108)")
    mTouch = Replace(mTouch, ".", "")
    mTouch = Replace(mTouch, ":", "")
    GetTouchValue = mTouch
End Function

Public Function UnitConvertion(xitemcode As String, xtype As String, xPrefix As String, xSrl As String, xsno As String, txtqty As TextBox, txtQty2 As TextBox, xUnit As String, xUnit2 As String, xTempFile As String, xFirstQty As Boolean, Grid As MSHFlexGrid)
    If xitemcode = "" Then Exit Function
    Dim mdec As Integer
    Dim mdec2 As Integer
    mdec = Val(Findvalue("select Isnull(NoOfDecimal,0) from unitmaster where ShortName='" + xUnit + "'"))
    If xUnit2 <> "" Then mdec2 = Findvalue("select NoOfDecimal from unitmaster where ShortName='" + xUnit2 + "'")
    Dim rsAllocation As New ADODB.Recordset, i As Integer
    
    '''jjjDeleteData xTempFile, "", " type='" + xtype + "' and srl='" + xSrl + "' and sno='" + xsno + "'"
    DeleteData xTempFile, ""
    OpenRsAdd rsAllocation, xTempFile, ""
    With rsAllocation
        .AddNew
        Call nullvaluechange(rsAllocation)
        For i = 0 To Grid.Rows - 1
            If Trim(Grid.TextMatrix(i, 1)) <> "" Then
                .Fields(Grid.TextMatrix(i, 0)) = Val(IIf(Grid.TextMatrix(i, 1) <> "", Grid.TextMatrix(i, 1), ""))
            End If
        Next
        !Type = xtype
        !Prefix = xPrefix
        !Srl = xSrl
        !Sno = xsno
        !Qty = Val(txtqty.Text)
        !Qty2 = Val(txtQty2.Text)
        .Update
    End With
    rsAllocation.Close
    
    Dim mequation As String
    mequation = Findvalue("select " + IIf(xFirstQty = True, "equation", "RevEquation") + " from unitconversion where code='" + xitemcode + "' and unit1code='" + xUnit2 + "'")
    If mequation <> "" Then
        On Error GoTo mError
        rsAllocation.CursorLocation = adUseClient
        rsAllocation.Open "select isnull(" + mequation + ",0) as result from " + xTempFile + " where type='" + xtype + "' and sno='" + xsno + "'", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
        If rsAllocation.RecordCount > 0 Then
            If xFirstQty = False Then
                txtqty.Text = Round(rsAllocation.Fields("result"), mdec)
            Else
                txtQty2.Text = Round(rsAllocation.Fields("result"), mdec2)
            End If
        End If
        rsAllocation.Close
    Else
        Dim mFactor1 As Double, moperator1 As String
        mFactor1 = Val(Findvalue("select IsNull(Factor1,0) From UnitConversion where code='" + xitemcode + "' and unit1code='" + xUnit2 + "'"))
        moperator1 = Findvalue("select IsNull(operator1,'') From UnitConversion where code='" + xitemcode + "' and unit1code='" + xUnit2 + "'")
        If mFactor1 <> 0 And moperator1 <> "" Then
            Dim mQty As Double
            If xFirstQty = False Then
                If moperator1 = "/" Then mQty = Val(txtQty2.Text) / mFactor1
                If moperator1 = "*" Then mQty = Val(txtQty2.Text) * mFactor1
                If moperator1 = "+" Then mQty = Val(txtQty2.Text) + mFactor1
                If moperator1 = "-" Then mQty = Val(txtQty2.Text) - mFactor1
                If mQty <> 0 Then txtqty.Text = Round(mQty, mdec)
            Else
                If moperator1 = "/" Then mQty = Val(txtqty.Text) / mFactor1
                If moperator1 = "*" Then mQty = Val(txtqty.Text) * mFactor1
                If moperator1 = "+" Then mQty = Val(txtqty.Text) + mFactor1
                If moperator1 = "-" Then mQty = Val(txtqty.Text) - mFactor1
                If mQty <> 0 Then txtQty2.Text = Round(mQty, mdec)
            End If
        End If
    End If
mError:
    Exit Function
End Function

Public Function TempFileAllocation()
    TempFileAllocation = ""
    Dim rs As New ADODB.Recordset
    Dim msqlstr As String
    rs.CursorLocation = adUseClient
    rs.Open "select max(name) as name from sysobjects where name like '%TempOth%'", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
        TempFileAllocation = Mid(rs.Fields("name"), 8, Len(rs.Fields("name")) - 1)
    End If
    rs.Close
    If TempFileAllocation <> "" Then
        TempFileAllocation = "TempOth" + Trim(Str(Val(TempFileAllocation) + 1))
    Else
        TempFileAllocation = "TempOth10001"
    End If
    rs.CursorLocation = adUseClient
    rs.Open "SELECT Name From Allocations GROUP BY Name", cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rs.EOF = False Then
        msqlstr = "create table " + TempFileAllocation + " ("
        rs.MoveFirst
        Do Until rs.EOF
            If Trim(rs.Fields("name").Value) <> "" Then
                msqlstr = msqlstr + rs.Fields("name") + " float(8),"
            End If
            rs.MoveNext
        Loop
    End If
    rs.Close
    If msqlstr <> "" Then msqlstr = Mid(msqlstr, 1, Len(msqlstr) - 1) + ",qty float(8),qty2 float(8),type varchar(3),prefix varchar(8),srl varchar(10),yearcode varchar(12),sno varchar(5))"
    If TempFileAllocation <> "" And msqlstr <> "" Then
        rs.CursorLocation = adUseClient
        rs.Open msqlstr, cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    End If
End Function

Public Function FindData(mtable As String, mField As String, Optional mCond As String = "", Optional mdatatype As String = "T", Optional msqlstr As String = "", Optional mTSGeneral As Boolean = False)
    If mdatatype = "N" Then
        mField = "IsNull(" + mField + ",0)"
    Else
        mField = "IsNull(" + mField + ",'')"
    End If
    
    If mTSGeneral = True Then mtable = "TSGeneral.Dbo." + mtable
    
    Dim rsFind As New ADODB.Recordset
    rsFind.CursorLocation = adUseClient
    rsFind.Open IIf(msqlstr <> "", msqlstr, "Select " + mField + " from " + mtable + IIf(mCond <> "", " Where " + mCond, "")), cnnDataBase, adOpenStatic, adLockReadOnly, adCmdText
    If rsFind.RecordCount > 0 Then
        FindData = rsFind.Fields(0)
    End If
    rsFind.Close
End Function
Public Function ReadFile(ByVal xFile As String) As String
    If Dir(xFile) = "" Then Exit Function
    ReadFile = ""
    Dim MyChar
    MyChar = ""
    'On Error GoTo mfilenotfound
    Open xFile For Input As #1  ' Open file.
    Do While Not EOF(1)   ' Loop until end of file.
       MyChar = Input(1, #1)   ' Get one character.
       ReadFile = ReadFile + MyChar
    Loop
    Close #1   ' Close file.
End Function


