Attribute VB_Name = "tsmodule"
Public columntotal(100) As Currency
Public savearray(100) As String
Public mbodyvartop As Integer
Public mbodyvardiff As Integer
Public mbodyvarheight As Integer
Public mbodylinetop As Integer
Public printerwidthnotset As Boolean
Dim mbodynarrheight As Integer
Dim printbody As Boolean
Dim mword As String
Dim mamt1 As String
Dim mhead As String
Public gorderby As String
Dim mtopbodynew As Integer
Public rsshortkey As New ADODB.Recordset
Public gfindnarr As Boolean
Public mtopbody As Integer
Public mprintpage As Integer
Public serialno As Integer
Public firstpage As Boolean
Public lastpage As Boolean
Public multiplepage As Boolean
Public pageno As Integer
Public blanktext As Boolean
Public repheading1 As String
Public repheading2 As String
Public reptopmargin As Integer
Public repleftmargin As Integer
Public repperdheading As String
Public rsrepheading As New ADODB.Recordset
Public rsrepfooter As New ADODB.Recordset
Public closingbalance As Currency
Public rsreportname As New ADODB.Recordset
'Global Variable From Company & Period Control Para
Public gdecitem As Integer
Public gdeccurrency As Integer
Public gdecrate As Integer
Public gusersalution As String
Public gdesignsrno As String
Public guserallright As Boolean
Public guserid As String
Public gcompname As String
Public gcompcode As String
Public gperdheading As String
Public formopentotal As Integer
Public gtrtype As String
Public gtrcode As String
Public rsuserdoctype As New ADODB.Recordset
Public gsalesroundaccount As String
Public gpurchroundaccount As String
Public gscrlimit As Boolean
Public gscrlimitos As Boolean
Public gscrlimitstop As Boolean
Public gsvatentry As Boolean
Public gsvatround As Boolean
Public gexcround As Boolean
Public gsratelock As Boolean
Public gsdisclock As Boolean
Public gsenquiry As Boolean
Public gsquote As Boolean
Public gsorder As Boolean
Public gschallan As Boolean
Public gsinvoiceorder As Boolean
Public gsprodentry As Boolean
Public gscrlimitqty As Boolean
Public gscrlimitqtystop As Boolean
Public gsstoffinsales As Boolean
Public gsagainstpurch As Boolean

Public emailprint As Boolean

Public gpratelock As Boolean
Public gpdisclock As Boolean
Public gpprodentry As Boolean
Public gpvatentry As Boolean
Public gpvatround As Boolean
Public gpenquiry As Boolean
Public gpquote As Boolean
Public gporder As Boolean
Public gpchallan As Boolean

Public gwgreyissue As Boolean
Public gwdesigndev As Boolean
Public gwpurch As Boolean
Public gwstoff As Boolean
Public gwjobrate As Boolean
Public ginegative As Boolean
Public ginegaccept As Boolean
Public gigreyrep  As Boolean
Public giqcpara As Boolean
Public gibarcode As Boolean
Public gimin As Boolean
Public gimax As Boolean
Public gireorder As Boolean
Public gichlnqtycheck As Boolean
Public gichlnqtyvariance As Currency
Public gistoffingrey As Boolean
Public gibale As Boolean
Public gisearchcode As Boolean
Public giproddisc As Boolean
Public gigodown As Boolean
Public giprodadd As Boolean
Public gachequebook As Boolean
Public gminlevel As Currency
Public gmaxlevel As Currency
Public greorder As Currency
Public gprinterpreview As String
Public gprinteremail As String
Public gemailfilepath As String

'Excise Related
Public gexcapp As Boolean
Public gexcmfg As Boolean
Public gexctrd As Boolean
Public gexcrate As Currency
Public gexccess As Currency
Public gexcsalespost As String
Public gexcpurchpost As String
Public gcesssalespost As String
Public gcesspurchpost As String
Public gacesssalespost As String
Public gacesspurchpost As String
Public gdataview As String

Public gexcaddcess As Currency
Public gexcaddcessname As String

Dim msqlstrprint As String
Public ggroupby As String
Public ginnerjoin As String
Public gwherecond As String
Public gprodimage As Boolean
Public Function formsetting(mformopen As Form)
       Dim mfheight As Integer
       Dim mfwidth As Integer
       mfheight = frmmain.StatusBar1.Top
       mfwidth = frmmain.Width
       If frmdesktop.Visible = True Then
          mformopen.Top = ((mfheight - mformopen.Height) / 2)
          mformopen.Left = (frmdesktop.Left - mformopen.Width) / 2
       Else
          mformopen.Top = ((mfheight - mformopen.Height) / 2)
          mformopen.Left = ((mfwidth - mformopen.Width) / 2)
       End If
End Function
Public Function lastcodefind(msqlstr As String, cnnlast As ADODB.Connection, tablename As String, formopen As Form)
       Dim lastcode As String
       Dim rsdata As New ADODB.Recordset
       rsdata.CursorLocation = adUseClient
       If msqlstr <> "" Then
          rsdata.Open msqlstr, cnnlast, adOpenKeyset, adLockReadOnly
       Else
          rsdata.Open "select * from " + tablename + " order by Code", cnnlast, adOpenKeyset, adLockPessimistic
       End If
       If rsdata.EOF = False Then
          rsdata.MoveLast
          lastcode = rsdata("Code")
       End If
       rsdata.Close
       If formopen.Name = "frmmaster" Or formopen.Name = "frmmastergroup" Then
          '10 code digit code update
          If (Val(lastcode) + 1) > 999999999 Then
             lastcode = Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 99999999 And (Val(lastcode) + 1) < 1000000000 Then
             lastcode = "0" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 9999999 And (Val(lastcode) + 1) < 100000000 Then
             lastcode = "00" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 999999 And (Val(lastcode) + 1) < 10000000 Then
             lastcode = "000" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 99999 And (Val(lastcode) + 1) < 1000000 Then
             lastcode = "0000" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 9999 And (Val(lastcode) + 1) < 100000 Then
             lastcode = "00000" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 999 And (Val(lastcode) + 1) < 10000 Then
             lastcode = "000000" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 99 And (Val(lastcode) + 1) < 1000 Then
             lastcode = "0000000" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 9 And (Val(lastcode) + 1) < 100 Then
             lastcode = "00000000" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) < 10 Then
             lastcode = "000000000" + Trim(Str((Val(lastcode) + 1)))
          End If
       Else
          '5 code digit code update
          If (Val(lastcode) + 1) > 9999 Then
             lastcode = Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 999 And (Val(lastcode) + 1) < 10000 Then
             lastcode = "0" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 99 And (Val(lastcode) + 1) < 1000 Then
              lastcode = "00" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 9 And (Val(lastcode) + 1) < 100 Then
             lastcode = "000" + Trim(Str((Val(lastcode) + 1)))
          End If
          If (Val(lastcode) + 1) > 0 And (Val(lastcode) + 1) < 10 Then
             lastcode = "0000" + Trim(Str((Val(lastcode) + 1)))
          End If
       End If
       formopen.mlastcode = lastcode
       'rsmiscsrl.Open "select * from " + mfilename + " Order by Code", cnnmisc, adOpenKeyset, adLockPessimistic
End Function
Public Function formsetup(mformname As String, mformcaption As String, mformopen As Form)
       Dim rsformsetup As New ADODB.Recordset
       rsformsetup.CursorLocation = adUseClient
       rsformsetup.Open "Select * from formsetup where formnm='" + mformname + "' and formcaption='" + mformcaption + "'", frmmain.cnngeneral, adOpenKeyset, adLockPessimistic
       If rsformsetup.EOF = False Then
          If rsformsetup.Fields("pictorcolor") = "P" Then
             mformopen.Picture = LoadPicture(App.Path + "\FormPicture\" + rsformsetup("formbackpicture"))
             gformpicture = True
          Else
             mformopen.Picture = LoadPicture()
             mformopen.BackColor = rsformsetup.Fields("formbackcolor")
             Call framecolorsetting(mformname, rsformsetup.Fields("framebackcolor"))
          End If
          For Each newcontrol In mformopen.Controls
              If TypeOf newcontrol Is TextBox Then
                 If newcontrol.Tag <> "NO" Then
                    newcontrol.BackColor = rsformsetup.Fields("tboxbackcolor")
                    newcontrol.ForeColor = rsformsetup.Fields("tboxtextcolor")
                    newcontrol.Font = rsformsetup.Fields("tboxtextfont")
                    newcontrol.FontSize = rsformsetup.Fields("tboxtextfontsize")
                    If rsformsetup.Fields("tboxfontbold") = "Y" Then newcontrol.FontBold = True
                 End If
              End If
              If TypeOf newcontrol Is Label Then
                 If newcontrol.Tag <> "NO" Then
                    newcontrol.BackColor = rsformsetup.Fields("lblbackcolor")
                    newcontrol.ForeColor = rsformsetup.Fields("lbltextcolor")
                    newcontrol.Font = rsformsetup.Fields("lbltextfont")
                    newcontrol.FontSize = rsformsetup.Fields("lbltextfontsize")
                    If rsformsetup.Fields("lblfontbold") = "Y" Then newcontrol.FontBold = True
                 End If
              End If
          Next
       End If
       rsformsetup.Close
End Function
Public Function framecolorsetting(xformname As String, framecolor As Currency)
       If xformname = "frmjournal" Then
          frmjournal.framejv.BackColor = framecolor
          frmjournal.frameloanaccount.BackColor = framecolor
       End If
End Function
Public Function userauditsave(mentrymode As String, mopt As String, maccountname As String, mtrtype As String, mdocno As String, mdocdate As Date)
       Dim msqlstr As String
       Dim rsuseraudit As New ADODB.Recordset
       msqlstr = "insert into useraudit(userid,entrymode,opt,description,trtype,docno,docdate,touchdate)"
       msqlstr = msqlstr + " values ('" + frmmain.userid + "','" + mentrymode + "','" + mopt + "','" + maccountname + "','" + mtrtype + "','" + mdocno + "','" + Format(mdocdate, "mm/dd/yyyy") + "','" + Format(Date, "mm/dd/yyyy") + " " + Format(Time, "hh:mm:ss") + "')"
       rsuseraudit.CursorLocation = adUseServer
       rsuseraudit.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
End Function
Public Function imagepicture(mformopen As Form, mimage As Image, mformcaption As String)
       Dim rsimage As New ADODB.Recordset
       rsimage.CursorLocation = adUseClient
       rsimage.Open "Select * from formsetup where formnm='" + mformopen.Name + "' and formcaption='" + mformcaption + "'", frmmain.cnngeneral, adOpenKeyset, adLockPessimistic
       If rsimage.EOF = False Then
          rsimage.MoveFirst
          mformopen.mimage.Picture = LoadPicture(App.Path + "\FormPicture\" + rsimage("formbackpicture"))
       End If
       rsimage.Close
End Function
Public Function txtboxenabletrue(formopen As Form)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              newcontrol.Enabled = True
           End If
       Next
End Function
Public Function txtboxtextblank(formopen As Form)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              newcontrol.Text = ""
           End If
       Next
End Function
Public Function textblanktag(formopen As Form, mtag As String)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox And newcontrol.Tag = mtag Then
              newcontrol.Text = ""
           End If
       Next
End Function
Public Function textblanktagexcept(formopen As Form, mtag As String)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox And newcontrol.Tag <> mtag Then
              newcontrol.Text = ""
           End If
       Next
End Function
Public Function txtboxblanktag(formopen As Form, mtag As String)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Text = ""
              End If
           End If
       Next
End Function
Public Function txtboxenablefalse(formopen As Form)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              newcontrol.Enabled = False
           End If
       Next
End Function
Public Function txtboxenablefalsetagwise(formopen As Form, mtag As String)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Enabled = False
              End If
           End If
       Next
End Function
Public Function txtboxvisiblefalsetagwise(formopen As Form, mtag As String)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Visible = False
              End If
           End If
       Next
End Function
Public Function txtboxvisibletruetagwise(formopen As Form, mtag As String)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Visible = True
              End If
           End If
       Next
End Function
Public Function labelvisibletruetagwise(formopen As Form, mtag As String)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is Label Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Visible = True
              End If
           End If
       Next
End Function
Public Function labelvisiblefalsetagwise(formopen As Form, mtag As String)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is Label Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Visible = False
              End If
           End If
       Next
End Function
Public Function lockcontrol(formopen As Form, menable As Boolean)
       If menable = False Then
          For Each newcontrol In formopen.Controls
              If TypeOf newcontrol Is TextBox Or TypeOf newcontrol Is CommandButton Or TypeOf newcontrol Is MSHFlexGrid Or TypeOf newcontrol Is ComboBox Or TypeOf newcontrol Is OptionButton Then
                 newcontrol.Enabled = False
              End If
              If TypeOf newcontrol Is datecontrol Then
                 newcontrol.lockdate
              End If
              If TypeOf newcontrol Is prodbutton Then
                 newcontrol.alldisable
              End If
          Next
       Else
          For Each newcontrol In formopen.Controls
              If TypeOf newcontrol Is TextBox Or TypeOf newcontrol Is CommandButton Or TypeOf newcontrol Is MSHFlexGrid Or TypeOf newcontrol Is ComboBox Or TypeOf newcontrol Is OptionButton Then
                 newcontrol.Enabled = True
              End If
              If TypeOf newcontrol Is datecontrol Then
                 newcontrol.opendate
              End If
              If TypeOf newcontrol Is prodbutton Then
                 newcontrol.allenable
              End If
          Next
       End If
End Function
Public Function lockcontroldaterange(formopen As Form, menable As Boolean)
       If menable = False Then
          For Each newcontrol In formopen.Controls
              If TypeOf newcontrol Is TextBox Or TypeOf newcontrol Is CommandButton Or TypeOf newcontrol Is MSHFlexGrid Or TypeOf newcontrol Is ComboBox Or TypeOf newcontrol Is OptionButton Then
                 newcontrol.Enabled = False
              End If
              If TypeOf newcontrol Is datecontrol Then
                 newcontrol.lockdate
              End If
              If TypeOf newcontrol Is prodbutton Then
                 newcontrol.alldisable
              End If
          Next
       Else
          For Each newcontrol In formopen.Controls
              If TypeOf newcontrol Is TextBox Or TypeOf newcontrol Is CommandButton Or TypeOf newcontrol Is MSHFlexGrid Or TypeOf newcontrol Is ComboBox Or TypeOf newcontrol Is OptionButton Then
                 newcontrol.Enabled = True
              End If
              If TypeOf newcontrol Is datecontrol Then
                 newcontrol.opendate
              End If
              If TypeOf newcontrol Is prodbutton Then
                 newcontrol.allenable
              End If
          Next
       End If
End Function
Public Function lockcontroltagwise(formopen As Form, menable As Boolean, mtag As String)
       If menable = False Then
          For Each newcontrol In formopen.Controls
              If (TypeOf newcontrol Is TextBox Or TypeOf newcontrol Is CommandButton Or TypeOf newcontrol Is MSHFlexGrid Or TypeOf newcontrol Is ComboBox Or TypeOf newcontrol Is OptionButton) And newcontrol.Tag = mtag Then
                 newcontrol.Enabled = False
              End If
              If TypeOf newcontrol Is okcancel And newcontrol.Tag = mtag Then
                 newcontrol.alldisable
              End If
              If TypeOf newcontrol Is savebutton And newcontrol.Tag = mtag Then
                 newcontrol.alldisable
              End If
              If TypeOf newcontrol Is prodbutton And newcontrol.Tag = mtag Then
                 newcontrol.alldisable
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
              If TypeOf newcontrol Is okcancel And newcontrol.Tag = mtag Then
                 newcontrol.allenable
              End If
              If TypeOf newcontrol Is savebutton And newcontrol.Tag = mtag Then
                 newcontrol.allenable
              End If
              If TypeOf newcontrol Is prodbutton And newcontrol.Tag = mtag Then
                 newcontrol.allenable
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
Public Function txtboxenabletruetagwise(formopen As Form, mtag As String)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is TextBox Then
              If newcontrol.Tag = mtag Then
                 newcontrol.Enabled = True
              End If
           End If
       Next
End Function
Public Function comboboxenabletrue(formopen As Form)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is ComboBox Then
              newcontrol.Enabled = True
           End If
       Next
End Function
Public Function comboboxenablefalse(formopen As Form)
       For Each newcontrol In formopen.Controls
           If TypeOf newcontrol Is ComboBox Then
              newcontrol.Enabled = False
           End If
       Next
End Function
Public Function numerictext(keyvalue As Integer, keystring As TextBox, dec As Integer)
       If keyvalue = 13 Then
          keystring.Text = Format(Round(Val(keystring.Text), dec), "############0." + Replace(Space(dec), " ", "0"))
       End If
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
Public Function numtxt(keyvalue As Integer, keystring As TextBox)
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
Public Function gridheading(reportgrid As MSHFlexGrid, mreportcode As String)
       pointerglass
       gorderby = ""
       Dim mrow As Integer
       Dim mcol As Integer
       Dim mheading As Integer
       Dim msechead As Integer
       Dim mpicture As Integer
       Dim mfontsize  As Integer
       Dim rsreport As New ADODB.Recordset
       repfontvariance = False
       '&H00E0E0E0&
       msechead = 0
       mpicture = 0
       rsreportname.MoveFirst
       rsreportname.Find ("repcode='" + mreportcode + "'")
       If rsreportname.EOF = False Then
          reportgrid.RowHeightMin = rsreportname.Fields("rowheight")
          'reportgrid.RowHeight(0) = rsreport.Fields("headingheight")
          'reportgrid.RowHeight(1) = rsreport.Fields("headingheight")
          If rsreportname.Fields("orderby") <> "" Then
             gorderby = rsreportname.Fields("orderby")
          Else
             gorderby = ""
          End If
       End If
       rsreport.CursorLocation = adUseClient
       rsreport.Open "Select * from reportfile where repcode='" + mreportcode + "' order by repsno", frmmain.cnngeneral, adOpenKeyset, adLockPessimistic
       If rsreport.EOF = False Then
          reportgrid.FixedRows = 0
          reportgrid.Cols = rsreport.RecordCount + 1
          reportgrid.Rows = 3
          reportgrid.ColWidth(0) = 0
          rsreport.MoveFirst
          mrow = 0
          mcol = 0
          mheading = 0
          Do Until rsreport.EOF
             mcol = mcol + 1
             reportgrid.Col = mcol
             Do While mheading <> 2
                reportgrid.Row = mheading
                reportgrid.CellFontName = rsreport.Fields("repfont")
                ''reportgrid.CellFontSize = rsreport.Fields("repfontsize")
                reportgrid.CellFontSize = 9
                reportgrid.CellFontBold = True
                reportgrid.CellFontItalic = IIf(rsreport.Fields("repfontitalic") = "T", True, False)
                reportgrid.CellFontUnderline = IIf(rsreport.Fields("repfontunderline") = "T", True, False)
                If mheading = 1 Then
                   reportgrid.TextMatrix(mheading - 1, mcol) = rsreport.Fields("repheading")
                Else
                   msechead = 1
                   reportgrid.TextMatrix(mheading + 1, mcol) = rsreport.Fields("repheading2")
                End If
                If rsreport.Fields("rephide") = "N" Then
                   reportgrid.ColWidth(mcol) = rsreport.Fields("repwidth")
                Else
                   reportgrid.ColWidth(mcol) = 0
                End If
                reportgrid.ColAlignment(mcol) = rsreport.Fields("repalign")
                reportgrid.CellAlignment = 4
                If rsreport.Fields("reptype") = "PCD" Then
                   mpicture = 1
                End If
                mheading = mheading + 1
             Loop
             mheading = 0
             rsreport.MoveNext
          Loop
          reportgrid.Rows = 2
          reportgrid.Rows = 3
          reportgrid.FixedRows = 2
          reportgrid.FixedCols = 1
          reportgrid.BackColorFixed = &HE0E0E0
          If mpicture = 1 Then
             reportgrid.RowHeightMin = 1000
          End If
       End If
       rsreport.Close
       pointerdefault
End Function
Public Function gridreport(formopen As Form, reportgrid As MSHFlexGrid, mreportcode As String, msqlstr As String)
       pointerglass
       Dim cnnreport As New ADODB.Connection
       Dim rsreport As New ADODB.Recordset
       Dim cnndata As New ADODB.Connection
       Dim rsdata As New ADODB.Recordset
       Dim rscolor As New ADODB.Recordset
       Dim mrow As Integer
       Dim mcol As Integer
       Dim mheading As Integer
       Dim msqlstr1 As String
       Dim mtotcol() As Currency
       ReDim mtotcol(reportgrid.Cols) As Currency
       reportgrid.Visible = False
       mrow = 2
       mcol = 0
       rsreport.CursorLocation = adUseClient
       rsreport.Open "Select * from reportfile where repcode='" + mreportcode + "' order by repsno", frmmain.cnngeneral, adOpenKeyset, adLockReadOnly
       If rsreport.EOF = False Then
          rsreport.MoveFirst
          mcol = 0
          Do Until rsreport.EOF
             mcol = mcol + 1
             If rsreport.Fields("repfunc") = 0 Then
                If rsreport.Fields("repcond") <> "" Then
                   If rsreport.Fields("reptype") = "STR" Then
                      msqlstr1 = msqlstr1 + " (case when " + rsreport.Fields("repcond") + " then " + rsreport.Fields("repfld") + " else ''  end)  as ts" + Trim(Str(mcol)) + ","
                   ElseIf rsreport.Fields("reptype") = "NUM" Then
                      msqlstr1 = msqlstr1 + " (case when " + rsreport.Fields("repcond") + " then " + rsreport.Fields("repfld") + " else 0  end)  as ts" + Trim(Str(mcol)) + ","
                   End If
                Else
                   msqlstr1 = msqlstr1 + rsreport.Fields("repfld") + " as ts" + Trim(Str(mcol)) + ","
                End If
             End If
             rsreport.MoveNext
          Loop
          msqlstr1 = "select " + Mid(msqlstr1, 1, Len(msqlstr1) - 1)
       End If
       msqlstr = msqlstr1 + " " + msqlstr
       reportgrid.Rows = 2
       rsdata.CursorLocation = adUseClient
       rsdata.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       If rsdata.EOF = False Then
          rsdata.MoveFirst
          Do Until rsdata.EOF
             mrow = mrow + 1
             rsreport.MoveFirst
             If rsreport.EOF = False Then
                rsreport.MoveFirst
                reportgrid.Rows = reportgrid.Rows + 1
                mrow = reportgrid.Rows - 1
                mcol = 0
                Do Until rsreport.EOF
                   mcol = mcol + 1
                   reportgrid.Col = mcol
                   reportgrid.Row = mrow
                   If rsreport.Fields("repfunc") = 0 Then
                      reportgrid.CellFontName = rsreport.Fields("repfont")
                      reportgrid.CellFontSize = rsreport.Fields("repfontsize")
                      reportgrid.CellFontBold = IIf(rsreport.Fields("repfontbold") = "T", True, False)
                      reportgrid.CellFontItalic = IIf(rsreport.Fields("repfontitalic") = "T", True, False)
                      reportgrid.CellFontUnderline = IIf(rsreport.Fields("repfontunderline") = "T", True, False)
                      If rsreport.Fields("reptype") = "STR" Then
                         reportgrid.TextMatrix(mrow, mcol) = rsdata.Fields("ts" + Trim(Str(mcol)))
                      End If
                      If rsreport.Fields("reptype") = "DTE" Then
                         reportgrid.TextMatrix(mrow, mcol) = Format(rsdata.Fields("ts" + Trim(Str(mcol))), "dd/mm/yyyy")
                      End If
                      If rsreport.Fields("reptype") = "NUM" Then
                         reportgrid.TextMatrix(mrow, mcol) = Format(rsdata.Fields("ts" + Trim(Str(mcol))), "#######0.00")
                      End If
                      If rsreport.Fields("reptype") = "PCD" Then
                      End If
                      If rsreport.Fields("reptot") = "Y" Then
                         mtotcol(mcol) = mtotcol(mcol) + Val(reportgrid.TextMatrix(mrow, mcol))
                      End If
                   End If
                   rsreport.MoveNext
                Loop
                mcol = 0
             End If
             rsdata.MoveNext
          Loop
       End If
       rsreport.MoveFirst
       
       'Total Call
       rsreport.MoveFirst
       reportgrid.Rows = reportgrid.Rows + 1
       mrow = reportgrid.Rows - 1
       mcol = 0
       Do While Not rsreport.EOF
          mcol = mcol + 1
          reportgrid.Col = mcol
          reportgrid.Row = mrow
          reportgrid.CellBackColor = &HFFC0C0
          If rsreport.Fields("reptot") = "Y" Then
             reportgrid.CellFontName = rsreport.Fields("repfont")
             reportgrid.CellFontBold = True
             reportgrid.CellFontSize = rsreport.Fields("repfontsize")
             reportgrid.TextMatrix(mrow, mcol) = Format(mtotcol(mcol), "#######0.00")
          End If
          If rsreport.Fields("repmerge") = True Then
             reportgrid.MergeCol(mcol) = True
          End If
          rsreport.MoveNext
       Loop
       rsreport.Close
       reportgrid.FixedRows = 2
       reportgrid.Visible = True
       pointerdefault
End Function
Public Function reportgenerate(reportgrid As MSHFlexGrid, mreportcode As String, msqlstr As String)
       pointerglass
       statusbargenerate
       Dim rsreport As New ADODB.Recordset
       Dim rsdata As New ADODB.Recordset
       Dim rscolor As New ADODB.Recordset
       Dim mrow As Integer
       Dim mcol As Integer
       Dim mheading As Integer
       Dim mhash As String
       Dim msqlstr1 As String
       Dim mtotcol() As Currency
       Dim mvariance As Boolean
       Dim mfontname As String
       Dim mfontsize As Integer
       ReDim mtotcol(reportgrid.Cols) As Currency
       Dim msqlsum As String
       reportgrid.Visible = False
       designfldrep = False
       mrow = 2
       mcol = 0
       mvariance = False
       msqlsum = ""
       rsreport.CursorLocation = adUseClient
       rsreport.Open "Select * from reportfile where repcode='" + mreportcode + "' order by repsno", frmmain.cnngeneral, adOpenKeyset, adLockReadOnly
       If rsreport.EOF = False Then
          mcol = 0
          rsreport.MoveFirst
          mfontname = rsreport.Fields("repfont")
          mfontsize = rsreport.Fields("repfontsize")
          Do Until rsreport.EOF
             mcol = mcol + 1
             If rsreport.Fields("repfunc") = 0 Then
                If rsreport.Fields("repcond") <> "" Then
                   If rsreport.Fields("reptype") = "STR" Or rsreport.Fields("reptype") = "PIC" Then
                      msqlstr1 = msqlstr1 + " (case when " + rsreport.Fields("repcond") + " then " + rsreport.Fields("repfld") + " else ''  end)  as ts" + Trim(Str(mcol)) + ","
                      msqlsum = msqlsum + "'' as ts" + Trim(Str(mcol)) + ","
                   ElseIf rsreport.Fields("reptype") = "DTE" Then
                      msqlstr1 = msqlstr1 + " (case when " + rsreport.Fields("repcond") + " then convert(varchar(10)," + rsreport.Fields("repfld") + ",103) else ''  end) as ts" + Trim(Str(mcol)) + ","
                      msqlsum = msqlsum + "'' as ts" + Trim(Str(mcol)) + ","
                   ElseIf rsreport.Fields("reptype") = "NUM" Then
                      mhash = "'0'"
                      If rsreport.Fields("repdec") <> 0 Then mhash = "'0." + Replace(Space(rsreport.Fields("repdec")), " ", "0") + "'"
                      msqlstr1 = msqlstr1 + " (case when " + rsreport.Fields("repcond") + " then ltrim(str(" + rsreport.Fields("repfld") + ",30," + Trim(Str(rsreport.Fields("repdec"))) + ")) else " + mhash + "  end)  as ts" + Trim(Str(mcol)) + ","
                      If rsreport.Fields("reptot") = "Y" Then
                         msqlsum = msqlsum + " sum(case when " + rsreport.Fields("repcond") + " then " + rsreport.Fields("repfld") + " else 0  end) as ts" + Trim(Str(mcol)) + ","
                      Else
                         msqlsum = msqlsum + "'' as ts" + Trim(Str(mcol)) + ","
                      End If
                   End If
                Else
                   If rsreport.Fields("reptype") = "DTE" Then
                      msqlstr1 = msqlstr1 + " convert(varchar(10)," + rsreport.Fields("repfld") + ",103) as ts" + Trim(Str(mcol)) + ","
                      msqlsum = msqlsum + "'' as ts" + Trim(Str(mcol)) + ","
                   ElseIf rsreport.Fields("reptype") = "NUM" Then
                      mhash = "'0'"
                      If rsreport.Fields("repdec") <> 0 Then mhash = "'0." + Replace(Space(rsreport.Fields("repdec")), " ", "0") + "'"
                      msqlstr1 = msqlstr1 + " (case when " + rsreport.Fields("repfld") + "<>0 then ltrim(str(" + rsreport.Fields("repfld") + ",30," + Trim(Str(rsreport.Fields("repdec"))) + ")) else " + mhash + "  end)  as ts" + Trim(Str(mcol)) + ","
                      If rsreport.Fields("reptot") = "Y" Then
                         If UCase(Mid(rsreport.Fields("repfld"), 1, 3)) = "SUM" Then
                            msqlsum = msqlsum + rsreport.Fields("repfld") + " as ts" + Trim(Str(mcol)) + ","
                         Else
                            msqlsum = msqlsum + " sum(" + rsreport.Fields("repfld") + ") as ts" + Trim(Str(mcol)) + ","
                         End If
                      Else
                         msqlsum = msqlsum + "'' as ts" + Trim(Str(mcol)) + ","
                      End If
                   Else
                      msqlstr1 = msqlstr1 + rsreport.Fields("repfld") + " as ts" + Trim(Str(mcol)) + ","
                      msqlsum = msqlsum + "'' as ts" + Trim(Str(mcol)) + ","
                   End If
                End If
                If rsreport.Fields("reptype") = "PIC" Then
                   designfldrep = True
                End If
             End If
             If mfontname <> rsreport.Fields("repfont") And mfontsize <> rsreport.Fields("repfontsize") Then mvariance = True
             rsreport.MoveNext
          Loop
          If msqlstr1 <> "" Then msqlstr1 = "select " + Mid(msqlstr1, 1, Len(msqlstr1) - 1)
          If msqlsum <> "" Then msqlsum = "select " + Mid(msqlsum, 1, Len(msqlsum) - 1)
       End If
       If mvariance = False Then
          rsreport.MoveFirst
          reportgrid.Font.Name = mfontname
          reportgrid.Font.Size = mfontsize
       End If
       msqlsum = msqlsum + " " + msqlstr
       msqlstr = msqlstr1 + " " + msqlstr + IIf(gorderby <> "", " order by " + gorderby, "")
       reportgrid.Rows = 3
       reportgrid.FixedRows = 2
       rsdata.CursorLocation = adUseClient
       rsdata.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       If rsdata.EOF = False Then
          Set reportgrid.DataSource = rsdata
          Dim rssum As New ADODB.Recordset
          If InStr(1, UCase(msqlsum), "ORDER BY") <> 0 Then
             msqlsum = Mid(msqlsum, 1, InStr(1, UCase(msqlsum), "ORDER BY") - 1)
          End If
          If InStr(1, UCase(msqlsum), "GROUP BY") <> 0 Then
             msqlsum = Mid(msqlsum, 1, InStr(1, UCase(msqlsum), "GROUP BY") - 1)
          End If
          rssum.CursorLocation = adUseClient
          rssum.Open msqlsum, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
          rsreport.MoveFirst
          reportgrid.Rows = reportgrid.Rows + 1
          mrow = reportgrid.Rows - 1
          mcol = 0
          Do While Not rsreport.EOF
             mcol = mcol + 1
             reportgrid.Col = mcol
             reportgrid.Row = mrow
             reportgrid.CellBackColor = &HFFC0C0
             reportgrid.ColAlignment(mcol) = rsreport.Fields("repalign")
             If rsreport.Fields("reptot") = "Y" Then
                reportgrid.CellFontName = rsreport.Fields("repfont")
                reportgrid.CellFontBold = True
                reportgrid.CellFontSize = rsreport.Fields("repfontsize")
                mhash = Replace(Space(rsreport.Fields("repnum")), " ", "#")
                mhash = mhash + "0"
                If rsreport.Fields("repdec") <> 0 Then
                   mhash = mhash + "." + Replace(Space(rsreport.Fields("repdec")), " ", "0")
                End If
                If rssum.EOF = False Then
                   reportgrid.TextMatrix(mrow, mcol) = Format(rssum.Fields("ts" + Trim(Str(mcol))), mhash)
                   rssum.MoveFirst
                End If
             End If
             If rsreport.Fields("repmerge") = True Then
                reportgrid.MergeCol(mcol) = True
             End If
             rsreport.MoveNext
          Loop
          rssum.Close
          
          rsreport.MoveFirst
          Do While Not rsreport.EOF
             mcol = rsreport.Fields("repsno")
             reportgrid.TextMatrix(0, mcol) = rsreport.Fields("repheading")
             reportgrid.Row = 0
             reportgrid.Col = mcol
             reportgrid.CellAlignment = 4
             reportgrid.CellFontBold = True
             reportgrid.TextMatrix(1, mcol) = rsreport.Fields("repheading2")
             reportgrid.Row = 1
             reportgrid.Col = mcol
             reportgrid.CellAlignment = 4
             reportgrid.CellFontBold = True
             rsreport.MoveNext
          Loop
          
          'Design Picture Setup
          If designfldrep = True Then
             mrow = reportgrid.FixedRows - 1
             Do While mrow <> reportgrid.Rows - 1
                mrow = mrow + 1
                rsreport.MoveFirst
                Do Until rsreport.EOF
                   If rsreport.Fields("reptype") = "PIC" Then
                      mcol = rsreport.Fields("repsno")
                      reportgrid.Row = mrow
                      reportgrid.Col = mcol
                   End If
                   rsreport.MoveNext
                Loop
             Loop
          End If
       Else
          reportgrid.Rows = 3
          reportgrid.FixedRows = 2
          Exit Function
       End If
       rsreport.Close
       reportgrid.Visible = True
       pointerdefault
       statusbarready
End Function
Private Function fontsetting()
        reportgrid.CellFontName = rsreport.Fields("repfont")
        reportgrid.CellFontSize = rsreport.Fields("repfontsize")
        reportgrid.CellFontBold = IIf(rsreport.Fields("repfontbold") = "T", True, False)
        reportgrid.CellFontItalic = IIf(rsreport.Fields("repfontitalic") = "T", True, False)
        reportgrid.CellFontUnderline = IIf(rsreport.Fields("repfontunderline") = "T", True, False)
End Function
Public Function reportfunction(reportgrid As MSHFlexGrid, mrepcode As String)
       Dim rsreport As New ADODB.Recordset
       Dim rsdata As New ADODB.Recordset
       Dim mrow As Integer
       Dim mcol As Integer
       Dim mheading As Integer
       Dim msqlstr1 As String
       Dim mdataval As String
       reportgrid.Visible = False
       mrow = 2
       mcol = 0
       pointerglass
       statusbargenerate
       rsreport.CursorLocation = adUseClient
       rsreport.Open "Select * from reportfile where repcode='" + mrepcode + "' order by repsno", frmmain.cnngeneral, adOpenKeyset, adLockReadOnly
       mrow = 1
       Do While mrow <> (reportgrid.Rows - 2)
          mrow = mrow + 1
          rsreport.MoveFirst
          mcol = 0
          Do While Not rsreport.EOF
             mcol = mcol + 1
             reportgrid.Col = mcol
             reportgrid.Row = mrow
             If rsreport.Fields("reprowheight") = "Y" Then
                Dim mtext As String
                Dim mwidth As Integer
                mbodynarrheight = 0
                mwidth = reportgrid.ColWidth(mcol)
                mtext = reportgrid.TextMatrix(mrow, mcol)
                If Printer.TextWidth(mtext) > mwidth And InStr(1, mtext, " ") > 0 Then
                   Dim mstr As String
                   Dim mstr1 As String
                   Dim mline As String
                   Dim mpos As Integer
                   Dim mx1 As Integer
                   Dim mlen As Integer
                   mstr = mtext
                   mlen = Len(mtext)
                   mline = ""
                   Do While mlen <> 0
                      mpos = InStr(1, mstr, " ")
                      mx1 = InStr(1, mstr, Chr(10))
                      If mpos <> 0 Then
                         mstr1 = Mid(mstr, 1, mpos)
                      Else
                         mpos = Len(mstr)
                         mstr1 = Mid(mstr, 1, mpos)
                      End If
                      If mx1 = 0 And mpos = 0 Then mlen = 0
                      If mbodynarrheight > 32000 Then Exit Do
                      If (Printer.TextWidth(mline) + Printer.TextWidth(mstr1)) > mwidth Then
                         Printer.CurrentX = mx
                         mbodynarrheight = mbodynarrheight + 250
                         mline = ""
                      End If
                      mline = mline + mstr1
                      If (mlen - Len(mstr1)) <> 0 Then
                         mstr = Mid(mstr, mpos + 1, Len(mstr))
                      End If
                      If mlen = 0 Then
                         Printer.CurrentX = mx
                         mbodynarrheight = mbodynarrheight + 250
                      End If
                   Loop
                   reportgrid.Row = mrow
                   reportgrid.Col = mcol
                   reportgrid.RowHeight(mrow) = mbodynarrheight
                End If
             End If
             
             If rsreport.Fields("repfunc") = True Then
                mdataval = datafunction(rsreport.Fields("repfld"), reportgrid, reportgrid.RowSel, reportgrid.ColSel)
                'reportgrid.TextMatrix(mrow, mcol) = mdataval
                reportgrid.CellFontName = rsreport.Fields("repfont")
                reportgrid.CellFontSize = rsreport.Fields("repfontsize")
                reportgrid.CellFontBold = IIf(rsreport.Fields("repfontbold") = "T", True, False)
                reportgrid.CellFontItalic = IIf(rsreport.Fields("repfontitalic") = "T", True, False)
                reportgrid.CellFontUnderline = IIf(rsreport.Fields("repfontunderline") = "T", True, False)
                If rsreport.Fields("reptype") = "STR" Then
                   reportgrid.TextMatrix(mrow, mcol) = mdataval
                End If
                If rsreport.Fields("reptype") = "DTE" Then
                   reportgrid.TextMatrix(mrow, mcol) = Format(mdataval, "dd/mm/yyyy")
                End If
                If rsreport.Fields("reptype") = "NUM" Then
                   reportgrid.TextMatrix(mrow, mcol) = Format(mdataval, "#######0.00")
                End If
             End If
             rsreport.MoveNext
          Loop
          mcol = 0
          rsreport.MoveFirst
       Loop
       rsreport.Close
       reportgrid.Visible = True
       pointerdefault
       statusbarready
End Function
Public Function gridtotal(reportgrid As MSHFlexGrid, mrepcode As String)
       pointerglass
       statusbargenerate
       Dim rsreport As New ADODB.Recordset
       Dim mrow As Integer
       Dim mcol As Integer
       Dim mhash As String
       Dim msqlstr1 As String
       Dim mtotcol() As Currency
       ReDim mtotcol(reportgrid.Cols) As Currency
       mrow = 2
       mcol = 0
       rsreport.CursorLocation = adUseClient
       rsreport.Open "Select * from reportfile where repcode='" + mrepcode + "' order by repsno", frmmain.cnngeneral, adOpenKeyset, adLockReadOnly
       If rsreport.EOF = True Then
          rsreport.Close
          pointerdefault
          statusbarready
          Exit Function
       End If
       'Data Format setting
       rsreport.MoveFirst
       mrow = 1
       Do While mrow <> reportgrid.Rows - 1
          mrow = mrow + 1
          mcol = 0
          rsreport.MoveFirst
          Do Until rsreport.EOF
             mcol = mcol + 1
             reportgrid.Col = mcol
             If rsreport.Fields("reptot") = "Y" Then
                mtotcol(mcol) = mtotcol(mcol) + Val(reportgrid.TextMatrix(mrow, mcol))
             End If
             rsreport.MoveNext
          Loop
          mcol = 0
       Loop
          
       'Total Calc
       rsreport.MoveFirst
       reportgrid.Rows = reportgrid.Rows + 1
       mrow = reportgrid.Rows - 1
       mcol = 0
       Do While Not rsreport.EOF
          mcol = mcol + 1
          reportgrid.Col = mcol
          reportgrid.Row = mrow
          reportgrid.CellBackColor = &HFFC0C0
          If rsreport.Fields("reptot") = "Y" Then
             reportgrid.CellFontName = rsreport.Fields("repfont")
             reportgrid.CellFontBold = True
             reportgrid.CellFontSize = rsreport.Fields("repfontsize")
             mhash = Replace(Space(rsreport.Fields("repnum")), " ", "#")
             mhash = mhash + "0"
             If rsreport.Fields("repdec") <> 0 Then
                mhash = mhash + "." + Replace(Space(rsreport.Fields("repdec")), " ", "0")
             End If
             reportgrid.TextMatrix(mrow, mcol) = Format(mtotcol(mcol), mhash)
          End If
          rsreport.MoveNext
       Loop
       rsreport.Close
       pointerdefault
       statusbarready
End Function
Public Function fitnarrgridheight(reportgrid As MSHFlexGrid, mcolsel As Integer, mrowsel As Integer)
       Dim mtext As String
       Dim mwidth As Integer
       mbodynarrheight = 0
       mwidth = reportgrid.ColWidth(mcolsel)
       mtext = reportgrid.TextMatrix(mrowsel, mcolsel)
       If Printer.TextWidth(mtext) > mwidth Then
          Dim mstr As String
          Dim mstr1 As String
          Dim mline As String
          Dim mpos As Integer
          Dim mx1 As Integer
          mstr = mtext
          mlen = Len(mtext)
          mwidth = mwidth
          mline = ""
          Do While mlen <> 0
             mpos = InStr(1, mstr, " ")
             mx1 = InStr(1, mstr, Chr(10))
             If mpos <> 0 Then
                mstr1 = Mid(mstr, 1, mpos)
             Else
                mpos = Len(mstr)
                mstr1 = Mid(mstr, 1, mpos)
             End If
             If mx1 = 0 And mpos = 0 Then mlen = 0
             If (Printer.TextWidth(mline) + Printer.TextWidth(mstr1)) > mwidth Then
                Printer.CurrentX = mx
                mbodynarrheight = mbodynarrheight + 250
                mline = ""
             End If
             mline = mline + mstr1
             If (mlen - Len(mstr1)) <> 0 Then
                mstr = Mid(mstr, mpos + 1, Len(mstr))
             End If
             If mlen = 0 Then
                mbodynarrheight = mbodynarrheight + 250
             End If
          Loop
          reportgrid.Row = mrowsel
          reportgrid.Col = mcolsel
          If reportgrid.RowHeight(mrowsel) < (mbodynarrheight + 250) Then reportgrid.RowHeight(mrowsel) = mbodynarrheight + 250
       End If
End Function
Public Function gridfunction(reportgrid As MSHFlexGrid, mrepcode As String)
       Dim rsreport As New ADODB.Recordset
       Dim rsdata As New ADODB.Recordset
       Dim mrow As Integer
       Dim mcol As Integer
       Dim mheading As Integer
       Dim msqlstr1 As String
       Dim mdataval As String
       reportgrid.Visible = False
       mrow = 2
       mcol = 0
       rsreport.CursorLocation = adUseClient
       rsreport.Open "Select * from reportfile where repcode='" + mrepcode + "' order by repsno", frmmain.cnngeneral, adOpenKeyset, adLockReadOnly
       mrow = 1
       Do While mrow <> (reportgrid.Rows - 2)
          mrow = mrow + 1
          rsreport.MoveFirst
          mcol = 0
          Do While Not rsreport.EOF
             mcol = mcol + 1
             reportgrid.Col = mcol
             reportgrid.Row = mrow
             If rsreport.Fields("repfunc") = True Then
                mdataval = datafunction(rsreport.Fields("repfld"), reportgrid, reportgrid.RowSel, reportgrid.ColSel)
                'reportgrid.TextMatrix(mrow, mcol) = mdataval
                reportgrid.CellFontName = rsreport.Fields("repfont")
                reportgrid.CellFontSize = rsreport.Fields("repfontsize")
                reportgrid.CellFontBold = IIf(rsreport.Fields("repfontbold") = "T", True, False)
                reportgrid.CellFontItalic = IIf(rsreport.Fields("repfontitalic") = "T", True, False)
                reportgrid.CellFontUnderline = IIf(rsreport.Fields("repfontunderline") = "T", True, False)
                If rsreport.Fields("reptype") = "STR" Then
                   reportgrid.TextMatrix(mrow, mcol) = mdataval
                End If
                If rsreport.Fields("reptype") = "DTE" Then
                   reportgrid.TextMatrix(mrow, mcol) = Format(mdataval, "dd/mm/yyyy")
                End If
                If rsreport.Fields("reptype") = "NUM" Then
                   reportgrid.TextMatrix(mrow, mcol) = Format(mdataval, "#######0.00")
                End If
             End If
             rsreport.MoveNext
          Loop
          mcol = 0
          rsreport.MoveFirst
       Loop
       rsreport.Close
       reportgrid.Visible = True
End Function
Public Function findrepcode(cnn As ADODB.Connection, ByVal msubof As String)
       Dim rsrep As New ADODB.Recordset
       rsrep.CursorLocation = adUseClient
       rsrep.Open "select * from sigeneral.dbo.reportname where subof='" + msubof + "'", cnn, adOpenKeyset, adLockPessimistic
       If rsrep.EOF = False Then
          findrepcode = rsrep.Fields("repcode")
       End If
       rsrep.Close
End Function
Public Function datafunction(ByVal mdatafield As String, griddata As MSHFlexGrid, mrow As Integer, mcol As Integer)
       Dim mcolno As Integer
       Dim mfunc As String
       Dim mtable As String
       Dim mgetfld As String
       Dim msourcefld As String
       Dim mtargetfld As String
       Dim mcolval As String
       Dim mpos As Integer
       Dim moperator As String
       Dim msql As String
       Dim mdatafld As String
       mfunc = Mid(mdatafield, 2, InStr(2, mdatafield, "{") - 2)
       Dim rsfunc As New ADODB.Recordset
       Select Case UCase(mfunc)
              Case "COLVAL"
                   '~ColVal{10}
                   mcolno = Val(Mid(mdatafield, InStr(2, mdatafield, "{") + 1, InStr(2, mdatafield, "}") - 1))
                   datafunction = griddata.TextMatrix(mrow, mcolno)
              Case "FLDSEEK"
                   '~FldSeek{ColorSeries,Code,Name,=,~Col{10}}
                   mdatafld = Mid(mdatafield, 10, Len(mdatafield))
                   mtable = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(mtable) + 2, Len(mdatafld))
                   mgetfld = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(mgetfld) + 2, Len(mdatafld))
                   mtargetfld = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(mtargetfld) + 2, Len(mdatafld))
                   moperator = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(moperator) + 2, Len(mdatafld))
                   mdatafld = Mid(mdatafld, 1, Len(mdatafld) - 2)
                   mcolno = Val(Mid(mdatafld, 9, 3))
                   mcolval = griddata.TextMatrix(mrow, mcolno)
                   msql = "select " + mgetfld + " as getfield from " + mtable + " where " + mtargetfld + moperator + "'" + mcolval + "'"
                   rsfunc.CursorLocation = adUseClient
                   rsfunc.Open msql, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
                   If rsfunc.EOF = False Then
                      datafunction = rsfunc("getfield")
                   End If
                   rsfunc.Close
              Case "RECLOOP"
                   '~RecLoop{ColorSeries,Code,Name,=,~Col{10}}
                   mdatafld = Mid(mdatafield, 10, Len(mdatafield))
                   mtable = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(mtable) + 2, Len(mdatafld))
                   mgetfld = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(mgetfld) + 2, Len(mdatafld))
                   mtargetfld = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(mtargetfld) + 2, Len(mdatafld))
                   moperator = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(moperator) + 2, Len(mdatafld))
                   mdatafld = Mid(mdatafld, 1, Len(mdatafld) - 2)
                   mcolno = Val(Mid(mdatafld, 9, 3))
                   mcolval = griddata.TextMatrix(mrow, mcolno)
                   msql = "select " + mgetfld + " as getfield from " + mtable + " where " + mtargetfld + moperator + "'" + mcolval + "'"
                   rsfunc.CursorLocation = adUseClient
                   rsfunc.Open msql, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
                   If rsfunc.EOF = False Then
                      rsfunc.MoveFirst
                      Do While Not rsfunc.EOF
                         datafunction = rsfunc("getfield")
                         rsfunc.MoveNext
                      Loop
                   End If
                   rsfunc.Close
       End Select
End Function
Public Function printfunction(ByVal mdatafield As String, mtext As String, mx As Integer, my As Integer, mheight As Integer, mwidth As Integer, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As Integer, mnumeric As String, mdec As Integer, msqlstr As String, mcondition As String)
       Dim mfunc As String
       Dim mtable As String
       Dim mgetfld As String
       Dim msourcefld As String
       Dim mtargetfld As String
       Dim mcolval As String
       Dim mpos As Integer
       Dim moperator As String
       Dim mcolno As Integer
       Dim msql As String
       Dim mdatafld As String
       Dim rsfind As New ADODB.Recordset
       Dim mstartrange As Integer
       Dim mhash As String
       Dim mendrange As Integer
       mfunc = Mid(mdatafield, 2, InStr(2, mdatafield, "{") - 2)
       Dim rsfunc As New ADODB.Recordset
       Select Case UCase(mfunc)
              Case "PAGENO"
                   Printer.CurrentY = my
                   Printer.Font = mfont
                   Printer.FontSize = mfontsize
                   Printer.FontBold = mbold
                   Printer.FontItalic = mitalic
                   Printer.FontUnderline = munderline
                   mtext = Str(pageno)
                   If mnumeric = "Y" Then
                      mhash = Replace(Space(12), " ", "#")
                      mhash = mhash + "0"
                      If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                      mtext = Format(Val(mtext), mhash)
                   End If
                   If malign = 0 Then
                      Printer.CurrentX = mx
                   ElseIf malign = 2 Then
                      Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext) / 2)
                   ElseIf malign = 1 Then
                      Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext))
                   End If
                   Printer.Print mtext
              Case "COLVAL"
                   '~ColVal{10}
                   mcolno = Val(Mid(mdatafield, InStr(2, mdatafield, "{") + 1, InStr(2, mdatafield, "}") - 1))
                   printfunction = griddata.TextMatrix(mrow, mcolno)
              Case "FLDSEEK"
                   '~FldSeek{ColorSeries,Code,Name,=,~Col{10}}
                   'select name from colorseries where code='125252'
                   mdatafld = Mid(mdatafield, 10, Len(mdatafield))
                   mtable = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(mtable) + 2, Len(mdatafld))
                   mgetfld = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(mgetfld) + 2, Len(mdatafld))
                   mtargetfld = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(mtargetfld) + 2, Len(mdatafld))
                   moperator = Mid(mdatafld, 1, InStr(1, mdatafld, ",") - 1)
                   mdatafld = Mid(mdatafld, Len(moperator) + 2, Len(mdatafld))
                   mdatafld = Mid(mdatafld, 1, Len(mdatafld) - 2)
                   mcolno = Val(Mid(mdatafld, 9, 3))
                   mcolval = griddata.TextMatrix(mrow, mcolno)
                   msql = "select " + mgetfld + " as getfield from " + mtable + " where " + mtargetfld + moperator + "'" + mcolval + "'"
                   rsfunc.Open msql, cnnfunc, adOpenKeyset, adLockPessimistic
                   If rsfunc.EOF = False Then
                      printfunction = rsfunc("getfield")
                   End If
                   rsfunc.Close
              Case "SERIALNO"
                   serialno = serialno + 1
                   Printer.CurrentY = my
                   Printer.Font = mfont
                   Printer.FontSize = mfontsize
                   Printer.FontBold = mbold
                   Printer.FontItalic = mitalic
                   Printer.FontUnderline = munderline
                   mtext = Str(serialno)
                   If mnumeric = "Y" Then
                      mhash = Replace(Space(12), " ", "#")
                      mhash = mhash + "0"
                      If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                      mtext = Format(Val(mtext), mhash)
                   End If
                   If malign = 0 Then
                      Printer.CurrentX = mx
                   ElseIf malign = 2 Then
                      Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext) / 2)
                   ElseIf malign = 1 Then
                      Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext))
                   End If
                   Printer.Print mtext
              Case "AMOUNTINWORDS"
                   Dim rsamt As New ADODB.Recordset
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, "{") + 1, Len(mdatafield))
                   mtargetfld = Mid(mdatafield, 1, InStr(2, mdatafield, "}") - 1)
                   rsamt.CursorLocation = adUseClient
                   rsamt.Open "select " + mtargetfld + " as printstr " + msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
                   If rsamt.EOF = False Then
                      mtext = amountinwords("", rsamt.Fields("printstr"))
                   Else
                      mtext = "Zero Only"
                   End If
                   Printer.CurrentY = my
                   Printer.Font = mfont
                   Printer.FontSize = mfontsize
                   Printer.FontBold = mbold
                   Printer.FontItalic = mitalic
                   Printer.FontUnderline = munderline
                   If malign = 0 Then
                      Printer.CurrentX = mx
                   ElseIf malign = 2 Then
                      Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext) / 2)
                   ElseIf malign = 1 Then
                      Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext))
                   End If
                   Printer.Print mtext
              Case "COLUMNTOTAL"
                   '~COLUMNTOTAL{1}
                   mcolno = Val(Mid(mdatafield, InStr(2, mdatafield, "{") + 1, InStr(2, mdatafield, "}") - 1))
                   Printer.CurrentY = my
                   Printer.Font = mfont
                   Printer.FontSize = mfontsize
                   Printer.FontBold = mbold
                   Printer.FontItalic = mitalic
                   Printer.FontUnderline = munderline
                   mtext = Str(columntotal(mcolno))
                   If mnumeric = "Y" Then
                      mhash = Replace(Space(12), " ", "#")
                      mhash = mhash + "0"
                      If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                      mtext = Format(Val(mtext), mhash)
                   End If
                   If malign = 0 Then
                      Printer.CurrentX = mx
                   ElseIf malign = 2 Then
                      Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext) / 2)
                   ElseIf malign = 1 Then
                      Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext))
                   End If
                   Printer.Print mtext
              Case "RECSET"
                   'select name from colorseries where code='125252'                   mdatafld = Mid(mdatafield, 10, Len(mdatafield))
                   '~RECSET{select name as printstr from colorseries where code=pickfield,workorder.name)
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, "{") + 1, Len(mdatafield))
                   msql = Mid(mdatafield, 1, InStr(1, mdatafield, "!") - 1)
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, "!") + 1, Len(mdatafield))
                   msourcefld = Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1)
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
                   mheight = Val(Mid(mdatafield, 1, InStr(1, mdatafield, "}") - 1))
                   rsfind.CursorLocation = adUseClient
                   rsfind.Open "select " + msourcefld + " as sourcefield " + msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
                   If rsfind.EOF = False Then
                      If IsNull(rsfind.Fields("sourcefield")) = True Then
                         Exit Function
                      End If
                      msourcefld = rsfind.Fields("sourcefield")
                      rsfind.Close
                      msql = Replace(UCase(msql), "PICKFIELD", "'" + msourcefld + "'")
                      rsfind.CursorLocation = adUseClient
                      rsfind.Open msql, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
                      If rsfind.EOF = False Then
                         rsfind.MoveFirst
                         Do Until rsfind.EOF
                            mtext = rsfind.Fields("printstr")
                            Printer.CurrentY = my
                            Printer.Font = mfont
                            Printer.FontSize = mfontsize
                            Printer.FontBold = mbold
                            Printer.FontItalic = mitalic
                            Printer.FontUnderline = munderline
                            If mnumeric = "Y" Then
                               mhash = Replace(Space(12), " ", "#")
                               mhash = mhash + "0"
                               If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                               mtext = Format(Val(mtext), mhash)
                            End If
                            If malign = 0 Then
                               Printer.CurrentX = mx
                            ElseIf malign = 2 Then
                               Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext) / 2)
                            ElseIf malign = 1 Then
                               Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext))
                            End If
                            Printer.Print mtext
                            my = my + mheight
                            rsfind.MoveNext
                         Loop
                      End If
                      rsfind.Close
                   Else
                      rsfind.Close
                   End If
              Case "SRNO"
                   '~SRNO{1,50,2,250}
                   Dim mstartno As Integer
                   Dim mendno As Integer
                   Dim msno As Integer
                   mstartno = Val(Mid(mdatafield, InStr(1, mdatafield, "{") + 1, InStr(1, mdatafield, ",") - InStr(1, mdatafield, "{") - 1))
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
                   mendno = Val(Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1))
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
                   msno = Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1)
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
                   mheight = Mid(mdatafield, 1, InStr(1, mdatafield, "}") - 1)
                   Do While mstartno <> mendno + 1
                      Printer.CurrentY = my
                      Printer.Font = mfont
                      Printer.FontSize = mfontsize
                      Printer.FontBold = mbold
                      Printer.FontItalic = mitalic
                      Printer.FontUnderline = munderline
                      mtext = Trim(Str(mstartno))
                      If malign = 0 Then
                         Printer.CurrentX = mx
                      ElseIf malign = 2 Then
                         Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext) / 2)
                      ElseIf malign = 1 Then
                         Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext))
                      End If
                      Printer.Print mtext
                      my = my + mheight
                      mstartno = mstartno + msno
                      If mstartno > mendno + 1 Then mstartno = mendno + 1
                   Loop
              Case "RECSETRANGE"
                   '~RECSETRANGE{SELECT baleno + '   ' + pcsno AS printstr FROM PcsDetail WHERE ((trtype + trprefix + docno) IN (SELECT (trtype+trprefix+docno) FROM Inventory WHERE (wonumber = PICKFIELD) AND (trcode = 'GI') AND (flag = 'C'))) ORDER BY docdate, trtype + docno
                   '!workorder.trbook+workorder.trcode+workorder.trtype+workorder.trprefix+workorder.docno+workorder.sno,300,6,10}
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, "{") + 1, Len(mdatafield))
                   msql = Mid(mdatafield, 1, InStr(1, mdatafield, "!") - 1)
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, "!") + 1, Len(mdatafield))
                   msourcefld = Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1)
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
                   mheight = Val(Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1))
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
                   mstartrange = Val(Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1))
                   mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
                   mendrange = Val(Mid(mdatafield, 1, InStr(1, mdatafield, "}") - 1))
                   rsfind.CursorLocation = adUseClient
                   rsfind.Open "select " + msourcefld + " as sourcefield " + msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
                   If rsfind.EOF = False Then
                      If IsNull(rsfind.Fields("sourcefield")) = True Then
                         Exit Function
                      End If
                      msourcefld = rsfind.Fields("sourcefield")
                      rsfind.Close
                      msql = Replace(UCase(msql), "PICKFIELD", "'" + msourcefld + "'")
                      rsfind.CursorLocation = adUseClient
                      rsfind.Open msql, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
                      If rsfind.EOF = False Then
                         mpos = 0
                         rsfind.MoveFirst
                         Do Until rsfind.EOF
                            mtext = rsfind.Fields("printstr")
                            mpos = mpos + 1
                            If mpos >= mstartrange And mpos <= mendrange Then
                               Printer.CurrentY = my
                               Printer.Font = mfont
                               Printer.FontSize = mfontsize
                               Printer.FontBold = mbold
                               Printer.FontItalic = mitalic
                               Printer.FontUnderline = munderline
                               If mnumeric = "Y" Then
                                  mhash = Replace(Space(12), " ", "#")
                                  mhash = mhash + "0"
                                  If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                                  mtext = Format(Val(mtext), mhash)
                               End If
                               If malign = 0 Then
                                  Printer.CurrentX = mx
                               ElseIf malign = 2 Then
                                  Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext) / 2)
                               ElseIf malign = 1 Then
                                 Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext))
                               End If
                               Printer.Print mtext
                               my = my + mheight
                            End If
                            rsfind.MoveNext
                         Loop
                      End If
                      rsfind.Close
                   Else
                      rsfind.Close
                   End If
                   
       End Select
End Function
Public Function reportfieldcollect(mreportcode As String)
       Dim rsreport As New ADODB.Recordset
       Dim rsdata As New ADODB.Recordset
       Dim mrow As Integer
       Dim mcol As Integer
       Dim msqlstr1 As String
       mrow = 2
       mcol = 0
       rsreport.CursorLocation = adUseClient
       rsreport.Open "Select * from reportfile where repcode='" + mreportcode + "' order by repsno", frmmain.cnngeneral, adOpenKeyset, adLockReadOnly
       If rsreport.EOF = False Then
          mcol = 0
          Do Until rsreport.EOF
             mcol = mcol + 1
             If rsreport.Fields("repfunc") = 0 Then
                If rsreport.Fields("repcond") <> "" Then
                   If rsreport.Fields("reptype") = "STR" Then
                      msqlstr1 = msqlstr1 + " (case when " + rsreport.Fields("repcond") + " then " + rsreport.Fields("repfld") + " else ''  end)  as ts" + Trim(Str(mcol)) + ","
                   ElseIf rsreport.Fields("reptype") = "NUM" Then
                      msqlstr1 = msqlstr1 + " (case when " + rsreport.Fields("repcond") + " then " + rsreport.Fields("repfld") + " else 0  end)  as ts" + Trim(Str(mcol)) + ","
                   End If
                Else
                   msqlstr1 = msqlstr1 + rsreport.Fields("repfld") + " as ts" + Trim(Str(mcol)) + ","
                End If
             End If
             rsreport.MoveNext
          Loop
          msqlstr1 = "select " + Mid(msqlstr1, 1, Len(msqlstr1) - 1)
       End If
       rsreport.Close
End Function
Public Function prodsnocalc(msno As String, formopen As Form)
       If (Val(msno) + 1) > 9999 And (Val(msno) + 1) < 999999 Then
          msno = Trim(Str(Val(msno) + 1))
       End If
       If (Val(msno) + 1) > 999 And (Val(msno) + 1) < 10000 Then
          msno = "0" + Trim(Str(Val(msno) + 1))
       End If
       If (Val(msno) + 1) > 99 And (Val(msno) + 1) < 1000 Then
          msno = "00" + Trim(Str(Val(msno) + 1))
       End If
       If (Val(msno) + 1) > 9 And (Val(msno) + 1) < 100 Then
          msno = "000" + Trim(Str(Val(msno) + 1))
       End If
       If (Val(msno) + 1) > 0 And (Val(msno) + 1) < 10 Then
          msno = "0000" + Trim(Str(Val(msno) + 1))
       End If
       formopen.mprodsno = msno
End Function
Public Function snocalcthree(msno As String, formopen As Form)
       If (Val(msno) + 1) > 99 And (Val(msno) + 1) < 1000 Then
          msno = "" + Trim(Str(Val(msno) + 1))
       End If
       If (Val(msno) + 1) > 9 And (Val(msno) + 1) < 100 Then
          msno = "0" + Trim(Str(Val(msno) + 1))
       End If
       If (Val(msno) + 1) > 0 And (Val(msno) + 1) < 10 Then
          msno = "00" + Trim(Str(Val(msno) + 1))
       End If
       formopen.mprodsno = msno
End Function
Public Function snocalc(ByVal msno As String)
       If (Val(msno) + 1) > 9999 And (Val(msno) + 1) < 999999 Then
          msno = Trim(Str(Val(msno) + 1))
       End If
       If (Val(msno) + 1) > 999 And (Val(msno) + 1) < 99999 Then
          msno = "0" + Trim(Str(Val(msno) + 1))
       End If
       If (Val(msno) + 1) > 99 And (Val(msno) + 1) < 9999 Then
          msno = "00" + Trim(Str(Val(msno) + 1))
       End If
       If (Val(msno) + 1) > 9 And (Val(msno) + 1) < 999 Then
          msno = "000" + Trim(Str(Val(msno) + 1))
       End If
       If (Val(msno) + 1) > 0 And (Val(msno) + 1) < 99 Then
          msno = "0000" + Trim(Str(Val(msno) + 1))
       End If
       snocalc = msno
End Function
Public Function chargesget(gridcharges1 As MSHFlexGrid, mtrtype As String)
       gridcharges1.Rows = 1
       gridcharges1.Cols = 13
       gridcharges1.FixedRows = 0
       gridcharges1.FixedCols = 0
       gridcharges1.TextMatrix(0, 0) = "Sno"
       gridcharges1.TextMatrix(0, 1) = "Heading"
       gridcharges1.TextMatrix(0, 2) = "Amount"
       gridcharges1.TextMatrix(0, 3) = "Result"
       gridcharges1.TextMatrix(0, 4) = " "
       gridcharges1.TextMatrix(0, 5) = "In Excisable"
       gridcharges1.TextMatrix(0, 6) = "In Taxable"
       gridcharges1.TextMatrix(0, 7) = "In Smancomm"
       gridcharges1.TextMatrix(0, 8) = "In Brokercomm"
       gridcharges1.TextMatrix(0, 9) = "In Costrate"
       gridcharges1.TextMatrix(0, 12) = "Posting Code"
       
       gridcharges1.ColWidth(0) = 0
       gridcharges1.ColWidth(1) = 2300
       gridcharges1.ColWidth(2) = 1300
       gridcharges1.ColWidth(3) = 1300
       gridcharges1.ColWidth(4) = 200
       gridcharges1.ColWidth(5) = 0
       gridcharges1.ColWidth(6) = 0
       gridcharges1.ColWidth(7) = 0
       gridcharges1.ColWidth(8) = 0
       gridcharges1.ColWidth(9) = 0
       gridcharges1.ColWidth(10) = 0
       gridcharges1.ColWidth(11) = 0
       gridcharges1.ColWidth(12) = 0
       
       Dim rscharges As New ADODB.Recordset
       Dim mrow As Integer
       rscharges.CursorLocation = adUseClient
       rscharges.Open "select * from doccharges where trtype='" + mtrtype + "' order by sno", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
       If rscharges.EOF = False Then
          rscharges.MoveFirst
          Do Until rscharges.EOF
             gridcharges1.Rows = gridcharges1.Rows + 1
             mrow = gridcharges1.Rows - 1
             gridcharges1.TextMatrix(mrow, 0) = rscharges.Fields("sno")
             gridcharges1.TextMatrix(mrow, 1) = rscharges.Fields("heading")
             gridcharges1.TextMatrix(mrow, 2) = rscharges.Fields("fldamt")
             gridcharges1.TextMatrix(mrow, 3) = rscharges.Fields("fldval")
             gridcharges1.TextMatrix(mrow, 4) = rscharges.Fields("indocamt")
             gridcharges1.TextMatrix(mrow, 5) = rscharges.Fields("inexcisableamt")
             gridcharges1.TextMatrix(mrow, 6) = rscharges.Fields("intaxableamt")
             gridcharges1.TextMatrix(mrow, 7) = rscharges.Fields("insmancomm")
             gridcharges1.TextMatrix(mrow, 8) = rscharges.Fields("inbrokeramt")
             gridcharges1.TextMatrix(mrow, 9) = rscharges.Fields("incostrate")
             gridcharges1.TextMatrix(mrow, 12) = rscharges.Fields("partycode")
             rscharges.MoveNext
          Loop
       End If
       rscharges.Close
End Function
Public Function chargescalc(gridcharges1 As MSHFlexGrid, rscharges1 As ADODB.Recordset, mtrtype As String, mtrprefix As String, mdocno As String, mqty As Currency)
       Dim rsdata As New ADODB.Recordset
       Dim rsresult As New ADODB.Recordset
       Dim msqlstr As String
       Dim msqlstr1 As String
       Dim msno As String
       rsresult.CursorLocation = adUseClient
       rsdata.CursorLocation = adUseServer
       rsdata.Open "select * from tmpcharges where trtype+trprefix+docno='" + mtrtype + mtrprefix + mdocno + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
       If rsdata.EOF = True Then
          rsdata.Close
          rsdata.CursorLocation = adUseServer
          rsdata.Open "select * from tmpcharges", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
          rsdata.AddNew
          rsdata.Fields("trtype") = mtrtype
          rsdata.Fields("trprefix") = mtrprefix
          rsdata.Fields("docno") = mdocno
          rsdata.Fields("qty") = 0
          For i = 1 To 50
              If i < 10 Then
                 rsdata.Fields("A00" + Trim(Str(i))) = 0
                 rsdata.Fields("V00" + Trim(Str(i))) = 0
              Else
                 rsdata.Fields("A0" + Trim(Str(i))) = 0
                 rsdata.Fields("V0" + Trim(Str(i))) = 0
              End If
          Next
          rsdata.Update
          rsdata.Close
          rsdata.CursorLocation = adUseServer
          rsdata.Open "select * from tmpcharges where trtype+trprefix+docno='" + mtrtype + mtrprefix + mdocno + "'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
       End If
       rsdata.MoveFirst
       Dim mrow As Integer
       Dim mvar As String
       rsdata.Fields("qty") = mqty
       mrow = 0
       Do While mrow <> (gridcharges1.Rows - 1)
          mrow = mrow + 1
          rsdata.Fields("A" + gridcharges1.TextMatrix(mrow, 0)) = Val(gridcharges1.TextMatrix(mrow, 2))
          rsdata.Fields("V" + gridcharges1.TextMatrix(mrow, 0)) = Val(gridcharges1.TextMatrix(mrow, 3))
          rsdata.Update
       Loop
       rscharges1.MoveFirst
       Do Until rscharges1.EOF
          msqlstr1 = rscharges1.Fields("equation")
          msno = rscharges1.Fields("Sno")
          msqlstr = "select (" + msqlstr1 + ") as resfld from tmpcharges where trtype+trprefix+docno='" + mtrtype + mtrprefix + mdocno + "'"
          rsresult.CursorLocation = adUseClient
          rsresult.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
          If rsresult.EOF = False Then
             rsdata.Fields("V" + msno) = rsresult.Fields("resfld")
             rsdata.Update
          End If
          rsresult.Close
          rscharges1.MoveNext
       Loop
       rscharges1.MoveFirst
       mrow = 0
       Do Until rscharges1.EOF
          mrow = mrow + 1
          msno = rscharges1.Fields("sno")
          gridcharges1.TextMatrix(mrow, 3) = rsdata.Fields("V" + msno)
          rscharges1.MoveNext
       Loop
       rsdata.Close
End Function
Public Function sptotamtcalc123(griddata As MSHFlexGrid, formopen As Form, sptotamt1 As Double)
       mrow = 1
       sptotamt1 = 0
       If griddata.Rows > 3 Then
          Do While mrow <> (griddata.Rows - 2)
             mrow = mrow + 1
             sptotamt1 = sptotamt1 + Val(griddata.TextMatrix(mrow, 13))
          Loop
       End If
       formopen.sptotamt = sptotamt1
End Function
Public Function prefixget(formopen As Form, mdocstyle As String, mdocdate As String)
       Dim mtrprefix As String
       Select Case mdocstyle
              Case "Y"
                   mtrprefix = frmmain.yearcode
              Case "M"
                   mtprefix = Mid(frmmain.yearcode, 1, 2) + Mid(frmmain.yearcode, 5, 2)
                   mtprefix = Trim(mtprefix) + Mid(mdocdate, 4, 2)
              Case "D"
                   mtprefix = Mid(frmmain.yearcode, 1, 2) + Mid(frmmain.yearcode, 5, 2)
                   mtprefix = Trim(mtprefix) + Mid(mdocdate, 4, 2) + Mid(mdocdate, 1, 2)
              Case "M"
                   mtrprefix = "Manual"
       End Select
       formopen.mtrprefix = mtrprefix
End Function
Public Function prefixgetbyval(ByVal mdocstyle As String, ByVal mdocdate As String)
       Select Case mdocstyle
              Case "Y"
                   prefixgetbyval = frmmain.yearcode
              Case "M"
                   prefixgetbyval = Mid(frmmain.yearcode, 1, 2) + Mid(frmmain.yearcode, 5, 2)
                   prefixgetbyval = Trim(mtprefix) + Mid(mdocdate, 4, 2)
              Case "D"
                   prefixgetbyval = Mid(frmmain.yearcode, 1, 2) + Mid(frmmain.yearcode, 5, 2)
                   prefixgetbyval = Trim(mtprefix) + Mid(mdocdate, 4, 2) + Mid(mdocdate, 1, 2)
              Case "M"
                   prefixgetbyval = "Manual"
       End Select
End Function
Public Function comboboxadd(cmbdata As ComboBox, rsdata As ADODB.Recordset, fldname As String)
       If rsdata.EOF = False Then
          rsdata.MoveFirst
          cmbdata.Clear
          Do Until rsdata.EOF
             cmbdata.AddItem rsdata.Fields(fldname)
             rsdata.MoveNext
          Loop
       End If
End Function
Public Function comboboxaddfromdata(cmbdata As ComboBox, cnn As ADODB.Connection, msqlstr As String, fldname As String)
       cmbdata.Clear
       Dim rscnn As New ADODB.Recordset
       rscnn.CursorLocation = adUseClient
       rscnn.Open msqlstr, cnn, adOpenKeyset, adLockReadOnly
       If rscnn.EOF = False Then
          rscnn.MoveFirst
          Do Until rscnn.EOF
             cmbdata.AddItem rscnn.Fields(fldname)
             rscnn.MoveNext
          Loop
       End If
       rscnn.Close
End Function
Public Function listboxadd(lstbox As ListBox, rsdata As ADODB.Recordset, fldname As String)
       If rsdata.EOF = False Then
          rsdata.MoveFirst
          lstbox.Clear
          Do Until rsdata.EOF
             lstbox.AddItem rsdata.Fields(fldname)
             rsdata.MoveNext
          Loop
       End If
End Function
Public Function listboxaddfromdata(lstbox As ListBox, cnn As ADODB.Connection, msqlstr As String, fldname As String)
       lstbox.Clear
       Dim rscnn As New ADODB.Recordset
       rscnn.CursorLocation = adUseClient
       rscnn.Open msqlstr, cnn, adOpenKeyset, adLockReadOnly
       If rscnn.EOF = False Then
          rscnn.MoveFirst
          Do Until rscnn.EOF
             lstbox.AddItem rscnn.Fields(fldname)
             rscnn.MoveNext
          Loop
       End If
       rscnn.Close
End Function
Public Function findval(ByVal msqlstr As String, ByVal cnn As ADODB.Connection, ByVal mfldname As String, mfldcode As String)
       Dim rs As New ADODB.Recordset
       findval = ""
       rs.CursorLocation = adUseClient
       rs.Open msqlstr, cnn, adOpenKeyset, adLockReadOnly
       If rs.EOF = False Then
          findval = rs.Fields(mfldcode)
       End If
       rs.Close
End Function
Public Function findvallistbox(ByVal lstbox As ListBox, ByVal msqlstr As String, ByVal cnn As ADODB.Connection, mfldname As String, mfldcode As String, ByVal mfinddata As Boolean)
       Dim rs As New ADODB.Recordset
       rs.CursorLocation = adUseClient
       rs.Open msqlstr, cnn, adOpenKeyset, adLockReadOnly
       If rs.EOF = True Then
          findvallistbox = ""
          rs.Close
          Exit Function
       End If
       findvallistbox = ""
       If mfinddata = True Then
          For i = 0 To lstbox.ListCount - 1
              lstbox.ListIndex = i
              If lstbox.Selected(i) = True Then
                 rs.MoveFirst
                 rs.Find (mfldname + "='" + lstbox.Text + "'")
                 If rs.EOF = False Then
                    findvallistbox = findvallistbox + "'" + rs.Fields("code") + "',"
                 End If
              End If
          Next
       Else
          For i = 0 To lstbox.ListCount - 1
              lstbox.ListIndex = i
              If lstbox.Selected(i) = True Then
                 findvallistbox = findvallistbox + "'" + rs.Fields("code") + "',"
              End If
          Next
       End If
       rs.Close
       If findvallistbox <> "" Then findvallistbox = Mid(findvallistbox, 1, Len(findvallistbox) - 1)
End Function
Public Function readybutton()
        frmmain.StatusBar1.Panels(9) = "Ready"
        frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonReady.ico")
End Function
Public Function gridrowcolor(gridview As MSHFlexGrid, mrowsel As Integer)
       Dim xrow As Integer
       Dim xcol As Integer
       xcol = 0
       gridview.RowSel = mrowsel
       Do While xcol <> (gridview.Cols)
          gridview.Row = mrowsel
          gridview.Col = xcol
          If gridview.CellBackColor = 32768 Then
             gridview.CellBackColor = 16777215
          Else
             gridview.CellBackColor = 32768
          End If
          xcol = xcol + 1
       Loop
       'white color      16777215
       'blue       12632064
End Function
Public Function designcolorsplit(mcolor As String, griddata As MSHFlexGrid)
       'Split Design Color From mcolor string into Color Grid
       Dim mrowcol As Integer
       Dim mcolor1 As String
       Dim mpos As Integer
       If mcolor <> "" Then
          mrowcol = 0
          griddata.Rows = 0
          Do While mrowcol <> 1
             mpos = InStr(1, mcolor, "^")
             mcolor1 = Mid(mcolor, 1, mpos - 1)
             mcolor = Mid(mcolor, mpos + 1, Len(mcolor))
             griddata.Rows = griddata.Rows + 1
             mrow = griddata.Rows - 1
             griddata.TextMatrix(mrow, 1) = mcolor1
             If Len(mcolor) = 0 Then
                mrowcol = 1
             Else
                mrowcol = 0
             End If
          Loop
       End If
End Function
Public Function designcolormerge(mcolor As String, griddata As MSHFlexGrid, formopen As Form)
       'Merger color from grid color into mcolor string
       Dim mrowcol As Integer
       mrowcol = 0
       mcolor = ""
       Do While mrowcol <> griddata.Rows
          If griddata.TextMatrix(mrowcol, 1) <> "" Then
             mcolor = mcolor + griddata.TextMatrix(mrowcol, 1) + "^"
          End If
          mrowcol = mrowcol + 1
       Loop
       formopen.mcolor = mcolor
End Function
Public Function imagesetup(mformname As String, mformcaption As String, mformopen As Form, Image1 As Image)
       Dim cnnformset As New ADODB.Connection
       Dim rsformsetup As New ADODB.Recordset
       cnnformset.ConnectionString = "Provider=SQLOLEDB.1;User Id=sa;Password=;server=" & frmmain.sqlserver & ";Initial Catalog=sigeneral"
       cnnformset.Open
       rsformsetup.Open "Select * from formsetup where formnm='" + mformname + "' and formcaption='" + mformcaption + "'", cnnformset, adOpenKeyset, adLockPessimistic
       If rsformsetup.EOF = False Then
          Image1.Picture = LoadPicture(App.Path + "\FormPicture\" + rsformsetup("formbackpicture"))
       End If
       rsformsetup.Close
       cnnformset.Close
End Function
Public Function repmessage(mno As Integer)
       Select Case mno
              Case 1
                   frmmain.StatusBar1.Panels(8) = "Report Generating...."
              Case 2
                   frmmain.StatusBar1.Panels(8) = "Function Generating..."
              Case 9
                   frmmain.StatusBar1.Panels(8) = ""
       End Select
End Function
Public Function pointerglass()
       Screen.MousePointer = vbHourglass
End Function
Public Function pointerdefault()
       Screen.MousePointer = vbDefault
End Function
Public Function printtxt(mx As Integer, my As Integer, mheight As Integer, mwidth As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As Integer, mnumeric As String, mdec As Integer)
       Dim mhash As String
       Printer.CurrentY = my
       Printer.Font = mfont
       Printer.FontSize = mfontsize
       Printer.FontBold = mbold
       Printer.FontItalic = mitalic
       Printer.FontUnderline = munderline
       If mnumeric = "Y" Then
          mhash = Replace(Space(12), " ", "#")
          mhash = mhash + "0"
          If mdec <> 0 Then mhash = mhash + Replace(Space(mdec), " ", "0")
          mtext = Format(mtext, mhash)
       End If
       If malign = 0 Then
          Printer.CurrentX = mx
       ElseIf malign = 2 Then
          Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext) / 2)
       ElseIf malign = 1 Then
          Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext))
       End If
       Printer.Print mtext
End Function
Public Function printstr(mx As Integer, my As Integer, mheight As Integer, mwidth As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As Integer, mnumeric As String, mdec As Integer, mfldborder As Boolean, mwordwrap As Boolean)
       If mtext = "" Then Exit Function
       Dim mhash As String
       Dim mtextheight As Integer
       mtopbodynew = 0
       If mfldborder = True Then
          Printer.Line (mx, my)-(mx + mwidth, my + mheight), , B
          Printer.CurrentY = my + ((mheight - (mfontsize * 195 / 8)) / 2)
       Else
          Printer.CurrentY = my
       End If
       Printer.Font = mfont
       Printer.FontSize = mfontsize
       Printer.FontBold = mbold
       Printer.FontItalic = mitalic
       Printer.FontUnderline = munderline
       If mnumeric = "Y" Then
          mhash = Replace(Space(12), " ", "#")
          mhash = mhash + "0"
          If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
          mtext = Format(Val(mtext), mhash)
       End If
       If mfldborder = True Then
          If malign = 0 Then
             Printer.CurrentX = mx + 50
          ElseIf malign = 2 Then
            Printer.CurrentX = mx + ((mwidth - Printer.TextWidth(mtext)) / 2)
          ElseIf malign = 1 Then
             Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext)) - 50
          End If
       Else
          If malign = 0 Then
             Printer.CurrentX = mx
          ElseIf malign = 2 Then
             Printer.CurrentX = mx + ((mwidth - Printer.TextWidth(mtext)) / 2)
          ElseIf malign = 1 Then
             Printer.CurrentX = mx + (mwidth - Printer.TextWidth(mtext)) - 50
          End If
       End If
       mx = Printer.CurrentX
       If mwordwrap = False Then
          Printer.Print mtext
          mtopbodynew = mheight
       Else
          If Printer.TextWidth(mtext) > mwidth Then
             Dim mstr As String
             Dim mstr1 As String
             Dim mline As String
             Dim mpos As Integer
             Dim mx1 As Integer
             mstr = mtext
             mlen = Len(mtext)
             mwidth = mwidth
             mline = ""
             Do While mlen <> 0
                mpos = InStr(1, mstr, " ")
                mx1 = InStr(1, mstr, Chr(10))
                If mpos <> 0 Then
                   mstr1 = Mid(mstr, 1, mpos)
                Else
                   mpos = Len(mstr)
                   mstr1 = Mid(mstr, 1, mpos)
                End If
                If mx1 = 0 And mpos = 0 Then mlen = 0
                If (Printer.TextWidth(mline) + Printer.TextWidth(mstr1)) > mwidth Then
                   Printer.CurrentX = mx
                   Printer.Print mline
                   mbodynarrheight = mbodynarrheight + 250
                   mtopbodynew = mtopbodynew + 250
                   mline = ""
                End If
                mline = mline + mstr1
                If (mlen - Len(mstr1)) <> 0 Then
                   mstr = Mid(mstr, mpos + 1, Len(mstr))
                End If
                If mlen = 0 Then
                   Printer.CurrentX = mx
                   Printer.Print mline
                   mbodynarrheight = mbodynarrheight + 250
                   mtopbodynew = mtopbodynew + 250
                End If
             Loop
          Else
             Printer.Print mtext
             mtopbodynew = mheight
          End If
       End If
End Function
Private Function printtxw(mx As Integer, my As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String)
        Dim mh As Integer
        Dim mw As Integer
        Dim mxz As Integer
        Dim mxyz As String
        Dim mcnt As Integer
        Dim mpos As Integer
        mxyz = mtext
        mcnt = 0
        Do While mxz <> 25
           mpos = InStr(1, mxyz, Chr(13))
           If mpos <> 0 Then
              mcnt = mcnt + 1
              Printer.CurrentX = mx
              Printer.CurrentY = my
              Printer.Font = mfont
              Printer.FontSize = mfontsize
              Printer.FontBold = mbold
              Printer.FontItalic = mitalic
              Printer.FontUnderline = munderline
              Printer.Print Trim(Mid(mxyz, 1, mpos - 1))
              mxyz = Mid(mxyz, mpos + 2, Len(mxyz))
              my = my + 250
           Else
              mxz = 25
           End If
        Loop
End Function
Public Function printnum(mx As Integer, my As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As String, mlength As Integer, mdec As Integer)
       Dim mhash As String
       mhash = Replace(Space(mlength), " ", "#")
       mhash = mhash + "0."
       mhash = mhash + Replace(Space(mdec), " ", "0")
       Printer.CurrentX = mx
       If malign = "R" Then
          Printer.CurrentX = mx
'          Printer.CurrentX = (Printer.ScaleWidth - Printer.TextWidth(Format(mtext, mhash)))
           Printer.CurrentX = mx - Printer.TextWidth(Format(mtext, mhash))
       End If
       If malign = "L" Then
          'Printer.CurrentX = mx + Printer.TextWidth(Format(mtext, mhash)) - Printer.TextWidth(Format(mtext, mhash))
       End If
       Printer.CurrentY = my
       Printer.Font = mfont
       Printer.FontSize = mfontsize
       Printer.FontBold = mbold
       Printer.FontItalic = mitalic
       Printer.FontUnderline = munderline
       Printer.Print Format(mtext, mhash)
End Function
Public Function printbox(mtop As Integer, mleft As Integer, mheight As Integer, mwidth As Integer)
       'Printer.Line (mleft, mtop)-(mwidth, mheight), , B
       Printer.Line (mleft, mtop)-(mleft + mwidth, mtop + mheight), , B
       'Printer.Line (Text1.Left, Text1.Top)-(Text1.Left + Text1.Width, Text1.Top + Text1.Height), , B
End Function
Public Function printline(mtop As Integer, mleft As Integer, mheight As Integer, mwidth As Integer, mfldtype As String)
       Printer.Line (mleft, mtop)-(mleft + mwidth, mtop + mheight), , B
       'Printer.Line (mleft, mtop)-(mleft + mwidth, mtop + mheight)
End Function
Public Function printpicture(mtop As Integer, mleft As Integer, mheight As Integer, mwidth As Integer, mfldtext As String, mdatapath As String, mfldcond As String)
       If mfldtext <> "" Then
          frmdesktop.imagepicture.Picture = LoadPicture(mdatapath + "\" + mfldtext)
          Printer.PaintPicture frmdesktop.imagepicture.Picture, mleft, mtop, mwidth, mheight
          mtopbodynew = mheight
          
       End If
End Function
Public Function docprintfield(ByVal rsdocprint As ADODB.Recordset)
       Dim mno As Integer
       msqlstrprint = ""
       If rsdocprint.EOF = False Then
          rsdocprint.MoveFirst
          Do Until rsdocprint.EOF
             ''If rsdocprint.Fields("FldType") = "TXT" And rsdocprint.Fields("Fldprint") <> "H" Then
             If rsdocprint.Fields("FldType") = "TXT" And Mid(rsdocprint.Fields("fldtext"), 1, 1) <> "~" Then
                mno = mno + 1
                If rsdocprint.Fields("fldcondition") = "" Then
                   msqlstrprint = msqlstrprint + rsdocprint.Fields("fldtext") + " as ts" + Trim(Str(mno)) + ","
                Else
                   If rsdocprint.Fields("FldNumeric") = "Y" Then
                      msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("fldcondition") + " then " + rsdocprint.Fields("fldtext") + " else 0 end )" + " as ts" + Trim(Str(mno)) + ","
                   Else
                      msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("fldcondition") + " then " + rsdocprint.Fields("fldtext") + " else '' end )" + " as ts" + Trim(Str(mno)) + ","
                   End If
                End If
             End If
             rsdocprint.MoveNext
          Loop
       End If
       If msqlstrprint <> "" Then msqlstrprint = Mid(msqlstrprint, 1, Len(msqlstrprint) - 1)
End Function
Public Function printdocheader(rsdoc As ADODB.Recordset, mpsqlstr As String, mtopmargin As Integer, mleftmargin As Integer)
       Dim rsprint As New ADODB.Recordset
       Dim mprintsql As String
       Dim msqlstr As String
       Dim mno As Integer
       Call docprintfield(rsdoc)
       If msqlstrprint <> "" Then
          rsprint.CursorLocation = adUseClient
          rsprint.Open "select " + msqlstrprint + " " + mpsqlstr, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       End If
       rsdoc.MoveFirst
       If rsdoc.EOF = False Then
          rsdoc.MoveFirst
          Do Until rsdoc.EOF
             If rsdoc.Fields("FldType") = "STR" And rsdoc.Fields("Fldprint") <> "H" Then
                ''Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsdoc.Fields("Fldcaption"), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                If rsdoc.Fields("fldprint") = "A" Then
                   Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsdoc.Fields("Fldcaption"), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                ElseIf rsdoc.Fields("fldprint") = "L" And lastpage = True Then
                   Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsdoc.Fields("Fldcaption"), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                ElseIf rsdoc.Fields("fldprint") = "F" And firstpage = True Then
                   Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsdoc.Fields("Fldcaption"), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                End If
             End If
             If rsdoc.Fields("FldType") = "TXT" And rsdoc.Fields("Fldprint") <> "H" Then
                If Mid(rsdoc.Fields("fldtext"), 1, 1) <> "~" Then
                   mno = mno + 1
                   If rsprint.EOF = False Then
                      If rsdoc.Fields("fldprint") = "A" Then
                         Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsprint.Fields("ts" + Trim(Str(mno))), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                      ElseIf rsdoc.Fields("fldprint") = "L" And lastpage = True Then
                         Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsprint.Fields("ts" + Trim(Str(mno))), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                      ElseIf rsdoc.Fields("fldprint") = "F" And firstpage = True Then
                         Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsprint.Fields("ts" + Trim(Str(mno))), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                      End If
                   End If
                Else
                   Call printfunction(rsdoc.Fields("fldtext"), "", rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), mpsqlstr, rsdoc.Fields("fldcondition"))
                End If
             End If
             If rsdoc.Fields("FldType") = "BOX" And rsdoc.Fields("fldprint") <> "H" Then
                Call printbox(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"))
             End If
             If rsdoc.Fields("FldType") = "LNV" And rsdoc.Fields("fldprint") <> "H" Then
                Call printline(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsdoc.Fields("fldtype"))
             End If
             If rsdoc.Fields("FldType") = "LNH" And rsdoc.Fields("fldprint") <> "H" Then
                Call printline(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsdoc.Fields("fldtype"))
             End If
             If rsdoc.Fields("FldType") = "PIC" Then
                If rsdoc.Fields("fldcaption") <> "" Then
                   msqlstr = "select " + rsdoc("fldcaption") + " as printstr " + mpsqlstr
                   Dim rsprintx As New ADODB.Recordset
                   rsprintx.CursorLocation = adUseClient
                   rsprintx.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
                   If rsprintx.EOF = False Then
                   Call printpicture(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsprintx.Fields("printstr"), rsdoc.Fields("fldcaption"), rsdoc.Fields("fldcondition"))
                   End If
                   rsprintx.Close
                Else
                   Call printpicture(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsdoc.Fields("fldtext"), rsdoc.Fields("fldcaption"), rsdoc.Fields("fldcondition"))
                End If
             End If
             rsdoc.MoveNext
          Loop
       End If
       If msqlstrprint <> "" Then rsprint.Close
End Function
Public Function printdocbody(rsdoc As ADODB.Recordset, mpsqlstr As String, mpbodytop As Integer, mpbodybottom As Integer, mtop As Integer, mtopmargin As Integer, mleftmargin As Integer)
       printbody = True
       Dim rsprint As New ADODB.Recordset
       Dim mprintsql As String
       Dim msqlstr1 As String
       Dim msqlstr As String
       Dim mxno As Integer
       mtopbodynew = 0
       mtopbody = 0
       mxno = 0
       mbodynarrheight = 0
       Dim mno As Integer
       Call docprintfield(rsdoc)
       If msqlstrprint <> "" Then
          rsprint.CursorLocation = adUseClient
          rsprint.Open "select " + msqlstrprint + " " + mpsqlstr, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       End If
       rsdoc.MoveFirst
       If rsdoc.EOF = False Then
          Do Until rsdoc.EOF
             blanktext = False
             mxno = mxno + 1
             mtopbodynew = 0
             mbodylinetop = rsdoc.Fields("fldtop")
             If rsdoc.Fields("FldType") = "STR" And rsdoc.Fields("Fldprint") <> "H" Then
                Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, mpbodytop + (rsdoc.Fields("FldTop") - mpbodytop) + mtop + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsdoc.Fields("Fldcaption"), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                columntotal(mx) = columntotal(mx) + Val(rsdoc.Fields("Fldcaption"))
             End If
             If rsdoc.Fields("FldType") = "TXT" And rsdoc.Fields("Fldprint") <> "H" Then
                If Mid(rsdoc.Fields("fldtext"), 1, 1) <> "~" Then
                   mno = mno + 1
                   If rsprint.EOF = False Then
                      Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, mpbodytop + (rsdoc.Fields("FldTop") - mpbodytop) + mtop + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsprint.Fields("ts" + Trim(Str(mno))), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                      columntotal(mxno) = columntotal(mxno) + Val(rsprint.Fields("ts" + Trim(Str(mno))))
                   Else
                      blanktext = True
                   End If
                Else
                   Call printfunction(rsdoc.Fields("fldtext"), "", rsdoc.Fields("FldLeft") + mleftmargin, mpbodytop + (rsdoc.Fields("FldTop") - mpbodytop) + mtop + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), mpsqlstr, rsdoc.Fields("fldcondition"))
                End If
             End If
             If rsdoc("FldType") = "BOX" And rsdoc("fldprint") <> "H" Then
                Call printbox(rsdoc.Fields("fldtop") + mtopmargin, rsdoc("fldleft") + mleftmargin, rsdoc("fldheight"), rsdoc("fldwidth"))
             End If
             If rsdoc("FldType") = "LNV" And rsdoc("fldprint") <> "H" Then
                Call printline(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsdoc.Fields("fldtype"))
             End If
             If rsdoc("FldType") = "LNH" And rsdoc("fldprint") <> "H" Then
                Call printline(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsdoc.Fields("fldtype"))
             End If
             If rsdoc.Fields("FldType") = "PIC" Then
                If rsdoc.Fields("fldcaption") <> "" Then
                   msqlstr = "select " + rsdoc("fldcaption") + " as printstr " + mpsqlstr
                   Dim rsprintx As New ADODB.Recordset
                   rsprintx.CursorLocation = adUseClient
                   rsprintx.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
                   If rsprintx.EOF = False Then
                      Call printpicture(mpbodytop + (rsdoc.Fields("FldTop") - mpbodytop) + mtop + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin + mpbodytop, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsprintx.Fields("printstr"), rsdoc.Fields("fldtext"), rsdoc.Fields("fldcondition"))
                     'Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, mpbodytop + (rsdoc.Fields("FldTop") - mpbodytop) + mtop + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsdoc.Fields("Fldcaption"), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                   End If
                   rsprintx.Close
                Else
                   Call printpicture(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsdoc.Fields("fldtext"), rsdoc.Fields("fldcaption"), rsdoc.Fields("fldcondition"))
                End If
             End If
             mtopbodynew = mtopbodynew + (mbodylinetop - mpbodytop)
             If mtopbodynew > mtopbody Then
                mtopbody = mtopbodynew
             End If
             rsdoc.MoveNext
           Loop
          rsdoc.MoveFirst
       End If
       printbody = False
       If msqlstrprint <> "" Then rsprint.Close
End Function
Public Function printdocfooter(rsdoc As ADODB.Recordset, mpsqlstr As String, mtopmargin As Integer, mleftmargin As Integer)
       Dim rsprint As New ADODB.Recordset
       Dim mprintsql As String
       Dim msqlstr As String
       Dim mcurrentx As Integer
       Dim mcurrenty As Integer
       Dim mno As Integer
       Call docprintfield(rsdoc)
       If msqlstrprint <> "" Then
          rsprint.CursorLocation = adUseClient
          rsprint.Open "select " + msqlstrprint + " " + mpsqlstr, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       End If
       rsdoc.MoveFirst
       If rsdoc.EOF = False Then
          rsdoc.MoveFirst
          Do Until rsdoc.EOF
             If rsdoc("FldType") = "STR" And rsdoc("Fldprint") <> "H" Then
                Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsdoc.Fields("Fldcaption"), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
             End If
             If rsdoc.Fields("FldType") = "TXT" And rsdoc.Fields("Fldprint") <> "H" Then
                If Mid(rsdoc.Fields("fldtext"), 1, 1) <> "~" Then
                   mno = mno + 1
                   If rsprint.EOF = False Then
                      If rsdoc.Fields("fldprint") = "A" Then
                         Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsprint.Fields("ts" + Trim(Str(mno))), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                      ElseIf rsdoc.Fields("fldprint") = "L" And lastpage = True Then
                         Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsprint.Fields("ts" + Trim(Str(mno))), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                      ElseIf rsdoc.Fields("fldprint") = "F" And firstpage = True Then
                         Call printstr(rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsprint.Fields("ts" + Trim(Str(mno))), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), rsdoc.Fields("fldborder"), rsdoc.Fields("fldwordwrap"))
                      End If
                   End If
                Else
                   Call printfunction(rsdoc.Fields("fldtext"), "", rsdoc.Fields("FldLeft") + mleftmargin, rsdoc.Fields("FldTop") + mtopmargin, rsdoc.Fields("fldheight"), rsdoc("fldwidth"), rsdoc("fldFontname"), rsdoc.Fields("fldFontSize"), rsdoc("fldBold"), rsdoc.Fields("FldItalic"), rsdoc.Fields("FldUnderLine"), rsdoc.Fields("fldalign"), rsdoc.Fields("fldnumeric"), rsdoc.Fields("flddec"), mpsqlstr, rsdoc.Fields("fldcondition"))
                End If
             End If
             If rsdoc("FldType") = "BOX" And rsdoc("fldprint") <> "H" Then
                Printer.DrawMode = 10
                Call printbox(rsdoc("fldtop") + mtopmargin, rsdoc("fldleft") + mleftmargin, rsdoc("fldheight"), rsdoc("fldwidth"))
             End If
             If rsdoc("FldType") = "LNV" And rsdoc("fldprint") <> "H" Then
                Call printline(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsdoc.Fields("fldtype"))
             End If
             If rsdoc("FldType") = "LNH" And rsdoc("fldprint") <> "H" Then
                Call printline(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsdoc.Fields("fldtype"))
             End If
             If rsdoc.Fields("FldType") = "PIC" Then
                If rsdoc.Fields("fldcaption") <> "" Then
                   msqlstr = "select " + rsdoc("fldcaption") + " as printstr " + mpsqlstr
                   Dim rsprintx As New ADODB.Recordset
                   rsprintx.CursorLocation = adUseClient
                   rsprintx.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
                   If rsprintx.EOF = False Then
                      Call printpicture(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsprintx.Fields("printstr"), rsdoc.Fields("fldcaption"), rsdoc.Fields("fldcondition"))
                   End If
                   rsprintx.Close
                Else
                   Call printpicture(rsdoc.Fields("fldtop") + mtopmargin, rsdoc.Fields("fldleft") + mleftmargin, rsdoc.Fields("fldheight"), rsdoc.Fields("fldwidth"), rsdoc.Fields("fldtext"), rsdoc.Fields("fldcaption"), rsdoc.Fields("fldcondition"))
                End If
             End If
             rsdoc.MoveNext
          Loop
       End If
       If msqlstrprint <> "" Then rsprint.Close
End Function
Public Function gridprint(gridrep As MSHFlexGrid, mrepcode As String)
       Dim rsrep As New ADODB.Recordset
       Dim rsreport As New ADODB.Recordset
       Dim mcurrentx As Currency
       Dim mcurrenty As Currency
       Dim mcellwidth As Integer
       Dim mtcolwidth As Integer
       Dim mrowheigh As Integer
       Dim mgridwidth As Integer
       Dim mcolwidth As Integer
       Dim mscaleheight As Integer
       Dim mscalewidth As Integer
       Dim mrow As Integer
       Dim mxrow As Integer
       Dim myrow As Integer
       Dim mcol As Integer
       Dim leftmargin As Integer
       Dim mtext As String
       Dim mtextlast As String
       Dim mpageno As Integer
       mpageno = 0
       mscaleheight = Printer.ScaleHeight
       mscalewidth = Printer.ScaleWidth
       leftmargin = repleftmargin
       mcurrentx = leftmargin
       mcol = 0
       mtcolwidth = 0
       Do While mcol <> gridrep.Cols
          mtcolwidth = mtcolwidth + gridrep.ColWidth(mcol)
          mcol = mcol + 1
       Loop
       printerwidthnotset = False
       If mtcolwidth > mscalewidth Then
          MsgBox "Dear " + frmmain.userid + ", Print Width Not Proper. Please Resize Some Column.", vbOKOnly + vbInformation
          printerwidthnotset = True
          Exit Function
       End If
       
       rsrep.CursorLocation = adUseClient
       rsrep.Open "select * from reportname where repcode='" + mrepcode + "'", frmmain.cnngeneral, adOpenKeyset, adLockReadOnly
       If rsrep.EOF = False Then
          rsrep.MoveFirst
          Call gridprintheading(rsrep, mpageno, gridrep)
       End If
       rsreport.CursorLocation = adUseClient
       rsreport.Open "select * from reportfile where repcode='" + mrepcode + "' order by repsno", frmmain.cnngeneral, adOpenKeyset, adLockReadOnly
       
       'Report Heading - Fixed row Print
       mcurrentx = repleftmargin
       mrow = 0
       mcurrenty = reptopmargin
       mcurrenty = 1300 + reptopmargin
       Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
       mrow = 0
       mcurrentx = leftmargin
       Do While mrow <> gridrep.FixedRows
          mcol = 0
          Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + gridrep.RowHeight(mrow))
          Do While mcol <> gridrep.Cols
             If gridrep.ColWidth(mcol) <> 0 Then
                gridrep.Row = mrow
                gridrep.Col = mcol
                mtext = gridrep.TextMatrix(mrow, mcol)
                mcolwidth = gridrep.ColWidth(mcol)
                Printer.Font = gridrep.CellFontName
                Printer.FontSize = gridrep.CellFontSize
                Printer.FontItalic = gridrep.CellFontItalic
                Printer.FontBold = True
                Printer.CurrentY = mcurrenty + ((gridrep.RowHeight(mrow) - Printer.TextHeight(Trim(mtext))) / 2)
                Printer.CurrentX = mcurrentx + ((mcolwidth - Printer.TextWidth(mtext)) / 2)
                Printer.Print mtext
                mcurrentx = mcurrentx + gridrep.ColWidth(mcol)
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + gridrep.RowHeight(mrow))
             End If
             mcol = mcol + 1
          Loop
          mcurrentx = leftmargin
          mcurrenty = mcurrenty + gridrep.RowHeight(mrow)
          Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
          mrow = mrow + 1
       Loop
      
       'Report Body Print
       mrow = gridrep.FixedRows
       Do While mrow <> gridrep.Rows
          mcol = 0
          Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + gridrep.RowHeight(mrow))
          Do While mcol <> gridrep.Cols
             If gridrep.ColWidth(mcol) <> 0 Then
                mtext = gridrep.TextMatrix(mrow, mcol)
                mcolwidth = gridrep.ColWidth(mcol)
                gridrep.Col = mcol
                gridrep.Row = mrow
                Printer.Font = gridrep.CellFontName
                Printer.FontSize = gridrep.CellFontSize
                Printer.FontBold = gridrep.CellFontBold
                Printer.FontItalic = gridrep.CellFontItalic
                Printer.CurrentX = mcurrentx + 50
                If gridrep.RowHeight(mrow) > 350 Then
                   Printer.CurrentY = mcurrenty
                Else
                   Printer.CurrentY = mcurrenty + ((gridrep.RowHeight(mrow) - Printer.TextHeight(Trim(mtext))) / 2)
                End If
                If gridrep.ColAlignment(mcol) >= 7 And gridrep.ColAlignment(mcol) <= 9 Then
                   Printer.CurrentX = mcurrentx + mcolwidth - Printer.TextWidth(mtext) - 50
                End If
                If gridrep.MergeCol(mcol) = True Then
                   If gridrep.TextMatrix(mrow - 1, mcol) <> mtext Then
                      Printer.Print mtext
                   End If
                ElseIf gridrep.MergeRow(mrow) = True And mcol < gridrep.Cols - 1 Then
                   If mtext <> mtextlast Then
                      Printer.Print mtext
                   End If
                Else
                   If Printer.TextWidth(mtext) > gridrep.ColWidth(mcol) Then
                      rsreport.MoveFirst
                      rsreport.Find ("repsno=" + Str(mcol))
                      If rsreport.EOF = False Then
                         If rsreport.Fields("reprowheight") = "Y" Then
                             'If gridrep.RowHeight(mrow) > 350 Then
                            Printer.CurrentY = mcurrenty
                            Call gridprintrowheight(mrow, mcol, mtext, gridrep.ColWidth(mcol), Printer.CurrentX, Printer.CurrentY)
                         Else
                            Printer.Print mtext
                         End If
                      Else
                         Printer.Print mtext
                      End If
                   Else
                      Printer.Print mtext
                   End If
                End If
                
                'Horizontal Line
                Printer.Line (mcurrentx, mcurrenty + gridrep.RowHeight(mrow))-(mcurrentx + gridrep.ColWidth(mcol), mcurrenty + gridrep.RowHeight(mrow))
                
                'Vertical Line
                Printer.Line (mcurrentx + gridrep.ColWidth(mcol), mcurrenty)-(mcurrentx + gridrep.ColWidth(mcol), mcurrenty + gridrep.RowHeight(mrow))
                mcurrentx = mcurrentx + gridrep.ColWidth(mcol)
                mtextlast = gridrep.TextMatrix(mrow, mcol)
             End If
            mcol = mcol + 1
          Loop
          mcurrentx = leftmargin
          mcurrenty = mcurrenty + gridrep.RowHeight(mrow)
          mrow = mrow + 1
          If mcurrenty >= (mscaleheight - 1000) And mrow <> gridrep.Rows Then
             Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
             
             
             Printer.CurrentY = mscaleheight - 250
             Printer.CurrentX = repleftmargin
             Printer.FontBold = True
             Printer.FontSize = 6
             Printer.FontName = "Verdana"
             Printer.Print "[Textware]"
       
             Printer.CurrentY = mscaleheight - 250
             Printer.CurrentX = repleftmargin + 800
             Printer.FontSize = 6
             Printer.FontName = "Verdana"
             'Printer.Line (mx, my)-(mx + mwidth, my + mheight), , B
             Printer.Print "Textile Software Developed By : Saheli Infotech, Ahmedabad. Tel.(079)25433913,32951313  Email : textilesoftware@rediffmail.com"
             
             Printer.NewPage
             Call gridprintheading(rsrep, mpageno, gridrep)
             mcurrentx = leftmargin
             mcurrenty = 1300
             Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
             mcurrentx = leftmargin
             mxrow = 0
             mxcol = 0
             Do While mxrow <> gridrep.FixedRows
                mxcol = 0
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + gridrep.RowHeight(mrow))
                Do While mxcol <> gridrep.Cols
                   If gridrep.ColWidth(mxcol) <> 0 Then
                      gridrep.Col = mxcol
                      gridrep.Row = mxrow
                      mtext = gridrep.TextMatrix(mxrow, mxcol)
                      mcolwidth = gridrep.ColWidth(mxcol)
                      Printer.Font = gridrep.CellFontName
                      Printer.FontSize = gridrep.CellFontSize
                      Printer.FontItalic = gridrep.CellFontItalic
                      Printer.FontBold = True
                      Printer.CurrentY = mcurrenty + ((gridrep.RowHeight(mxrow) - Printer.TextHeight(Trim(mtext))) / 2)
                      Printer.CurrentX = mcurrentx + ((mcolwidth - Printer.TextWidth(mtext)) / 2)
                      Printer.Print mtext
                      mcurrentx = mcurrentx + gridrep.ColWidth(mxcol)
                      Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + gridrep.RowHeight(mxrow))
                   End If
                   mxcol = mxcol + 1
                Loop
                mcurrentx = leftmargin
                mcurrenty = mcurrenty + gridrep.RowHeight(mxrow)
                Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
                mxrow = mxrow + 1
             Loop
          End If
       Loop
       
       Printer.CurrentY = mscaleheight - 150
       Printer.CurrentX = repleftmargin
       Printer.FontBold = True
       Printer.FontSize = 6
       Printer.FontName = "Verdana"
       Printer.Print "[Textware]"
       
       Printer.CurrentY = mscaleheight - 150
       Printer.CurrentX = repleftmargin + 800
       Printer.FontSize = 6
       Printer.FontName = "Verdana"
'       Printer.Line (mx, my)-(mx + mwidth, my + mheight), , B
       Printer.Print "Textile Software Developed By : Saheli Infotech, Ahmedabad. Tel.(079)25433913,32951313  Email : textilesoftware@rediffmail.com"
       'Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
       Printer.EndDoc
       rsreport.Close
       rsrep.Close
End Function
Public Function gridprintrowheight(mrow As Integer, mcol As Integer, mtext As String, mwidth As Integer, mcurx As Integer, mcury As Integer)
       If Printer.TextWidth(mtext) > mwidth Then
          Dim mstr As String
          Dim mstr1 As String
          Dim mline As String
          Dim mpos As Integer
          Dim mx1 As Integer
          Dim mlen As Integer
          mbodynarrheight = 0
          mstr = mtext
          mlen = Len(mtext)
          mline = ""
          Do While mlen <> 0
             mpos = InStr(1, mstr, " ")
             'mx1 = InStr(1, mstr, Chr(10))
             If mpos <> 0 Then
                mstr1 = Mid(mstr, 1, mpos)
             Else
                mpos = Len(mstr)
                mstr1 = Mid(mstr, 1, mpos)
             End If
             If mpos = 0 Then mlen = 0
             
             If (Printer.TextWidth(mline) + Printer.TextWidth(mstr1)) > mwidth Then
                Printer.CurrentX = mcurx
                Printer.Print mline
                mbodynarrheight = mbodynarrheight + 250
                mline = ""
             End If
             mline = mline + mstr1
             If (mlen - Len(mstr1)) <> 0 Then
                mstr = Mid(mstr, mpos + 1, Len(mstr))
             End If
             If mlen = 0 Then
                Printer.CurrentX = mcurx
                Printer.Print mline
                mbodynarrheight = mbodynarrheight + 250
             End If
          Loop
       End If
End Function
Public Function gridprintonly(gridrep As MSHFlexGrid, mrepcode As String, mbodytop As Integer, mbodybottom As Integer, mtopmargin As Integer, mleftmargin As Integer)
       Dim rsrep As New ADODB.Recordset
       Dim mcurrentx As Currency
       Dim mcurrenty As Currency
       Dim mcellwidth As Integer
       Dim mtcolwidth As Integer
       Dim mrowheigh As Integer
       Dim mgridwidth As Integer
       Dim mcolwidth As Integer
       Dim mscaleheight As Integer
       Dim mscalewidth As Integer
       Dim mrow As Integer
       Dim mxrow As Integer
       Dim myrow As Integer
       Dim mcol As Integer
       Dim leftmargin As Integer
       Dim mtext As String
       Dim mpageno As Integer
       mpageno = 0
       mscaleheight = Printer.ScaleHeight
       mscalewidth = Printer.ScaleWidth
       leftmargin = mleftmargin
       mcurrentx = leftmargin
       mcol = 0
       mtcolwidth = 0
       Do While mcol <> gridrep.Cols
          mtcolwidth = mtcolwidth + gridrep.ColWidth(mcol)
          mcol = mcol + 1
       Loop
       If mtcolwidth > mscalewidth Then
          MsgBox "Dear " + frmmain.userid + ", Print Width Not Proper. Please Resize Some Column.", vbOKOnly + vbInformation
          Exit Function
       End If
       
       'Report Heading - Fixed row Print
       mcurrentx = leftmargin
       mrow = 0
       mcurrenty = mbodytop
       Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
       mrow = 0
       mcurrentx = leftmargin
       Do While mrow <> gridrep.FixedRows
          mcol = 0
          Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + gridrep.RowHeight(mrow))
          Do While mcol <> gridrep.Cols
             If gridrep.ColWidth(mcol) <> 0 Then
                mtext = gridrep.TextMatrix(mrow, mcol)
                mcolwidth = gridrep.ColWidth(mcol)
                Printer.Font = gridrep.CellFontName
                Printer.FontSize = gridrep.CellFontSize
                Printer.FontItalic = gridrep.CellFontItalic
                Printer.FontBold = True
                Printer.CurrentY = mcurrenty + ((gridrep.RowHeight(mrow) - Printer.TextHeight(Trim(mtext))) / 2)
                Printer.CurrentX = mcurrentx + ((mcolwidth - Printer.TextWidth(mtext)) / 2)
                Printer.Print mtext
                mcurrentx = mcurrentx + gridrep.ColWidth(mcol)
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + gridrep.RowHeight(mrow))
             End If
             mcol = mcol + 1
          Loop
          mcurrentx = leftmargin
          mcurrenty = mcurrenty + gridrep.RowHeight(mrow)
          Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
          mrow = mrow + 1
       Loop
             
       
       'Report Body Print
       mrow = gridrep.FixedRows
       Do While mrow <> gridrep.Rows
          mcol = 0
          Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + gridrep.RowHeight(mrow))
          Do While mcol <> gridrep.Cols
             If gridrep.ColWidth(mcol) <> 0 Then
                mtext = gridrep.TextMatrix(mrow, mcol)
                mcolwidth = gridrep.ColWidth(mcol)
                Printer.Font = gridrep.CellFontName
                Printer.FontSize = gridrep.CellFontSize
                Printer.FontBold = gridrep.CellFontBold
                Printer.FontItalic = gridrep.CellFontItalic
                Printer.CurrentX = mcurrentx
                Printer.CurrentY = mcurrenty + ((gridrep.RowHeight(mrow) - Printer.TextHeight(Trim(mtext))) / 2)
                If gridrep.ColAlignment(mcol) >= 7 And gridrep.ColAlignment(mcol) <= 9 Then
                   Printer.CurrentX = mcurrentx + mcolwidth - Printer.TextWidth(mtext)
                End If
                If gridrep.MergeCol(mcol) = True Then
                   If gridrep.TextMatrix(mrow - 1, mcol) <> mtext Then
                      Printer.Print mtext
                   End If
                Else
                   Printer.Print mtext
                End If
                'Horizontal Line
                Printer.Line (mcurrentx, mcurrenty + gridrep.RowHeight(mrow))-(mcurrentx + gridrep.ColWidth(mcol), mcurrenty + gridrep.RowHeight(mrow))
                
                'Vertical Line
                Printer.Line (mcurrentx + gridrep.ColWidth(mcol), mcurrenty)-(mcurrentx + gridrep.ColWidth(mcol), mcurrenty + gridrep.RowHeight(mrow))
                mcurrentx = mcurrentx + gridrep.ColWidth(mcol)
             End If
             mcol = mcol + 1
          Loop
          mcurrentx = leftmargin
          mcurrenty = mcurrenty + gridrep.RowHeight(mrow)
          mrow = mrow + 1
          ''If mcurrenty >= (mscaleheight - (mscaleheight - mbodybottom)) And mrow <> gridrep.rows Then
          If mcurrenty >= mbodybottom And mrow <> gridrep.Rows Then
             Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
             Printer.NewPage
             mcurrentx = leftmargin
             mcurrenty = mbodytop
             Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
             mcurrentx = leftmargin
             mxrow = 0
             mxcol = 0
             Do While mxrow <> gridrep.FixedRows
                mxcol = 0
                Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + gridrep.RowHeight(mrow))
                Do While mxcol <> gridrep.Cols
                   If gridrep.ColWidth(mxcol) <> 0 Then
                      mtext = gridrep.TextMatrix(mxrow, mxcol)
                      mcolwidth = gridrep.ColWidth(mxcol)
                      Printer.Font = gridrep.CellFontName
                      Printer.FontSize = gridrep.CellFontSize
                      Printer.FontItalic = gridrep.CellFontItalic
                      Printer.FontBold = True
                      Printer.CurrentY = mcurrenty + ((gridrep.RowHeight(mxrow) - Printer.TextHeight(Trim(mtext))) / 2)
                      Printer.CurrentX = mcurrentx + ((mcolwidth - Printer.TextWidth(mtext)) / 2)
                      Printer.Print mtext
                      mcurrentx = mcurrentx + gridrep.ColWidth(mxcol)
                      Printer.Line (mcurrentx, mcurrenty)-(mcurrentx, mcurrenty + gridrep.RowHeight(mxrow))
                   End If
                   mxcol = mxcol + 1
                Loop
                mcurrentx = leftmargin
                mcurrenty = mcurrenty + gridrep.RowHeight(mxrow)
                Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
                mxrow = mxrow + 1
             Loop
          End If
       Loop
       'Printer.Line (leftmargin, mcurrenty)-(mtcolwidth, mcurrenty)
End Function
Public Function gridprintheading(rsdata As ADODB.Recordset, mpageno As Integer, gridrep As MSHFlexGrid)
       Dim xleftmargin As Integer
       Dim xtopmargin As Integer
       Dim my As Integer
       Dim mx As Integer
       If emailprint = True Then
          Printer.PaintPicture frmdesktop.imageredline, 0, 0, 10000, 300
          reptopmargin = reptopmargin + 250
       End If
       mpageno = mpageno + 1
       Call printpageno(mpageno)
       mx = repleftmargin
       my = reptopmargin
       Printer.CurrentX = repleftmargin
       Printer.CurrentY = my
       Printer.FontName = "Tahoma"
       Printer.FontBold = True
       Printer.FontSize = 13
       Printer.Print frmmain.compname
       Printer.FontBold = False
       Printer.FontSize = 10
       my = my + 500
       Printer.CurrentX = repleftmargin
       Printer.CurrentY = my
       Printer.CurrentX = repleftmargin
       Printer.Print repheading1
       Printer.CurrentX = repleftmargin
       Printer.CurrentY = my + 300
       Printer.Print repheading2
       Printer.CurrentX = repleftmargin
       Printer.CurrentY = my + 300
       Printer.Print repperdheading
       Printer.CurrentX = repleftmargin + gridrep.Width - 2000
       Printer.CurrentY = my
       Printer.Print "Page No. " + Trim(Str(mpageno))
       Printer.CurrentY = my + 300
End Function
Public Function printheading(repleftmargin As Integer, reptopmargin As Integer, mpageno As Integer, repheading1 As String, repheading2 As String, repheading3 As String)
       Dim xleftmargin As Integer
       Dim xtopmargin As Integer
       Dim my As Integer
       Dim mx As Integer
       mpageno = mpageno + 1
       Call printpageno(mpageno)
       mx = repleftmargin
       my = reptopmargin
       Printer.CurrentX = repleftmargin
       Printer.CurrentY = my
       Printer.FontName = "Tahoma"
       Printer.FontBold = True
       Printer.FontSize = 13
       Printer.Print frmmain.compname
       Printer.FontBold = False
       Printer.FontSize = 10
       my = my + 500
       Printer.CurrentX = repleftmargin
       Printer.CurrentY = my
       Printer.CurrentX = repleftmargin
       Printer.Print repheading1
       Printer.CurrentX = repleftmargin
       Printer.CurrentY = my + 300
       Printer.Print repheading2
       Printer.CurrentX = repleftmargin
       Printer.CurrentY = my + 300
       Printer.Print repperdheading
       Printer.CurrentX = repleftmargin
       Printer.CurrentY = my
       Printer.Print "Page No. " + Trim(Str(mpageno))
       Printer.CurrentY = my + 300
End Function
Public Function godowndefcheck(ByVal mdefcode As String, cnngdwn As ADODB.Connection)
       Dim rsgdwnfind As New ADODB.Recordset
       rsgdwnfind.CursorLocation = adUseClient
       rsgdwnfind.Open "select * from godown where code='" + mdefcode + "'", frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       If rsgdwnfind.EOF = False Then
          godowndefcheck = rsgdwnfind.Fields("name")
       Else
          godowndefcheck = ""
       End If
       rsgdwnfind.Close
End Function
Public Function fabrictypecheck(ByVal mdefcode As String)
       Dim rsfabdeftype As New ADODB.Recordset
       rsfabdeftype.CursorLocation = adUseClient
       rsfabdeftype.Open "select * from fabrictype where code='" + mdefcode + "'", frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       If rsfabdeftype.EOF = False Then
          fabrictypecheck = rsfabdeftype.Fields("name")
       Else
          fabrictypecheck = ""
       End If
       rsfabdeftype.Close
End Function
Public Function doctypecheck(mformopen As Form, cnndata As ADODB.Connection, xtrtype As String)
       Dim rsdoctype As New ADODB.Recordset
       Dim doctypefind As Boolean
       rsdoctype.CursorLocation = adUseClient
       rsdoctype.Open "select * from transactiontype where trtype='" + xtrtype + "'", cnndata, adOpenKeyset, adLockReadOnly
       If rsdoctype.EOF = False Then
          mformopen.mtrtype = rsdoctype.Fields("trtype")
          mformopen.mtrcode = rsdoctype.Fields("trcode")
          mformopen.mtrbook = rsdoctype.Fields("trbook")
          mformopen.mdocauto = rsdoctype.Fields("docauto")
          mformopen.mdocstyle = rsdoctype.Fields("docstyle")
          mformopen.Caption = rsdoctype.Fields("name")
       End If
       rsdoctype.Close
End Function
Public Function closeopenform(mclop As String, formname As Form, mfheight, mfwidth, mframe As Frame)
       If UCase(mclop) = "CLOSE" Then
          mframe.Top = 0
          mframe.Left = 0
          formname.Height = mframe.Height + 300
          formname.Width = mframe.Width + 0
          mframe.Visible = True
       ElseIf UCase(mclop) = "OPEN" Then
          formname.Height = mfheight
          formname.Width = mfwidth
          mframe.Visible = False
       End If
       Call formsetting(formname)
End Function
Public Function partycollectrep(listparty As ListBox, mans As String, rsdata As ADODB.Recordset)
       partycollect = ""
       If UCase(mans) = "SELECT" Then
          For i = 0 To listparty.ListCount - 1
              listparty.ListIndex = i
              If listparty.Selected(i) = True Then
                 rsdata.MoveFirst
                 rsdata.Find ("name='" + listparty.Text + "'")
                 If rsdata.EOF = False Then
                    partycollect = partycollect + "'" + rsdata.Fields("code") + "',"
                 End If
              End If
          Next
          If partycollect <> "" Then
             partycollect = Mid(partycollect, 1, Len(partycollect) - 1)
          End If
       End If
End Function
Public Function statusbargenerate()
       'frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\but_red.ico")
       frmmain.StatusBar1.Panels(9).Picture = frmdesktop.Imagewatch
       frmmain.StatusBar1.Panels(9).Text = "Please Wait Generating"
End Function
Public Function statusbarready()
       frmmain.StatusBar1.Panels(9) = "Ready"
       frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonReady.ico")
End Function
Public Function findbalance(ByVal partynm As String, ByVal partycode As String, mdate As String, lblbalance As Label)
       Dim rsbal As New ADODB.Recordset
       Dim mclbal As Currency
       Dim mbasegr As String
       Dim msqlstr As String
       If partycode = "" Then
          rsbal.CursorLocation = adUseClient
          rsbal.Open "select code from master where name='" + partynm + "' and flag='L'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
          If rsbal.EOF = False Then partycode = rsbal.Fields("code")
          rsbal.Close
       End If
       msqlstr = "select code,opening,basegr,"
       msqlstr = msqlstr + "isnull((select sum(debit) from ledger where partycode=master.code),0) as debit,"
       msqlstr = msqlstr + "isnull((select sum(credit) from ledger where partycode=master.code),0) as credit"
       msqlstr = msqlstr + " from master where code='" + partycode + "'"
       rsbal.CursorLocation = adUseClient
       rsbal.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       If rsbal.EOF = False Then
          mclbal = rsbal.Fields("opening") + rsbal.Fields("debit") - rsbal.Fields("credit")
          mbasegr = rsbal.Fields("basegr")
       End If
       rsbal.Close
       If mclbal > 0 Then
          findbalance = Format(Str(Abs(mclbal)), "#############0.00") + " Dr."
          If mbasegr = "A" Or mbasegr = "I" Then
             lblbalance.ForeColor = vbYellow + vbRed
          Else
             lblbalance.ForeColor = vbGreen
          End If
       ElseIf mclbal < 0 Then
          findbalance = Format(Str(Abs(mclbal)), "#############0.00") + " Cr."
          If mbasegr = "L" Or mbasegr = "E" Then
             lblbalance.ForeColor = vbYellow + vbRed
          Else
             lblbalance.ForeColor = vbGreen
          End If
       End If
       findbalance = "Cl.Balance " + Trim(findbalance)
End Function
Public Function findbal(ByVal partynm As String, ByVal partycode As String)
       Dim rsbal As New ADODB.Recordset
       Dim mclbal As Currency
       rsbal.CursorLocation = adUseClient
       If partynm <> "" Then
          rsbal.Open "select * from master where name='" + partynm + "' and flag='L'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
       Else
          rsbal.Open "select * from master where code='" + partycode + "' and flag='L'", frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
       End If
       If rsbal.EOF = False Then
          mclbal = rsbal.Fields("opening")
          If partycode = "" Then
             partycode = rsbal.Fields("code")
          End If
       End If
       rsbal.Close
       rsbal.CursorLocation = adUseClient
       rsbal.Open "select sum(debit) as debit,sum(credit) as credit from ledger where partycode='" + partycode + "'", frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       If rsbal.EOF = False Then
          If IsNull(rsbal.Fields("debit")) = False Then
             mclbal = mclbal + rsbal.Fields("debit")
          End If
          If IsNull(rsbal.Fields("credit")) = False Then
             mclbal = mclbal - rsbal.Fields("credit")
          End If
       End If
       rsbal.Close
       findbal = mclbal
End Function
Public Function gridlastrowcolor(griddata As MSHFlexGrid)
       Dim mrow1 As Integer
       Dim mcol1 As Integer
       mcol1 = 0
       mrow1 = griddata.Rows - 1
       Do While mcol1 <> griddata.Cols
          griddata.Col = mcol1
          griddata.Row = mrow1
          griddata.CellBackColor = &HFFC0C0
          mcol1 = mcol1 + 1
       Loop
End Function
Function gridrowcolorblue(griddata As MSHFlexGrid, mrow1 As Integer)
         Dim mcol1 As Integer
         mcol1 = 0
         Do While mcol1 <> griddata.Cols
            griddata.Col = mcol1
            griddata.Row = mrow1
            griddata.CellBackColor = &HFFC0C0
            mcol1 = mcol1 + 1
         Loop
End Function
Function gridlastrowcolorwhite(griddata As MSHFlexGrid)
         Dim mrow1 As Integer
         Dim mcol1 As Integer
         mcol1 = 0
         mrow1 = griddata.Rows - 1
         Do While mcol1 <> griddata.Cols
            griddata.Col = mcol1
            griddata.Row = mrow1
            griddata.CellFontBold = False
            griddata.CellBackColor = 16777215
            mcol1 = mcol1 + 1
         Loop
End Function
Public Function findstock(ByVal mgodownname As String, ByVal mgodowncode As String, ByVal mitemcode As String, ByVal mitemname As String)
       Dim rsfind As New ADODB.Recordset
       Dim msql As String
       If mgodownname <> "" Then
          rsfind.Open "select * from godown where name='" + mgodownname + "'", frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
          If rsfind.EOF = False Then
             mgodowncode = rsfind.Fields("code")
          End If
          rsfind.Close
       End If
       If mitemname <> "" Then
          rsfind.Open "select * from itemmaster where name='" + mitemname + "'", frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
          If rsfind.EOF = False Then
             mitemcode = rsfind.Fields("code")
          End If
          rsfind.Close
       End If
       msql = "select isnull((select sum(opqty) from opstock where itemcode='" + mitemcode + "' and godown='" + mgodowncode + "'),0) as opqty,"
       msql = msql + " isnull(sum(qty),0) as qty  from inventory where itemcode='" + mitemcode + "' and godown='" + mgodowncode + "'"
       rsfind.CursorLocation = adUseClient
       rsfind.Open msql, frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       If rsfind.EOF = False Then
          findstock = rsfind("opqty") + rsfind("qty")
       Else
          findstock = 0
       End If
       rsfind.Close
End Function
Public Function zoomindocument(mtrbook As String, mtrcode As String, mtrtype As String, mtrprefix As String, mdocno As String)
       'Dim mzoomrow As Integer
       'mzoomrow = gridrep.RowSel
       'Call zoomindocument(gridrep.TextMatrix(mzoomrow, 1), gridrep.TextMatrix(mzoomrow, 2), gridrep.TextMatrix(mzoomrow, 3), gridrep.TextMatrix(mzoomrow, 4), gridrep.TextMatrix(mzoomrow, 5))
       Dim rstrtype As New ADODB.Recordset
       Dim mchargessno As Integer
       Dim mrounddec As Integer
       Dim mdocstyle As String
       Dim mtrsuffix As String
       Dim mtrtypeheading As String
       rstrtype.CursorLocation = adUseClient
       rstrtype.Open "select * from transactiontype where trtype='" + mtrtype + "'", frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       If rstrtype.EOF = False Then
          mtrtypeheading = rstrtype.Fields("name")
          mchargessno = rstrtype.Fields("chargessno")
          mrounddec = rstrtype.Fields("rounddec")
          mdocstyle = rstrtype.Fields("docstyle")
          mtrsuffix = rstrtype.Fields("trsuffix")
          mdocauto = rstrtype.Fields("docauto")
          mdefgodown = rstrtype.Fields("defgodown")
       End If
       Select Case mtrcode
              'Purchase Management
               Case "PO"  'Purchase Order Open
                    frmpurchase.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmpurchase.mtrtype = mtrtype
                    frmpurchase.mtrcode = mtrcode
                    frmpurchase.mtrprefix = mtrprefix
                    frmpurchase.mtrbook = mtrbook
                    frmpurchase.mchargessno = mchargessno
                    frmpurchase.mrounddec = mrounddec
                    frmpurchase.entrymode = "Edit"
                    frmpurchase.mdocstyle = mdocstyle
                    frmpurchase.mtrsuffix = mtrsuffix
                    frmpurchase.mopenfrom = "Transaction"
                    frmpurchase.mtable = "orders"
                    frmpurchase.mtablestk = "ordersstk"
                    frmpurchase.mtable1 = "orders"
                    frmpurchase.mtablestk1 = "ordersstk"
                    frmpurchase.entrymode = "Edit"
                    frmpurchase.Caption = mtrtypeheading
                    frmpurchase.Show
               Case "PC"  'Purchase Inward Challan
                    frmpurchase.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmpurchase.mdocno = mdocno
                    frmpurchase.mtrtype = mtrtype
                    frmpurchase.mtrcode = mtrcode
                    frmpurchase.mtrprefix = mtrprefix
                    frmpurchase.mtrbook = mtrbook
                    frmpurchase.mchargessno = mchargessno
                    frmpurchase.mrounddec = mrounddec
                    frmpurchase.entrymode = "Edit"
                    frmpurchase.mdocstyle = mdocstyle
                    frmpurchase.mtrsuffix = mtrsuffix
                    frmpurchase.mopenfrom = "Transaction"
                    frmpurchase.mtable = "purchase"
                    frmpurchase.mtablestk = "inventory"
                    frmpurchase.mtable1 = "purchase"
                    frmpurchase.mtablestk1 = "inventory"
                    frmpurchase.mopenfrom = "Transaction"
                    frmpurchase.entrymode = "Edit"
                    frmpurchase.Caption = mtrtypeheading
                    frmpurchase.Show
               Case "PI"  'Purchase Inward Challan
                    frmpurchase.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmpurchase.mtrtype = mtrtype
                    frmpurchase.mtrcode = mtrcode
                    frmpurchase.mtrprefix = mtrprefix
                    frmpurchase.mtrbook = mtrbook
                    frmpurchase.mchargessno = mchargessno
                    frmpurchase.mrounddec = mrounddec
                    frmpurchase.entrymode = "Edit"
                    frmpurchase.mdocstyle = mdocstyle
                    frmpurchase.mtrsuffix = mtrsuffix
                    frmpurchase.mopenfrom = "Transaction"
                    frmpurchase.mtable = "purchase"
                    frmpurchase.mtablestk = "inventory"
                    frmpurchase.mtable1 = "purchase"
                    frmpurchase.mtablestk1 = "inventory"
                    frmpurchase.entrymode = "Edit"
                    frmpurchase.Caption = mtrtypeheading
                    frmpurchase.Show
               'Sales Management
               Case "SE"  'sales enquiry open
                    frmsales.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmsales.mdocno = mdocno
                    frmsales.Caption = "Sales Enquiry"
                    frmsales.mopenfrom = "Transaction"
                    frmsales.mtable1 = "enquiry"
                    frmsales.mtablestk1 = "enquirystk"
                    frmsales.entrymode = "Edit"
                    frmsales.Show
               Case "SQ"  'Sales Quotation Open
                    frmsales.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmsales.mtrtype = mtrtype
                    frmsales.mtrprefix = mtrprefix
                    frmsales.mtrbook = mtrbook
                    frmsales.mtrcode = mtrcode
                    frmsales.mdocno = mdocno
                    frmsales.Caption = "Sales Quotation"
                    frmsales.mopenfrom = "Transaction"
                    frmsales.mtable1 = "quote"
                    frmsales.mtablestk1 = "quotestk"
                    frmsales.entrymode = "Edit"
                    frmsales.Show
               Case "SO"  'Sales Order Open"
                    frmsales.entrymode = "Edit"
                    frmsales.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmsales.mtrtype = mtrtype
                    frmsales.mtrcode = mtrcode
                    frmsales.mtrprefix = mtrprefix
                    frmsales.mtrbook = mtrbook
                    frmsales.mchargessno = mchargessno
                    frmsales.mrounddec = mrounddec
                    frmsales.entrymode = "Edit"
                    frmsales.mdocstyle = mdocstyle
                    frmsales.mtrsuffix = mtrsuffix
                    frmsales.mtable = "orders"
                    frmsales.mtablestk = "ordersstk"
                    frmsales.mtable1 = "orders"
                    frmsales.mtablestk1 = "ordersstk"
                    frmsales.Caption = mtrtypeheading
                    frmsales.Show
               Case "SC"  'Sales Delivery Challan
                    frmsales.entrymode = "Edit"
                    frmsales.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmsales.mtrtype = mtrtype
                    frmsales.mtrcode = mtrcode
                    frmsales.mtrprefix = mtrprefix
                    frmsales.mtrbook = mtrbook
                    frmsales.mdocno = mdocno
                    frmsales.mchargessno = mchargessno
                    frmsales.mrounddec = mrounddec
                    frmsales.entrymode = "Edit"
                    frmsales.mdocstyle = mdocstyle
                    frmsales.mtrsuffix = mtrsuffix
                    frmsales.mtable = "sales"
                    frmsales.mtablestk = "inventory"
                    frmsales.mtable1 = "sales"
                    frmsales.mtablestk1 = "inventory"
                    frmsales.Caption = mtrtypeheading
                    frmsales.Show
               Case "SI"  'Sales Invoice - Credit
                    frmsales.entrymode = "Edit"
                    frmsales.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmsales.mtrtype = mtrtype
                    frmsales.mtrcode = mtrcode
                    frmsales.mtrprefix = mtrprefix
                    frmsales.mtrbook = mtrbook
                    frmsales.mdocno = mdocno
                    frmsales.mchargessno = mchargessno
                    frmsales.mrounddec = mrounddec
                    frmsales.entrymode = "Edit"
                    frmsales.mdocstyle = mdocstyle
                    frmsales.mtrsuffix = mtrsuffix
                    frmsales.mtable = "sales"
                    frmsales.mtablestk = "inventory"
                    frmsales.mtable1 = "sales"
                    frmsales.mtablestk1 = "inventory"
                    frmsales.Caption = mtrtypeheading
                    frmsales.Show
               Case "SS"  'Sample Issue
                    frmsample.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmsample.mdocno = mdocno
                    frmsample.Caption = "Sample Issue"
                    frmsample.entrymode = "Edit"
                    frmsample.mtrbook = mtrbook
                    frmsample.mtrcode = mtrcode
                    frmsample.mtrtype = mtrtype
                    frmsample.mtrprefix = mtrprefix
                    frmsales.entrymode = "Edit"
                    frmsample.Show
                    
               
               'Inventory Management
               Case "WO"  'Work Order
                    frmworkorder.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmworkorder.mdocno = mdocno
                    frmworkorder.mtrbook = mtrbook
                    frmworkorder.mtrcode = mtrcode
                    frmworkorder.mtrtype = mtrtype
                    frmworkorder.mtrprefix = mtrprefix
                    frmworkorder.entrymode = "Edit"
                    frmworkorder.Show
               Case "KI"  'Strike Off Issue in Factory
                    frmstrikeoff.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmstrikeoff.mdocno = mdocno
                    frmstrikeoff.mtrbook = mtrbook
                    frmstrikeoff.mtrcode = mtrcode
                    frmstrikeoff.mtrtype = mtrtype
                    frmstrikeoff.mtrprefix = mtrprefix
                    frmstrikeoff.Tag = "Issue"
                    frmstrikeoff.entrymode = "Edit"
                    frmstrikeoff.Show
               Case "KR"  'Strike Off Receive From Factory
                    frmstrikeoff.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmstrikeoff.mdocno = mdocno
                    frmstrikeoff.mtrbook = mtrbook
                    frmstrikeoff.mtrcode = mtrcode
                    frmstrikeoff.mtrtype = mtrtype
                    frmstrikeoff.mtrprefix = mtrprefix
                    frmstrikeoff.Tag = "Receive"
                    frmstrikeoff.entrymode = "Edit"
                    frmstrikeoff.Show
               Case "DI"  'Design Issue For Devlopment
                    frmscreenissue.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmscreenissue.mdocno = mdocno
                    frmscreenissue.mtrbook = mtrbook
                    frmscreenissue.mtrcode = mtrcode
                    frmscreenissue.mtrtype = mtrtype
                    frmscreenissue.mtrprefix = mtrprefix
                    frmscreenissue.entrymode = "Edit"
                    frmscreenissue.Show
               Case "DR"  'Design Receive From Development
                    frmscreenissue.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmscreenissue.mdocno = mdocno
                    frmscreenissue.mtrbook = mtrbook
                    frmscreenissue.mtrcode = mtrcode
                    frmscreenissue.mtrtype = mtrtype
                    frmscreenissue.mtrprefix = mtrprefix
                    frmscreenissue.entryform = "Receive Design From Devlopment"
                    frmscreenissue.entrymode = "Edit"
                    frmscreenissue.Show
               Case "GI"  'Grey Issue For Printing
                    frmgreyissue.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmgreyissue.mdocno = mdocno
                    frmgreyissue.mtrbook = mtrbook
                    frmgreyissue.mtrcode = mtrcode
                    frmgreyissue.mtrtype = mtrtype
                    frmgreyissue.mtrprefix = mtrprefix
                    frmgreyissue.entryform = ""
                    frmgreyissue.entrymode = "Edit"
                    frmgreyissue.Show
               Case "GR"  'Grey Issue For Printing
                    frmgreyissue.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmgreyissue.mdocno = mdocno
                    frmgreyissue.mtrbook = mtrbook
                    frmgreyissue.mtrcode = mtrcode
                    frmgreyissue.mtrtype = mtrtype
                    frmgreyissue.mtrprefix = mtrprefix
                    frmgreyissue.entryform = "Receive"
                    frmgreyissue.entrymode = "Edit"
                    frmgreyissue.Show
               Case "SD"  'Grey Issue For Printing
                    frmscreendebitnote.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmscreendebitnote.mdocno = mdocno
                    frmscreendebitnote.mtrbook = mtrbook
                    frmscreendebitnote.mtrcode = mtrcode
                    frmscreendebitnote.mtrtype = mtrtype
                    frmscreendebitnote.mtrprefix = mtrprefix
                    frmscreendebitnote.entrymode = "Edit"
                    frmscreendebitnote.Show
               Case "SN"  'Grey Issue For Printing
                    frmscreendebitnote.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmscreendebitnote.mdocno = mdocno
                    frmscreendebitnote.mtrbook = mtrbook
                    frmscreendebitnote.mtrcode = mtrcode
                    frmscreendebitnote.mtrtype = mtrtype
                    frmscreendebitnote.mtrprefix = mtrprefix
                    frmscreendebitnote.entrymode = "Edit"
                    frmscreendebitnote.Show
               
               'Bank Entry
               Case "BR"  'Bank Receipt
                    frmjournal.mformtype = "RECV"
                    frmjournal.mcashbank = "BANK"
                    frmjournal.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmjournal.mdocno = mdocno
                    frmjournal.mtrbook = mtrbook
                    frmjournal.mtrcode = mtrcode
                    frmjournal.mtrtype = mtrtype
                    frmjournal.mtrprefix = mtrprefix
                    frmjournal.entrymode = "Edit"
                    frmjournal.Show
               Case "BP"  'Bank Payment
                    frmjournal.mformtype = "PAY"
                    frmjournal.mcashbank = "BANK"
                    frmjournal.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmjournal.mdocno = mdocno
                    frmjournal.mtrbook = mtrbook
                    frmjournal.mtrcode = mtrcode
                    frmjournal.mtrtype = mtrtype
                    frmjournal.mtrprefix = mtrprefix
                    frmjournal.entrymode = "Edit"
                    frmjournal.Show
                    
               'Cash Entry
               Case "CR"  'Cash Receipt
                    frmjournal.mformtype = "RECV"
                    frmjournal.mcashbank = "CASH"
                    frmjournal.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmjournal.mdocno = mdocno
                    frmjournal.mtrbook = mtrbook
                    frmjournal.mtrcode = mtrcode
                    frmjournal.mtrtype = mtrtype
                    frmjournal.mtrprefix = mtrprefix
                    frmjournal.entrymode = "Edit"
                    frmjournal.Show
               Case "CP"  'Cash Payment
                    frmjournal.mformtype = "PAY"
                    frmjournal.mcashbank = "CASH"
                    frmjournal.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmjournal.mdocno = mdocno
                    frmjournal.mtrbook = mtrbook
                    frmjournal.mtrcode = mtrcode
                    frmjournal.mtrtype = mtrtype
                    frmjournal.mtrprefix = mtrprefix
                    frmjournal.entrymode = "Edit"
                    frmjournal.Show
                    
               'Journal Entry
               Case "JV"  'Bank Receipt
                    frmjournal.mformtype = ""
                    frmjournal.mcashbank = ""
                    frmjournal.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmjournal.mdocno = mdocno
                    frmjournal.mtrbook = mtrbook
                    frmjournal.mtrcode = mtrcode
                    frmjournal.mtrtype = mtrtype
                    frmjournal.mtrprefix = mtrprefix
                    frmjournal.entrymode = "Edit"
                    frmjournal.Show
               Case "CN"  'Credit Note
                    frmjournal.mformtype = ""
                    frmjournal.mcashbank = ""
                    frmjournal.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmjournal.mdocno = mdocno
                    frmjournal.mtrbook = mtrbook
                    frmjournal.mtrcode = mtrcode
                    frmjournal.mtrtype = mtrtype
                    frmjournal.mtrprefix = mtrprefix
                    frmjournal.entrymode = "Edit"
                    frmjournal.Show
               Case "DN"  'Debit Note
                    frmjournal.mformtype = ""
                    frmjournal.mcashbank = ""
                    frmjournal.mlinkdocno = Trim(mtrbook) + Trim(mtrcode) + Trim(mtrtype) + Trim(mtrprefix) + Trim(mdocno)
                    frmjournal.mdocno = mdocno
                    frmjournal.mtrbook = mtrbook
                    frmjournal.mtrcode = mtrcode
                    frmjournal.mtrtype = mtrtype
                    frmjournal.mtrprefix = mtrprefix
                    frmjournal.entrymode = "Edit"
                    frmjournal.Show
         End Select
End Function
Public Function amountinwords(ByVal mxyz As String, ByVal mamt As Currency)
       mword = ""
       ' Amount Calculate For Lacs.
       If mamt > 99999.99 And mamt < 1000000 Then
          mamt1 = Mid(Trim(Str(mamt)), 1, 1)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mhead + " Lac"
             mamt1 = ""
          End If
          mamt1 = Mid(Trim(Str(mamt)), 2, 2)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead + " Thousand"
             mamt1 = ""
          End If
          mamt1 = Mid(Trim(Str(mamt)), 4, 1)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead + " Hundred"
             mamt1 = ""
          End If
          mamt1 = Mid(Trim(Str(mamt)), 5, 2)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead
             mamt1 = ""
          End If
       End If
       ' Amount Calculate For 99,999 Thousand.
       If mamt > 9999.99 And mamt < 100000 Then
          mamt1 = Mid(Trim(Str(mamt)), 1, 2)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead + " Thousand"
             mamt1 = ""
          End If
          mamt1 = Mid(Trim(Str(mamt)), 3, 1)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead + " Hundred"
             mamt1 = ""
          End If
          mamt1 = Mid(Trim(Str(mamt)), 4, 2)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead
             mamt1 = ""
          End If
       End If

       ' Amount Calculate For 9,999 Thousand.
       If mamt > 999.99 And mamt < 10000 Then
          mamt1 = Mid(Trim(Str(mamt)), 1, 1)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead + " Thousand"
             mamt1 = ""
          End If
          mamt1 = Mid(Trim(Str(mamt)), 2, 1)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead + " Hundred"
             mamt1 = ""
          End If
          mamt1 = Mid(Trim(Str(mamt)), 3, 2)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead
             mamt1 = ""
          End If
       End If

       ' Amount Calculate For 999 Hundred
       If mamt > 99.99 And mamt < 1000 Then
          mamt1 = Mid(Trim(Str(mamt)), 1, 1)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead + " Hundred"
             mamt1 = ""
          End If
          mamt1 = Mid(Trim(Str(mamt)), 2, 2)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead
             mamt1 = ""
          End If
       End If

       ' Amount Calculate For 99
       If mamt > 9.99 And mamt < 100 Then
          mamt1 = Mid(Trim(Str(mamt)), 1, 2)
          If Val(mamt1) <> 0 Then
             Call mword1(Val(mamt1))
             mword = mword + " " + mhead
             mamt1 = ""
          End If
       End If
       amountinwords = mword + " Only."
End Function
Public Function mword1(mx As Integer)
       If mx = 1 Then mhead = "One"
       If mx = 2 Then mhead = "Two"
       If mx = 3 Then mhead = "Three"
       If mx = 4 Then mhead = "Four"
       If mx = 5 Then mhead = "Five"
       If mx = 6 Then mhead = "Six"
       If mx = 7 Then mhead = "Seven"
       If mx = 8 Then mhead = "Eight"
       If mx = 9 Then mhead = "Nine"
       If mx = 10 Then mhead = "Ten"
       If mx = 11 Then mhead = "Eleven"
       If mx = 12 Then mhead = "Twelve"
       If mx = 13 Then mhead = "Thirteen"
       If mx = 14 Then mhead = "Fourteen"
       If mx = 15 Then mhead = "Fifteen"
       If mx = 16 Then mhead = "Sixteen"
       If mx = 17 Then mhead = "Seventeen"
       If mx = 18 Then mhead = "Eighteen"
       If mx = 19 Then mhead = "Ninteen"
       If mx = 20 Then mhead = "Twenty"
       If mx = 21 Then mhead = "Twentyone"
       If mx = 22 Then mhead = "Twentytwo"
       If mx = 23 Then mhead = "Twentythree"
       If mx = 24 Then mhead = "Twentyfour"
       If mx = 25 Then mhead = "Twentyfive"
       If mx = 26 Then mhead = "Twentysix"
       If mx = 27 Then mhead = "Twentyseven"
       If mx = 28 Then mhead = "Twentyeight"
       If mx = 29 Then mhead = "Twentynine"
       If mx = 30 Then mhead = "Thirty"
       If mx = 31 Then mhead = "Thirtyone"
       If mx = 32 Then mhead = "Thirtytwo"
       If mx = 33 Then mhead = "Thirtythree"
       If mx = 34 Then mhead = "Thirtyfour"
       If mx = 35 Then mhead = "Thirtyfive"
       If mx = 36 Then mhead = "Thirtysix"
       If mx = 37 Then mhead = "Thirtyseven"
       If mx = 38 Then mhead = "Thirtyeight"
       If mx = 39 Then mhead = "Thirtynine"
       If mx = 40 Then mhead = "Forty"
       If mx = 41 Then mhead = "Fortyone"
       If mx = 42 Then mhead = "Fortytwo"
       If mx = 43 Then mhead = "Fortythree"
       If mx = 44 Then mhead = "Fortyfour"
       If mx = 45 Then mhead = "Fortyfive"
       If mx = 46 Then mhead = "Fortysix"
       If mx = 47 Then mhead = "Fortyseven"
       If mx = 48 Then mhead = "Fortyeight"
       If mx = 49 Then mhead = "Fortynine"
       If mx = 50 Then mhead = "Fifty"
       If mx = 51 Then mhead = "Fiftyone"
       If mx = 52 Then mhead = "Fiftytwo"
       If mx = 53 Then mhead = "Fiftythree"
       If mx = 54 Then mhead = "Fiftyfour"
       If mx = 55 Then mhead = "Fiftyfive"
       If mx = 56 Then mhead = "Fiftysix"
       If mx = 57 Then mhead = "Fiftyseven"
       If mx = 58 Then mhead = "Fiftyeight"
       If mx = 59 Then mhead = "Fiftynine"
       If mx = 60 Then mhead = "Sixty"
       If mx = 61 Then mhead = "Sixtyone"
       If mx = 62 Then mhead = "Sixtytwo"
       If mx = 63 Then mhead = "Sixtythree"
       If mx = 64 Then mhead = "Sixtyfour"
       If mx = 65 Then mhead = "Sixtyfive"
       If mx = 66 Then mhead = "Sixtysix"
       If mx = 67 Then mhead = "Sixtyseven"
       If mx = 68 Then mhead = "Sixtyeight"
       If mx = 69 Then mhead = "Sixtynine"
       If mx = 70 Then mhead = "Seventy"
       If mx = 71 Then mhead = "Seventyone"
       If mx = 72 Then mhead = "Seventytwo"
       If mx = 73 Then mhead = "Seventythree"
       If mx = 74 Then mhead = "Seventyfour"
       If mx = 75 Then mhead = "Seventyfive"
       If mx = 76 Then mhead = "Seventysix"
       If mx = 77 Then mhead = "Seventyseven"
       If mx = 78 Then mhead = "Seventyeight"
       If mx = 79 Then mhead = "Seventynine"
       If mx = 80 Then mhead = "Eighty"
       If mx = 81 Then mhead = "Eightyone"
       If mx = 82 Then mhead = "Eightytwo"
       If mx = 83 Then mhead = "Eightythree"
       If mx = 84 Then mhead = "Eightyfour"
       If mx = 85 Then mhead = "Eightyfive"
       If mx = 86 Then mhead = "Eightysix"
       If mx = 87 Then mhead = "Eightyseven"
       If mx = 88 Then mhead = "Eightyeight"
       If mx = 89 Then mhead = "Eightynine"
       If mx = 90 Then mhead = "Ninety"
       If mx = 91 Then mhead = "Ninetyone"
       If mx = 92 Then mhead = "Ninetytwo"
       If mx = 93 Then mhead = "Ninetythree"
       If mx = 94 Then mhead = "Ninetyfour"
       If mx = 95 Then mhead = "Ninetyfive"
       If mx = 96 Then mhead = "Ninetysix"
       If mx = 97 Then mhead = "Ninetyseven"
       If mx = 98 Then mhead = "Ninetyeight"
       If mx = 99 Then mhead = "Ninetynine"
       If mx = 100 Then mhead = "Hundred"
End Function
Function entrycompletecheck(ByVal entrycomplete As Boolean)
         entrycompletecheck = False
         If entrycomplete = False Then
            Dim entryans As Integer
            entryans = MsgBox("Dear " + frmmain.userid + ", Your Entry is pending. Are you sure to exit?", vbYesNo + vbCritical, "Entry Check")
            If entryans = vbYes Then
               entrycompletecheck = True
            Else
               entrycompletecheck = False
            End If
         Else
            entrycompletecheck = True
         End If
End Function
Function lastdocnofind(ByVal mtrbook As String, ByVal mtrcode As String, ByVal mtrtype As String)
         Dim rsfinddoc As New ADODB.Recordset
         Dim mtable As String
         mtrcode = UCase(mtrcode)
         lastdocnofind = "000000"
         If mtrcode = "JV" Or mtrcode = "DN" Or mtrcode = "CN" Or mtrcode = "BP" Or mtrcode = "BR" Or mtrcode = "CP" Or mtrcode = "CR" Then
            mtable = "ledger"
         ElseIf mtrcode = "SL" Or mtrcode = "SC" Then
            mtable = "sales"
         ElseIf mtrcode = "SO" Or mtrcode = "PO" Then
            mtable = "orders"
         ElseIf mtrcode = "SQ" Or mtrcode = "PQ" Then
            mtable = "quote"
         ElseIf mtrcode = "SE" Or mtrcode = "PE" Then
            mtable = "enquiry"
         ElseIf mtrcode = "PI" Or mtrcode = "PC" Then
            mtable = "purchase"
         ElseIf mtrcode = "WO" Then
            mtable = "workorder"
         End If
         If mtrbook = "IM" Then
            mtable = "inventory"
         End If
         If mtable <> "" Then
            rsfinddoc.CursorLocation = adUseClient
            rsfinddoc.Open "select * from " + mtable + " where trtype='" + mtrtype + "' and (docdate between '" + Format(frmmain.yearstdate, "mm/dd/yyyy") + "' and '" + Format(frmmain.yeareddate, "mm/dd/yyyy") + "') order by docno", frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
            If rsfinddoc.EOF = False Then
               rsfinddoc.MoveLast
               lastdocnofind = rsfinddoc.Fields("docno")
            End If
            rsfinddoc.Close
         End If
End Function
Public Function gridsorting(griddata As MSHFlexGrid)
       Dim mcolsel As Integer
       Dim mrowsel As Integer
       Dim mrow As Integer
       mcolsel = griddata.ColSel
       mrowsel = griddata.RowSel
       mrow = griddata.Row
       If mrowsel <> griddata.Rows - 1 Or mrow = griddata.Rows - 1 Then Exit Function
       Dim mcol As Integer
       frmdesktop.gridrep.Clear
       frmdesktop.gridrep.Rows = 1
       frmdesktop.gridrep.Cols = griddata.Cols
       Dim mtot As Integer
       mtot = 0
       Do While mtot <> griddata.Cols - 1
          frmdesktop.gridrep.TextMatrix(0, mtot) = griddata.TextMatrix(griddata.Rows - 1, mtot)
          mtot = mtot + 1
       Loop
       If griddata.Rows > 3 Then griddata.RemoveItem (griddata.Rows - 1)
       griddata.ColSel = mcolsel
       griddata.Col = griddata.ColSel
       griddata.Sort = 1
       griddata.Rows = griddata.Rows + 1
       mtot = 0
       Do While mtot <> griddata.Cols
          griddata.TextMatrix(griddata.Rows - 1, mtot) = frmdesktop.gridrep.TextMatrix(0, mtot)
          griddata.Col = mtot
          griddata.Row = griddata.Rows - 1
          griddata.CellFontName = "Tahoma"
          griddata.CellFontBold = True
          griddata.CellBackColor = &HFFC0C0
          mtot = mtot + 1
       Loop
End Function
Public Function newdocnoget(ByVal mxtable As String, ByVal mxtrtype As String, ByVal mxtrprefix As String)
       Dim rsdocno As New ADODB.Recordset
       rsdocno.CursorLocation = adUseClient
       rsdocno.Open "select docno from " + mxtable + " where trtype='" + mxtrtype + "' and trprefix='" + mxtrprefix + "' order by trtype", frmmain.cnndatabase, adOpenKeyset, adLockReadOnly
       If rsdocno.EOF = True Then
          newdocnoget = "000001"
       Else
          rsdocno.MoveLast
          newdocnoget = rsdocno.Fields("docno")
          If (Val(newdocnoget) + 1) > 99999 And (Val(newdocnoget) + 1) < 9999999 Then
             newdocnoget = Trim(Str(Val(newdocnoget) + 1))
          ElseIf (Val(newdocnoget) + 1) > 9999 And (Val(newdocnoget) + 1) < 999999 Then
             newdocnoget = "0" + Trim(Str(Val(newdocnoget) + 1))
          ElseIf (Val(newdocnoget) + 1) > 999 And (Val(newdocnoget) + 1) < 99999 Then
             newdocnoget = "00" + Trim(Str(Val(newdocnoget) + 1))
          ElseIf (Val(newdocnoget) + 1) > 99 And (Val(newdocnoget) + 1) < 9999 Then
             newdocnoget = "000" + Trim(Str(Val(newdocnoget) + 1))
          ElseIf (Val(newdocnoget) + 1) > 9 And (Val(newdocnoget) + 1) < 999 Then
             newdocnoget = "0000" + Trim(Str(Val(newdocnoget) + 1))
          ElseIf (Val(newdocnoget) + 1) > 0 And (Val(newdocnoget) + 1) < 99 Then
             newdocnoget = "00000" + Trim(Str(Val(newdocnoget) + 1))
          End If
       End If
       rsdocno.Close
End Function
Function entrypicture(mentrymode As String)
         If mentrymode = "Add" Then
            frmmain.StatusBar1.Panels(9) = "Add Mode"
            frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonAdd.ico")
         ElseIf mentrymode = "Edit" Then
            frmmain.StatusBar1.Panels(9) = "Edit Mode"
            frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonEdit.ico")
         ElseIf mentrymode = "Delete" Then
            frmmain.StatusBar1.Panels(9) = "Delete Mode"
            frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonDelete.ico")
         ElseIf mentrymode = "View" Then
            frmmain.StatusBar1.Panels(9) = "View Mode"
            frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonFind.ICO")
         ElseIf mentrymode = "Ready" Then
            frmmain.StatusBar1.Panels(9) = "Ready"
            frmmain.StatusBar1.Panels(9).Picture = LoadPicture(App.Path + "\Icon\ButtonReady.ico")
         ElseIf mentrymode = "Print" Then
            frmmain.StatusBar1.Panels(9) = "Printing"
            frmmain.StatusBar1.Panels(9).Picture = frmdesktop.iconprinter
         End If
End Function
Function printpageno(xpageno As Integer)
         frmmain.StatusBar1.Panels(9) = "Printing Page :" + Trim(Str(xpageno))
End Function
Function daterangedisplay(mdate1 As String, mdate2 As String)
         frmmain.StatusBar1.Panels(8).Text = "Date Range : " + mdate1 + " To " + mdate2
End Function
Function usercontrolopen(mformopen As Form, mopclose As String)
         If UCase(mopclose) = "CLOSE" Then
            For Each newcontrol In mformopen.Controls
                If TypeOf newcontrol Is TextBox Then
                   newcontrol.Enabled = False
                End If
                If TypeOf newcontrol Is CommandButton Then
                   newcontrol.Enabled = False
                End If
                If TypeOf newcontrol Is ComboBox Then
                   newcontrol.Enabled = False
                End If
                If TypeOf newcontrol Is ListBox Then
                   newcontrol.Enabled = False
                End If
            Next
         Else
            For Each newcontrol In mformopen.Controls
                If TypeOf newcontrol Is TextBox Then
                   newcontrol.Enabled = True
                End If
                If TypeOf newcontrol Is CommandButton Then
                   newcontrol.Enabled = True
                End If
                If TypeOf newcontrol Is ComboBox Then
                   newcontrol.Enabled = True
                End If
                If TypeOf newcontrol Is ListBox Then
                   newcontrol.Enabled = True
                End If
            Next
         End If
End Function
Public Function monthenddate(ByVal mdate As Date)
       If Month(mdate) = 1 Or Month(mdate) = 3 Or Month(mdate) = 5 Or Month(mdate) = 7 Or Month(mdate) = 8 Or Month(mdate) = 10 Or Month(mdate) = 12 Then
          monthenddate = Format("31/" + Mid(mdate, 4, 7), "dd/mm/yyyy")
       ElseIf Month(mdate) = 4 Or Month(mdate) = 6 Or Month(mdate) = 9 Or Month(mdate) = 11 Then
          monthenddate = Format("30/" + Mid(mdate, 4, 7), "dd/mm/yyyy")
       ElseIf Month(mdate) = 2 Then
          Dim mround As Currency
          mround = (Year(mdate) / 4) + 0.5
          If mround = Round(mround, 0) Then
             monthenddate = Format("29/" + Mid(mdate, 4, 7), "dd/mm/yyyy")
          Else
             monthenddate = Format("28/" + Mid(mdate, 4, 7), "dd/mm/yyyy")
          End If
       End If
End Function
Public Function listboxselectall(listdata As ListBox)
       For i = 0 To listdata.ListCount - 1
           listdata.ListIndex = i
           listdata.Selected(i) = True
       Next
End Function
Public Function listboxunselectall(listdata As ListBox)
       For i = 0 To listdata.ListCount - 1
           listdata.ListIndex = i
           listdata.Selected(i) = False
       Next
End Function
Public Function formopenadd(mstr As String)
       formopentotal = formopentotal + 1
       frmdesktop.cmbform.AddItem mstr
End Function
Public Function formopenremove(mstr As String)
       formopentotal = formopentotal - 1
       For i = 0 To frmdesktop.cmbform.ListCount - 1
           frmdesktop.cmbform.ListIndex = i
           If frmdesktop.cmbform.Text = mstr Then
              frmdesktop.cmbform.RemoveItem (i)
              Exit For
           End If
       Next
End Function
Public Function repcodedefault(ByVal mrepcode As String)
       Dim rsrep As New ADODB.Recordset
       rsrep.CursorLocation = adUseClient
       rsrep.Open "select repcode from reportname where mainrepcode='" + mrepcode + "' and defaultrep='Y' order by repcode", frmmain.cnngeneral, adOpenKeyset, adLockReadOnly
       If rsrep.EOF = False Then
          repcodedefault = rsrep.Fields("repcode")
       Else
          repcodedefault = mrepcode
       End If
       rsrep.Close
End Function
Public Function shortkeyfind(keyno As Integer, tbox As TextBox)
       rsshortkey.MoveFirst
       rsshortkey.Find ("keyno=" + Trim(Str(keyno)))
       If rsshortkey.EOF = False Then
          tbox.Text = tbox.Text + rsshortkey.Fields("narr")
       End If
       tbox.SelStart = Len(tbox.Text) + 1
       tbox.SetFocus
       gfindnarr = False
End Function
Public Function shortkeyfindcmb(keyno As Integer, cbox As ComboBox)
       rsshortkey.MoveFirst
       rsshortkey.Find ("keyno=" + Trim(Str(keyno)))
       If rsshortkey.EOF = False Then
          cbox.Text = cbox.Text + rsshortkey.Fields("narr")
       End If
       cbox.SelStart = Len(cbox.Text) + 1
       cbox.SetFocus
       gfindnarr = False
End Function
Public Function inventorylevelcheck(mitemcode As String, mcurstock As Currency, menteredqty As Currency, mminlevel As Currency, mmaxlevel As Currency, mreorderlevel As Currency)
       If gimin = True And mminlevel > (mcurstock + menteredqty) Then
          MsgBox "Dear " + frmmain.userid + ", Stock Goes Below Minimum Level (" + Trim(Str(mminlevel)) + ")", vbOKOnly + vbInformation
       End If
       If gimax = True And (mcurstock + menteredqty) > mmaxlevel Then
          MsgBox "Dear " + frmmain.userid + ", Stock Goes Above Maximum Level (" + Trim(Str(mmaxlevel)) + ")", vbOKOnly + vbInformation
       End If
       If gireorder = True And mreorderlevel > (mcurstock + menteredqty) And (mcurstock + menteredqty) > mminlevel Then
          MsgBox "Dear " + frmmain.userid + ", Stock Goes Below Reorder Level (" + Trim(Str(mreorderlevel)) + ")", vbOKOnly + vbInformation
       End If
End Function
Public Function capitaltextfirst(keyvalue As Integer, keystring As TextBox)
       '65 To 90  (ABCD Capital)
       '97 To 122 (abcd small)  97-32=65   a=A
       Dim mlength As Integer
       Dim mchr As String
       Dim mchr1 As String
       Dim mtext As String
       mlength = 0
       mtext = ""
       Do While mlength <> Len(keystring.Text)
          mlength = mlength + 1
          mcur = Mid(keystring.Text, 1, mlength)
          mlast = IIf(mlength > 1, Mid(keystring.Text, 1, mlength - 1), 0)
          If mlength > 1 And (Asc(mcur) >= 97 And Asc(mcur) <= 122) And (Asc(mlast) >= 65 And Asc(mlast) <= 90) Then
             mtext = mtext + LCase(mchr1)
          ElseIf mlength > 1 And (Asc(mcur) >= 97 And Asc(mcur) <= 122) And (Asc(mlast) <= 65 And Asc(mlast) >= 90) Then
             mtext = mtext + UCase(mchr1)
          ElseIf mlength > 1 And (Asc(mcur) <= 97 And Asc(mcur) >= 122) And (Asc(mlast) <= 65 And Asc(mlast) >= 90) Then
             'asdf
          ElseIf (Asc(mchr1) >= 97 And Asc(mchr1) <= 122) And (Asc(mchr) <= 65 And Asc(mchr) >= 90) Then
             mtext = mtext + mchr1
          End If
       Loop
       keystring.Text = mtext
End Function

Public Function getreportquery(mrepcode As String)
    ginnerjoin = ""
    gwherecond = ""
    ggroupby = ""
    rsreportname.MoveFirst
    rsreportname.Find ("repcode='" + mrepcode + "'")
    If rsreportname.EOF = False Then
       ginnerjoin = rsreportname.Fields("innerjoin")
       gwherecond = rsreportname.Fields("wherecond")
       ggroupby = rsreportname.Fields("groupby")
    End If
End Function
Public Function innerjoinset(msqlstr As String)
       If ginnerjoin <> "" Then msqlstr = msqlstr + " " + ginnerjoin + " "
End Function
Public Function wherecondset(ByVal msqlstr As String, ByVal mbackword As String)
       If gwherecond <> "" Then msqlstr = msqlstr + " " + gwherecond + IIf(mbackword <> "", " " + mbackword, "")
End Function
Public Function groupbyset(msqlstr As String)
       If ggroupby <> "" Then msqlstr = msqlstr + " " + groupbyset
End Function
Public Function nullvalueupd(msqlstr As String)
       Dim rstable As New ADODB.Recordset
       Dim mtotalfld As Integer
       rstable.CursorLocation = adUseServer
       rstable.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
       If rstable.EOF = False Then
          mtotalfld = rstable.Fields.Count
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
       rstable.CursorLocation = adUseServer
       rstable.Open msqlstr, frmmain.cnndatabase, adOpenKeyset, adLockPessimistic
       If rstable.EOF = False Then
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
                    End If
                 End If
             Next
             rstable.Update
             rstable.MoveNext
          Loop
       End If
       rstable.Close
End Function

