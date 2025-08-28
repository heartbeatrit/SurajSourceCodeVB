Attribute VB_Name = "ModulePrint"
Option Explicit
    Public serialno As Integer
    Public columntotal(100) As Currency
    Public savearray(100) As String
    Public mbodyvartop As Integer
    Public mbodyvardiff As Integer
    Public mbodyvarheight As Integer
    Public mbodylinetop As Integer
    Public printerwidthnotset As Boolean
    Public gemailidreport As String
    Dim msqlstrprint  As String
    Dim mbodynarrheight As Integer
    Dim printbody As Boolean
    Dim mword As String
    Dim mamt1 As String
    Dim mhead As String
    Public gorderby As String
    Dim mtopbodynew As Integer
    Public rsshortkey As New ADODB.Recordset
    Public mtopbody As Integer
    Public mprintpage As Integer
    Public firstpage As Boolean
    Public lastpage As Boolean
    Public multiplepage As Boolean
    Public pageno As Integer
    Public blanktext As Boolean
    Dim mX As Integer, mRow As Integer, mCol As Integer, mLen As Integer

Public Function PrintDocHeader(rsdoc As ADODB.Recordset, mpsqlstr As String, mTopMargin As Integer, mLeftMargin As Integer)
    'Justfy  1=Right 0=Left
    Dim rsprint As New ADODB.Recordset
    Dim mprintsql As String
    Dim msqlstr As String
    Dim mNo As Integer
    Call docprintfield(rsdoc)
    'transferintextfile "select " + msqlstrprint + " " + mpsqlstr
    
    If msqlstrprint <> "" Then
        rsprint.CursorLocation = adUseClient
        rsprint.Open "Select " + msqlstrprint + " " + mpsqlstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    End If
    rsdoc.MoveFirst
    If rsdoc.EOF = False Then
        rsdoc.MoveFirst
        Do Until rsdoc.EOF
            If rsdoc.Fields("ControlType") = "T" And rsdoc.Fields("OnPage") <> 3 Then
                mNo = mNo + 1
                Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc.Fields("Caption"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
            End If
            If rsdoc.Fields("ControlType") = "E" And rsdoc.Fields("OnPage") <> 3 Then
                If InStr(1, rsdoc.Fields("Equation"), "~") <> 0 Then
                    If rsprint.EOF = False Then
                        mNo = mNo + 1
                        'Changed By Jignesh 25-03-2010 set first page, last page
                        'Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                        If rsdoc!OnPage = 2 And lastpage = True Then
                            Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                        ElseIf rsdoc!OnPage = 1 And firstpage = True Then
                            Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                        Else
                            Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                        End If
                    End If
                Else
                    mNo = mNo + 1
                    'Changed By Jignesh 25-03-2010 set first page, last page
                    'Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mno))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                    If rsdoc!OnPage = 2 And lastpage = True Then
                        Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                    ElseIf rsdoc!OnPage = 1 And firstpage = True Then
                        Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                    ElseIf rsdoc!OnPage = 0 Then
                        Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                    End If
                End If
            End If
            If rsdoc.Fields("ControlType") = "B" And rsdoc.Fields("OnPage") <> 3 Then
                Call printbox(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"))
            End If
            If rsdoc.Fields("ControlType") = "L" And rsdoc.Fields("OnPage") <> 3 Then
                If rsdoc.Fields("x1") = rsdoc.Fields("x2") Then
                    'Vertical Line
                    Call printline(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, 15, rsdoc.Fields("y2"), rsdoc.Fields("ControlType"))
               ElseIf rsdoc.Fields("y1") = rsdoc.Fields("y2") Then
                    'Horizontal Line
                    Call printline(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, 15, rsdoc.Fields("x2"), rsdoc.Fields("ControlType"))
               End If
            End If
            If rsdoc.Fields("ControlType") = "P" Then
                If rsdoc.Fields("Caption") <> "" Then Call printpicture(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("Caption"), App.Path, rsdoc.Fields("cond"))
            End If
            rsdoc.MoveNext
        Loop
    End If
    If msqlstrprint <> "" Then rsprint.Close
End Function

Public Function printdocbody(rsdoc As ADODB.Recordset, mpsqlstr As String, mpbodytop As Integer, mpbodybottom As Integer, mtop As Integer, mTopMargin As Integer, mLeftMargin As Integer)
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
    Dim mNo As Integer
    Call docprintfield(rsdoc)
    If msqlstrprint <> "" Then
        rsprint.CursorLocation = adUseClient
        rsprint.Open "select " + msqlstrprint + " " + mpsqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    rsdoc.MoveFirst
    If rsdoc.EOF = False Then
        Do Until rsdoc.EOF
            blanktext = False
            mxno = mxno + 1
            mtopbodynew = 0
            mbodylinetop = rsdoc.Fields("Y1")
            If rsdoc.Fields("ControlType") = "T" And rsdoc.Fields("OnPage") <> 3 Then
                Call printstr(rsdoc.Fields("X1") + mLeftMargin, mpbodytop + (rsdoc.Fields("Y1") - mpbodytop) + mtop + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc.Fields("caption"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                columntotal(mX) = columntotal(mX) + Val(rsdoc.Fields("caption"))
            End If
            If rsdoc.Fields("ControlType") = "E" And rsdoc.Fields("OnPage") <> 3 Then
                If InStr(1, rsdoc.Fields("Equation"), "~") = 0 Then
                    mNo = mNo + 1
                    If rsprint.EOF = False Then
                        Call printstr(rsdoc.Fields("X1") + mLeftMargin, mpbodytop + (rsdoc.Fields("Y1") - mpbodytop) + mtop + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                        'Changed on 23-03-2011
                        columntotal(mxno) = columntotal(mxno) + Val(rsprint.Fields("ts" + Trim(Str(mNo))))
                        'columntotal(mxno) = columntotal(mxno) + Val(rsprint.Fields("ts" + Trim(Str(mxno))))
                    Else
                        blanktext = True
                    End If
                Else
                
                    Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, mpbodytop + (rsdoc.Fields("Y1") - mpbodytop) + mtop + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                End If
            End If
            If rsdoc("ControlType") = "B" And rsdoc("OnPage") <> 3 Then
                Call printbox(rsdoc.Fields("Y1") + mTopMargin, rsdoc("X1") + mLeftMargin, rsdoc("Height"), rsdoc("Width"))
            End If
            If rsdoc("ControlType") = "LNV" And rsdoc("OnPage") <> 3 Then
                Call printline(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("ControlType"))
            End If
            If rsdoc("ControlType") = "LNH" And rsdoc("OnPage") <> 3 Then
                Call printline(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("ControlType"))
            End If
            If rsdoc.Fields("ControlType") = "PIC" Then
                If rsdoc.Fields("fldcaption") <> "" Then
                    msqlstr = "select " + rsdoc("fldcaption") + " as printstr " + mpsqlstr
                    Dim rsprintx As New ADODB.Recordset
                    rsprintx.CursorLocation = adUseClient
                    rsprintx.Open msqlstr, CnnDatabase, adOpenKeyset, adLockPessimistic
                    If rsprintx.EOF = False Then
                        Call printpicture(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsprintx.Fields("printstr"), rsdoc.Fields("fldcaption"), rsdoc.Fields("cond"))
                    End If
                    rsprintx.Close
                Else
                    Call printpicture(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("Equation"), rsdoc.Fields("fldcaption"), rsdoc.Fields("cond"))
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

Public Function printdocfooter(rsdoc As ADODB.Recordset, mpsqlstr As String, mTopMargin As Integer, mLeftMargin As Integer)
    Dim rsprint As New ADODB.Recordset
    Dim mprintsql As String
    Dim msqlstr As String
    Dim mcurrentx As Integer
    Dim mcurrenty As Integer
    Dim mNo As Integer
    Call docprintfield(rsdoc)
    If msqlstrprint <> "" Then
        rsprint.CursorLocation = adUseClient
        rsprint.Open "select " + msqlstrprint + " " + mpsqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    rsdoc.MoveFirst
    If rsdoc.EOF = False Then
        rsdoc.MoveFirst
        Do Until rsdoc.EOF
            If rsdoc("ControlType") = "T" And rsdoc("OnPage") <> 3 Then
                Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc.Fields("caption"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
            End If
            If rsdoc.Fields("ControlType") = "TXT" And rsdoc.Fields("OnPage") <> 3 Then
                If Mid(rsdoc.Fields("Equation"), 1, 1) <> "~" Then
                    mNo = mNo + 1
                    If rsprint.EOF = False Then
                        If rsdoc.Fields("fldprint") = "A" Then
                            Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                        ElseIf rsdoc.Fields("fldprint") = "L" And lastpage = True Then
                            Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                        ElseIf rsdoc.Fields("fldprint") = "F" And firstpage = True Then
                            Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mNo))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                        End If
                    End If
                Else
                    If rsdoc!OnPage = 2 And lastpage = True Then
                        Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                    ElseIf rsdoc!OnPage = 1 And firstpage = True Then
                        Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                    Else
                        Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                    End If
                End If
            End If
            If rsdoc("ControlType") = "B" And rsdoc("OnPage") <> 3 Then
                Printer.DrawMode = 10
                Call printbox(rsdoc("Y1") + mTopMargin, rsdoc("X1") + mLeftMargin, rsdoc("Height"), rsdoc("Width"))
            End If
            If rsdoc("ControlType") = "LNV" And rsdoc("OnPage") <> 3 Then
                Call printline(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("ControlType"))
            End If
            If rsdoc("ControlType") = "LNH" And rsdoc("OnPage") <> 3 Then
                Call printline(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("ControlType"))
            End If
            If rsdoc.Fields("ControlType") = "PIC" Then
                If rsdoc.Fields("fldcaption") <> "" Then
                    msqlstr = "select " + rsdoc("fldcaption") + " as printstr " + mpsqlstr
                    Dim rsprintx As New ADODB.Recordset
                    rsprintx.CursorLocation = adUseClient
                    rsprintx.Open msqlstr, CnnDatabase, adOpenKeyset, adLockPessimistic
                    If rsprintx.EOF = False Then
                        Call printpicture(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsprintx.Fields("printstr"), rsdoc.Fields("fldcaption"), rsdoc.Fields("cond"))
                    End If
                    rsprintx.Close
                Else
                    Call printpicture(rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Height"), rsdoc.Fields("width"), rsdoc.Fields("Equation"), rsdoc.Fields("fldcaption"), rsdoc.Fields("cond"))
                End If
            End If
            rsdoc.MoveNext
        Loop
    End If
    If msqlstrprint <> "" Then rsprint.Close
End Function

Public Function printfunction(ByVal mdatafield As String, mtext As String, mX As Integer, my As Integer, mHeight As Integer, mWidth As Integer, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As Integer, mnumeric As String, mdec As Integer, msqlstr As String, mcondition As String)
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
    Dim rsFind As New ADODB.Recordset
    Dim mstartrange As Integer
    Dim mhash As String
    Dim mendrange As Integer
    If InStr(1, mdatafield, "{") <> 0 Then
       mfunc = Mid(mdatafield, 2, InStr(2, mdatafield, "{") - 2)
    Else
       Exit Function
    End If
    Dim rsfunc As New ADODB.Recordset
    Select Case UCase(Mid(mfunc, 2))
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
                Printer.CurrentX = mX
            ElseIf malign = 2 Then
                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext))
            End If
            Printer.Print mtext
        Case "COLVAL"
            '~ColVal{10}
            mcolno = Val(Mid(mdatafield, InStr(2, mdatafield, "{") + 1, InStr(2, mdatafield, "}") - 1))
            'printfunction = GridData.TextMatrix(mRow, mcolno)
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
            'mcolval = GridData.TextMatrix(mRow, mcolno)
            msql = "select " + mgetfld + " as getfield from " + mtable + " where " + mtargetfld + moperator + "'" + mcolval + "'"
            'rsfunc.Open msql, cnnfunc, adOpenKeyset, adLockPessimistic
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
                Printer.CurrentX = mX
            ElseIf malign = 2 Then
                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext))
            End If
            Printer.Print mtext
        Case "SERIALNUMBER"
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
                Printer.CurrentX = mX
            ElseIf malign = 2 Then
                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext))
            End If
            Printer.Print mtext
        Case "AMOUNTINWORDS"
            Dim rsamt As New ADODB.Recordset
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, "{") + 1, Len(mdatafield))
            mtargetfld = Mid(mdatafield, 1, InStr(2, mdatafield, "}") - 1)
            rsamt.CursorLocation = adUseClient
            rsamt.Open "select " + mtargetfld + " as printstr " + msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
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
                Printer.CurrentX = mX
            ElseIf malign = 2 Then
                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext))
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
                Printer.CurrentX = mX
            ElseIf malign = 2 Then
                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext))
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
            mHeight = Val(Mid(mdatafield, 1, InStr(1, mdatafield, "}") - 1))
            rsFind.CursorLocation = adUseClient
            rsFind.Open "select " + msourcefld + " as sourcefield " + msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
            If rsFind.EOF = False Then
                If IsNull(rsFind.Fields("sourcefield")) = True Then
                    Exit Function
                End If
                msourcefld = rsFind.Fields("sourcefield")
                rsFind.Close
                msql = Replace(UCase(msql), "PICKFIELD", "'" + msourcefld + "'")
                rsFind.CursorLocation = adUseClient
                rsFind.Open msql, CnnDatabase, adOpenStatic, adLockReadOnly
                If rsFind.EOF = False Then
                    rsFind.MoveFirst
                    Do Until rsFind.EOF
                        mtext = rsFind.Fields("printstr")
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
                            Printer.CurrentX = mX
                        ElseIf malign = 2 Then
                            Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext) / 2)
                        ElseIf malign = 1 Then
                            Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext))
                        End If
                        Printer.Print mtext
                        my = my + mHeight
                        rsFind.MoveNext
                    Loop
                End If
                rsFind.Close
            Else
                rsFind.Close
            End If
        Case "SRNO"
            '~SRNO{1,50,2,250}
            Dim mstartno As Integer
            Dim mendno As Integer
            Dim mSno As Integer
            mstartno = Val(Mid(mdatafield, InStr(1, mdatafield, "{") + 1, InStr(1, mdatafield, ",") - InStr(1, mdatafield, "{") - 1))
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mendno = Val(Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1))
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mSno = Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1)
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mHeight = Mid(mdatafield, 1, InStr(1, mdatafield, "}") - 1)
            Do While mstartno <> mendno + 1
                Printer.CurrentY = my
                Printer.Font = mfont
                Printer.FontSize = mfontsize
                Printer.FontBold = mbold
                Printer.FontItalic = mitalic
                Printer.FontUnderline = munderline
                mtext = Trim(Str(mstartno))
                If malign = 0 Then
                    Printer.CurrentX = mX
                ElseIf malign = 2 Then
                    Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext) / 2)
                ElseIf malign = 1 Then
                    Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext))
                End If
                Printer.Print mtext
                my = my + mHeight
                mstartno = mstartno + mSno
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
            mHeight = Val(Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1))
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mstartrange = Val(Mid(mdatafield, 1, InStr(1, mdatafield, ",") - 1))
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, ",") + 1, Len(mdatafield))
            mendrange = Val(Mid(mdatafield, 1, InStr(1, mdatafield, "}") - 1))
            rsFind.CursorLocation = adUseClient
            rsFind.Open "select " + msourcefld + " as sourcefield " + msqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
            If rsFind.EOF = False Then
                If IsNull(rsFind.Fields("sourcefield")) = True Then Exit Function
                msourcefld = rsFind.Fields("sourcefield")
                rsFind.Close
                msql = Replace(UCase(msql), "PICKFIELD", "'" + msourcefld + "'")
                rsFind.CursorLocation = adUseClient
                rsFind.Open msql, CnnDatabase, adOpenStatic, adLockReadOnly
                If rsFind.EOF = False Then
                    mpos = 0
                    rsFind.MoveFirst
                    Do Until rsFind.EOF
                        mtext = rsFind.Fields("printstr")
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
                                Printer.CurrentX = mX
                            ElseIf malign = 2 Then
                                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext) / 2)
                            ElseIf malign = 1 Then
                                Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext))
                            End If
                            Printer.Print mtext
                            my = my + mHeight
                        End If
                        rsFind.MoveNext
                    Loop
                End If
                rsFind.Close
            Else
                rsFind.Close
            End If
    End Select
End Function

Public Function docprintfield(ByVal rsdocprint As ADODB.Recordset)
    Dim mNo As Integer
    msqlstrprint = ""
    If rsdocprint.RecordCount > 0 Then
        rsdocprint.MoveFirst
        Do Until rsdocprint.EOF
            'If rsdocprint.Fields("ControlType") = "E" And Mid(rsdocprint.Fields("Equation"), 1, 1) <> "~" Then
            If rsdocprint.Fields("ControlType") = "E" And InStr(1, rsdocprint.Fields("Equation"), "~") = 0 Then
                mNo = mNo + 1
                If Trim(rsdocprint.Fields("cond")) = "" Then
                    msqlstrprint = msqlstrprint + rsdocprint.Fields("Equation") + " as ts" + Trim(Str(mNo)) + ","
                Else
                    If rsdocprint.Fields("FldType") = "S" Then
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then " + rsdocprint.Fields("Equation") + " else 0 end )" + " as ts" + Trim(Str(mNo)) + ","
                    Else
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then " + rsdocprint.Fields("Equation") + " else '' end )" + " as ts" + Trim(Str(mNo)) + ","
                    End If
                End If
            'New Part add
            ElseIf rsdocprint.Fields("ControlType") = "T" And InStr(1, rsdocprint.Fields("Equation"), "~") = 0 Then
                mNo = mNo + 1
                If Trim(rsdocprint.Fields("cond")) = "" Then
                    msqlstrprint = msqlstrprint + "'" + rsdocprint.Fields("Caption") + "' as ts" + Trim(Str(mNo)) + ","
                Else
                    If rsdocprint.Fields("FldType") = "S" Then
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then '" + rsdocprint.Fields("Caption") + "' else '' end )" + " as ts" + Trim(Str(mNo)) + ","
                    Else
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then '" + rsdocprint.Fields("Caption") + "' else '' end )" + " as ts" + Trim(Str(mNo)) + ","
                    End If
                End If
            ElseIf InStr(1, rsdocprint.Fields("Equation"), "~") <> 0 Then
                mNo = mNo + 1
                'If InStr(1, rsdocprint.Fields("Equation"), "~") <> 0 Then msqlstrprint = msqlstrprint + "'' as ts" + Trim(Str(mno)) + ","
                msqlstrprint = msqlstrprint + "'~F' as ts" + Trim(Str(mNo)) + ","
            End If
            rsdocprint.MoveNext
        Loop
    End If
    If msqlstrprint <> "" Then msqlstrprint = Mid(msqlstrprint, 1, Len(msqlstrprint) - 1)
    'transferintextfile msqlstrprint
End Function

Public Function printtxt(mX As Integer, my As Integer, mHeight As Integer, mWidth As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As Integer, mnumeric As String, mdec As Integer)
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
        Printer.CurrentX = mX
    ElseIf malign = 2 Then
        Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext) / 2)
    ElseIf malign = 1 Then
        Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext))
    End If
    Printer.Print mtext
End Function

Public Function printstr(mX As Integer, my As Integer, mHeight As Integer, mWidth As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As Boolean, mitalic As Boolean, munderline As Boolean, malign As Integer, mnumeric As String, mdec As Integer, mwordwrap As Boolean)
    If mtext = "" Then Exit Function
    Dim mhash As String
    Dim mtextheight As Integer
    mtopbodynew = 0
    Printer.CurrentY = my
    Printer.Font = mfont
    Printer.FontSize = mfontsize
    Printer.FontBold = IIf(mbold = True, True, False)
    Printer.FontItalic = IIf(mitalic = True, True, False)
    Printer.FontUnderline = IIf(munderline = True, True, False)
    If mnumeric = "S" Then
        mhash = Replace(Space(12), " ", "#")
        mhash = mhash + "0"
        If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
        mtext = Format(Val(mtext), mhash)
    End If
    If malign = 0 Then
        Printer.CurrentX = mX
    ElseIf malign = 2 Then
        Printer.CurrentX = mX + ((mWidth - Printer.TextWidth(mtext)) / 2)
    ElseIf malign = 1 Then
        Printer.CurrentX = mX + (mWidth - Printer.TextWidth(mtext)) - 50
    End If
    mX = Printer.CurrentX
    If mwordwrap = False Then
        Printer.Print mtext
        mtopbodynew = mHeight
    Else
        If Printer.TextWidth(mtext) > mWidth Then
            Dim mStr As String
            Dim mStr1 As String
            Dim mline As String
            Dim mpos As Integer
            Dim mx1 As Integer
            mStr = mtext
            mLen = Len(mtext)
            mWidth = mWidth
            mline = ""
            Do While mLen <> 0
                mpos = InStr(1, mStr, " ")
                mx1 = InStr(1, mStr, Chr(13))
                If mpos <> 0 Then
                    mStr1 = Mid(mStr, 1, mpos)
                Else
                    mpos = Len(mStr)
                    mStr1 = Mid(mStr, 1, mpos)
                End If
                If mx1 = 0 And mpos = 0 Then mLen = 0
                If (Printer.TextWidth(mline) + Printer.TextWidth(mStr1)) > mWidth Then
                    Printer.CurrentX = mX
                    Printer.Print mline
                    mbodynarrheight = mbodynarrheight + 250
                    mtopbodynew = mtopbodynew + 250
                    mline = ""
                End If
                mline = mline + mStr1
                If (mLen - Len(mStr1)) <> 0 Then
                    mStr = Mid(mStr, mpos + 1, Len(mStr))
                End If
                If mLen = 0 Then
                    Printer.CurrentX = mX
                    Printer.Print mline
                    mbodynarrheight = mbodynarrheight + 250
                    mtopbodynew = mtopbodynew + 250
                End If
            Loop
        Else
            Printer.Print mtext
            mtopbodynew = mHeight
        End If
    End If
End Function

Private Function printtxw(mX As Integer, my As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String)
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
            Printer.CurrentX = mX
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

Public Function printnum(mX As Integer, my As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As String, mlength As Integer, mdec As Integer)
    Dim mhash As String
    mhash = Replace(Space(mlength), " ", "#")
    mhash = mhash + "0."
    mhash = mhash + Replace(Space(mdec), " ", "0")
    Printer.CurrentX = mX
    If malign = "R" Then
        Printer.CurrentX = mX
    '          Printer.CurrentX = (Printer.ScaleWidth - Printer.TextWidth(Format(mtext, mhash)))
        Printer.CurrentX = mX - Printer.TextWidth(Format(mtext, mhash))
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

Public Function printbox(mtop As Integer, mleft As Integer, mHeight As Integer, mWidth As Integer)
    'Printer.Line (mleft, mtop)-(mwidth, mheight), , B
    Printer.Line (mleft, mtop)-(mleft + mWidth, mtop + mHeight), , B
    'Printer.Line (Text1.Left, Text1.Top)-(Text1.Left + Text1.Width, Text1.Top + Text1.Height), , B
End Function

Public Function printline(mtop As Integer, mleft As Integer, mHeight As Integer, mWidth As Integer, mfldtype As String)
    Printer.Line (mleft, mtop)-(mleft + mWidth, mtop + mHeight), , B
End Function
Public Function printpicture(mtop As Integer, mleft As Integer, mHeight As Integer, mWidth As Integer, mfldtext As String, mdatapath As String, mfldcond As String)
    On Error Resume Next
    FrmDesktop.ImagePicture.Picture = LoadPicture(mdatapath + "\" + mfldtext)
    Printer.PaintPicture FrmDesktop.ImagePicture.Picture, mleft, mtop, mWidth, mHeight
    FrmDesktop.Hide
End Function

Public Function amountinwords(ByVal mxyz As String, ByVal mAmt As Currency)
    mword = ""
    If mAmt > 999999.99 And mAmt < 10000000 Then
        '10,50,250
        mamt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mhead + " Lac"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 3, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 5, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 6, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For Lacs.
    If mAmt > 99999.99 And mAmt < 1000000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mhead + " Lac"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 2, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 4, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 5, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 99,999 Thousand.
    If mAmt > 9999.99 And mAmt < 100000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 3, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 4, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 9,999 Thousand.
    If mAmt > 999.99 And mAmt < 10000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead + " Thousand"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 2, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 3, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 999 Hundred
    If mAmt > 99.99 And mAmt < 1000 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead + " Hundred"
            mamt1 = ""
        End If
        mamt1 = Mid(Trim(Str(mAmt)), 2, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead
            mamt1 = ""
        End If
    End If
    
    ' Amount Calculate For 99
    If mAmt > 9.99 And mAmt < 100 Then
        mamt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mamt1) <> 0 Then
            Call mword1(Val(mamt1))
            mword = mword + " " + mhead
            mamt1 = ""
        End If
    End If
    amountinwords = mword + " Only."
End Function

Public Function mword1(mX As Integer)
    If mX = 1 Then mhead = "One"
    If mX = 2 Then mhead = "Two"
    If mX = 3 Then mhead = "Three"
    If mX = 4 Then mhead = "Four"
    If mX = 5 Then mhead = "Five"
    If mX = 6 Then mhead = "Six"
    If mX = 7 Then mhead = "Seven"
    If mX = 8 Then mhead = "Eight"
    If mX = 9 Then mhead = "Nine"
    If mX = 10 Then mhead = "Ten"
    If mX = 11 Then mhead = "Eleven"
    If mX = 12 Then mhead = "Twelve"
    If mX = 13 Then mhead = "Thirteen"
    If mX = 14 Then mhead = "Fourteen"
    If mX = 15 Then mhead = "Fifteen"
    If mX = 16 Then mhead = "Sixteen"
    If mX = 17 Then mhead = "Seventeen"
    If mX = 18 Then mhead = "Eighteen"
    If mX = 19 Then mhead = "Ninteen"
    If mX = 20 Then mhead = "Twenty"
    If mX = 21 Then mhead = "Twentyone"
    If mX = 22 Then mhead = "Twentytwo"
    If mX = 23 Then mhead = "Twentythree"
    If mX = 24 Then mhead = "Twentyfour"
    If mX = 25 Then mhead = "Twentyfive"
    If mX = 26 Then mhead = "Twentysix"
    If mX = 27 Then mhead = "Twentyseven"
    If mX = 28 Then mhead = "Twentyeight"
    If mX = 29 Then mhead = "Twentynine"
    If mX = 30 Then mhead = "Thirty"
    If mX = 31 Then mhead = "Thirtyone"
    If mX = 32 Then mhead = "Thirtytwo"
    If mX = 33 Then mhead = "Thirtythree"
    If mX = 34 Then mhead = "Thirtyfour"
    If mX = 35 Then mhead = "Thirtyfive"
    If mX = 36 Then mhead = "Thirtysix"
    If mX = 37 Then mhead = "Thirtyseven"
    If mX = 38 Then mhead = "Thirtyeight"
    If mX = 39 Then mhead = "Thirtynine"
    If mX = 40 Then mhead = "Forty"
    If mX = 41 Then mhead = "Fortyone"
    If mX = 42 Then mhead = "Fortytwo"
    If mX = 43 Then mhead = "Fortythree"
    If mX = 44 Then mhead = "Fortyfour"
    If mX = 45 Then mhead = "Fortyfive"
    If mX = 46 Then mhead = "Fortysix"
    If mX = 47 Then mhead = "Fortyseven"
    If mX = 48 Then mhead = "Fortyeight"
    If mX = 49 Then mhead = "Fortynine"
    If mX = 50 Then mhead = "Fifty"
    If mX = 51 Then mhead = "Fiftyone"
    If mX = 52 Then mhead = "Fiftytwo"
    If mX = 53 Then mhead = "Fiftythree"
    If mX = 54 Then mhead = "Fiftyfour"
    If mX = 55 Then mhead = "Fiftyfive"
    If mX = 56 Then mhead = "Fiftysix"
    If mX = 57 Then mhead = "Fiftyseven"
    If mX = 58 Then mhead = "Fiftyeight"
    If mX = 59 Then mhead = "Fiftynine"
    If mX = 60 Then mhead = "Sixty"
    If mX = 61 Then mhead = "Sixtyone"
    If mX = 62 Then mhead = "Sixtytwo"
    If mX = 63 Then mhead = "Sixtythree"
    If mX = 64 Then mhead = "Sixtyfour"
    If mX = 65 Then mhead = "Sixtyfive"
    If mX = 66 Then mhead = "Sixtysix"
    If mX = 67 Then mhead = "Sixtyseven"
    If mX = 68 Then mhead = "Sixtyeight"
    If mX = 69 Then mhead = "Sixtynine"
    If mX = 70 Then mhead = "Seventy"
    If mX = 71 Then mhead = "Seventyone"
    If mX = 72 Then mhead = "Seventytwo"
    If mX = 73 Then mhead = "Seventythree"
    If mX = 74 Then mhead = "Seventyfour"
    If mX = 75 Then mhead = "Seventyfive"
    If mX = 76 Then mhead = "Seventysix"
    If mX = 77 Then mhead = "Seventyseven"
    If mX = 78 Then mhead = "Seventyeight"
    If mX = 79 Then mhead = "Seventynine"
    If mX = 80 Then mhead = "Eighty"
    If mX = 81 Then mhead = "Eightyone"
    If mX = 82 Then mhead = "Eightytwo"
    If mX = 83 Then mhead = "Eightythree"
    If mX = 84 Then mhead = "Eightyfour"
    If mX = 85 Then mhead = "Eightyfive"
    If mX = 86 Then mhead = "Eightysix"
    If mX = 87 Then mhead = "Eightyseven"
    If mX = 88 Then mhead = "Eightyeight"
    If mX = 89 Then mhead = "Eightynine"
    If mX = 90 Then mhead = "Ninety"
    If mX = 91 Then mhead = "Ninetyone"
    If mX = 92 Then mhead = "Ninetytwo"
    If mX = 93 Then mhead = "Ninetythree"
    If mX = 94 Then mhead = "Ninetyfour"
    If mX = 95 Then mhead = "Ninetyfive"
    If mX = 96 Then mhead = "Ninetysix"
    If mX = 97 Then mhead = "Ninetyseven"
    If mX = 98 Then mhead = "Ninetyeight"
    If mX = 99 Then mhead = "Ninetynine"
    If mX = 100 Then mhead = "Hundred"
End Function

Public Function CenterMe(mForm As Form)
    Dim mHeight As Integer, mWidth As Integer
    mHeight = frmmain.StatusBar1.Top
    mWidth = frmmain.Width
    mForm.Top = ((mHeight - mForm.Height) / 2)
    mForm.Left = ((mWidth - mForm.Width) / 2)
End Function
