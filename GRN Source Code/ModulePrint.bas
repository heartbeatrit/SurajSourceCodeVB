Attribute VB_Name = "ModulePrint"
Option Explicit
    Public SerialNo As Integer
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
    Dim mAmt1 As String
    Dim mhead As String
    Public gorderby As String
    Dim mtopbodynew As Integer
    Public rsshortkey As New ADODB.Recordset
    Public mTopBody As Integer
    Public mprintpage As Integer
    Public firstpage As Boolean
    Public lastpage As Boolean
    Public multiplepage As Boolean
    Public pageno As Integer
    Public blanktext As Boolean
    Dim mx As Integer, mRow As Integer, mCol As Integer, mLen As Integer

Public Function PrintDocHeader(rsDoc As ADODB.Recordset, mpsqlstr As String, mTopMargin As Integer, mLeftMargin As Integer)
    'Justfy  1=Right 0=Left
    Dim rsprint As New ADODB.Recordset
    Dim mprintsql As String
    Dim msqlstr As String
    Dim mno As Integer
    Call docprintfield(rsDoc)
    'transferintextfile "select " + msqlstrprint + " " + mpsqlstr
    
    If msqlstrprint <> "" Then
        rsprint.CursorLocation = adUseClient
        rsprint.Open "select " + msqlstrprint + " " + mpsqlstr, CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
    End If
    rsDoc.MoveFirst
    If rsDoc.EOF = False Then
        rsDoc.MoveFirst
        Do Until rsDoc.EOF
            If rsDoc.Fields("ControlType") = "T" And rsDoc.Fields("OnPage") <> 3 Then
                mno = mno + 1
                Call printstr(rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsDoc.Fields("Caption"), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), rsDoc.Fields("Wordwraps"))
            End If
            If rsDoc.Fields("ControlType") = "E" And rsDoc.Fields("OnPage") <> 3 Then
                If InStr(1, rsDoc.Fields("Equation"), "~") <> 0 Then
                    If rsprint.EOF = False Then
                        mno = mno + 1
                        'Changed By Jignesh 25-03-2010 set first page, last page
                        'Call printfunction(rsdoc.Fields("Equation"), "", rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), mpsqlstr, rsdoc.Fields("cond"))
                        If rsDoc!OnPage = 2 And lastpage = True Then
                            Call printfunction(rsDoc.Fields("Equation"), "", rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), mpsqlstr, rsDoc.Fields("cond"))
                        ElseIf rsDoc!OnPage = 1 And firstpage = True Then
                            Call printfunction(rsDoc.Fields("Equation"), "", rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), mpsqlstr, rsDoc.Fields("cond"))
                        Else
                            Call printfunction(rsDoc.Fields("Equation"), "", rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), mpsqlstr, rsDoc.Fields("cond"))
                        End If
                    End If
                Else
                    mno = mno + 1
                
                    'Changed By Jignesh 25-03-2010 set first page, last page
                    'Call printstr(rsdoc.Fields("X1") + mLeftMargin, rsdoc.Fields("Y1") + mTopMargin, rsdoc.Fields("Height"), rsdoc("Width"), rsprint.Fields("ts" + Trim(Str(mno))), rsdoc("Fontname"), rsdoc.Fields("FontSize"), rsdoc("FontBold"), rsdoc.Fields("FontItalics"), rsdoc.Fields("FontUnderLine"), rsdoc.Fields("Justify"), rsdoc.Fields("FldType"), rsdoc.Fields("Decs"), rsdoc.Fields("Wordwraps"))
                    If rsDoc!OnPage = 2 And lastpage = True Then
                        Call printstr(rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsprint.Fields("ts" + Trim(Str(mno))), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), rsDoc.Fields("Wordwraps"))
                    ElseIf rsDoc!OnPage = 1 And firstpage = True Then
                        Call printstr(rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsprint.Fields("ts" + Trim(Str(mno))), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), rsDoc.Fields("Wordwraps"))
                    ElseIf rsDoc!OnPage = 0 Then
                        
                        Call printstr(rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsprint.Fields("ts" + Trim(Str(mno))), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), rsDoc.Fields("Wordwraps"))
                    End If
                End If
            End If
            If rsDoc.Fields("ControlType") = "B" And rsDoc.Fields("OnPage") <> 3 Then
                Call printbox(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Height"), rsDoc.Fields("width"))
            End If
            If rsDoc.Fields("ControlType") = "L" And rsDoc.Fields("OnPage") <> 3 Then
                If rsDoc.Fields("x1") = rsDoc.Fields("x2") Then
                    'Vertical Line
                    Call printline(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, 15, rsDoc.Fields("y2"), rsDoc.Fields("ControlType"))
               ElseIf rsDoc.Fields("y1") = rsDoc.Fields("y2") Then
                    'Horizontal Line
                    Call printline(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, 15, rsDoc.Fields("x2"), rsDoc.Fields("ControlType"))
               End If
            End If
            If rsDoc.Fields("ControlType") = "P" Then
                If rsDoc.Fields("Caption") <> "" Then Call printpicture(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Height"), rsDoc.Fields("width"), rsDoc.Fields("Caption"), App.Path, rsDoc.Fields("cond"))
            End If
            rsDoc.MoveNext
        Loop
    End If
    If msqlstrprint <> "" Then rsprint.Close
End Function

Public Function printdocbody(rsDoc As ADODB.Recordset, mpsqlstr As String, mpbodytop As Integer, mpbodybottom As Integer, mTop As Integer, mTopMargin As Integer, mLeftMargin As Integer)
    printbody = True
    Dim rsprint As New ADODB.Recordset
    Dim mprintsql As String
    Dim msqlstr1 As String
    Dim msqlstr As String
    Dim mxno As Integer
    mtopbodynew = 0
    mTopBody = 0
    mxno = 0
    mbodynarrheight = 0
    
    Dim mno As Integer
    Call docprintfield(rsDoc)
    If msqlstrprint <> "" Then
        rsprint.CursorLocation = adUseClient
        rsprint.Open "select " + msqlstrprint + " " + mpsqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    rsDoc.MoveFirst
    If rsDoc.EOF = False Then
        Do Until rsDoc.EOF
            blanktext = False
            mxno = mxno + 1
            mtopbodynew = 0
            mbodylinetop = rsDoc.Fields("Y1")
            If rsDoc.Fields("ControlType") = "T" And rsDoc.Fields("OnPage") <> 3 Then
                Call printstr(rsDoc.Fields("X1") + mLeftMargin, mpbodytop + (rsDoc.Fields("Y1") - mpbodytop) + mTop + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsDoc.Fields("Fldcaption"), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), rsDoc.Fields("Wordwraps"))
                columntotal(mx) = columntotal(mx) + Val(rsDoc.Fields("Fldcaption"))
            End If
            If rsDoc.Fields("ControlType") = "E" And rsDoc.Fields("OnPage") <> 3 Then
                If InStr(1, rsDoc.Fields("Equation"), "~") = 0 Then
                    mno = mno + 1
                    If rsprint.EOF = False Then
                        Call printstr(rsDoc.Fields("X1") + mLeftMargin, mpbodytop + (rsDoc.Fields("Y1") - mpbodytop) + mTop + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsprint.Fields("ts" + Trim(Str(mno))), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), rsDoc.Fields("Wordwraps"))
                        'Changed on 23-03-2011
                        columntotal(mxno) = columntotal(mxno) + Val(rsprint.Fields("ts" + Trim(Str(mno))))
                        'columntotal(mxno) = columntotal(mxno) + Val(rsprint.Fields("ts" + Trim(Str(mxno))))
                    Else
                        blanktext = True
                    End If
                Else
                
                    Call printfunction(rsDoc.Fields("Equation"), "", rsDoc.Fields("X1") + mLeftMargin, mpbodytop + (rsDoc.Fields("Y1") - mpbodytop) + mTop + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), mpsqlstr, rsDoc.Fields("cond"))
                End If
            End If
            If rsDoc("ControlType") = "B" And rsDoc("OnPage") <> 3 Then
                Call printbox(rsDoc.Fields("Y1") + mTopMargin, rsDoc("X1") + mLeftMargin, rsDoc("Height"), rsDoc("Width"))
            End If
            If rsDoc("ControlType") = "LNV" And rsDoc("OnPage") <> 3 Then
                Call printline(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Height"), rsDoc.Fields("width"), rsDoc.Fields("ControlType"))
            End If
            If rsDoc("ControlType") = "LNH" And rsDoc("OnPage") <> 3 Then
                Call printline(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Height"), rsDoc.Fields("width"), rsDoc.Fields("ControlType"))
            End If
            If rsDoc.Fields("ControlType") = "PIC" Then
                If rsDoc.Fields("fldcaption") <> "" Then
                    msqlstr = "select " + rsDoc("fldcaption") + " as printstr " + mpsqlstr
                    Dim rsprintx As New ADODB.Recordset
                    rsprintx.CursorLocation = adUseClient
                    rsprintx.Open msqlstr, CnnDatabase, adOpenKeyset, adLockPessimistic
                    If rsprintx.EOF = False Then
                        Call printpicture(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Height"), rsDoc.Fields("width"), rsprintx.Fields("printstr"), rsDoc.Fields("fldcaption"), rsDoc.Fields("cond"))
                    End If
                    rsprintx.Close
                Else
                    Call printpicture(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Height"), rsDoc.Fields("width"), rsDoc.Fields("Equation"), rsDoc.Fields("fldcaption"), rsDoc.Fields("cond"))
                End If
            End If
            mtopbodynew = mtopbodynew + (mtopbodynew)
            If mtopbodynew > mTopBody Then
                mTopBody = mtopbodynew
            End If
            rsDoc.MoveNext
        Loop
        rsDoc.MoveFirst
    End If
    printbody = False
    If msqlstrprint <> "" Then rsprint.Close
End Function

Public Function printdocfooter(rsDoc As ADODB.Recordset, mpsqlstr As String, mTopMargin As Integer, mLeftMargin As Integer)
    Dim rsprint As New ADODB.Recordset
    Dim mprintsql As String
    Dim msqlstr As String
    Dim mcurrentx As Integer
    Dim mcurrenty As Integer
    Dim mno As Integer
    Call docprintfield(rsDoc)
    If msqlstrprint <> "" Then
        rsprint.CursorLocation = adUseClient
        rsprint.Open "select " + msqlstrprint + " " + mpsqlstr, CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    rsDoc.MoveFirst
    If rsDoc.EOF = False Then
        rsDoc.MoveFirst
        Do Until rsDoc.EOF
            If rsDoc("ControlType") = "T" And rsDoc("OnPage") <> 3 Then
                Call printstr(rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsDoc.Fields("caption"), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), rsDoc.Fields("Wordwraps"))
            End If
            If rsDoc.Fields("ControlType") = "TXT" And rsDoc.Fields("OnPage") <> 3 Then
                If Mid(rsDoc.Fields("Equation"), 1, 1) <> "~" Then
                    mno = mno + 1
                    If rsprint.EOF = False Then
                        If rsDoc.Fields("fldprint") = "A" Then
                            Call printstr(rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsprint.Fields("ts" + Trim(Str(mno))), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), rsDoc.Fields("Wordwraps"))
                        ElseIf rsDoc.Fields("fldprint") = "L" And lastpage = True Then
                            Call printstr(rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsprint.Fields("ts" + Trim(Str(mno))), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), rsDoc.Fields("Wordwraps"))
                        ElseIf rsDoc.Fields("fldprint") = "F" And firstpage = True Then
                            Call printstr(rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsprint.Fields("ts" + Trim(Str(mno))), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), rsDoc.Fields("Wordwraps"))
                        End If
                    End If
                Else
                    If rsDoc!OnPage = 2 And lastpage = True Then
                        Call printfunction(rsDoc.Fields("Equation"), "", rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), mpsqlstr, rsDoc.Fields("cond"))
                    ElseIf rsDoc!OnPage = 1 And firstpage = True Then
                        Call printfunction(rsDoc.Fields("Equation"), "", rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), mpsqlstr, rsDoc.Fields("cond"))
                    Else
                        Call printfunction(rsDoc.Fields("Equation"), "", rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("Height"), rsDoc("Width"), rsDoc("Fontname"), rsDoc.Fields("FontSize"), rsDoc("FontBold"), rsDoc.Fields("FontItalics"), rsDoc.Fields("FontUnderLine"), rsDoc.Fields("Justify"), rsDoc.Fields("FldType"), rsDoc.Fields("Decs"), mpsqlstr, rsDoc.Fields("cond"))
                    End If
                End If
            End If
            If rsDoc("ControlType") = "B" And rsDoc("OnPage") <> 3 Then
                Printer.DrawMode = 10
                Call printbox(rsDoc("Y1") + mTopMargin, rsDoc("X1") + mLeftMargin, rsDoc("Height"), rsDoc("Width"))
            End If
            If rsDoc("ControlType") = "LNV" And rsDoc("OnPage") <> 3 Then
                Call printline(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Height"), rsDoc.Fields("width"), rsDoc.Fields("ControlType"))
            End If
            If rsDoc("ControlType") = "LNH" And rsDoc("OnPage") <> 3 Then
                Call printline(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Height"), rsDoc.Fields("width"), rsDoc.Fields("ControlType"))
            End If
            If rsDoc.Fields("ControlType") = "PIC" Then
                If rsDoc.Fields("fldcaption") <> "" Then
                    msqlstr = "select " + rsDoc("fldcaption") + " as printstr " + mpsqlstr
                    Dim rsprintx As New ADODB.Recordset
                    rsprintx.CursorLocation = adUseClient
                    rsprintx.Open msqlstr, CnnDatabase, adOpenKeyset, adLockPessimistic
                    If rsprintx.EOF = False Then
                        Call printpicture(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Height"), rsDoc.Fields("width"), rsprintx.Fields("printstr"), rsDoc.Fields("fldcaption"), rsDoc.Fields("cond"))
                    End If
                    rsprintx.Close
                Else
                    Call printpicture(rsDoc.Fields("Y1") + mTopMargin, rsDoc.Fields("X1") + mLeftMargin, rsDoc.Fields("Height"), rsDoc.Fields("width"), rsDoc.Fields("Equation"), rsDoc.Fields("fldcaption"), rsDoc.Fields("cond"))
                End If
            End If
            rsDoc.MoveNext
        Loop
    End If
    If msqlstrprint <> "" Then rsprint.Close
End Function

Public Function printfunction(ByVal mdatafield As String, mtext As String, mx As Integer, my As Integer, mHeight As Integer, mWidth As Integer, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As Integer, mnumeric As String, mdec As Integer, msqlstr As String, mcondition As String)
    Dim mfunc As String
    Dim mtable As String
    Dim mgetfld As String
    Dim msourcefld As String
    Dim mtargetfld As String
    Dim mcolval As String
    Dim mPos As Integer
    Dim moperator As String
    Dim mcolno As Integer
    Dim mSQL As String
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
                Printer.CurrentX = mx
            ElseIf malign = 2 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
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
            mSQL = "select " + mgetfld + " as getfield from " + mtable + " where " + mtargetfld + moperator + "'" + mcolval + "'"
            'rsfunc.Open msql, cnnfunc, adOpenKeyset, adLockPessimistic
            If rsfunc.EOF = False Then
               printfunction = rsfunc("getfield")
            End If
            rsfunc.Close
        Case "SERIALNO"
            SerialNo = SerialNo + 1
            Printer.CurrentY = my
            Printer.Font = mfont
            Printer.FontSize = mfontsize
            Printer.FontBold = mbold
            Printer.FontItalic = mitalic
            Printer.FontUnderline = munderline
            mtext = Str(SerialNo)
            If mnumeric = "Y" Then
                mhash = Replace(Space(12), " ", "#")
                mhash = mhash + "0"
                If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                mtext = Format(Val(mtext), mhash)
            End If
            If malign = 0 Then
                Printer.CurrentX = mx
            ElseIf malign = 2 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
            End If
            Printer.Print mtext
        Case "SERIALNUMBER"
            SerialNo = SerialNo + 1
            Printer.CurrentY = my
            Printer.Font = mfont
            Printer.FontSize = mfontsize
            Printer.FontBold = mbold
            Printer.FontItalic = mitalic
            Printer.FontUnderline = munderline
            mtext = Str(SerialNo)
            If mnumeric = "Y" Then
                mhash = Replace(Space(12), " ", "#")
                mhash = mhash + "0"
                If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                mtext = Format(Val(mtext), mhash)
            End If
            If malign = 0 Then
                Printer.CurrentX = mx
            ElseIf malign = 2 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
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
                Printer.CurrentX = mx
            ElseIf malign = 2 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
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
            If mnumeric = "S" Then
                mhash = Replace(Space(12), " ", "#")
                mhash = mhash + "0"
                If mdec <> 0 Then mhash = mhash + "." + Replace(Space(mdec), " ", "0")
                mtext = Format(Val(mtext), mhash)
            End If
            If malign = 0 Then
                Printer.CurrentX = mx
            ElseIf malign = 2 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
            ElseIf malign = 1 Then
                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
            End If
            Printer.Print mtext
        Case "RECSET"
            'select name from colorseries where code='125252'                   mdatafld = Mid(mdatafield, 10, Len(mdatafield))
            '~RECSET{select name as printstr from colorseries where code=pickfield,workorder.name)
            mdatafield = Mid(mdatafield, InStr(1, mdatafield, "{") + 1, Len(mdatafield))
            mSQL = Mid(mdatafield, 1, InStr(1, mdatafield, "!") - 1)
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
                mSQL = Replace(UCase(mSQL), "PICKFIELD", "'" + msourcefld + "'")
                rsFind.CursorLocation = adUseClient
                rsFind.Open mSQL, CnnDatabase, adOpenStatic, adLockReadOnly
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
                            Printer.CurrentX = mx
                        ElseIf malign = 2 Then
                            Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
                        ElseIf malign = 1 Then
                            Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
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
                    Printer.CurrentX = mx
                ElseIf malign = 2 Then
                    Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
                ElseIf malign = 1 Then
                    Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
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
            mSQL = Mid(mdatafield, 1, InStr(1, mdatafield, "!") - 1)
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
                mSQL = Replace(UCase(mSQL), "PICKFIELD", "'" + msourcefld + "'")
                rsFind.CursorLocation = adUseClient
                rsFind.Open mSQL, CnnDatabase, adOpenStatic, adLockReadOnly
                If rsFind.EOF = False Then
                    mPos = 0
                    rsFind.MoveFirst
                    Do Until rsFind.EOF
                        mtext = rsFind.Fields("printstr")
                        mPos = mPos + 1
                        If mPos >= mstartrange And mPos <= mendrange Then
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
                                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
                            ElseIf malign = 1 Then
                                Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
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
    Dim mno As Integer
    msqlstrprint = ""
    If rsdocprint.RecordCount > 0 Then
        rsdocprint.MoveFirst
        Do Until rsdocprint.EOF
            'If rsdocprint.Fields("ControlType") = "E" And Mid(rsdocprint.Fields("Equation"), 1, 1) <> "~" Then
            If rsdocprint.Fields("ControlType") = "E" And InStr(1, rsdocprint.Fields("Equation"), "~") = 0 Then
                mno = mno + 1
                If Trim(rsdocprint.Fields("cond")) = "" Then
                    msqlstrprint = msqlstrprint + rsdocprint.Fields("Equation") + " as ts" + Trim(Str(mno)) + ","
                Else
                    If rsdocprint.Fields("FldType") = "S" Then
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then " + rsdocprint.Fields("Equation") + " else 0 end )" + " as ts" + Trim(Str(mno)) + ","
                    Else
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then " + rsdocprint.Fields("Equation") + " else '' end )" + " as ts" + Trim(Str(mno)) + ","
                    End If
                End If
            'New Part add
            ElseIf rsdocprint.Fields("ControlType") = "T" And InStr(1, rsdocprint.Fields("Equation"), "~") = 0 Then
                mno = mno + 1
                If Trim(rsdocprint.Fields("cond")) = "" Then
                    msqlstrprint = msqlstrprint + "'" + rsdocprint.Fields("Caption") + "' as ts" + Trim(Str(mno)) + ","
                Else
                    If rsdocprint.Fields("FldType") = "S" Then
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then '" + rsdocprint.Fields("Caption") + "' else '' end )" + " as ts" + Trim(Str(mno)) + ","
                    Else
                        msqlstrprint = msqlstrprint + "(case when " + rsdocprint.Fields("cond") + " then '" + rsdocprint.Fields("Caption") + "' else '' end )" + " as ts" + Trim(Str(mno)) + ","
                    End If
                End If
            ElseIf InStr(1, rsdocprint.Fields("Equation"), "~") <> 0 Then
                mno = mno + 1
                'If InStr(1, rsdocprint.Fields("Equation"), "~") <> 0 Then msqlstrprint = msqlstrprint + "'' as ts" + Trim(Str(mno)) + ","
                msqlstrprint = msqlstrprint + "'~F' as ts" + Trim(Str(mno)) + ","
            End If
            rsdocprint.MoveNext
        Loop
    End If
    If msqlstrprint <> "" Then msqlstrprint = Mid(msqlstrprint, 1, Len(msqlstrprint) - 1)
    'transferintextfile msqlstrprint
End Function

Public Function printtxt(mx As Integer, my As Integer, mHeight As Integer, mWidth As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String, malign As Integer, mnumeric As String, mdec As Integer)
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
        Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext) / 2)
    ElseIf malign = 1 Then
        Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext))
    End If
    Printer.Print mtext
End Function

Public Function printstr(mx As Integer, my As Integer, mHeight As Integer, mWidth As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As Boolean, mitalic As Boolean, munderline As Boolean, malign As Integer, mnumeric As String, mdec As Integer, mwordwrap As Boolean)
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
        Printer.CurrentX = mx
    ElseIf malign = 2 Then
        Printer.CurrentX = mx + ((mWidth - Printer.TextWidth(mtext)) / 2)
    ElseIf malign = 1 Then
        Printer.CurrentX = mx + (mWidth - Printer.TextWidth(mtext)) - 50
    End If
    mx = Printer.CurrentX
    If mwordwrap = False Then
        Printer.Print mtext
        mtopbodynew = mHeight
    Else
        If Printer.TextWidth(mtext) > mWidth Then
            Dim mStr As String
            Dim mStr1 As String
            Dim mline As String
            Dim mPos As Integer
            Dim mx1 As Integer
            mStr = mtext
            mLen = Len(mtext)
            mWidth = mWidth
            mline = ""
            Do While mLen <> 0
                mPos = InStr(1, mStr, " ")
                mx1 = InStr(1, mStr, Chr(13))
                If mPos <> 0 Then
                    mStr1 = Mid(mStr, 1, mPos)
                Else
                    mPos = Len(mStr)
                    mStr1 = Mid(mStr, 1, mPos)
                End If
                If mx1 = 0 And mPos = 0 Then mLen = 0
                If (Printer.TextWidth(mline) + Printer.TextWidth(mStr1)) > mWidth Then
                    Printer.CurrentX = mx
                    Printer.Print mline
                    If gSubtype = "GT" Or gSubtype = "IP" Or gSubtype = "IC" Then
                        mbodynarrheight = mbodynarrheight
                        mtopbodynew = mtopbodynew
                    Else
                        mbodynarrheight = mbodynarrheight + 250
                        mtopbodynew = mtopbodynew + 250
                    End If
                    
                    mline = ""
                End If
                mline = mline + mStr1
                If (mLen - Len(mStr1)) <> 0 Then
                    mStr = Mid(mStr, mPos + 1, Len(mStr))
                End If
                If mLen = 0 Then
                    Printer.CurrentX = mx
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

Private Function printtxw(mx As Integer, my As Integer, mtext As String, mfont As String, mfontsize As Integer, mbold As String, mitalic As String, munderline As String)
    Dim mh As Integer
    Dim mw As Integer
    Dim mxz As Integer
    Dim mxyz As String
    Dim mcnt As Integer
    Dim mPos As Integer
    mxyz = mtext
    mcnt = 0
    Do While mxz <> 25
        mPos = InStr(1, mxyz, Chr(13))
        If mPos <> 0 Then
            mcnt = mcnt + 1
            Printer.CurrentX = mx
            Printer.CurrentY = my
            Printer.Font = mfont
            Printer.FontSize = mfontsize
            Printer.FontBold = mbold
            Printer.FontItalic = mitalic
            Printer.FontUnderline = munderline
            Printer.Print Trim(Mid(mxyz, 1, mPos - 1))
            mxyz = Mid(mxyz, mPos + 2, Len(mxyz))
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

Public Function printbox(mTop As Integer, mLeft As Integer, mHeight As Integer, mWidth As Integer)
    'Printer.Line (mleft, mtop)-(mwidth, mheight), , B
    Printer.Line (mLeft, mTop)-(mLeft + mWidth, mTop + mHeight), , B
    'Printer.Line (Text1.Left, Text1.Top)-(Text1.Left + Text1.Width, Text1.Top + Text1.Height), , B
End Function

Public Function printline(mTop As Integer, mLeft As Integer, mHeight As Integer, mWidth As Integer, mfldtype As String)
    Printer.Line (mLeft, mTop)-(mLeft + mWidth, mTop + mHeight), , B
    'Printer.Line (mleft, mtop)-(mleft + mwidth, mtop + mheight)
End Function

Public Function printpicture(mTop As Integer, mLeft As Integer, mHeight As Integer, mWidth As Integer, mfldtext As String, mdatapath As String, mfldcond As String)
    On Error Resume Next
    FrmDesktop.ImagePicture.Picture = LoadPicture(mdatapath + "\" + mfldtext)
    Printer.PaintPicture FrmDesktop.ImagePicture.Picture, mLeft, mTop, mWidth, mHeight
    FrmDesktop.Hide
End Function

Public Function amountinwords(ByVal mxyz As String, ByVal mAmt As Currency)
    mword = ""
    
    If mAmt > 999999.99 And mAmt < 10000000 Then
        '10,50,250
        mAmt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mhead + " Lac"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 3, 2)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead + " Thousand"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 5, 1)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead + " Hundred"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 6, 2)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead
            mAmt1 = ""
        End If
    End If
    
    
    ' Amount Calculate For Lacs.
    If mAmt > 99999.99 And mAmt < 1000000 Then
        mAmt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mhead + " Lac"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 2, 2)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead + " Thousand"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 4, 1)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead + " Hundred"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 5, 2)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead
            mAmt1 = ""
        End If
    End If
    
    ' Amount Calculate For 99,999 Thousand.
    If mAmt > 9999.99 And mAmt < 100000 Then
        mAmt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead + " Thousand"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 3, 1)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead + " Hundred"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 4, 2)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead
            mAmt1 = ""
        End If
    End If
    
    ' Amount Calculate For 9,999 Thousand.
    If mAmt > 999.99 And mAmt < 10000 Then
        mAmt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead + " Thousand"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 2, 1)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead + " Hundred"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 3, 2)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead
            mAmt1 = ""
        End If
    End If
    
    ' Amount Calculate For 999 Hundred
    If mAmt > 99.99 And mAmt < 1000 Then
        mAmt1 = Mid(Trim(Str(mAmt)), 1, 1)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead + " Hundred"
            mAmt1 = ""
        End If
        mAmt1 = Mid(Trim(Str(mAmt)), 2, 2)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead
            mAmt1 = ""
        End If
    End If
    
    ' Amount Calculate For 99
    If mAmt > 9.99 And mAmt < 100 Then
        mAmt1 = Mid(Trim(Str(mAmt)), 1, 2)
        If Val(mAmt1) <> 0 Then
            Call mword1(Val(mAmt1))
            mword = mword + " " + mhead
            mAmt1 = ""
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

Public Function CenterMe(mForm As Form)
    Dim mHeight As Integer, mWidth As Integer
    mHeight = frmmain.StatusBar1.Top
    mWidth = frmmain.Width
    mForm.Top = ((mHeight - mForm.Height) / 2)
    mForm.Left = ((mWidth - mForm.Width) / 2)
End Function
