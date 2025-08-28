VERSION 5.00
Begin VB.Form FrmPrinter 
   BackColor       =   &H00808080&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3750
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   5190
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3750
   ScaleWidth      =   5190
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Page Oriention"
      Height          =   975
      Left            =   2280
      TabIndex        =   7
      Top             =   1920
      Width           =   2775
      Begin VB.OptionButton optlandscape 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Landscape"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1080
         TabIndex        =   9
         Top             =   600
         Width           =   1575
      End
      Begin VB.OptionButton optportrait 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Portrait"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1080
         TabIndex        =   8
         Top             =   240
         Value           =   -1  'True
         Width           =   1575
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Print Quality"
      Height          =   975
      Left            =   240
      TabIndex        =   4
      Top             =   1920
      Visible         =   0   'False
      Width           =   1695
      Begin VB.OptionButton optgraphic 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Graphic"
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
         Left            =   240
         TabIndex        =   6
         Top             =   240
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton optdraft 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Draft"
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
         Left            =   240
         TabIndex        =   5
         Top             =   600
         Width           =   1335
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3960
      TabIndex        =   3
      Top             =   3240
      Width           =   975
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&Print"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2880
      TabIndex        =   2
      Top             =   3240
      Width           =   975
   End
   Begin VB.ComboBox cmbPrinter 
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
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   1200
      Width           =   3975
   End
   Begin VB.ComboBox cmbDesign 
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
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   720
      Width           =   3975
   End
   Begin VB.Line Line2 
      X1              =   0
      X2              =   5160
      Y1              =   480
      Y2              =   480
   End
   Begin VB.Line Line3 
      X1              =   0
      X2              =   5160
      Y1              =   3120
      Y2              =   3120
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Design"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Printer"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Printing Option"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   360
      TabIndex        =   10
      Top             =   120
      Width           =   1815
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      Height          =   3615
      Left            =   75
      Top             =   75
      Width           =   5055
   End
End
Attribute VB_Name = "FrmPrinter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim rsdesign As New ADODB.Recordset
    
    Public mPrinter As Printer
    Public mYearCode As String
    Public mBranch As String
    Public msubtype As String
    Public mtype As String
    Public mprefix As String
    Public msrl As String
    Public mdesignname As String
    
    Dim mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign1 As New ADODB.Recordset, rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency
    Dim mtable As String, mTableStk As String, mAddon As String
    Dim msqlstr As String

Private Sub cmbdesign_Click()
    mdesignname = cmbDesign.text
End Sub

Private Sub cmdprint_Click()
    If cmbDesign.text = "" Then Exit Sub
    
    If cmbPrinter.text = "" Then
        cmbPrinter.SetFocus
    End If
    
    For Each mPrinter In Printers
        If mPrinter.DeviceName = cmbPrinter.text Then
            Set Printer = mPrinter
        End If
    Next
    If optportrait.Value = True Then
        Printer.Orientation = 1
    Else
        Printer.Orientation = 2
    End If
    If optdraft.Value = True Then
        Printer.PrintQuality = vbPRPQDraft
    End If
End Sub

Private Sub UserControl_Initialize()
    For Each mPrinter In Printers
        cmbPrinter.AddItem mPrinter.DeviceName
    Next
End Sub


Public Function paperorientionlandscap()
       optlandscape.Value = True
End Function

Public Function paperorientionportraite()
       optportrait.Value = True
End Function

Private Sub Form_Load()
    mdesignname = FindValue("Select Formats from doctypes where subtype='" + msubtype + "' and branch='" = gBranch + "'")
    If mdesignname <> "" Then
        mdesignname = SplitValue(",", mdesignname)
        Call comboboxaddfromdata(cmbDesign, "select code from" + gnTfatSet + ".DBO.tfatformats where Code in (" + mdesignname + ") order by code", "code")
    End If
    mdesignname = ""
End Sub

Private Function PrintVoucher()
    If msubtype = "MP" Then
        mtable = "Stock"
        mTableStk = "Stock"
        mAddon = "AddonMP"
    ElseIf msubtype = "WO" Then
        mtable = "WorkOrder"
        mTableStk = "WorkOrderStk"
        mAddon = "AddonWO"
    ElseIf msubtype = "GT" Then
        mtable = "Stock"
        mTableStk = "Stock"
        mAddon = "AddonGT"
    End If
    
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from ntfatset.dbo.tfatformats where code='" + mdesignname + "'", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        '04483 05585 09783 09798 14982
        '1     7     13    19    25
        '  ColHeader
        '         BodyStart
        '               ChargesHeader
        '                     Footer
        '                           End.
        mBodyTop = Val(Mid(rsDocDesign.Fields("Dividers"), 7, 5))
        mBodyBottom = Val(Mid(rsDocDesign.Fields("Dividers"), 13, 5))
        mBase1 = "ordersstk"
        mTopMargin = 100
        mLeftMargin = 100
        mHeader = 0
        mColHeader = Val(Mid(rsDocDesign.Fields("Dividers"), 1, 5))
        mFooter = Val(Mid(rsDocDesign.Fields("Dividers"), 19, 5))
        mEnd = Val(Mid(rsDocDesign.Fields("Dividers"), 25, 5))
    End If
    rsDocDesign.Close
       
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".DBO.tfatform where format='" + mdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " From " + mtable
        If msubtype = "WO" Or msubtype = "GT" Or msubtype = "MP" Then
            msqlstr = msqlstr + " inner join ItemMaster on itemmaster.code=" + mtable + ".code"
        End If
        msqlstr = msqlstr + " left outer join " + mAddon + " on " + mAddon + ".yearcode=stock.yearcode and " + mAddon + ".type=stock.type and " + mAddon + ".prefix=stock.prefix and " + mAddon + ".srl=stock.srl"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".DBO.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " where " + mtable + ".yearcode='" + mYearCode + "' and " + mtable + ".type='" + mtype + "' and " + mtable + ".prefix='" + mprefix + "' and " + mtable + ".srl='" + msrl + "'"
        If mtable = "Stock" Then msqlstr = msqlstr + " order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".DBO.tfatform where format='" + mdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " From " + mtable
        If msubtype = "WO" Or msubtype = "GT" Or msubtype = "MP" Then
            msqlstr = msqlstr + " inner join ItemMaster on itemmaster.code=" + mtable + ".code"
        End If
        msqlstr = msqlstr + " left outer join " + mAddon + " on " + mAddon + ".yearcode=stock.yearcode and " + mAddon + ".type=stock.type and " + mAddon + ".prefix=stock.prefix and " + mAddon + ".srl=stock.srl"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".DBO.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " where " + mtable + ".yearcode='" + mYearCode + "' and " + mtable + ".type='" + mtype + "' and " + mtable + ".prefix='" + mprefix + "' and " + mtable + ".srl='" + msrl + "'"
        If mtable = "Stock" Then msqlstr = msqlstr + " order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close

    'Body Part Print
    Dim rsData As New ADODB.Recordset
    Dim rsdata1 As New ADODB.Recordset
    Dim mtop As Integer
    mbodylinetop = 0
    mtop = 0
    mxTop = 0
    mtopbody = 0
    rsData.CursorLocation = adUseClient
    rsData.Open "select * from " + mTableStk + " where yearcode='" + mYearCode + "' and  type='" + mtype + "' and prefix='" + mprefix + "' and srl='" + msrl + "' order by sno", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".DBO.tfatform where format='" + mdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
            msqlstr = " from " + mTableStk
            msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=" + mTableStk + ".code"
            msqlstr = msqlstr + " left outer join addon@d on addon@d.yearcode='" + rsData!YearCode + "' And Addon@d.Branch='" + rsData!YearCode + "' And  addon@d.type='" + rsData!Type + "' And Addon@d.Prefix='" + rsData!Prefix + "' And Addon@d.Srl='" + rsData!srl + "' And addon@d.sno='" + rsData!Sno + "'"
            msqlstr = msqlstr + " where  " + mTableStk + ".yearcode='" + rsData!YearCode + "' and  " + mTableStk + ".type='" + rsData!Type + "' and " + mTableStk + ".prefix='" + rsData!Prefix + "' and " + mTableStk + ".srl='" + rsData!srl + "' and " + mTableStk + ".sno='" + rsData!Sno + "' order by " + mTableStk + ".sno"
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                rsDocDesign1.Close
                mtop = 0
                'PageBreak
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".DBO.tfatform where format='" + mdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype,fldtop,fldleft", CnnDatabase, adOpenStatic, adLockReadOnly
                msqlstr = " from " + mTableStk
                msqlstr = msqlstr + " inner join itemmaster on itemmaster.code=" + mTableStk + ".code"
                msqlstr = msqlstr + " left outer join addon@d on addon@d.yearcode='" + rsData!YearCode + "' And Addon@d.Branch='" + rsData!YearCode + "' And  addon@d.type='" + rsData!Type + "' And Addon@d.Prefix='" + rsData!Prefix + "' And Addon@d.Srl='" + rsData!srl + "' And addon@d.sno='" + rsData!Sno + "'"
                msqlstr = msqlstr + " where  " + mTableStk + ".yearcode='" + rsData!YearCode + "' and  " + mTableStk + ".type='" + rsData!Type + "' and " + mTableStk + ".prefix='" + rsData!Prefix + "' and " + mTableStk + ".srl='" + rsData!srl + "' and " + mTableStk + ".sno='" + rsData!Sno + "' order by " + mTableStk + ".sno"
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            Else
                If rsDocDesign.EOF = False Then Call printdocbody(rsDocDesign, msqlstr, mBodyTop, mBodyBottom, mtop, mTopMargin, mLeftMargin)
            End If
            If blanktext = False Then mtop = mtop + mtopbody
            'Base1 Print
            rsData.MoveNext
            If mxTop <> 0 Then
                If mtop < mxTop Then
                    mtop = mxTop
                Else
                    mxTop = mtop
                End If
            End If
        Loop
        rsDocDesign.Close
    End If
    rsData.Close
      
    lastpage = True
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".DBO.tfatform where format='" + mdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
        msqlstr = " From " + mtable
        If msubtype = "WO" Or msubtype = "GT" Or msubtype = "MP" Then
            msqlstr = msqlstr + " inner join ItemMaster on itemmaster.code=" + mtable + ".code"
        End If
        msqlstr = msqlstr + " left outer join " + mAddon + " on " + mAddon + ".yearcode=stock.yearcode and " + mAddon + ".type=stock.type and " + mAddon + ".prefix=stock.prefix and " + mAddon + ".srl=stock.srl"
        msqlstr = msqlstr + " LEFT OUTER JOIN " + gnTfatSet + ".DBO.tfatcomp as tfatcomp ON tfatcomp.code='001'"
        msqlstr = msqlstr + " where " + mtable + ".yearcode='" + mYearCode + "' and " + mtable + ".type='" + mtype + "' and " + mtable + ".prefix='" + mprefix + "' and " + mtable + ".srl='" + msrl + "'"
        If mtable = "Stock" Then msqlstr = msqlstr + " order by stock.sno"
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.EndDoc
    firstpage = False
    multiplepage = False
    lastpage = False
    pageno = 0
End Function


