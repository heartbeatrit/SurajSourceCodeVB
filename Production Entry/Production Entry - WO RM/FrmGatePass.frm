VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.OCX"
Begin VB.Form FrmGatePass 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8595
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   11550
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8595
   ScaleWidth      =   11550
   Begin VB.TextBox txtValue 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFF00&
      BorderStyle     =   0  'None
      Height          =   360
      Left            =   6480
      TabIndex        =   24
      Top             =   600
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.TextBox txtBOECRate 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   8520
      MultiLine       =   -1  'True
      TabIndex        =   22
      Top             =   6240
      Width           =   975
   End
   Begin VB.TextBox TxtF130 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4440
      TabIndex        =   5
      Top             =   6240
      Width           =   1455
   End
   Begin VB.TextBox TxtF005 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1800
      TabIndex        =   4
      Top             =   6240
      Width           =   1455
   End
   Begin SSLProd.printdoc printdoc 
      Height          =   3735
      Left            =   3000
      TabIndex        =   17
      Top             =   1680
      Visible         =   0   'False
      Width           =   5175
      _extentx        =   9128
      _extenty        =   6588
   End
   Begin VB.TextBox txtRemarks 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   1800
      MultiLine       =   -1  'True
      TabIndex        =   6
      Top             =   6840
      Width           =   9495
   End
   Begin VB.TextBox TxtGNo 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1800
      TabIndex        =   8
      Top             =   5760
      Width           =   1455
   End
   Begin VB.CommandButton cmdData 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Pick GRN"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6360
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1080
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Caption         =   "Party Name"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   855
      Left            =   240
      TabIndex        =   7
      Top             =   720
      Width           =   5775
      Begin VB.ComboBox CmbParty 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   240
         Sorted          =   -1  'True
         TabIndex        =   1
         Text            =   "CmbParty"
         Top             =   360
         Width           =   5295
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid Grid 
      Height          =   3735
      Left            =   240
      TabIndex        =   0
      Top             =   1800
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   6588
      _Version        =   393216
      Cols            =   11
      FixedCols       =   0
      RowHeightMin    =   350
      BackColorFixed  =   16251578
      BackColorBkg    =   16777215
      AllowUserResizing=   3
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   11
   End
   Begin MSComCtl2.DTPicker txtDate 
      Height          =   375
      Left            =   4440
      TabIndex        =   3
      Top             =   5760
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
      Format          =   216858625
      CurrentDate     =   40985
   End
   Begin XButtons.XButton cmdCancel 
      Height          =   465
      Left            =   10125
      TabIndex        =   12
      Top             =   7920
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmGatePass.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   855608
   End
   Begin XButtons.XButton cmdSave 
      Height          =   465
      Left            =   9000
      TabIndex        =   13
      Top             =   7920
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Save"
      Picture         =   "FrmGatePass.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   855608
   End
   Begin XButtons.XButton cmdexit 
      Height          =   525
      Left            =   11040
      TabIndex        =   15
      Top             =   0
      Width           =   510
      _ExtentX        =   900
      _ExtentY        =   926
      ForeColor       =   0
      ImageLeft       =   7
      Picture         =   "FrmGatePass.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   855608
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   7920
      TabIndex        =   16
      Top             =   7920
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmGatePass.frx":100E
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   855608
   End
   Begin XButtons.XButton cmdView 
      Height          =   540
      Left            =   8880
      TabIndex        =   18
      Top             =   1080
      Width           =   2475
      _ExtentX        =   4366
      _ExtentY        =   953
      ForeColor       =   0
      Caption         =   "&View Save Gatepass"
      Picture         =   "FrmGatePass.frx":1568
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   855608
   End
   Begin XButtons.XButton cmdDelete 
      Height          =   465
      Left            =   360
      TabIndex        =   21
      Top             =   7920
      Visible         =   0   'False
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Delete"
      Picture         =   "FrmGatePass.frx":4102
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   855608
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Bill of Entry Curr Rate"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6240
      TabIndex        =   23
      Top             =   6240
      Width           =   2055
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Time"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3600
      TabIndex        =   20
      Top             =   6240
      Width           =   615
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Vehicle No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   19
      Top             =   6240
      Width           =   1335
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Gate Pass Entry"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   120
      TabIndex        =   14
      Top             =   100
      Width           =   2055
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00404040&
      BackStyle       =   1  'Opaque
      Height          =   525
      Left            =   0
      Top             =   0
      Width           =   11775
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Remarks"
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
      Left            =   240
      TabIndex        =   11
      Top             =   6840
      Width           =   975
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3600
      TabIndex        =   10
      Top             =   5760
      Width           =   735
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Gatepass No."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   5760
      Width           =   1335
   End
End
Attribute VB_Name = "FrmGatePass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public mUserID As String
    Dim mxTop As Integer, mBodyTop As Integer, mTopMargin As Integer
    Dim mLeftMargin As Integer, mBodyBottom As Integer
    Dim rsDocDesign1 As New ADODB.Recordset, rsDocDesign As New ADODB.Recordset
    Dim mBase1 As String, mHeader As Currency, mColHeader As Currency
    Dim mFooter As Currency, mEnd As Currency, mtable As String
    Dim mTableStk As String, mBatch As String, mFinalStore As String
    Dim mQtyLock As Boolean, mInkType As Boolean
    Dim mAutoTransfer As Boolean
    Public mToStore As String
    Dim mrow As Integer, mcol As Integer
Dim msqlstr As String
Private Sub cmdcancel_Click()
    Grid.Clear
    txtRemarks.text = ""
    CmbParty.Enabled = True
    TxtGNo.Enabled = True
    Grid.Enabled = True
    cmdSave.Enabled = True
End Sub
Private Sub cmdData_Click()
    If CmbParty.text = "" Then
        CmbParty.SetFocus
        MsgBox "Dear User, Please select party name first", vbOKOnly + vbInformation
        Exit Sub
    End If
    CmbParty.Enabled = True
    TxtGNo.Enabled = True
    Grid.Enabled = True
    cmdSave.Enabled = True
    Grid.Clear
    Grid.Rows = 2
    TxtGNo.text = ""
    txtRemarks.text = ""
    Dim mPartycode As String
    mPartycode = FindValue("select code from master where flag='L' and name='" + CmbParty.text + "'")
    If mPartycode = "" Then
        CmbParty.SetFocus
        MsgBox "Dear User, Please select party name proper", vbOKOnly + vbInformation
        Exit Sub
    End If
    If mPartycode <> "" Then
        mPickFrom = "GRN"
        With frmpickdata
            .mRepStr = "Select YearCode+Type+Prefix+Srl as Link,Srl,Docdate,Master.Name as Party,Billnumber from Purchase as a"
            .mRepStr = frmpickdata.mRepStr + " inner join master on master.code=a.Code"
            .mRepStr = frmpickdata.mRepStr + " where a.type in ('GRI','GRM','GSM','GII') And  a.Subtype='IC' And  a.Code='" + mPartycode + "' and left(A.Authorise,1) = 'N' And A.BRanch = '" + gBranch + "' And YearCode+Type+Prefix+srl not in (Select left(Chlnnumber,22)+RIGHT(chlnnumber,6) From Gatepassentry)"
            .mRepStr = frmpickdata.mRepStr + " order by a.docdate,a.srl"
            .lblheading.Caption = "Pick From GRN"
            .mlinkdocno = ""
            .mMultiSelect = False
            .Show vbModal
            Grid.Cols = 19
            If .mlinkdocno <> "" Then
                    Dim mlinkdocno As String, mOType As String, mOYearCode As String, mOPrefix As String, mOSrl As String
                mlinkdocno = frmpickdata.mlinkdocno
                If mlinkdocno = "" Then Exit Sub
                Dim rspick As New ADODB.Recordset
                rspick.CursorLocation = adUseClient
                'If mPickFrom = "ordersstk" Then
                Dim i As Integer, n As Integer
                    
                Dim mRs As New ADODB.Recordset
              
                
                    rspick.Open "Select Yearcode+Type+Prefix+Sno+srl as Link,(Select Name from Itemmaster where code = Stock.Code) as Descr,* from Stock where yearcode+type+prefix+srl  = '" + mlinkdocno + "' and Branch='" + gBranch + "'", CnnDatabase, adOpenStatic, adLockReadOnly, adCmdText
                    'End If
                    n = 1
                    If rspick.EOF <> True Then
                        Do While rspick.EOF <> True
                            Grid.TextMatrix(0, 0) = "Link"
                            Grid.TextMatrix(0, 1) = "Type"
                            Grid.TextMatrix(0, 2) = "Srl"
                            Grid.TextMatrix(0, 3) = "Sno"
                            Grid.TextMatrix(0, 4) = "Doc DATE"
                            Grid.TextMatrix(0, 5) = "Code"
                            Grid.TextMatrix(0, 6) = "Item Name"
                            Grid.TextMatrix(0, 7) = "Qty"
                            Grid.TextMatrix(0, 8) = "Ord Number"
                            Grid.TextMatrix(0, 9) = "Bill NO"
                            Grid.TextMatrix(0, 10) = "Allocation"
                            Grid.TextMatrix(0, 11) = "Allocation"
                            Grid.TextMatrix(0, 12) = ""
                            Grid.TextMatrix(0, 13) = "Amt"
                            Grid.TextMatrix(0, 15) = "Lic No 1"
                            Grid.TextMatrix(0, 16) = "Lic 1 Qty"
                            Grid.TextMatrix(0, 17) = "Lic No 2"
                            Grid.TextMatrix(0, 18) = "Lic 2 Qty"
                            
                            Grid.TextMatrix(n, 0) = rspick!Link
                            Grid.TextMatrix(n, 1) = rspick!Type
                            Grid.TextMatrix(n, 2) = rspick!srl
                            Grid.TextMatrix(n, 3) = rspick!Sno
                            Grid.TextMatrix(n, 4) = rspick!Docdate
                            Grid.TextMatrix(n, 5) = rspick!Code
                            Grid.TextMatrix(n, 6) = rspick!Descr
                            Grid.TextMatrix(n, 7) = rspick!Qty
                            Grid.TextMatrix(n, 8) = rspick!OrdNumber
                            Grid.TextMatrix(n, 9) = rspick!BillNumber
                            
                            For i = 0 To rspick.Fields.Count - 1
                                If Left(UCase(rspick.Fields(i).Name), 1) = "X" Then
                                    Grid.TextMatrix(n, 10) = Grid.TextMatrix(n, 10) + rspick.Fields(i).Name + "~" + rspick.Fields(i).Value + "^"
                                End If
                            Next
                            Grid.TextMatrix(n, 11) = rspick!xOd
                            'Grid.TextMatrix(n, 12) = rspick!StockSerial
                            Grid.TextMatrix(n, 13) = rspick!Amt
                            Grid.TextMatrix(n, 14) = rspick!CurrRate
                            
                            Grid.TextMatrix(n, 15) = rspick!StockSerial
                            Grid.TextMatrix(n, 16) = rspick!Dim1
                            Grid.TextMatrix(n, 17) = rspick!AgreementNumber
                            Grid.TextMatrix(n, 18) = rspick!Dim2
                            
                            
                            Grid.Rows = Grid.Rows + 1
                            n = n + 1
                            rspick.MoveNext
                        Loop
                        Grid.ColWidth(0) = 0
                        Grid.Rows = Grid.Rows - 1
                    End If
                    rspick.Close
            Else
            End If
        End With
        Unload frmpickdata
    End If
End Sub

Private Sub cmddelete_Click()
    mStr = "Delete From GatepassEntry Where GRNBranch ='HO' And GPNo = '" + TxtGNo.text + "' and gpdate =   '" + Format(txtDate.Value, "DD-MMM-YYYY") + "'"
    CnnDatabase.Execute mStr
    Grid.Clear
    Grid.Rows = 2
    CmbParty.Enabled = True
    TxtGNo.text = ""
    txtRemarks.text = ""
    MsgBox "Deleted Successfully", vbOKOnly + vbInformation
    cmdDelete.Enabled = False
End Sub

Private Sub cmdExit_Click()
    Unload Me
    Unload frmmain
    Unload FrmPassWord
End Sub

Private Sub cmdPrint_Click()
    Dim mStr As String, mRs As New ADODB.Recordset
    If Grid.Rows = 2 And Grid.TextMatrix(1, 1) = "" Then
        MsgBox "Nothing to print", vbOKOnly + vbInformation
        Exit Sub
    End If
    If TxtGNo.text = "" Then Exit Sub
    printdoc.getdesigndata "IC"
    printdoc.Top = (Me.Height - printdoc.Height) / 2
    printdoc.Left = (Me.Width - printdoc.Width) / 2
    'Printdoc.txtcopy.Visible = True
    'Text1.Visible = True
    printdoc.Visible = True
    
    
   ' mStr = " select remarks,Gpno,gpdate,partyname,(select name from itemmaster where code = gatepassentry.code) as Item," _
   '     & " Gatepassentry.qty,Gatepassentry.billnumber,gatepassentry.grnsno,convert(varchar(10),stock.chlndate,103) as chlndate, " _
   '     & " Orders.Ordnumber,convert(varchar(10),Orders.orddate,103) as Oadate"
        
'        from gatepassentry " _
'        & " Inner join stock on stock.branch = 'HO' And Stock.Yearcode = LEFT(gatepassentry.chlnnumber,11) And Stock.Type = substring(gatepassentry.chlnnumber,12,3) " _
'        & " And stock.Prefix = Substring(gatepassentry.chlnnumber,15,8) and Stock.Sno = substring(gatepassentry.chlnnumber,23,5) " _
'        & " and stock.srl = RIGHT(gatepassentry.chlnnumber,6) Inner join orders on Orders.branch = 'HO' And Orders.Yearcode = LEFT(gatepassentry.Ordnumber,11) And Orders.Type = substring(gatepassentry.Ordnumber,12,3) " _
'        & " And Orders.Prefix = Substring(gatepassentry.Ordnumber,15,8) and Orders.srl = RIGHT(gatepassentry.Ordnumber,6) " _
'        & " Where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "'"
'    mrs.Open mStr, CnnDatabase, adOpenStatic, adLockReadOnly
'    If mrs.EOF <> True Then
'        Set Gatepass.DataSource = Nothing
'        Set Gatepass.DataSource = mrs
'        Gatepass.Sections("Section2").Controls("lblgpNo").Caption = mrs.Fields("GPNO")
'        Gatepass.Sections("Section2").Controls("lblgpdate").Caption = mrs.Fields("GPdate")
'        Gatepass.Sections("Section2").Controls("lblpartyname").Caption = mrs.Fields("Partyname")
'        Gatepass.Sections("Section2").Controls("lblBIllno").Caption = mrs.Fields("Billnumber")
'        Gatepass.Sections("Section3").Controls("lblremarks").Caption = mrs.Fields("remarks")
'
'
'                'Dim i As Integer
'                For i = 1 To 10000
'                Next
'       ' Printer.PaperSize = vbPRPSA4
'
'        Gatepass.TopMargin = 1
'        Gatepass.RightMargin = 0.25
'        Gatepass.LeftMargin = 0.25
'        Gatepass.BottomMargin = 2
'
'                Gatepass.Show
'    End If
End Sub

Private Sub cmdsave_Click()
    If CmbParty.text = "" Then
        MsgBox "Party not selected", vbOKOnly + vbInformation
        Exit Sub
    End If
    If txtBOECRate.text = "" Then
        MsgBox "Bill of Entry Currency Rate not entered", vbOKOnly + vbInformation
        Exit Sub
    End If
    
    
    If Grid.Rows = 2 And Grid.TextMatrix(1, 1) = "" Then
        MsgBox "Nothing to save ", vbOKOnly + vbInformation
        Exit Sub
    End If
    Dim x As Integer
    For x = 1 To Grid.Rows - 1
        If Grid.TextMatrix(x, 15) = "" Then
            MsgBox "Lic No not selected in line number " + CStr(x), vbOKOnly + vbInformation
            Exit Sub
        End If
    Next
    Dim a As Integer
    
    Dim rssales As New ADODB.Recordset
    Dim msrl As String
    
    If TxtGNo.text = "" Then
        gYearcode = GetYearCode(txtDate.Value)
        msrl = CStr(FindValue("Select isnull(Case When max(Isnull(GPNo,'')) < isnull((select Max(isnull(F131,0)) From AddonIC Where Branch='" + gBranch + "' And YearCode= '" + gYearcode + "'),'') then  isnull((select Max(isnull(F131,0)) From AddonIC Where Branch='HO' And YearCode = '" + gYearcode + "'),'') Else max(Isnull(GPNo,'')) End,'') From GatepassEntry Where GRNBranch ='" + gBranch + "' And YearCode ='" + gYearcode + "'"))
        If msrl = "" Then
            msrl = "000001"
        Else
            msrl = GetSnoIncrease(msrl, 6)
        End If
        
        For a = 1 To Grid.Rows - 1
            CnnDatabase.BeginTrans
            If a = 1 Then
                If TxtF005.text <> "" Then
                    CnnDatabase.Execute "Update AddonIC Set F005 = '" + TxtF005.text + "' Where Branch ='" + gBranch + "' and Docdate='" + Format(Grid.TextMatrix(a, 4), "DD-MMM-YYYY") + "' and Type = '" + Grid.TextMatrix(a, 1) + "' and Srl = '" + Grid.TextMatrix(a, 2) + "'"
                End If
                If TxtF130.text <> "" Then
                    CnnDatabase.Execute "Update AddonIC Set F130 = '" + TxtF130.text + "' Where Branch ='" + gBranch + "' and Docdate='" + Format(Grid.TextMatrix(a, 4), "DD-MMM-YYYY") + "' and Type = '" + Grid.TextMatrix(a, 1) + "' and Srl = '" + Grid.TextMatrix(a, 2) + "'"
                End If
            End If
            
            If Grid.TextMatrix(a, 15) <> "" Then
                'CnnDatabase.Execute
               Dim ms As String
               ms = "Update Stock Set StockSerial = '" + Grid.TextMatrix(a, 15) + "',Dim1 ='" & Val(Grid.TextMatrix(a, 16)) & "' Where Branch='" + gBranch + "' And YearCode+Type+Prefix+Sno+Srl ='" + Grid.TextMatrix(a, 0) + "' "
               CnnDatabase.Execute ms
               CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + '" & Val(Grid.TextMatrix(a, 16)) & "',AmtImpINR =AmtImpINR + '" & Val(Grid.TextMatrix(a, 13)) & "',AmtImpUSD =AmtImpUSD + '" & Val(Grid.TextMatrix(a, 13)) / Val(Grid.TextMatrix(a, 14)) & "' Where LicNo ='" + Grid.TextMatrix(a, 15) + "'"
            End If
            
            If Grid.TextMatrix(a, 17) <> "" Then
                'CnnDatabase.Execute
               'Dim ms As String
               ms = "Update Stock Set Agreementnumber = '" + Grid.TextMatrix(a, 17) + "',Dim2='" & Val(Grid.TextMatrix(a, 18)) & "' Where Branch='" + gBranch + "' And YearCode+Type+Prefix+Sno+Srl ='" + Grid.TextMatrix(a, 0) + "' "
               CnnDatabase.Execute ms
               CnnDatabase.Execute "Update AdvanceLic Set QtyImp = QtyImp + '" & Val(Grid.TextMatrix(a, 18)) & "',AmtImpINR =AmtImpINR + '" & Val(Grid.TextMatrix(a, 13)) & "',AmtImpUSD =AmtImpUSD + '" & Val(Grid.TextMatrix(a, 13)) / Val(Grid.TextMatrix(a, 14)) & "' Where LicNo ='" + Grid.TextMatrix(a, 17) + "'"
            End If
            OpenRsAdd rssales, "GatepassEntry", ""
            With rssales
                .AddNew
                NullValueChange rssales
                !GRNBranch = gBranch
                !Gpno = msrl
                !GpDate = Format(txtDate.Value, "DD-MMM-YYYY")
                !YearCode = gYearcode
                !GRNNo = Grid.TextMatrix(a, 2)
                !grnSno = Grid.TextMatrix(a, 3)
                !Qty = Grid.TextMatrix(a, 7)
                !PartyName = CmbParty.text
                !remarks = txtRemarks.text
                !GRNType = Grid.TextMatrix(a, 1)
                !GRNDate = Format(Grid.TextMatrix(a, 4), "DD-MMM-YYYY")
                !BillNumber = Grid.TextMatrix(a, 9)
                !Code = Grid.TextMatrix(a, 5)
                !OrdNumber = Grid.TextMatrix(a, 8)
                !chlnnumber = Grid.TextMatrix(a, 0)
                !userid = mUserID
                !BOECurrRate = Val(txtBOECRate.text)
                .Update
                .Close
            End With
        CnnDatabase.CommitTrans
        Next
    End If
    
    MsgBox "Record saved", vbOKOnly + vbInformation
    Grid.Clear
    txtRemarks.text = ""
End Sub

Private Sub cmdView_Click()
' If CmbParty.text = "" Then
'        CmbParty.SetFocus
'        MsgBox "Dear User, Please select party name first", vbOKOnly + vbInformation
'        Exit Sub
'    End If
'    Dim mPartycode As String
'    mPartycode = FindValue("select code from master where flag='L' and name='" + CmbParty.text + "'")
'    If mPartycode <> "" Then
        mPickFrom = "GRN"
        
        With frmpickdata
            .mRepStr = "Select * from Gatepassentry where grnbranch = '" + gBranch + "'"
            
            .lblheading.Caption = "Pick From Gatepass"
            .mRepCode = "Pick From Gatepass"
            .mlinkdocno = ""
            .mMultiSelect = False
            .Tag = "Gatepass"
            .Show vbModal
            
            
                   
'                            Grid.TextMatrix(n, 0) = rspick!link
'                            Grid.TextMatrix(n, 1) = rspick!Type
'                            Grid.TextMatrix(n, 2) = rspick!srl
'                            Grid.TextMatrix(n, 3) = rspick!Sno
'                            Grid.TextMatrix(n, 4) = rspick!dOCDATE
'                            Grid.TextMatrix(n, 5) = rspick!Code
'                            Grid.TextMatrix(n, 6) = rspick!Descr
'                            Grid.TextMatrix(n, 7) = rspick!Qty
'                            Grid.TextMatrix(n, 8) = rspick!OrdNumber
'                            Grid.TextMatrix(n, 9) = rspick!BillNUmber
                            
                            
            If .mlinkdocno <> "" Then
                Dim mRs As New ADODB.Recordset
                mRs.Open "Select Left(Chlnnumber,22)+right(chlnnumber,6) as Link,GrnType,GrnNo,GrnSno,GrnDate,Code,(select name from itemmaster where code = gatepassentry.code) as Name,Qty,Ordnumber,Billnumber,Partyname,remarks,GpNo,GpDate from gatepassentry where grnbranch = '" + gBranch + "' and gpno = '" + .mlinkdocno + "' AND GPDATE = '" + Format(.mDate, "dd-mmm-yyyy") + "'", CnnDatabase, adOpenKeyset, adLockOptimistic
                If mRs.EOF <> True Then
                    Set Grid.DataSource = mRs
                    ComboDataSelect CmbParty, mRs!PartyName
                    txtRemarks.text = mRs!remarks
                    txtDate.Value = mRs!GpDate
                    TxtGNo.text = mRs!Gpno
                    
                    
                    CmbParty.Enabled = False
                    TxtGNo.Enabled = False
                    Grid.Enabled = False
                    cmdSave.Enabled = False
                    If UCase(FrmPassWord.gUser) = "SUPER" Then
                        cmdDelete.Enabled = True
                        cmdDelete.Visible = True
                    Else
                        cmdDelete.Enabled = False
                        cmdDelete.Visible = False
                    End If
                Else
                    cmdDelete.Enabled = False
                End If
                mRs.Close
            End If
        End With
        Unload frmpickdata
   ' End If
End Sub

Private Sub Form_Load()
    If FindValue("Select Isnull(Name,'') From sysobjects where name = 'GatepassEntry'") = "" Then
        CnnDatabase.Execute "Create Table GatepassEntry (GPNo varchar(10),GPDate datetime,YearCode varchar(50),GRNNO varchar(10),GRNDate datetime,PartyName varchar(254),Remarks text,GRNType varchar(10),GRNBranch varchar(6),BillNumber varchar(254),GRNSno varchar(10),Qty Money,Code varchar(100),OrdNumber varchar(100),Chlnnumber varchar(100),Userid varchar(100))"
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'GatepassEntry'  And COLUMN_NAME ='UserId'") = "" Then
        CnnDatabase.Execute "Alter Table GatepassEntry Add UserId varchar(100)"
        CnnDatabase.Execute "Update GatepassEntry Set UserId= '' "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'GatepassEntry'  And COLUMN_NAME ='BOECurrRate'") = "" Then
        CnnDatabase.Execute "Alter Table GatepassEntry Add BOECurrRate Money"
        CnnDatabase.Execute "Update GatepassEntry Set BOECurrRate=0 "
    End If
    If FindValue("Select  COLUMN_NAME from INFORMATION_SCHEMA.COLUMNS where Table_name = 'GatepassEntry'  And COLUMN_NAME ='LICNO'") = "" Then
        CnnDatabase.Execute "Alter Table GatepassEntry Add LICNO varchar(100)"
        CnnDatabase.Execute "Update GatepassEntry Set LICNO='' "
    End If
   ' gBranch = "HO"
    gBranch = "SLCHND"
    Me.Height = 8625
    Me.Width = 11535
    Call comboboxaddfromdata(CmbParty, "Select Name From Master Where Flag ='L' and basegr in ('S','U') Order By Name", "Name")
    txtDate.Value = Now
End Sub

Private Sub Grid_DblClick()
  '  On Error Resume Next
    Dim i As Integer
    mrow = Grid.RowSel
    mcol = Grid.ColSel
    If mcol = "15" Or mcol = "17" Then
        
        Dim OD As String
        If mcol = "15" Then
            If Val(Grid.TextMatrix(mrow, 16)) = 0 Then Exit Sub
        End If
        If mcol = "17" Then
            If Val(Grid.TextMatrix(mrow, 18)) = 0 Then Exit Sub
        End If
        
        OD = Grid.TextMatrix(mrow, 11)
        Dim mDocDate As String
        mDocDate = Grid.TextMatrix(mrow, 4)
        If OD <> "" Then
            If Val(OD) < 42 Then
                'as per mail of Mihir they require not od validation in Licence pickup
                frmpickdata.Tag = "Advance License"
                'frmpickdata.mRepStr = "Select '' as Sel, LicNo,QtyImp as ImportedQty From AdvanceLic Where ExpDate>='" + Format(mDocDate, "DD-MMM-YYYY") + "' and OD <='41.99'"
                frmpickdata.mRepStr = "Select '' as Sel, LicNo,QtyImp as ImportedQty From AdvanceLic Where ExpDate>='" + Format(mDocDate, "DD-MMM-YYYY") + "' and OD ='42'"
                frmpickdata.lblheading.Caption = "Pick From Advance License"
                frmpickdata.mMultiSelect = False
                frmpickdata.mFormOpen = ""
                frmpickdata.Show vbModal
                         If frmpickdata.Tag <> "" Then
                    Dim mLicQtyTot As String, mLicAmtTot As String
                    mLicQtyTot = 0: mLicAmtTot = 0
                        For x = 1 To Grid.Rows - 1
                            If frmpickdata.Tag = Grid.TextMatrix(x, 15) Or frmpickdata.Tag = Grid.TextMatrix(x, 17) Then
                                If mcol = "15" Then
                                    mLicQtyTot = mLicQtyTot + Val(Grid.TextMatrix(x, 16))
                                ElseIf mcol = "17" Then
                                    mLicQtyTot = mLicQtyTot + Val(Grid.TextMatrix(x, 18))
                                End If
                                mLicAmtTot = mLicAmtTot + Val(Grid.TextMatrix(x, 13))
                            End If
                        Next
                        'If mLicQtyTot = 0 Then mLicQtyTot = Val(Grid.TextMatrix(mRow, 7))
                        Dim mLicQty As String, mLicImpQty As String, mLicOD As String, mQtyImp As String, mQtyExp As String
                        Dim mLicImpValue As String, mImpValue As String, mLicImportedAmt As String
                        
                        Dim mRs As New ADODB.Recordset, mLicUSD As String, ImpCurrRate As String, EligableImp As String
                        mRs.Open "Select OD,sum(Qty) as LicQty,Sum(QtyImp) as QtyImp,Sum(AmtImpInr) as AmtImp,Sum(AmtINR) as Amt,Sum(AmtUSD) as AmtUSD,ImpCurrRate From  AdvanceLic Where LicNo='" + frmpickdata.Tag + "' Group by OD,ImpCurrRate", CnnDatabase, adOpenKeyset
                        If mRs.EOF <> True Then
                            mLicQty = mRs!licQty
                            mLicOD = mRs!OD
                            mQtyImp = mRs!QtyImp
                            mImpValue = mRs!AmtImp
                            mLicImpValue = mRs!Amt
                            mLicUSD = mRs!AMtUsd
                            ImpCurrRate = mRs!ImpCurrRate
                        End If
                        mRs.Close
                        
                        
                        Dim mLicImpAmt As String
                        If mLicImpValue <> "" Then
                            If Val(OD) >= 42 Then
                                mLicImpAmt = Round(mLicImpValue * 86.95 / 100, 2)
                            Else
                                mLicImpAmt = Round(mLicImpValue * 86.95 / 100, 2)
                            End If
                        End If
                        
                        If Val(mImpValue) + Val(mLicAmtTot) + Val(Grid.TextMatrix(mrow, 13)) > Val(mLicImpAmt) Then
                            MsgBox "Amt not allow more than License Allowed Amt Lic No is " + rsStock!StockSerial + "", vbOKOnly + vbCritical
                            rsStock.Close
                            Exit Sub
                        Else
                        End If
                        If Val(OD) >= 42 Then
                            mLicImpQty = Round(mLicQty * 135 / 100, 2)
                        Else
                            mLicImpQty = Round(mLicQty * 118 / 100, 2)
                        End If
                        
                        If InStr(1, UCase((frmpickdata.Tag)), "DUTY DRAWBACK") = 0 And InStr(1, UCase((frmpickdata.Tag)), "NO USE") = 0 Then
                            If Val(mQtyImp) + Val(mLicQtyTot) + Val(Grid.TextMatrix(mrow, 7)) > Val(mLicImpQty) Then
                                MsgBox "Qty not allow more than License Allowed qty Lic No is " + frmpickdata.Tag + "", vbOKOnly + vbCritical
                                Exit Sub
                            Else
                                Grid.TextMatrix(mrow, mcol) = frmpickdata.Tag
                            End If
                        Else
                                Grid.TextMatrix(mrow, mcol) = frmpickdata.Tag
                        End If
                    End If
           ElseIf Val(OD) >= 42 Then
                frmpickdata.Tag = "Advance License"
                frmpickdata.mRepStr = "Select '' as Sel,LicNo,QtyImp as ImportedQty From AdvanceLic Where ExpDate>='" + Format(mDocDate, "DD-MMM-YYYY") + "' and OD='42'"
                frmpickdata.mFormOpen = ""
                frmpickdata.mMultiSelect = False
                frmpickdata.lblheading.Caption = "Pick From Advance License"
                'frmpickdata.Show
                frmpickdata.Show vbModal
                If frmpickdata.Tag <> "" Then
                  '  Dim mLicQtyTot As String, mLicAmtTot As String
                    mLicQtyTot = 0
                    mLicAmtTot = 0
                        For x = 1 To Grid.Rows - 1
                            If frmpickdata.Tag = Grid.TextMatrix(x, 15) Or frmpickdata.Tag = Grid.TextMatrix(x, 17) Then
                                If mcol = "15" Then
                                    mLicQtyTot = mLicQtyTot + Val(Grid.TextMatrix(x, 16))
                                ElseIf mcol = "17" Then
                                    mLicQtyTot = mLicQtyTot + Val(Grid.TextMatrix(x, 18))
                                End If
                                
                                mLicAmtTot = mLicAmtTot + Val(Grid.TextMatrix(x, 13))
                            End If
                        Next
                        'If mLicQtyTot = 0 Then mLicQtyTot = Val(Grid.TextMatrix(mRow, 7))
                        'Dim mLicQty As String, mLicImpQty As String, mLicOD As String, mQtyImp As String, mQtyExp As String
                        'Dim mLicImpValue As String, mImpValue As String, mLicImportedAmt As String
                        
                       ' Dim mRs As New ADODB.Recordset, mLicUSD As String, ImpCurrRate As String, EligableImp As String
                        mRs.Open "Select OD,sum(Qty) as LicQty,Sum(QtyImp) as QtyImp,Sum(AmtImpInr) as AmtImp,Sum(AmtINR) as Amt,Sum(AmtUSD) as AmtUSD,ImpCurrRate From  AdvanceLic Where LicNo='" + frmpickdata.Tag + "' Group by OD,ImpCurrRate", CnnDatabase, adOpenKeyset
                        If mRs.EOF <> True Then
                            mLicQty = mRs!licQty
                            mLicOD = mRs!OD
                            mQtyImp = mRs!QtyImp
                            mImpValue = mRs!AmtImp
                            mLicImpValue = mRs!Amt
                            mLicUSD = mRs!AMtUsd
                            ImpCurrRate = mRs!ImpCurrRate
                        End If
                        mRs.Close
                        'Dim mLicImpAmt As String
                        If mLicImpValue <> "" Then
                            If Val(OD) >= 42 Then
                                mLicImpAmt = Round(mLicImpValue * 86.95 / 100, 2)
                            Else
                                mLicImpAmt = Round(mLicImpValue * 86.95 / 100, 2)
                            End If
                        End If
                        
                        If Val(mImpValue) + Val(mLicAmtTot) + Val(Grid.TextMatrix(mrow, 13)) > Val(mLicImpAmt) Then
                            MsgBox "Amt not allow more than License Allowed Amt Lic No is " + frmpickdata.Tag + "", vbOKOnly + vbCritical
                            'rsStock.Close
                            Exit Sub
                        Else
                        End If
                        
                        If Val(OD) >= 42 Then
                            mLicImpQty = Round(mLicQty * 135 / 100, 2)
                        Else
                            mLicImpQty = Round(mLicQty * 118 / 100, 2)
                        End If
                        
                        If InStr(1, UCase((frmpickdata.Tag)), "DUTY DRAWBACK") = 0 And InStr(1, UCase((frmpickdata.Tag)), "NO USE") = 0 Then
                            If mcol = "15" Then
                                If Val(mQtyImp) + Val(mLicQtyTot) + Val(Grid.TextMatrix(mrow, 16)) > Val(mLicImpQty) Then
                                    MsgBox "Qty not allow more than License Allowed qty Lic No is " + frmpickdata.Tag + "", vbOKOnly + vbCritical
                                    Exit Sub
                                Else
                                    Grid.TextMatrix(mrow, mcol) = frmpickdata.Tag
                                End If
                            ElseIf mcol = "17" Then
                                If Val(mQtyImp) + Val(mLicQtyTot) + Val(Grid.TextMatrix(mrow, 18)) > Val(mLicImpQty) Then
                                    MsgBox "Qty not allow more than License Allowed qty Lic No is " + frmpickdata.Tag + "", vbOKOnly + vbCritical
                                    Exit Sub
                                Else
                                    Grid.TextMatrix(mrow, mcol) = frmpickdata.Tag
                                End If
                            End If
                        Else
                        
                                Grid.TextMatrix(mrow, Grid.ColSel) = frmpickdata.Tag
                         End If
                End If
            End If
        End If
    ElseIf mcol = "16" Or mcol = "18" Then
            txtValue.Move Grid.Left + Grid.CellLeft, Grid.Top + Grid.CellTop, Grid.CellWidth, Grid.CellHeight
            txtValue.text = Grid.TextMatrix(mrow, mcol)
            txtValue.Visible = True
            txtValue.SetFocus
    End If
End Sub

Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
   ' txtcopy.Visible = False
End Sub
Private Sub printdoc_printdoc()
    pointerglass
    Call PrintVoucher(Grid.TextMatrix(1, 0), Grid.TextMatrix(1, 1), Grid.TextMatrix(i, 2), Grid.TextMatrix(i, 3), printdoc.mdesignname)
    printdoc.Visible = False
    'txtcopy.Visible = True
    pointerdefault
End Sub

'*** The Number of Printout of TC ***

Private Function PrintVoucher(xYearCode As String, xtype As String, xPrefix As String, xsrl As String, xdesignname As String)
    Dim msqlstr As String, mpage As String, i As Integer
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    mpage = 1
    For i = 0 To mpage - 1
    Dim rsDocDesign As New ADODB.Recordset
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatformats where code='" + xdesignname + "'", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            mBodyTop = Val(Mid(rsDocDesign.Fields("Dividers"), 7, 5))
            mBodyBottom = Val(Mid(rsDocDesign.Fields("Dividers"), 13, 5))
            mBase1 = "Gatepass"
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
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            msqlstr = "   from gatepassentry " _
                        & " Inner join stock on stock.branch = 'HO' And Stock.Yearcode = LEFT(gatepassentry.chlnnumber,11) And Stock.Type = substring(gatepassentry.chlnnumber,12,3) " _
                        & " And stock.Prefix = Substring(gatepassentry.chlnnumber,15,8) and Stock.Sno = substring(gatepassentry.chlnnumber,23,5) " _
                        & " and stock.srl = RIGHT(gatepassentry.chlnnumber,6) Inner join orders on Orders.branch = 'HO' And Orders.Yearcode = LEFT(gatepassentry.Ordnumber,11) And Orders.Type = substring(gatepassentry.Ordnumber,12,3) " _
                        & " And Orders.Prefix = Substring(gatepassentry.Ordnumber,15,8) and Orders.srl = RIGHT(gatepassentry.Ordnumber,6) " _
                        & " Where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "'"
                
            Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        
        'Col.Header Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
                    msqlstr = "   from gatepassentry " _
                        & " Inner join stock on stock.branch = 'HO' And Stock.Yearcode = LEFT(gatepassentry.chlnnumber,11) And Stock.Type = substring(gatepassentry.chlnnumber,12,3) " _
                        & " And stock.Prefix = Substring(gatepassentry.chlnnumber,15,8) and Stock.Sno = substring(gatepassentry.chlnnumber,23,5) " _
                        & " and stock.srl = RIGHT(gatepassentry.chlnnumber,6) Inner join orders on Orders.branch = 'HO' And Orders.Yearcode = LEFT(gatepassentry.Ordnumber,11) And Orders.Type = substring(gatepassentry.Ordnumber,12,3) " _
                        & " And Orders.Prefix = Substring(gatepassentry.Ordnumber,15,8) and Orders.srl = RIGHT(gatepassentry.Ordnumber,6) " _
                        & " Where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "'"
        
            Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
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
    If gCompany = "SURAJ" Then
        rsData.Open "select * from Gatepassentry where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "'   order by grnsno", CnnDatabase, adOpenStatic, adLockReadOnly
    Else
        rsData.Open "select * from Gatepassentry where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "'   order by grnsno", CnnDatabase, adOpenStatic, adLockReadOnly
    End If
    If rsData.EOF = False Then
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        rsData.MoveFirst
        mtop = 0
        Do Until rsData.EOF
                    msqlstr = "   from gatepassentry " _
                        & " Inner join stock on stock.branch = 'HO' And Stock.Yearcode = LEFT(gatepassentry.chlnnumber,11) And Stock.Type = substring(gatepassentry.chlnnumber,12,3) " _
                        & " And stock.Prefix = Substring(gatepassentry.chlnnumber,15,8) and Stock.Sno = substring(gatepassentry.chlnnumber,23,5) " _
                        & " and stock.srl = RIGHT(gatepassentry.chlnnumber,6) Inner join orders on Orders.branch = 'HO' And Orders.Yearcode = LEFT(gatepassentry.Ordnumber,11) And Orders.Type = substring(gatepassentry.Ordnumber,12,3) " _
                        & " And Orders.Prefix = Substring(gatepassentry.Ordnumber,15,8) and Orders.srl = RIGHT(gatepassentry.Ordnumber,6) " _
                        & " Where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "' And grnsno = '" + rsData!grnSno + "'"
         
            'If (mtop + mBodyTop) >= mBodyBottom Then
            If (mtop + mBodyTop) >= mBodyBottom Then
                rsDocDesign.Close
                'rsDocDesign1.Close
                mtop = 0
                PageBreak xdesignname, xYearCode, xtype, xPrefix, xsrl
                rsDocDesign.CursorLocation = adUseClient
                rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyTop)) + " and y1<=" + Trim(Str(mBodyBottom)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
                        msqlstr = "   from gatepassentry " _
                        & " Inner join stock on stock.branch = 'HO' And Stock.Yearcode = LEFT(gatepassentry.chlnnumber,11) And Stock.Type = substring(gatepassentry.chlnnumber,12,3) " _
                        & " And stock.Prefix = Substring(gatepassentry.chlnnumber,15,8) and Stock.Sno = substring(gatepassentry.chlnnumber,23,5) " _
                        & " and stock.srl = RIGHT(gatepassentry.chlnnumber,6) Inner join orders on Orders.branch = 'HO' And Orders.Yearcode = LEFT(gatepassentry.Ordnumber,11) And Orders.Type = substring(gatepassentry.Ordnumber,12,3) " _
                        & " And Orders.Prefix = Substring(gatepassentry.Ordnumber,15,8) and Orders.srl = RIGHT(gatepassentry.Ordnumber,6) " _
                        & " Where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "' And grnsno = '" + rsData!grnSno + "'"
         
         'transferintextfile msqlstr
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
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            'msqlstr = " from AddonSG" _
            '    & " Left Outer Join Stock on Stock.YearCode=Left(AddonSG.F001,11) And Stock.Branch=AddonSG.Branch " _
            '    & "   And Stock.Type=SubString(AddonSG.F012,12,3) And Stock.Prefix=SubString(AddonSG.F012,15,8)" _
            '    & "   And Stock.Sno=SubString(AddonSG.F012,23,5) And Stock.Srl=SubString(AddonSG.F012,28,7)"
                       msqlstr = "   from gatepassentry " _
                        & " Inner join stock on stock.branch = 'HO' And Stock.Yearcode = LEFT(gatepassentry.chlnnumber,11) And Stock.Type = substring(gatepassentry.chlnnumber,12,3) " _
                        & " And stock.Prefix = Substring(gatepassentry.chlnnumber,15,8) and Stock.Sno = substring(gatepassentry.chlnnumber,23,5) " _
                        & " and stock.srl = RIGHT(gatepassentry.chlnnumber,6) Inner join orders on Orders.branch = 'HO' And Orders.Yearcode = LEFT(gatepassentry.Ordnumber,11) And Orders.Type = substring(gatepassentry.Ordnumber,12,3) " _
                        & " And Orders.Prefix = Substring(gatepassentry.Ordnumber,15,8) and Orders.srl = RIGHT(gatepassentry.Ordnumber,6) " _
                        & " Where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "'"
                     Call PrintDocHeader(rsDocDesign, msqlstr, 100, 100)
        End If
        rsDocDesign.Close
        Printer.EndDoc
        firstpage = False
        multiplepage = False
        lastpage = False
        pageno = 0
    Next
End Function
Private Function PageBreak(xdesignname As String, xYearCode As String, xtype As String, xPrefix As String, xsrl As String)
    multiplepage = True
    lastpage = False
    'Footer Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
                      msqlstr = "   from gatepassentry " _
                        & " Inner join stock on stock.branch = 'HO' And Stock.Yearcode = LEFT(gatepassentry.chlnnumber,11) And Stock.Type = substring(gatepassentry.chlnnumber,12,3) " _
                        & " And stock.Prefix = Substring(gatepassentry.chlnnumber,15,8) and Stock.Sno = substring(gatepassentry.chlnnumber,23,5) " _
                        & " and stock.srl = RIGHT(gatepassentry.chlnnumber,6) Inner join orders on Orders.branch = 'HO' And Orders.Yearcode = LEFT(gatepassentry.Ordnumber,11) And Orders.Type = substring(gatepassentry.Ordnumber,12,3) " _
                        & " And Orders.Prefix = Substring(gatepassentry.Ordnumber,15,8) and Orders.srl = RIGHT(gatepassentry.Ordnumber,6) " _
                        & " Where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "' Order BY grnSno"
             
        
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
    
    Printer.NewPage
    pageno = pageno + 1
    
    'Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1<" + Trim(Str(mColHeader)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
              msqlstr = "   from gatepassentry " _
                        & " Inner join stock on stock.branch = 'HO' And Stock.Yearcode = LEFT(gatepassentry.chlnnumber,11) And Stock.Type = substring(gatepassentry.chlnnumber,12,3) " _
                        & " And stock.Prefix = Substring(gatepassentry.chlnnumber,15,8) and Stock.Sno = substring(gatepassentry.chlnnumber,23,5) " _
                        & " and stock.srl = RIGHT(gatepassentry.chlnnumber,6) Inner join orders on Orders.branch = 'HO' And Orders.Yearcode = LEFT(gatepassentry.Ordnumber,11) And Orders.Type = substring(gatepassentry.Ordnumber,12,3) " _
                        & " And Orders.Prefix = Substring(gatepassentry.Ordnumber,15,8) and Orders.srl = RIGHT(gatepassentry.Ordnumber,6) " _
                        & " Where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "' Order BY grnSno"
             
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
       
    'Col.Header Part
    rsDocDesign.CursorLocation = adUseClient
    rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
    If rsDocDesign.EOF = False Then
              msqlstr = "   from gatepassentry " _
                        & " Inner join stock on stock.branch = 'HO' And Stock.Yearcode = LEFT(gatepassentry.chlnnumber,11) And Stock.Type = substring(gatepassentry.chlnnumber,12,3) " _
                        & " And stock.Prefix = Substring(gatepassentry.chlnnumber,15,8) and Stock.Sno = substring(gatepassentry.chlnnumber,23,5) " _
                        & " and stock.srl = RIGHT(gatepassentry.chlnnumber,6) Inner join orders on Orders.branch = 'HO' And Orders.Yearcode = LEFT(gatepassentry.Ordnumber,11) And Orders.Type = substring(gatepassentry.Ordnumber,12,3) " _
                        & " And Orders.Prefix = Substring(gatepassentry.Ordnumber,15,8) and Orders.srl = RIGHT(gatepassentry.Ordnumber,6) " _
                        & " Where Gpno = '" + TxtGNo.text + "' and gpdate = '" + Format(txtDate.Value, "DD-MMM-YYYY") + "' Order BY grnSno"
             
        Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
    End If
    rsDocDesign.Close
End Function
Private Sub txtValue_Change()
    If Grid.ColSel = "16" Or Grid.ColSel = "18" Then
        If Grid.ColSel = "16" Then
            If Val(Grid.TextMatrix(Grid.RowSel, 16)) + Val(Grid.TextMatrix(Grid.RowSel, 18)) > Val(Grid.TextMatrix(Grid.RowSel, 7)) Then
                Grid.TextMatrix(Grid.RowSel, 16) = Val(Grid.TextMatrix(Grid.RowSel, 7))
                Grid.TextMatrix(Grid.RowSel, 18) = 0
            ElseIf Val(txtValue.text) > Val(Grid.TextMatrix(Grid.RowSel, 7)) Then
                Grid.TextMatrix(Grid.RowSel, 16) = Val(Grid.TextMatrix(Grid.RowSel, 7))
            ElseIf Val(txtValue.text) + Val(Grid.TextMatrix(Grid.RowSel, 18)) > Val(Grid.TextMatrix(Grid.RowSel, 7)) Then
                Grid.TextMatrix(Grid.RowSel, 16) = Val(Grid.TextMatrix(Grid.RowSel, 7)) - Val(Grid.TextMatrix(Grid.RowSel, 18))
            Else
                Grid.TextMatrix(Grid.RowSel, 16) = Val(txtValue.text)
            End If
        End If
        If Grid.ColSel = "18" Then
            If Val(Grid.TextMatrix(Grid.RowSel, 16)) + Val(txtValue.text) > Val(Grid.TextMatrix(Grid.RowSel, 7)) Then
                Grid.TextMatrix(Grid.RowSel, 18) = Val(Grid.TextMatrix(Grid.RowSel, 7)) - Val(Grid.TextMatrix(Grid.RowSel, 16))
                'Grid.TextMatrix(Grid.RowSel, 18) = 0
            ElseIf Val(txtValue.text) + Val(Grid.TextMatrix(Grid.RowSel, 18)) > Val(Grid.TextMatrix(Grid.RowSel, 7)) Then
                Grid.TextMatrix(Grid.RowSel, 18) = 0
            ElseIf Val(txtValue.text) > Val(Grid.TextMatrix(Grid.RowSel, 7)) Then
                Grid.TextMatrix(Grid.RowSel, 18) = Val(Grid.TextMatrix(Grid.RowSel, 7)) - Val(Grid.TextMatrix(Grid.RowSel, 16))
            Else
                Grid.TextMatrix(Grid.RowSel, 18) = Val(txtValue.text)
            End If
        End If
    End If
End Sub
Private Sub txtValue_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
         txtValue.Visible = False
    End If
End Sub
