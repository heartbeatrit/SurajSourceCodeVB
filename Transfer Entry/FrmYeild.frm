VERSION 5.00
Object = "{AE106030-6295-4032-B94A-58E066679281}#1.1#0"; "XButtons.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmYeild 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "Yield Sheet Report"
   ClientHeight    =   7725
   ClientLeft      =   3030
   ClientTop       =   2070
   ClientWidth     =   10575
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
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7725
   ScaleWidth      =   10575
   ShowInTaskbar   =   0   'False
   Visible         =   0   'False
   Begin VB.TextBox txtWonumber 
      Height          =   375
      Left            =   3480
      TabIndex        =   53
      Text            =   "Text4"
      Top             =   240
      Width           =   3495
   End
   Begin SSLProd.printdoc printdoc 
      Height          =   3735
      Left            =   3240
      TabIndex        =   50
      Top             =   1560
      Visible         =   0   'False
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   6588
   End
   Begin VB.TextBox TxtOrderFP 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   6000
      TabIndex        =   47
      Top             =   1080
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   375
      Left            =   2280
      TabIndex        =   46
      Top             =   1080
      Width           =   1335
      _ExtentX        =   2355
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
      Format          =   155254785
      CurrentDate     =   41157
   End
   Begin VB.TextBox Text3 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   6840
      TabIndex        =   45
      Top             =   6480
      Width           =   3495
   End
   Begin VB.TextBox Text2 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1560
      TabIndex        =   43
      Top             =   6480
      Width           =   3735
   End
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   8280
      TabIndex        =   41
      Top             =   6000
      Width           =   1935
   End
   Begin VB.TextBox TxtRLPer 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4920
      TabIndex        =   39
      Top             =   6000
      Width           =   1815
   End
   Begin VB.TextBox TxtFinishYield 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1560
      TabIndex        =   37
      Top             =   6000
      Width           =   1815
   End
   Begin VB.TextBox TxtTotal3 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9120
      TabIndex        =   35
      Top             =   4560
      Width           =   1215
   End
   Begin VB.TextBox TxtP3 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9120
      TabIndex        =   34
      Top             =   2520
      Width           =   1215
   End
   Begin VB.TextBox txtP2 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   7800
      TabIndex        =   33
      Top             =   2520
      Width           =   1215
   End
   Begin VB.TextBox txtP1 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   6480
      TabIndex        =   32
      Top             =   2520
      Width           =   1215
   End
   Begin VB.TextBox TxtRmk3 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9120
      TabIndex        =   31
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox TxtRmk2 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   7800
      TabIndex        =   30
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox TxtRmk1 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   6480
      TabIndex        =   29
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox TxtTotal2 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4200
      TabIndex        =   25
      Top             =   4560
      Width           =   1215
   End
   Begin VB.TextBox TxtTotal1 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1560
      TabIndex        =   24
      Top             =   4560
      Width           =   1215
   End
   Begin VB.TextBox TxtBl3 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4200
      TabIndex        =   23
      Top             =   3960
      Width           =   1215
   End
   Begin VB.TextBox txtBl2 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2880
      TabIndex        =   22
      Top             =   3960
      Width           =   1215
   End
   Begin VB.TextBox TxtBL1 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1560
      TabIndex        =   21
      Top             =   3960
      Width           =   1215
   End
   Begin VB.TextBox TxtScrap3 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4200
      TabIndex        =   20
      Top             =   3480
      Width           =   1215
   End
   Begin VB.TextBox TxtScrap2 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2880
      TabIndex        =   19
      Top             =   3480
      Width           =   1215
   End
   Begin VB.TextBox TxtScrap1 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1560
      TabIndex        =   18
      Top             =   3480
      Width           =   1215
   End
   Begin VB.TextBox TxtReject3 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4200
      TabIndex        =   17
      Top             =   3000
      Width           =   1215
   End
   Begin VB.TextBox TxtReject2 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2880
      TabIndex        =   16
      Top             =   3000
      Width           =   1215
   End
   Begin VB.TextBox TxtReject1 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1560
      TabIndex        =   15
      Top             =   3000
      Width           =   1215
   End
   Begin VB.TextBox TxtRl3 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4200
      TabIndex        =   14
      Top             =   2520
      Width           =   1215
   End
   Begin VB.TextBox TxtRl2 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2880
      TabIndex        =   13
      Top             =   2520
      Width           =   1215
   End
   Begin VB.TextBox TxtRl1 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1560
      TabIndex        =   12
      Top             =   2520
      Width           =   1215
   End
   Begin VB.TextBox TxtFk3 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   4200
      TabIndex        =   11
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox txtFk2 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2880
      TabIndex        =   10
      Top             =   2040
      Width           =   1215
   End
   Begin VB.TextBox txtFK1 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1560
      TabIndex        =   9
      Top             =   2040
      Width           =   1215
   End
   Begin XButtons.XButton cmdexit 
      Height          =   405
      Left            =   10080
      TabIndex        =   48
      Top             =   120
      Width           =   390
      _ExtentX        =   688
      _ExtentY        =   714
      ForeColor       =   0
      ImageLeft       =   3
      Picture         =   "FrmYeild.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   8521726
   End
   Begin XButtons.XButton cmdPrint 
      Height          =   465
      Left            =   7800
      TabIndex        =   49
      Top             =   7080
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Print"
      Picture         =   "FrmYeild.frx":055A
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   8521726
   End
   Begin XButtons.XButton cmdcancel 
      Height          =   465
      Left            =   9000
      TabIndex        =   51
      Top             =   7080
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   820
      ForeColor       =   0
      Caption         =   "&Cancel"
      Picture         =   "FrmYeild.frx":0AB4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   8521726
   End
   Begin XButtons.XButton cmdAccept 
      Height          =   405
      Left            =   240
      TabIndex        =   52
      Tag             =   "PROD"
      Top             =   240
      Width           =   2670
      _ExtentX        =   4710
      _ExtentY        =   714
      ForeColor       =   0
      Caption         =   "&Pick Lot No"
      Picture         =   "FrmYeild.frx":100E
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   8521726
   End
   Begin VB.Shape Shape1 
      Height          =   7695
      Left            =   0
      Top             =   0
      Width           =   10575
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "B.L. %"
      Height          =   375
      Left            =   5880
      TabIndex        =   44
      Top             =   6480
      Width           =   615
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap %"
      Height          =   375
      Left            =   240
      TabIndex        =   42
      Top             =   6480
      Width           =   975
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Reject %"
      Height          =   375
      Left            =   6960
      TabIndex        =   40
      Top             =   6000
      Width           =   975
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "RL/Excess %"
      Height          =   375
      Left            =   3600
      TabIndex        =   38
      Top             =   6000
      Width           =   1335
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Finish Yield %"
      Height          =   255
      Left            =   240
      TabIndex        =   36
      Top             =   6000
      Width           =   1215
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Total"
      Height          =   375
      Left            =   5640
      TabIndex        =   28
      Top             =   4560
      Width           =   615
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Pilger"
      Height          =   375
      Left            =   5640
      TabIndex        =   27
      Top             =   2520
      Width           =   615
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "RM Kg"
      Height          =   375
      Left            =   5640
      TabIndex        =   26
      Top             =   2040
      Width           =   615
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Total"
      Height          =   375
      Left            =   240
      TabIndex        =   8
      Top             =   4560
      Width           =   975
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "B.L."
      Height          =   375
      Left            =   240
      TabIndex        =   7
      Top             =   3960
      Width           =   975
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Scrap"
      Height          =   375
      Left            =   240
      TabIndex        =   6
      Top             =   3480
      Width           =   1215
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Reject"
      Height          =   375
      Left            =   240
      TabIndex        =   5
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "RL / Excess"
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   2520
      Width           =   1455
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Finish Kg"
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "RM TO Finish Yield"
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
      Left            =   8160
      TabIndex        =   2
      Top             =   1080
      Width           =   2055
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Order Full / Part "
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
      Left            =   4080
      TabIndex        =   1
      Top             =   1080
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Order Complete Dt."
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
      TabIndex        =   0
      Top             =   1080
      Width           =   2055
   End
End
Attribute VB_Name = "FrmYeild"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdaccept_Click()
 With frmpickdata
            'If gCompany <> "SURAJ" Then
                .mRepStr = " from workorder as a" & _
                    " inner join itemmaster on itemmaster.code=a.code" & _
                    " Where a.Pending<>0" & _
                    " order by a.docdate,a.type,a.srl"
                .mRepCode = "PICKDATA - WORKORDER"
                '.mFormOpen = frmmfg.Name
                .lblheading.Caption = "Pick from Work Order"
                .Tag = "WorkOrder"
                .Show vbModal
                txtWonumber.text = .Tag
                
                If gCompany = "PARIKH" And gKnack = False Then
                    cmdTimeValidate.Tag = ""
                    'FrmAddon.UpdateAddonValueManually "F003", ""
                    'FrmAddon.UpdateAddonValueManually "F004", ""
                    
                    If cmdTimeValidate.Visible = True Then
                        Dim mEndTime As String
                        'mEndTime = FindValue("Select Top 1 IsNull(OrdDate,'') From Stock where Type='" + gType + "'  Order by TouchValue Desc")
                        
                        'Edit by Ritesh on 18-Jun-2011
                        mEndTime = FindValue("Select Top 1 IsNull(OrdDate,'') From Stock where Type='" + gType + "' and  Machine = '" + cmbMachine.text + "' Order by TouchValue Desc")
                        If IsDate(mEndTime) = True Then
                            FrmTimeValidate.txtDateFrom.getdate Format(mEndTime, "dd/mm/yyyy")
                            FrmTimeValidate.txtStartTime.Value = Format(mEndTime, "hh:mm:ss")
                        End If
                    End If
                    
                    Dim mValue As String
                    mValue = FindValue("Select IsNull('F003~'+F003+'^'+'F004~'+F004+'^'+'F005~'+F005+'^'+'F006~'+F006+'^'+'F007~'+F007+'^'+'F008~'+F008+'^'+'F009~'+F009+'^'+'F010~'+F010+'^'+'F011~'+F011+'^'+'F012~'+F012+'^'+'F013~'+F013+'^'+'F014~'+F014,'') " _
                        & " From AddonMP where Convert(Varchar(1000),F003+F004+F005+F006+F007+F008+F009+F010+F011+F012+F013+F014)<>'' And YearCode+Type+Prefix+Srl+Branch In " _
                        & " (Select Top 1 YearCode+Type+Prefix+Srl+Branch From Stock " _
                        & "    where WoNumber='" + txtWonumber.text + "' And Docdate='" + MMddYY(DateDoc.mDate) + "' And SubType='MP')")
                    If InStr(mValue, "^") <> 0 Then
                        FrmAddon.UpdateAddonValueManually mValue
                    End If
                End If
            'End If
        End With
  Unload frmpickdata
End Sub

Private Sub cmdcancel_Click()
    TextBoxBlank Me
End Sub

Private Sub cmdexit_Click()
    Unload frmmain
    Unload Me
End Sub

Private Sub cmdprint_Click()
    printdoc.getdesigndata "DI"
    printdoc.Top = (Me.Height - printdoc.Height) / 2
    printdoc.Left = (Me.Width - printdoc.Width) / 2
    'Printdoc.txtcopy.Visible = True
    Text1.Visible = True
    printdoc.Visible = True
End Sub

Private Sub PrintDoc_cancelprint()
    printdoc.Visible = False
   ' txtcopy.Visible = False
End Sub
Private Sub printdoc_printdoc()
    pointerglass
    Call PrintVoucher(txtsrl.text, printdoc.mdesignname)
    printdoc.Visible = False
    txtcopy.Visible = True
    pointerdefault
End Sub

'*** The Number of Printout of TC ***

Private Function PrintVoucher(xsrl As String, xdesignname As String)
    Dim msqlstr As String, mpage As String, i As Integer
    serialno = 0
    mBodyTop = 0
    mBodyBottom = 0
    firstpage = True
    lastpage = False
    multiplepage = False
    pageno = 1
    mpage = txtcopy.text
    For i = 0 To mpage - 1
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatformats where code='" + xdesignname + "'", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            mBodyTop = Val(Mid(rsDocDesign.Fields("Dividers"), 7, 5))
            mBodyBottom = Val(Mid(rsDocDesign.Fields("Dividers"), 13, 5))
            mBase1 = "TCmaster"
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
            msqlstr = " from TCMaster " _
                & " Where Srl = '" + txtsrl.text + "'"
                
            'Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
        End If
        rsDocDesign.Close
        
        'Col.Header Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mColHeader)) + " and y1<" + Trim(Str(mBodyTop)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            msqlstr = " from AddonSG" _
                & " Where Srl = '" + txtsrl.text + "' " _
                
            'Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
        End If
        rsDocDesign.Close
        
        lastpage = True
        'Footer Part
        rsDocDesign.CursorLocation = adUseClient
        rsDocDesign.Open "select * from " + gnTfatSet + ".dbo.tfatform where format='" + xdesignname + "' and y1>=" + Trim(Str(mBodyBottom)) + " and y1<=" + Trim(Str(mEnd)) + " order by fldtype", CnnDatabase, adOpenStatic, adLockReadOnly
        If rsDocDesign.EOF = False Then
            'msqlstr = " from AddonSG" _
            '    & " Left Outer Join Stock on Stock.YearCode=Left(AddonSG.F001,11) And Stock.Branch=AddonSG.Branch " _
            '    & "   And Stock.Type=SubString(AddonSG.F012,12,3) And Stock.Prefix=SubString(AddonSG.F012,15,8)" _
            '    & "   And Stock.Sno=SubString(AddonSG.F012,23,5) And Stock.Srl=SubString(AddonSG.F012,28,7)"
            
           ' Call PrintDocHeader(rsDocDesign, msqlstr, mTopMargin, mLeftMargin)
        End If
        rsDocDesign.Close
        Printer.EndDoc
        firstpage = False
        multiplepage = False
        lastpage = False
        pageno = 0
    Next
End Function


