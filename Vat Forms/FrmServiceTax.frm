VERSION 5.00
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{9B3511F7-7F9B-44C4-B34A-3A04E018851B}#1.0#0"; "XButtons69.OCX"
Begin VB.Form FrmServiceTax 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Service Tax"
   ClientHeight    =   5025
   ClientLeft      =   4170
   ClientTop       =   2820
   ClientWidth     =   10575
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "FrmServiceTax.frx":0000
   ScaleHeight     =   5025
   ScaleWidth      =   10575
   Begin VB.TextBox txtcess 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9960
      TabIndex        =   17
      Text            =   "2"
      Top             =   3120
      Width           =   375
   End
   Begin VB.TextBox txtBed 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9960
      TabIndex        =   16
      Text            =   "12"
      Top             =   2760
      Width           =   375
   End
   Begin VB.TextBox txtshe 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   9960
      TabIndex        =   15
      Text            =   "1"
      Top             =   3480
      Width           =   375
   End
   Begin VB.ListBox LstParty 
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
      Height          =   1380
      Left            =   5520
      Style           =   1  'Checkbox
      TabIndex        =   12
      Top             =   960
      Width           =   4935
   End
   Begin VB.ComboBox CmbBranch 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   5520
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   480
      Width           =   3135
   End
   Begin MSComCtl2.DTPicker DTPStart 
      Height          =   330
      Left            =   5520
      TabIndex        =   4
      Top             =   3960
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   102432769
      CurrentDate     =   40355
   End
   Begin MSComCtl2.DTPicker DTPEnd 
      Height          =   330
      Left            =   8160
      TabIndex        =   5
      Top             =   3960
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   102432769
      CurrentDate     =   40355
   End
   Begin ProjetXPButton.XPButton CmdGenerate 
      DragIcon        =   "FrmServiceTax.frx":9CBC
      Height          =   495
      Left            =   8760
      TabIndex        =   11
      Top             =   4440
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   873
      Caption         =   "&Generate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin XButtons69.XButton69 CmdAllTax 
      Height          =   300
      Left            =   10150
      TabIndex        =   13
      Top             =   650
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      ForeColor       =   0
      TextJustify     =   0
      ImageLeft       =   2
      Picture         =   "FrmServiceTax.frx":9FC6
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   526170
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "BED. On Service Tax (%)"
      Height          =   255
      Left            =   7320
      TabIndex        =   20
      Top             =   2760
      Width           =   2295
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7320
      TabIndex        =   21
      Top             =   2760
      Width           =   2055
   End
   Begin VB.Shape Shape2 
      Height          =   1215
      Left            =   7200
      Top             =   2640
      Width           =   3255
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "CESS On Service Tax (%)"
      Height          =   255
      Left            =   7320
      TabIndex        =   19
      Top             =   3120
      Width           =   2295
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "SHECESS On Service Tax (%)"
      Height          =   255
      Left            =   7320
      TabIndex        =   18
      Top             =   3480
      Width           =   2535
   End
   Begin MSForms.Label Label3 
      Height          =   360
      Left            =   7200
      TabIndex        =   14
      Top             =   2400
      Width           =   1695
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Tax Bifurcation"
      Size            =   "2990;635"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label Label1 
      Height          =   240
      Left            =   4440
      TabIndex        =   10
      Top             =   2640
      Width           =   990
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Freight"
      Size            =   "1746;423"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.OptionButton OBJOutward 
      Height          =   330
      Left            =   5640
      TabIndex        =   9
      Top             =   2925
      Width           =   1365
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "2408;582"
      Value           =   "0"
      Caption         =   "OUTWARD"
      FontName        =   "Arial"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin VB.Shape Shape1 
      Height          =   615
      Left            =   5520
      Top             =   2640
      Width           =   1575
   End
   Begin MSForms.OptionButton OBJInward 
      Height          =   330
      Left            =   5640
      TabIndex        =   8
      Top             =   2640
      Width           =   1365
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "2408;582"
      Value           =   "0"
      Caption         =   "INWARD"
      FontName        =   "Arial"
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.Label LblToDate 
      Height          =   255
      Left            =   7320
      TabIndex        =   7
      Top             =   4005
      Width           =   855
      BackColor       =   16777215
      VariousPropertyBits=   8388627
      Caption         =   "To Date"
      Size            =   "1508;450"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label Lblfromdate 
      Height          =   255
      Left            =   4440
      TabIndex        =   6
      Top             =   4005
      Width           =   975
      BackColor       =   16777215
      VariousPropertyBits=   8388627
      Caption         =   "From Date"
      Size            =   "1720;450"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label Label2 
      Height          =   240
      Left            =   4440
      TabIndex        =   3
      Top             =   960
      Width           =   510
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Party"
      Size            =   "900;423"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Service Tax"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   360
      Left            =   6600
      TabIndex        =   2
      Top             =   0
      Width           =   1785
   End
   Begin MSForms.Label lblqrt 
      Height          =   240
      Left            =   4440
      TabIndex        =   1
      Top             =   480
      Width           =   690
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Branch"
      Size            =   "1217;423"
      FontName        =   "Arial"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00008080&
      X1              =   4320
      X2              =   4320
      Y1              =   120
      Y2              =   4920
   End
End
Attribute VB_Name = "FrmServiceTax"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mConnData As New ADODB.Connection, mConnTfat As New ADODB.Connection
Public mRs As New ADODB.Recordset
Public mRs1 As New ADODB.Recordset
Public mRs2 As New ADODB.Recordset
Public mRs3 As New ADODB.Recordset
Public mtax As New ADODB.Recordset
Public mBookType As New ADODB.Recordset
Public Database As String
Public nTfat As String, Server As String
Public mCount As Integer
Public SelBook As String
Public SelTax As String
Public Lcount As Integer
Public mBranch As String
Public mFtype As String

Private Sub CmdAllTax_Click()
    If LstParty.ListCount <> Lcount Then
        Lcount = 0
        Do While LstParty.ListCount <> Lcount
            LstParty.Selected(Lcount) = True
            Lcount = Lcount + 1
        Loop
        'CmdSelectAll.Caption = "UnSelect All"
    ElseIf LstParty.ListCount = Lcount Then
        Lcount = Lcount - 1
        Do While Lcount <> -1
            If Lcount <> -1 Then
                LstParty.Selected(Lcount) = False
                Lcount = Lcount - 1
            End If
        Loop
        'CmdSelectAll.Caption = "Select All"
    End If
End Sub

Private Sub CmdGenerate_Click()
    mCount = 0
    SelBook = ""
    Do While mCount <> LstParty.ListCount
        If LstParty.Selected(mCount) = True Then
            SelBook = SelBook + "'" + LstParty.List(mCount) + "',"
        End If
            mCount = mCount + 1
    Loop
    If OBJInward.Value = False And OBJOutward.Value = False Then
        MsgBox "Freight Type Not selected", vbInformation + vbOKCancel, "T.Fat ERP"
        Exit Sub
    Else
        If OBJInward.Value = True Then
            mFtype = ""
            mFtype = "075101645"
        ElseIf OBJOutward.Value = True Then
            mFtype = ""
            mFtype = "075101758"
        End If
        If SelBook <> "" Then SelBook = Mid(SelBook, 1, Len(SelBook) - 1)
        Call Register
    End If
    
End Sub

Private Sub Form_Load()
   'Call Main
   ' nTfat = nTfat
    'Server = "(Local)"
    Server = "(LOCAL)"
    DTPStart.Value = Now
    DTPEnd.Value = Now
    nTfat = "nTfatSet"
    mConnTfat.Open ("Provider=SQLOLEDB.1;Uid=SA;Data Source=" & Server & ";Initial Catalog=" & nTfat & "")
    mRs.Open "Select Name From TfatBranch where code ='HO'", mConnTfat, adOpenDynamic, adLockReadOnly
    CmbBranch.Clear
    Do While mRs.EOF <> True
        CmbBranch.AddItem mRs!Name
        mRs.MoveNext
    Loop
    mRs.Close
    CmbBranch.Text = CmbBranch.List(0)
    Database = "Nature001"
    mConnData.Open ("Provider=SQLOLEDB.1;UID=SA;Data Source=" & Server & ";Initial Catalog=" & Database & " ")
    
    
    ' for Fill Party in Listbox
    Dim sqlstring As String
    mtax.Open "select Name as party from Master where Flag='L' order by Name ", mConnData, adOpenDynamic, adLockReadOnly
    LstParty.Clear
    Do While mtax.EOF <> True
        LstParty.AddItem mtax!Party
        mtax.MoveNext
    Loop
    mtax.Close
     
End Sub

Private Function Register()
   Dim sqlstr As String
   Dim FDate As Variant
   Dim Edate As Variant
   Dim a As Integer
   Dim r As Integer
   Dim c As Integer
   Dim mq As New ADODB.Recordset
   Dim stax As Variant
   Dim shess As Variant
   Dim Cess As Variant
         
   mRs.Open "Select code From TfatBranch where name ='" + CmbBranch.Text + "'", mConnTfat, adOpenDynamic, adLockReadOnly
   mBranch = mRs!code
   mRs.Close
            Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            Set OExcel = CreateObject("Excel.Application")
            OExcel.Visible = True
            Set oBook = OExcel.Workbooks.Add
            'Add data to cells of the first worksheet in the new workbook
            Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            'oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            
            oSheet.Range("A1:K1").Select
            Selection.Merge
            'oSheet.Rows.Cells(1, 1).Formula = "SERVICE TAX PAYBLE"
            oSheet.Rows.Cells(1, 1).Formula = ""
            oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(2, 1).Formula = "Knack Packaging"
            oSheet.Rows.Cells(3, 1).Formula = CmbBranch.Text
            oSheet.Rows.Cells(4, 1).Formula = "Tax Period  :  " & Format(DTPStart.Value, "DD-MMM-YYYY") & "  To  " & Format(DTPEnd.Value, "DD-MMM-YYYY") & ""
            
            oSheet.Range("A5:K5").Select
            Selection.Merge
            If OBJInward.Value = True Then
                oSheet.Rows.Cells(5, 1).Formula = "SERVICE TAX PAYBLE FOR FREIGHT INWARD"
            Else
                oSheet.Rows.Cells(5, 1).Formula = "SERVICE TAX PAYBLE FOR FREIGHT OUTWARD"
            End If
            oSheet.Rows.Cells(5, 1).HorizontalAlignment = xlCenter
            
            oSheet.Rows.Cells(6, 1).Formula = "SR NO."
            oSheet.Rows.Cells(6, 2).Formula = "TAX & INVOICE NO"
            oSheet.Rows.Cells(6, 3).Formula = "PARTY NAME"
            oSheet.Rows.Cells(6, 4).Formula = "BILL Amt."
            oSheet.Rows.Cells(6, 5).Formula = "ST. PAYBLE BILL Amt."
            oSheet.Rows.Cells(6, 6).Formula = "REBATE @ 75%"
            oSheet.Rows.Cells(6, 7).Formula = "ST.LIABILITY BILL Amt. @ 25%"
            oSheet.Rows.Cells(6, 8).Formula = "EXCISE @ 12%"
            oSheet.Rows.Cells(6, 9).Formula = "CESS @ 2%"
            oSheet.Rows.Cells(6, 10).Formula = "SHE   @ 1%"
            oSheet.Rows.Cells(6, 11).Formula = "TOTAL ST. PAYBLE Amt."
            
            oSheet.Rows.Cells(6, 1).Select
            ActiveCell.RowHeight = 45
            oSheet.Range("A1:K6").Font.Bold = True
            
            oSheet.Range("A6:A1000").WrapText = True
            oSheet.Range("B6:B1000").WrapText = True
            oSheet.Range("C6:C1000").WrapText = True
            oSheet.Range("E6:E1000").WrapText = True
            oSheet.Range("F6:F1000").WrapText = True
            oSheet.Range("G6:G1000").WrapText = True
            oSheet.Range("H6:H1000").WrapText = True
            oSheet.Range("I6:I1000").WrapText = True
            oSheet.Range("J6:J1000").WrapText = True
            oSheet.Range("K6:K1000").WrapText = True
            
            oSheet.Range("A5:K6").VerticalAlignment = xlCenter
            oSheet.Range("A5:K6").Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Range("A5:K6").Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Range("A5:K6").Borders(xlRight).LineStyle = xlContinuous
            oSheet.Range("A5:K6").Borders(xlTop).LineStyle = xlContinuous
        
            oSheet.Range("A6:A1000").ColumnWidth = 4.57
            oSheet.Range("B6:B1000").ColumnWidth = 11.29
            oSheet.Range("C6:C1000").ColumnWidth = 37.57
            oSheet.Range("D6:D1000").ColumnWidth = 9.43
            oSheet.Range("E6:E1000").ColumnWidth = 10.57
            oSheet.Range("F6:F1000").ColumnWidth = 8.57
            oSheet.Range("G6:G1000").ColumnWidth = 10.14
            oSheet.Range("H6:H1000").ColumnWidth = 7.57
            oSheet.Range("I6:I1000").ColumnWidth = 6.29
            oSheet.Range("J6:J1000").ColumnWidth = 6.29
            oSheet.Range("K6:K1000").ColumnWidth = 9.43
    
            Dim mTableCheck As New ADODB.Recordset
                mTableCheck.Open "Select Count(*) From Sysobjects Where Name = 'TempData'", mConnData, adOpenDynamic, adLockReadOnly
            If mTableCheck.Fields(0) = 1 Then
                mConnData.Execute "Drop table TempData"
            End If
            
            
            Dim mSqlStr As String
            mSqlStr = ""
           
            mSqlStr = "select * into Tempdata from ("
            mSqlStr = mSqlStr + "(Select Branch+YearCode+TYPE+Prefix+Srl as Link,F005 as Per From AddonBP Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F005>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F002 From AddonBR Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F002 From AddonCR Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F002 From AddOnCN Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F002 From AddOnDN Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F002 From AddOnGJ Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F002 From AddOnHP Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F017 From AddOnNP Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F017>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F003 From AddOnNS Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F003>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F046 From AddOnXS Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F046>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F002 From AddOnRP Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0) "
            mSqlStr = mSqlStr + "Union all (Select Branch+YearCode+TYPE+Prefix+Srl,F050 From AddOnRS Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F050>0)) as a"

'            msqlstr = "select * into  tempdata from ((Select Branch+YearCode+TYPE+Prefix+Srl as link,F002 as Per From AddOnRP Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0)"
'            msqlstr = msqlstr + "union all (Select Branch+YearCode+TYPE+Prefix+Srl as link,F002 as Per From AddOnCN Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0)"
'            msqlstr = msqlstr + "union all (Select Branch+YearCode+TYPE+Prefix+Srl as link,F002 as Per From AddOnGJ Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0)"
'            msqlstr = msqlstr + "union all (Select Branch+YearCode+TYPE+Prefix+Srl as link,F002 as Per From AddOnDN Where Branch = '" + mBranch + "' And convert(varchar(10),docdate,103) between '" + Format(DTPStart.Value, "dd/mm/yyyy") + "' And '" + Format(DTPEnd.Value, "dd/mm/yyyy") + "' And F002>0)) as a"
            mConnData.Execute mSqlStr
            
            If SelBook <> "" Then
                mSqlStr = ""
                mSqlStr = "Select '' as Sno,Ledger.Type+'-'+Ledger.Srl as TypeSrl,Master.Name as party,Ledger.Debit,"
                mSqlStr = mSqlStr + "(select Per From Tempdata where Link=Ledger.Branch+Ledger.YearCode+Ledger.Type+Ledger.Prefix+Ledger.Srl) as Per,0 as STLia,0 as Bed,0 as Cess,0 as she,0 as tot,0 as mtot from Ledger "
                mSqlStr = mSqlStr + "inner join Master on Master.Code=Ledger.AltCode "
                mSqlStr = mSqlStr + "Where Branch+YearCode+Type+Prefix+Srl In (Select Link From TempData) and Branch = '" + mBranch + "' And DocDate Between '" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' And '" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "' and ledger.code='" + mFtype + "' and master.name in ( " + SelBook + ") order by ledger.docdate"
            Else
                mSqlStr = ""
                mSqlStr = "Select '' as Sno,Ledger.Type+'-'+Ledger.Srl as TypeSrl,Master.Name as party,Ledger.Debit,"
                mSqlStr = mSqlStr + "(select Per From Tempdata where Link=Ledger.Branch+Ledger.YearCode+Ledger.Type+Ledger.Prefix+Ledger.Srl) as Per,0 as STLia,0 as Bed,0 as Cess,0 as she,0 as tot,0 as mtot from Ledger "
                mSqlStr = mSqlStr + "inner join Master on Master.Code=Ledger.AltCode "
                mSqlStr = mSqlStr + "Where Branch+YearCode+Type+Prefix+Srl In (Select Link From TempData) and Branch = '" + mBranch + "' And DocDate Between '" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' And '" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "' and ledger.code='" + mFtype + "' order by ledger.docdate"
            End If
            
            Set mRs = Nothing
            mRs.Open mSqlStr, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer
            Dim mBillAmt As String, mStPay As String, mRebate As String, mSTLia As String, mExcise As String, mCess As String, mShe As String, mTotal As String, mRows As String
            z = 0
            For Row = 0 To mRs.RecordCount - 1
                For Col = 0 To mRs.Fields.Count - 1
                    If Col = 0 Then
                        z = z + 1
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = z
                        
                    ElseIf Col = 1 Or Col = 2 Then
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = mRs.Fields(Col)
                    ElseIf Col = 3 Then
                            oSheet.Rows.Cells(Row + 7, Col + 1).Formula = Val(mRs.Fields(3))
                            mBillAmt = Val(mBillAmt) + Val(mRs.Fields(3))
                    ElseIf Col = 4 Then
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = Val(mRs.Fields(4))
                        mStPay = Val(mStPay) + Val(mRs.Fields(4))
                    ElseIf Col = 5 Then
                        Dim Rb As String
                        Rb = ""
                        Rb = Val(mRs.Fields(4)) * 75 / 100
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = Round(Val(Rb), 0)
                        mRebate = Val(mRebate) + Round(Val(Rb), 0)
                    ElseIf Col = 6 Then
                        Dim ST As String
                        ST = ""
                        ST = Val(mRs.Fields(4)) * 25 / 100
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = Round(Val(ST), 0)
                        mSTLia = Val(mSTLia) + Round(Val(ST), 0)
                    ElseIf Col = 7 Then
                        Dim bed As String
                        bed = ""
                        bed = ST * Val(txtBed.Text) / 100
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = Round(Val(bed), 0)
                        mExcise = Val(mExcise) + Round(Val(bed), 0)
                    ElseIf Col = 8 Then
                        Dim Css As String
                        Css = ""
                        Css = Val(bed) * Val(txtcess.Text) / 100
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = Round(Val(Css), 0)
                        mCess = Val(mCess) + Round(Val(Css), 0)
                    ElseIf Col = 9 Then
                        Dim She As String
                        She = ""
                        She = Val(bed) * Val(txtshe.Text) / 100
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = Round(Val(She), 0)
                        mShe = Val(mShe) + Round(Val(She), 0)
                    Else
                        oSheet.Rows.Cells(Row + 7, Col + 1).Formula = Round(Val(bed), 0) + Round(Val(Css), 0) + Round(Val(She), 0)
                        mTotal = Val(mTotal) + Round(Val(bed), 0) + Round(Val(Css), 0) + Round(Val(She), 0)
                    End If
                    oSheet.Cells(Row + 7, Col + 1).Borders.LineStyle = xlContinuous
                Next
                mRs.MoveNext
                mRows = Row + 1
            Next
            mRs.Close
            oSheet.Rows.Cells(Row + 7, 3).Formula = "Total"
            oSheet.Rows.Cells(Row + 7, 4).Formula = Val(mBillAmt)
            oSheet.Rows.Cells(Row + 7, 5).Formula = Val(mStPay)
            oSheet.Rows.Cells(Row + 7, 6).Formula = Val(mRebate)
            oSheet.Rows.Cells(Row + 7, 7).Formula = Val(mSTLia)
            oSheet.Rows.Cells(Row + 7, 8).Formula = Val(mExcise)
            oSheet.Rows.Cells(Row + 7, 9).Formula = Val(mCess)
            oSheet.Rows.Cells(Row + 7, 10).Formula = Val(mShe)
            oSheet.Rows.Cells(Row + 7, 11).Formula = Val(mTotal)
            
            oSheet.Rows.Cells(Row + 7, 1).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 2).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 3).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 4).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 5).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 6).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 7).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 8).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 9).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 10).Font.Bold = True
            oSheet.Rows.Cells(Row + 7, 11).Font.Bold = True
        
            Unload FrmServiceTax
        

End Function

Public Function findvalue(ByVal xsqlstr As String)
    findvalue = ""
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open xsqlstr, mConnData, adOpenStatic, adLockReadOnly, adCmdText
    If rs.RecordCount > 0 Then findvalue = rs.Fields(0)
    rs.Close
End Function
