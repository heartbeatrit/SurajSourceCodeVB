VERSION 5.00
Object = "{E644C91B-78F7-4D86-8316-181A41A236A9}#1.0#0"; "XPButton.ocx"
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{9B3511F7-7F9B-44C4-B34A-3A04E018851B}#1.0#0"; "XButtons69.ocx"
Begin VB.Form frmVatForms 
   Appearance      =   0  'Flat
   BackColor       =   &H0096B6B1&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Vat Forms"
   ClientHeight    =   5655
   ClientLeft      =   4845
   ClientTop       =   2265
   ClientWidth     =   9120
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "Form1.frx":0ECA
   ScaleHeight     =   5655
   ScaleWidth      =   9120
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox CmbComp 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   930
      Left            =   5280
      Style           =   1  'Checkbox
      TabIndex        =   22
      Top             =   120
      Width           =   3735
   End
   Begin XButtons69.XButton69 CmdAllTax 
      Height          =   255
      Left            =   8760
      TabIndex        =   20
      Top             =   2520
      Visible         =   0   'False
      Width           =   255
      _ExtentX        =   450
      _ExtentY        =   450
      ForeColor       =   0
      TextJustify     =   0
      ImageLeft       =   0.533
      Picture         =   "Form1.frx":17139
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   263780
   End
   Begin VB.ListBox LstBooktype 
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
      Height          =   1650
      Left            =   4440
      Style           =   1  'Checkbox
      TabIndex        =   7
      Top             =   2760
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.ListBox LstTaxcode 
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
      Height          =   1650
      Left            =   6360
      Style           =   1  'Checkbox
      TabIndex        =   8
      Top             =   2760
      Visible         =   0   'False
      Width           =   2655
   End
   Begin MSComCtl2.DTPicker DTPStart 
      Height          =   330
      Left            =   5400
      TabIndex        =   9
      Top             =   4560
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   582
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
      Format          =   132251649
      CurrentDate     =   40355
   End
   Begin ProjetXPButton.XPButton CmdGenerate 
      DragIcon        =   "Form1.frx":17432
      Height          =   495
      Left            =   7320
      TabIndex        =   11
      Top             =   5040
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   873
      State           =   2
      Enabled         =   0   'False
      Caption         =   "&Generate"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComCtl2.DTPicker DTPEnd 
      Height          =   330
      Left            =   7680
      TabIndex        =   10
      Top             =   4560
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   582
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
      Format          =   132251649
      CurrentDate     =   40355
   End
   Begin XButtons69.XButton69 CmdAllBook 
      Height          =   255
      Left            =   5760
      TabIndex        =   21
      Top             =   2520
      Visible         =   0   'False
      Width           =   255
      _ExtentX        =   450
      _ExtentY        =   450
      ForeColor       =   0
      TextJustify     =   0
      ImageLeft       =   0.533
      Picture         =   "Form1.frx":1773C
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   263780
   End
   Begin XButtons69.XButton69 XButton691 
      Height          =   300
      Left            =   5000
      TabIndex        =   23
      Top             =   750
      Width           =   300
      _ExtentX        =   529
      _ExtentY        =   529
      ForeColor       =   0
      TextJustify     =   0
      ImageLeft       =   2
      Picture         =   "Form1.frx":17A35
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ContainerID     =   263780
   End
   Begin VB.Label lblWait 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Please Wait..."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   5160
      TabIndex        =   24
      Top             =   5160
      Width           =   1620
   End
   Begin MSForms.OptionButton OBTaxSummary 
      Height          =   375
      Left            =   4560
      TabIndex        =   19
      Top             =   1995
      Width           =   1815
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3201;661"
      Value           =   "0"
      Caption         =   "Tax Summary"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00528D7D&
      X1              =   4320
      X2              =   4320
      Y1              =   120
      Y2              =   5520
   End
   Begin MSForms.Label lblbooktype 
      Height          =   240
      Left            =   4440
      TabIndex        =   18
      Top             =   2520
      Visible         =   0   'False
      Width           =   1005
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Book Type"
      Size            =   "1773;423"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.OptionButton OBForm201ADN 
      Height          =   255
      Left            =   6600
      TabIndex        =   3
      Top             =   1320
      Visible         =   0   'False
      Width           =   2175
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3836;450"
      Value           =   "0"
      Caption         =   "Form 201A Debit Note"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.OptionButton OBForm201BCN 
      Height          =   255
      Left            =   6600
      TabIndex        =   4
      Top             =   1680
      Visible         =   0   'False
      Width           =   2295
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "4048;450"
      Value           =   "0"
      Caption         =   "Form 201B Credit Note"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label lbltax 
      Height          =   240
      Left            =   6360
      TabIndex        =   17
      Top             =   2520
      Visible         =   0   'False
      Width           =   885
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Tax Code"
      Size            =   "1561;423"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label Label2 
      Height          =   240
      Left            =   240
      TabIndex        =   16
      Top             =   1680
      Visible         =   0   'False
      Width           =   630
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Period"
      Size            =   "1111;423"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label Label1 
      Height          =   240
      Left            =   4440
      TabIndex        =   15
      Top             =   120
      Width           =   690
      BackColor       =   16777215
      VariousPropertyBits=   276824083
      Caption         =   "Branch"
      Size            =   "1217;423"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label LblToDate 
      Height          =   255
      Left            =   6840
      TabIndex        =   14
      Top             =   4560
      Width           =   855
      BackColor       =   16777215
      VariousPropertyBits=   8388627
      Caption         =   "To Date"
      Size            =   "1508;450"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   195
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.Label Lblfromdate 
      Height          =   255
      Left            =   4440
      TabIndex        =   13
      Top             =   4560
      Width           =   975
      BackColor       =   16777215
      VariousPropertyBits=   8388627
      Caption         =   "From Date"
      Size            =   "1720;450"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   180
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin VB.Shape Shape1 
      Height          =   1215
      Left            =   4440
      Top             =   1200
      Width           =   4575
   End
   Begin MSForms.OptionButton OBCstSales 
      Height          =   255
      Left            =   8280
      TabIndex        =   6
      Top             =   1800
      Visible         =   0   'False
      Width           =   1455
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "2566;450"
      Value           =   "0"
      Caption         =   "Cst Sales"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.OptionButton OBAppendixII 
      Height          =   375
      Left            =   6600
      TabIndex        =   5
      Top             =   1995
      Visible         =   0   'False
      Width           =   1815
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "3201;661"
      Value           =   "0"
      Caption         =   "Appendix - II"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.OptionButton OBForm201B 
      Height          =   255
      Left            =   4560
      TabIndex        =   2
      Top             =   1680
      Visible         =   0   'False
      Width           =   1455
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "2566;450"
      Value           =   "0"
      Caption         =   "Form 201B"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
   Begin MSForms.ComboBox CmbPeriod 
      Height          =   300
      Left            =   960
      TabIndex        =   12
      Top             =   1680
      Visible         =   0   'False
      Width           =   3255
      VariousPropertyBits=   746604571
      BorderStyle     =   1
      DisplayStyle    =   3
      Size            =   "5741;529"
      MatchEntry      =   1
      ShowDropButtonWhen=   2
      SpecialEffect   =   0
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.ComboBox CmbComp1 
      Height          =   300
      Left            =   960
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   1320
      Visible         =   0   'False
      Width           =   3255
      VariousPropertyBits=   746604571
      BackColor       =   16777215
      BorderStyle     =   1
      DisplayStyle    =   3
      Size            =   "5741;529"
      MatchEntry      =   1
      ShowDropButtonWhen=   2
      SpecialEffect   =   0
      FontName        =   "Tahoma"
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
   End
   Begin MSForms.OptionButton OBForm201A 
      Height          =   255
      Left            =   4560
      TabIndex        =   1
      Top             =   1320
      Visible         =   0   'False
      Width           =   1455
      VariousPropertyBits=   746588179
      BackColor       =   16777215
      ForeColor       =   -2147483630
      DisplayStyle    =   5
      Size            =   "2566;450"
      Value           =   "0"
      Caption         =   "Form 201A"
      FontName        =   "Tahoma"
      FontEffects     =   1073741825
      FontHeight      =   165
      FontCharSet     =   0
      FontPitchAndFamily=   2
      FontWeight      =   700
   End
End
Attribute VB_Name = "frmVatForms"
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
Public Lcount1 As Integer
Public Lcount2 As Integer
Public nBranch As String
Public gBranch As String
Private Sub CmbTax_Change()
    CmdGenerate.Enabled = True
End Sub

Private Sub CmdAllBook_Click()
    If LstBooktype.ListCount <> Lcount1 Then
        Lcount1 = 0
        Do While LstBooktype.ListCount <> Lcount1
            LstBooktype.Selected(Lcount1) = True
            Lcount1 = Lcount1 + 1
        Loop
        'CmdSelectAll.Caption = "UnSelect All"
    ElseIf LstBooktype.ListCount = Lcount1 Then
        Lcount1 = Lcount1 - 1
        Do While Lcount1 <> -1
            If Lcount1 <> -1 Then
                LstBooktype.Selected(Lcount1) = False
                Lcount1 = Lcount1 - 1
            End If
        Loop
        'CmdSelectAll.Caption = "Select All"
    End If
End Sub

Private Sub CmdAllTax_Click()
    If LstTaxcode.ListCount <> Lcount2 Then
        Lcount2 = 0
        Do While LstTaxcode.ListCount <> Lcount2
            LstTaxcode.Selected(Lcount2) = True
            Lcount2 = Lcount2 + 1
        Loop
        'CmdSelectAll.Caption = "UnSelect All"
    ElseIf LstTaxcode.ListCount = Lcount2 Then
        Lcount2 = Lcount2 - 1
        Do While Lcount2 <> -1
            If Lcount2 <> -1 Then
                LstTaxcode.Selected(Lcount2) = False
                Lcount2 = Lcount2 - 1
            End If
        Loop
        'CmdSelectAll.Caption = "Select All"
    End If
End Sub

Private Sub Form_Load()
   'Call Main
    'nTfat = nTfat
    Server = "(Local)"
    'Server = "Pankaj-PC"
    DTPStart.Value = Now
    DTPEnd.Value = Now
    nTfat = "nTfatSet"
    mConnTfat.Open ("Provider=SQLOLEDB.1;Uid=SA;Data Source=" & Server & ";Initial Catalog=" & nTfat & "")
    mRs.Open "Select Name From TfatBranch Where Code ='HO'", mConnTfat, adOpenDynamic, adLockReadOnly
    CmbComp.Clear
    Do While mRs.EOF <> True
        CmbComp.AddItem mRs!Name
        mRs.MoveNext
    Loop
    mRs.Close
    CmbComp.Text = CmbComp.List(0)
    Database = "Nature001"
    mConnData.Open ("Provider=SQLOLEDB.1;UID=SA;Data Source=" & Server & ";Initial Catalog=" & Database & " ")
    'mConnData.Close
    lblWait.Caption = ""
End Sub
 
Public Function findvalue(ByVal xsqlstr As String)
    findvalue = ""
    Dim rs As New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open xsqlstr, mConnTfat, adOpenStatic, adLockReadOnly, adCmdText
    If rs.RecordCount > 0 Then findvalue = rs.Fields(0)
    rs.Close
End Function

Private Sub CmbComp_Change()
        'mRs.Open "Select Convert(Varchar,StartDate,105)+' - '+Convert(Varchar,LastDate ,105)+'-'+DatabaseName From TfatPerd Where Code='" & Mid(CmbComp.Text, 1, 3) & "' Order by PerdCode", mConnTfat, adOpenDynamic, adLockReadOnly
        mRs.Open "Select Convert(Varchar,StartDate,105)+' - '+Convert(Varchar,LastDate ,105) From TfatPerd Where Code='" & Mid(CmbComp.Text, 1, 3) & "' Order by PerdCode", mConnTfat, adOpenDynamic, adLockReadOnly
        CmbPeriod.Clear
        Do While mRs.EOF <> True
            CmbPeriod.AddItem mRs.Fields(0)
            mRs.MoveNext
        Loop
        mRs.Close
End Sub
Private Sub CmdGenerate_Click()
    lblWait.Caption = "Please Wait..."
    CmdGenerate.Enabled = False
    mCount = 0
    SelBook = ""
    Do While mCount <> LstBooktype.ListCount
        If LstBooktype.Selected(mCount) = True Then
            SelBook = SelBook + "'" + Mid(LstBooktype.List(mCount), 1, 6) + "',"
        End If
            mCount = mCount + 1
    Loop
    If OBTaxSummary.Value = False Then
        If SelBook = "" Then
            MsgBox "Book Not selected", vbInformation + vbOKCancel, "Vat Forms"
            SelBook = ""
            Exit Sub
        End If
    End If
    
    mCount = 0
    SelTax = ""
    Do While mCount <> LstTaxcode.ListCount
    If LstTaxcode.Selected(mCount) = True Then
        SelTax = SelTax + "'" + LstTaxcode.List(mCount) + "',"
    End If
        mCount = mCount + 1
    Loop
    If OBTaxSummary.Value = False Then
        If SelTax = "" Then
            MsgBox "Tax Code Not selected", vbInformation + vbOKCancel, "Vat Forms"
            SelTax = ""
            Exit Sub
        End If
    End If
    
        'mRs.Open "Select code From TfatBranch where name ='" + CmbComp.Text + "'", mConnTfat, adOpenDynamic, adLockReadOnly
        'nBranch = mRs!Code
        'mRs.Close
        If OBForm201A.Value = True Then
            Call Form201A
        ElseIf OBForm201B.Value = True Then
            Call Form201B
        ElseIf OBForm201ADN.Value = True Then
            Call Form201ADN
        ElseIf OBForm201BCN.Value = True Then
            Call Form201BCN
        ElseIf OBAppendixII.Value = True Then
            Call AppendixII
        ElseIf OBCstSales.Value = True Then
            Call CSTSales
        ElseIf OBTaxSummary.Value = True Then
            Call TaxSummary
        End If
        Unload Me
        mConnData.Close
End Sub

Sub Form201A()
            
            mCount = 0
            SelBook = ""
            Do While mCount <> LstBooktype.ListCount
                If LstBooktype.Selected(mCount) = True Then
                    SelBook = SelBook + "'" + Mid(LstBooktype.List(mCount), 1, 6) + "',"
                End If
                    mCount = mCount + 1
            Loop
            If SelBook <> "" Then SelBook = Mid(SelBook, 1, Len(SelBook) - 1)
            
            mCount = 0
            SelTax = ""
            Do While mCount <> LstTaxcode.ListCount
                If LstTaxcode.Selected(mCount) = True Then
                    SelTax = SelTax + "'" + LstTaxcode.List(mCount) + "',"
                End If
                    mCount = mCount + 1
            Loop
            If SelTax <> "" Then SelTax = Mid(SelTax, 1, Len(SelTax) - 1)
            

            Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            Set OExcel = CreateObject("Excel.Application")
            'OExcel.Visible = True
            Set oBook = OExcel.Workbooks.Add
            'Add data to cells of the first worksheet in the new workbook
            Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            'oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            
            oSheet.Range("A1:J1").Select
            Selection.Merge
            oSheet.Rows.Cells(1, 1).Formula = "FORM 201A                                                                                        APPENDIX TO FORM 201A"
            
            'oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
            oSheet.Range("A2:J2").Select
            Selection.Merge
            oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
            
            oSheet.Rows.Cells(2, 1).Formula = "(List of Sales)"
            
            oSheet.Range("A3:J3").Select
            Selection.Merge
            oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter
            
            oSheet.Rows.Cells(3, 1).Formula = "(See sub-rule (2) of rule 19)"
            
            oSheet.Rows.Cells(5, 1).Formula = "List of sale of goods against tax invoice in the State"
            
            oSheet.Range("A7:J7").Select
            Selection.Merge
            
            oSheet.Rows.Cells(7, 1).Formula = "Registration Certificate" + "     " + findvalue("Select LstNo From " & nTfat & ".Dbo.Tfatcomp Where Code='" & Mid(CmbComp.Text, 1, 3) & "'")
            'oSheet.Rows.Cells(8, 1).Formula = "Name and Style Of Business    :  " & Mid(CmbComp.Text, 5, 60) & ""
            oSheet.Rows.Cells(8, 1).Formula = "Name and Style Of Business    :  SURAJ LIMITED"
            oSheet.Rows.Cells(9, 1).Formula = "Tax Period  :  " & Format(DTPStart.Value, "DD-MMM-YYYY") & " To " & Format(DTPEnd.Value, "DD-MMM-YYYY") & ""
            oSheet.Rows.Cells(11, 1).Formula = "A. List showing sale of goods to registered dealers."
            
            oSheet.Rows.Cells(13, 1).HorizontalAlignment = xlCenter
            oSheet.Range("A13:A14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(13, 1).Formula = "Sr.No."
            oSheet.Rows.Cells(13, 2).Formula = "Tax Invoice No"
            oSheet.Rows.Cells(13, 3).Formula = "Date"
            
            oSheet.Rows.Cells(13, 4).HorizontalAlignment = xlCenter
            oSheet.Range("D13:E13").Select
            Selection.Merge
            oSheet.Columns.Cells(13, 2).ColumnWidth = 11
            
            oSheet.Rows.Cells(13, 4).Formula = "Name with RC No. of the registered dealer to whom goods sold"
            oSheet.Columns.Cells(13, 4).ColumnWidth = 32
            oSheet.Rows.Cells(13, 4).RowHeight = 27
            oSheet.Rows.Cells(13, 1).Select
            ActiveCell.RowHeight = 35
            
            oSheet.Rows.Cells(13, 6).HorizontalAlignment = xlCenter
            oSheet.Range("F13:J13").Select
            Selection.Merge
            
            oSheet.Rows.Cells(13, 6).Formula = "Turnover of sale of taxable goods"
            
            oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
            oSheet.Range("D14:E14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(14, 4).Formula = "(a)"
            
            oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
            oSheet.Range("F14:I14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(14, 6).Formula = "(b)"
            oSheet.Rows.Cells(15, 4).Formula = "Name"
            oSheet.Rows.Cells(15, 5).Formula = "R.C.No."
            oSheet.Rows.Cells(15, 6).Formula = "Goods with HSN"
            oSheet.Rows.Cells(15, 7).Formula = "Value Of Goods"
            oSheet.Rows.Cells(15, 8).Formula = "Tax"
            oSheet.Rows.Cells(15, 9).Formula = "Add Tax"
            oSheet.Rows.Cells(15, 10).Formula = "Total"
            oSheet.Rows.Cells(15, 1).Select
            ActiveCell.RowHeight = 35
            oSheet.Range("A13:J15").Font.Bold = True
            
            oSheet.Range("A13:J15").WrapText = True
            oSheet.Range("A13:J15").HorizontalAlignment = xlCenter
            oSheet.Range("A13:J15").VerticalAlignment = xlCenter
            oSheet.Range("A13:J15").Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlRight).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlTop).LineStyle = xlContinuous
            
            
            'sqlstring = "select '' As Serial,s.srl,convert(Varchar,s.docdate,105),M.name,(case when s.taxcode like 'V%' then left(lstno,case when (patindex('%DT%',lstno)-1) = -1 then len(lstno) else (patindex('%DT%',lstno)-1) end) else left(cstno,case when (patindex('%DT%',cstno)-1) = -1 then len(cstno) else (patindex('%DT%',cstno)-1) end) end) as VATCST,(Case When a.Vatreg='' Then a.Tinno Else a.Vatreg End) as HSN,s.taxable,s.taxamt,s.addtax,(s.taxable+s.taxamt+s.addtax) as Amt"
            'sqlstring = sqlstring + " from sales s,address a,taxmaster t,Master M "
            'sqlstring = sqlstring + " where S.DelyCode = M.Code And s.type in (" + SelBook + ") and s.Delycode=a.code and  s.Delyaltadd=a.sno"
            'sqlstring = sqlstring + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            'sqlstring = sqlstring + "  and t.scope='s' and t.code=s.taxcode  and t.code+'-'+t.name in (" + SelTax + ") and S.type not in('SRT','SRI','SDN')"
            'sqlstring = sqlstring + " order by s.docdate,s.srl"
            
            sqlstring = "select '' as Serial,S.Srl,convert(varchar,s.docdate,105),(select name from master where code=S.code) as name,"
            sqlstring = sqlstring + " isnull((case when s.taxcode like 'V%' then left(lstno,case when (patindex('%DT%',lstno)-1) = -1 then len(lstno) else (patindex('%DT%',lstno)-1) end) else left(cstno,case when (patindex('%DT%',cstno)-1) = -1 then len(cstno) else (patindex('%DT%',cstno)-1) end) end),'') as VATCST,isnull((Case When a.vatno='' Then '' Else a.vatno End),'') as HSN,(Case when S.Subtype='XS' then (S.Taxable) else (S.taxable)end) as Taxable,S.taxamt,S.addtax,(S.Amt) as Amt"
            sqlstring = sqlstring + " from Sales s Left Outer Join Address a on s.Delycode=a.code and s.DelyAltadd=a.Sno  Left Outer Join taxmaster t on s.Taxcode=t.code and t.Scope='S' "
            sqlstring = sqlstring + " where s.subtype in ('RS','XS') and s.type in (" + SelBook + ") and s.branch in (" + gBranch + ") "
            sqlstring = sqlstring + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and S.DocDate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            sqlstring = sqlstring + " and t.code+'-'+t.name in (" + SelTax + ") And s.type Not in ('SRT','SRI','SDN')"
            sqlstring = sqlstring + " order by s.docdate,s.type,S.srl"
            
            
            
            Set mRs = Nothing
            mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer
            Dim mNetTotal As String, mtax As String, mAddTax As String, mTotal As String, mRows As String
            z = 0
            For Row = 0 To mRs.RecordCount - 1
                For Col = 0 To mRs.Fields.Count - 1
                    If Col = 0 Then
                        z = z + 1
                        oSheet.Rows.Cells(Row + 16, Col + 1).Formula = z
                    ElseIf Col = 2 Then
                        oSheet.Rows.Cells(Row + 16, Col + 1).Formula = Format(mRs.Fields(Col), "DD-MMM-yyyy")
                    Else
                        oSheet.Rows.Cells(Row + 16, Col + 1).Formula = mRs.Fields(Col)
                    End If
                    If Col = 6 Then
                        mNetTotal = Val(mNetTotal) + mRs.Fields(Col)
                    ElseIf Col = 7 Then
                        mtax = Val(mtax) + mRs.Fields(Col)
                    ElseIf Col = 8 Then
                        mAddTax = Val(mAddTax) + mRs.Fields(Col)
                    ElseIf Col = 9 Then
                        mTotal = Val(mTotal) + mRs.Fields(Col)
                    End If
                Next
                mRs.MoveNext
                mRows = Row + 1
            Next
            
            oSheet.Rows.Cells(Row + 16, 1).Formula = "Total"
            oSheet.Rows.Cells(Row + 16, 7).Formula = mNetTotal
            oSheet.Rows.Cells(Row + 16, 8).Formula = mtax
            oSheet.Rows.Cells(Row + 16, 9).Formula = mAddTax
            oSheet.Rows.Cells(Row + 16, 10).Formula = mTotal
            
            oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(Row + 19, 10).Formula = "DECLARATION"
            
            'oSheet.Range("A" & Row + 19 & " :J" & Rows + 19 & "").Select
            Dim Temp As String
            Temp = "A" + CStr(Row + 19) + ":J" + CStr(Row + 19)
            oSheet.Range(Temp).Select
            Selection.Merge
            oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
            Temp = "A" + CStr(Row + 20) + ":J" + CStr(Row + 20)
            oSheet.Range(Temp).Select
            Selection.Merge
            oSheet.Rows.Cells(Row + 20, 1).Formula = "                      I,__________________________________(name in CAPITALS), hereby declare that the contents of the"
            oSheet.Rows.Cells(Row + 21, 1).Formula = "above lists and tables are true and correct and nothing has been concealed therein."
            oSheet.Rows.Cells(Row + 24, 1).Formula = "Place: "
            oSheet.Rows.Cells(Row + 24, 7).Formula = "Full signature of the authorised signatory"
            oSheet.Rows.Cells(Row + 25, 1).Formula = "Date:"
            oSheet.Rows.Cells(Row + 25, 7).Formula = "Name:"
            oSheet.Rows.Cells(Row + 26, 7).Formula = "Status"
            oSheet.Rows.Cells(Row + 28, 1).Formula = "Note: An authorized person alone shall sign each page of this list. A list signed by any person not authorised or an "
            oSheet.Rows.Cells(Row + 29, 1).Formula = "      unsigned list shall be treated as invalid."
            
            mRs.Close
            Unload Me
            OExcel.Visible = True
    
End Sub

' For DebitNote
Sub Form201ADN()
            
            mCount = 0
            SelBook = ""
            Do While mCount <> LstBooktype.ListCount
                If LstBooktype.Selected(mCount) = True Then
                    SelBook = SelBook + "'" + Mid(LstBooktype.List(mCount), 1, 6) + "',"
                End If
                    mCount = mCount + 1
            Loop
            If SelBook <> "" Then SelBook = Mid(SelBook, 1, Len(SelBook) - 1)
            
            mCount = 0
            SelTax = ""
            
            Do While mCount <> LstTaxcode.ListCount
                If LstTaxcode.Selected(mCount) = True Then
                    SelTax = SelTax + "'" + LstTaxcode.List(mCount) + "',"
                End If
                    mCount = mCount + 1
            Loop
            If SelTax <> "" Then SelTax = Mid(SelTax, 1, Len(SelTax) - 1)
            
            
            Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            Set OExcel = CreateObject("Excel.Application")
            'OExcel.Visible = True
               Set oBook = OExcel.Workbooks.Add
               'Add data to cells of the first worksheet in the new workbook
               Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            'oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            
            oSheet.Range("A1:J1").Select
            Selection.Merge
            oSheet.Rows.Cells(1, 1).Formula = "FORM 201A (Debit Note)                                                                                     APPENDIX TO FORM 201A"
            
            'oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
            oSheet.Range("A2:J2").Select
            Selection.Merge
            oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
            
                oSheet.Rows.Cells(2, 1).Formula = "(List of Sales)"
            
            
            oSheet.Range("A3:J3").Select
            Selection.Merge
            oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter
            
            oSheet.Rows.Cells(3, 1).Formula = "(See sub-rule (2) of rule 19)"
            
            oSheet.Rows.Cells(5, 1).Formula = "List of sale of goods against tax invoice in the State"
            
            oSheet.Range("A7:J7").Select
            Selection.Merge
            
            oSheet.Rows.Cells(7, 1).Formula = "Registration Certificate" + "     " + findvalue("Select LstNo From " & nTfat & ".Dbo.Tfatcomp Where Code='" & Mid(CmbComp.Text, 1, 3) & "'")
            'oSheet.Rows.Cells(8, 1).Formula = "Name and Style Of Business    :  " & Mid(CmbComp.Text, 5, 60) & ""
            oSheet.Rows.Cells(8, 1).Formula = "Name and Style Of Business    :  SURAJ LIMITED"
            oSheet.Rows.Cells(9, 1).Formula = "Tax Period  :  " & Format(DTPStart.Value, "DD-MMM-YYYY") & " To " & Format(DTPEnd.Value, "DD-MMM-YYYY") & ""
            oSheet.Rows.Cells(11, 1).Formula = "A. List showing sale of goods to registered dealers."
            
            oSheet.Rows.Cells(13, 1).HorizontalAlignment = xlCenter
            oSheet.Range("A13:A14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(13, 1).Formula = "Sr.No."
            oSheet.Rows.Cells(13, 2).Formula = "Tax Invoice No"
            oSheet.Rows.Cells(13, 3).Formula = "Date"
            
            oSheet.Rows.Cells(13, 4).HorizontalAlignment = xlCenter
            oSheet.Range("D13:E13").Select
            Selection.Merge
            oSheet.Columns.Cells(13, 2).ColumnWidth = 11
            
            oSheet.Rows.Cells(13, 4).Formula = "Name with RC No. of the registered dealer to whom goods sold"
            oSheet.Columns.Cells(13, 4).ColumnWidth = 32
            oSheet.Rows.Cells(13, 4).RowHeight = 27
            oSheet.Rows.Cells(13, 1).Select
            ActiveCell.RowHeight = 35
            
            oSheet.Rows.Cells(13, 6).HorizontalAlignment = xlCenter
            oSheet.Range("F13:J13").Select
            Selection.Merge
            
            oSheet.Rows.Cells(13, 6).Formula = "Turnover of sale of taxable goods"
            
            oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
            oSheet.Range("D14:E14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(14, 4).Formula = "(a)"
            
            oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
            oSheet.Range("F14:I14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(14, 6).Formula = "(b)"
            oSheet.Rows.Cells(15, 4).Formula = "Name"
            oSheet.Rows.Cells(15, 5).Formula = "R.C.No."
            oSheet.Rows.Cells(15, 6).Formula = "Goods with HSN"
            oSheet.Rows.Cells(15, 7).Formula = "Value Of Goods"
            oSheet.Rows.Cells(15, 8).Formula = "Tax"
            oSheet.Rows.Cells(15, 9).Formula = "Add Tax"
            oSheet.Rows.Cells(15, 10).Formula = "Total"
            oSheet.Rows.Cells(15, 1).Select
            ActiveCell.RowHeight = 35
            oSheet.Range("A13:I15").Font.Bold = True
            
            oSheet.Range("A13:J15").WrapText = True
            oSheet.Range("A13:J15").HorizontalAlignment = xlCenter
            oSheet.Range("A13:J15").VerticalAlignment = xlCenter
            oSheet.Range("A13:J15").Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlRight).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlTop).LineStyle = xlContinuous
            'oSheet.Rows.Cells(4, 1).HorizontalAlignment = xlLeft
            'This query is for Tfat
           '     SqlString = "select '' As Serial,s.srl,convert(Varchar,s.docdate,105),a.name,(Case When a.Vatreg='' Then a.Tinno Else a.Vatreg End),'' as HSN,s.taxable,s.taxamt,s.addtax,s.aMT"
           ' SqlString = SqlString + " from sales s,address a,taxmaster t "
           ' SqlString = SqlString + " where s.subtype in ('rs','xs','cs','np') and s.code=a.code and S.Branch=A.Branch and s.altaddress=a.sno"
           ' SqlString = SqlString + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
           ' SqlString = SqlString + " And t.Branch= S.branch and t.scope='s' and t.code=s.taxcode  and t.code like '%V%'"
           ' SqlString = SqlString + " order by s.docdate,s.srl"
            
            Dim mTableCheck As New ADODB.Recordset
    
            mTableCheck.Open "Select Count(*) From Sysobjects Where Name = 'TempDebitNote'", mConnData, adOpenDynamic, adLockReadOnly
        
            If mTableCheck.Fields(0) = 1 Then
                mConnData.Execute "Drop table TempDebitNote"
            End If
            
            sqlstring = "select * into tempDebitnote from"
            sqlstring = sqlstring + " (select ' ' As Serial,s.type+' - '+s.srl as Srl,convert(Varchar,s.docdate,105) as DocDate,(select name from master where code=s.DelyCode) as Name,isnull((case when s.taxcode like 'V%' then left(lstno,case when (patindex('%DT%',lstno)-1) = -1 then len(lstno) else (patindex('%DT%',lstno)-1) end) else left(cstno,case when (patindex('%DT%',cstno)-1) = -1 then len(cstno) else (patindex('%DT%',cstno)-1) end) end),'') as VATCST,isnull((Case When a.Vatreg='' Then a.Tinno Else a.Vatreg End),'') as HSN,(Case when S.Subtype='XS' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.Amt9+S.Amt10) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.Amt9+S.Amt10+S.ExcAmt)end) as Taxable,s.taxamt,s.addtax,(s.Amt) as Amt"
            sqlstring = sqlstring + " from sales s  Left outer join Address a on S.Delycode=a.code and S.DelyAltAdd=a.Sno  Left outer join taxmaster t on S.Taxcode=t.Code and t.Scope='S'"
            sqlstring = sqlstring + " where S.subtype in ('RS','XS') And s.type in (" + SelBook + ") and S.Branch in (" + gBranch + ") "
            sqlstring = sqlstring + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            sqlstring = sqlstring + " and t.code+'-'+t.name in (" + SelTax + ")"
            sqlstring = sqlstring + " Union All"
            sqlstring = sqlstring + " select ' ' As Serial,s.type+' - '+s.srl as Srl,convert(Varchar,s.docdate,105) as DocDate,(select name from master where code=s.Code) as Name,isnull((case when s.taxcode like 'V%' then left(lstno,case when (patindex('%DT%',lstno)-1) = -1 then len(lstno) else (patindex('%DT%',lstno)-1) end) else left(cstno,case when (patindex('%DT%',cstno)-1) = -1 then len(cstno) else (patindex('%DT%',cstno)-1) end) end),'') as VATCST,isnull((Case When a.Vatreg='' Then a.Tinno Else a.Vatreg End),'') as HSN,(Case when S.Subtype='IM' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.ExcAmt)end) as Taxable,s.taxamt,s.addtax,(s.Amt) as Amt"
            sqlstring = sqlstring + " from Purchase s  Left outer join Address a on S.code=a.code and S.AltAddress=a.Sno  Left outer join taxmaster t on S.Taxcode=t.Code and t.Scope='P'"
            sqlstring = sqlstring + " where S.subtype in ('NP','IM') And s.type in (" + SelBook + ") and S.Branch in (" + gBranch + ") "
            sqlstring = sqlstring + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            sqlstring = sqlstring + " and t.code+'-'+t.name in (" + SelTax + ")) as a"
                        
            mConnData.Execute sqlstring
            
            sqlstring = "select Serial,Srl,DocDate,name,VATCST,HSN,abs(Taxable),abs(taxamt),abs(Addtax),abs(amt) from  tempdebitnote Order by DocDate,Srl"
            Set mRs = Nothing
            mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer
            Dim mNetTotal As String, mtax As String, mAddTax As String, mTotal As String, mRows As String
            z = 0
            If mRs.EOF <> True Then
                For Row = 0 To mRs.RecordCount - 1
                    For Col = 0 To mRs.Fields.Count - 1
                        If Col = 0 Then
                            z = z + 1
                            oSheet.Rows.Cells(Row + 16, Col + 1).Formula = z
                        ElseIf Col = 2 Then
                            oSheet.Rows.Cells(Row + 16, Col + 1).Formula = Format(mRs.Fields(Col), "DD-MMM-yyyy")
                        Else
                            oSheet.Rows.Cells(Row + 16, Col + 1).Formula = mRs.Fields(Col)
                        End If
                        If Col = 6 Then
                            mNetTotal = Val(mNetTotal) + mRs.Fields(Col)
                        ElseIf Col = 7 Then
                            mtax = Val(mtax) + mRs.Fields(Col)
                        ElseIf Col = 8 Then
                            mAddTax = Val(mAddTax) + mRs.Fields(Col)
                        ElseIf Col = 9 Then
                            mTotal = Val(mTotal) + mRs.Fields(Col)
                        End If
                    
                    Next
                    mRs.MoveNext
                    mRows = Row + 1
                Next
            End If
                oSheet.Rows.Cells(Row + 16, 1).Formula = "Total"
                oSheet.Rows.Cells(Row + 16, 7).Formula = mNetTotal
                oSheet.Rows.Cells(Row + 16, 8).Formula = mtax
                oSheet.Rows.Cells(Row + 16, 9).Formula = mAddTax
                oSheet.Rows.Cells(Row + 16, 10).Formula = mTotal
            
                oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
                oSheet.Rows.Cells(Row + 19, 10).Formula = "DECLARATION"
            
                'oSheet.Range("A" & Row + 19 & " :J" & Rows + 19 & "").Select
                Dim Temp As String
                Temp = "A" + CStr(Row + 19) + ":J" + CStr(Row + 19)
                oSheet.Range(Temp).Select
                Selection.Merge
                oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
                Temp = "A" + CStr(Row + 20) + ":J" + CStr(Row + 20)
                oSheet.Range(Temp).Select
                Selection.Merge
                oSheet.Rows.Cells(Row + 20, 1).Formula = "                      I,__________________________________(name in CAPITALS), hereby declare that the contents of the"
                oSheet.Rows.Cells(Row + 21, 1).Formula = "above lists and tables are true and correct and nothing has been concealed therein."
                oSheet.Rows.Cells(Row + 24, 1).Formula = "Place: "
                oSheet.Rows.Cells(Row + 24, 7).Formula = "Full signature of the authorised signatory"
                oSheet.Rows.Cells(Row + 25, 1).Formula = "Date:"
                oSheet.Rows.Cells(Row + 25, 7).Formula = "Name:"
                oSheet.Rows.Cells(Row + 26, 7).Formula = "Status"
                oSheet.Rows.Cells(Row + 28, 1).Formula = "Note: An authorized person alone shall sign each page of this list. A list signed by any person not authorised or an "
                oSheet.Rows.Cells(Row + 29, 1).Formula = "      unsigned list shall be treated as invalid."
                
                
            mRs.Close
            Unload Me
            OExcel.Visible = True
End Sub

Sub Form201B()

            mCount = 0
            SelBook = ""
            Do While mCount <> LstBooktype.ListCount
                If LstBooktype.Selected(mCount) = True Then
                    SelBook = SelBook + "'" + Mid(LstBooktype.List(mCount), 1, 6) + "',"
                End If
                    mCount = mCount + 1
            Loop
            If SelBook <> "" Then SelBook = Mid(SelBook, 1, Len(SelBook) - 1)
            
            mCount = 0
            SelTax = ""
            Do While mCount <> LstTaxcode.ListCount
                If LstTaxcode.Selected(mCount) = True Then
                    SelTax = SelTax + "'" + LstTaxcode.List(mCount) + "',"
                End If
                    mCount = mCount + 1
            Loop
            If SelTax <> "" Then SelTax = Mid(SelTax, 1, Len(SelTax) - 1)
            
            Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            Set OExcel = CreateObject("Excel.Application")
            'OExcel.Visible = True
            Set oBook = OExcel.Workbooks.Add
               
            
               'Add data to cells of the first worksheet in the new workbook
               Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            'oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            
            oSheet.Range("A1:J1").Select
            Selection.Merge
            oSheet.Rows.Cells(1, 1).Formula = "FORM 201B                                                                                      APPENDIX TO FORM 201B"
            
            'oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
            oSheet.Range("A2:J2").Select
            Selection.Merge
            oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
            
                oSheet.Rows.Cells(2, 1).Formula = "(List of Purchase)"
            
            
            oSheet.Range("A3:J3").Select
            Selection.Merge
            oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter
            
            oSheet.Rows.Cells(3, 1).Formula = "(See sub-rule (2) of rule 19)"
            
            oSheet.Rows.Cells(5, 1).Formula = "List of Purchase of goods against tax invoice in the State"
            
            oSheet.Range("A7:J7").Select
            Selection.Merge
            
            oSheet.Rows.Cells(7, 1).Formula = "Registration Certificate" + "        " + findvalue("Select LStNo From " & nTfat & ".Dbo.Tfatcomp Where Code='" & Mid(CmbComp.Text, 1, 3) & "'")
            'oSheet.Rows.Cells(8, 1).Formula = "Name and Style Of Business    :  " & Mid(CmbComp.Text, 5, 60) & ""
            oSheet.Rows.Cells(8, 1).Formula = "Name and Style Of Business    :  SURAJ LIMITED"
            oSheet.Rows.Cells(9, 1).Formula = "Tax Period  :  " & Format(DTPStart.Value, "DD-MMM-YYYY") & " To " & Format(DTPEnd.Value, "DD-MMM-YYYY") & ""
            oSheet.Rows.Cells(11, 1).Formula = "A. List showing sale of goods to registered dealers."
            
            oSheet.Rows.Cells(13, 1).HorizontalAlignment = xlCenter
            oSheet.Range("A13:A14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(13, 1).Formula = "Sr.No."
            oSheet.Rows.Cells(13, 2).Formula = "Tax Invoice No"
            oSheet.Rows.Cells(13, 3).Formula = "Date"
            
            oSheet.Rows.Cells(13, 4).HorizontalAlignment = xlCenter
            oSheet.Range("D13:E13").Select
            Selection.Merge
            oSheet.Columns.Cells(13, 2).ColumnWidth = 11
            
            oSheet.Rows.Cells(13, 4).Formula = "Name with RC No. of the registered dealer From whom goods Purchase"
            oSheet.Columns.Cells(13, 4).ColumnWidth = 32
            oSheet.Rows.Cells(13, 4).RowHeight = 27
            oSheet.Rows.Cells(13, 1).Select
            ActiveCell.RowHeight = 35
            
            oSheet.Rows.Cells(13, 6).HorizontalAlignment = xlCenter
            oSheet.Range("F13:J13").Select
            Selection.Merge
            
            oSheet.Rows.Cells(13, 6).Formula = "Turnover of Purchase of taxable goods"
            
            oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
            oSheet.Range("D14:E14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(14, 4).Formula = "(a)"
            
            oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
            oSheet.Range("F14:I14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(14, 6).Formula = "(b)"
            oSheet.Rows.Cells(15, 4).Formula = "Name"
            oSheet.Rows.Cells(15, 5).Formula = "R.C.No."
            oSheet.Rows.Cells(15, 6).Formula = "Goods with HSN"
            oSheet.Rows.Cells(15, 7).Formula = "Value Of Goods"
            oSheet.Rows.Cells(15, 8).Formula = "Tax"
            oSheet.Rows.Cells(15, 9).Formula = "Add Tax"
            oSheet.Rows.Cells(15, 10).Formula = "Total"
            oSheet.Rows.Cells(15, 1).Select
            ActiveCell.RowHeight = 35
            oSheet.Range("A13:J15").Font.Bold = True
            
            oSheet.Range("A13:J15").WrapText = True
            oSheet.Range("A13:J15").HorizontalAlignment = xlCenter
            oSheet.Range("A13:J15").VerticalAlignment = xlCenter
            oSheet.Range("A13:J15").Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlRight).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlTop).LineStyle = xlContinuous
            'oSheet.Rows.Cells(4, 1).HorizontalAlignment = xlLeft
            
            'SqlString = "select '' As Serial,s.srl,convert(Varchar,s.docdate,105),a.name,(Case When a.Vatreg='' Then a.Tinno Else a.Vatreg End),'' as HSN,s.taxable,s.taxamt,s.addtax,s.aMT"
            'SqlString = SqlString + " from sales s,address a,taxmaster t "
            'SqlString = SqlString + " where s.subtype in ('rs','xs','cs','np') and s.code=a.code and s.branch=a.branch and s.altaddress=a.sno"
            'SqlString = SqlString + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            'SqlString = SqlString + " and t.branch=s.branch and t.scope='s' and t.code=s.taxcode and t.vatapp=1 and t.code like '%V%'"
            'SqlString = SqlString + " order by s.docdate,s.srl"
            
            'SqlString = "select '' as Serial,s.srl,s.docdate,a.name,(Case When a.Vatreg='' Then a.Tinno Else a.Vatreg End),'' as HSN,s.taxable,s.taxamt,s.addtax,(s.taxable+s.taxamt+s.addtax) as AMt"
            'SqlString = SqlString + " from Purchase s,address a,taxmaster t "
            'SqlString = SqlString + " where s.subtype in ('rp','xp','cp','np') and s.code=a.code and s.branch=a.branch and s.altaddress=a.sno"
            'SqlString = SqlString + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and S.DocDate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            'SqlString = SqlString + " and t.branch=s.branch and t.Scope='P' and t.code=s.taxcode and t.vatapp=1 and t.code like '%V%'"
            'SqlString = SqlString + " order by s.docdate,s.srl"
            
            
            sqlstring = "select '' as Serial,s.BillNumber,s.docdate,(select name from master where code=S.code) as name,"
            sqlstring = sqlstring + " isnull((case when s.taxcode like 'V%' then left(lstno,case when (patindex('%DT%',lstno)-1) = -1 then len(lstno) else (patindex('%DT%',lstno)-1) end) else left(cstno,case when (patindex('%DT%',cstno)-1) = -1 then len(cstno) else (patindex('%DT%',cstno)-1) end) end),'') as VATCST, "
            sqlstring = sqlstring + " isnull((Case When a.vatno='' Then '' Else a.vatno End),'') as HSN,(Case when S.Subtype='IM' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.ExcAmt)end) as Taxable,S.Taxamt,S.AddTax,(S.Amt) as Amt "
            sqlstring = sqlstring + " from Purchase s Left Outer Join Address a on s.code=a.code and s.Altaddress=a.Sno  Left Outer Join taxmaster t on s.Taxcode=t.code and t.Scope='P' "
            sqlstring = sqlstring + " where s.subtype in ('RP','IM') and s.type in (" + SelBook + ") and S.Branch in (" + gBranch + ") "
            sqlstring = sqlstring + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and S.DocDate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            sqlstring = sqlstring + " and t.code+'-'+t.name in (" + SelTax + ") And s.type Not in('PRT','PRI','PCN')"
            sqlstring = sqlstring + " order by s.docdate,s.type"
            
            Set mRs = Nothing
            mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer
            Dim mNetTotal As String, mtax As String, mAddTax As String, mTotal As String, mRows As String
            z = 0
            For Row = 0 To mRs.RecordCount - 1
                For Col = 0 To mRs.Fields.Count - 1
                    If Col = 0 Then
                        z = z + 1
                        oSheet.Rows.Cells(Row + 16, Col + 1).Formula = z
                    ElseIf Col = 2 Then
                        oSheet.Rows.Cells(Row + 16, Col + 1).Formula = Format(mRs.Fields(Col), "DD-MMM-yyyy")
                    Else
                        oSheet.Rows.Cells(Row + 16, Col + 1).Formula = mRs.Fields(Col)
                    End If
                    
                    If Col = 6 Then
                        mNetTotal = Val(mNetTotal) + mRs.Fields(Col)
                    ElseIf Col = 7 Then
                        mtax = Val(mtax) + mRs.Fields(Col)
                    ElseIf Col = 8 Then
                        mAddTax = Val(mAddTax) + mRs.Fields(Col)
                    ElseIf Col = 9 Then
                        mTotal = Val(mTotal) + mRs.Fields(Col)
                    End If
                    
                Next
                mRs.MoveNext
                mRows = Row + 1
            Next
            
            oSheet.Rows.Cells(Row + 16, 1).Formula = "Total"
            oSheet.Rows.Cells(Row + 16, 7).Formula = mNetTotal
            oSheet.Rows.Cells(Row + 16, 8).Formula = mtax
            oSheet.Rows.Cells(Row + 16, 9).Formula = mAddTax
            oSheet.Rows.Cells(Row + 16, 10).Formula = mTotal
            
            oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(Row + 19, 10).Formula = "DECLARATION"
            
            'oSheet.Range("A" & Row + 19 & " :J" & Rows + 19 & "").Select
            Dim Temp As String
            Temp = "A" + CStr(Row + 19) + ":J" + CStr(Row + 19)
            oSheet.Range(Temp).Select
            Selection.Merge
            oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
            Temp = "A" + CStr(Row + 20) + ":J" + CStr(Row + 20)
            oSheet.Range(Temp).Select
            Selection.Merge
            oSheet.Rows.Cells(Row + 20, 1).Formula = "                      I,__________________________________(name in CAPITALS), hereby declare that the contents of the"
            oSheet.Rows.Cells(Row + 21, 1).Formula = "above lists and tables are true and correct and nothing has been concealed therein."
            oSheet.Rows.Cells(Row + 24, 1).Formula = "Place: "
            oSheet.Rows.Cells(Row + 24, 7).Formula = "Full signature of the authorised signatory"
            oSheet.Rows.Cells(Row + 25, 1).Formula = "Date:"
            oSheet.Rows.Cells(Row + 25, 7).Formula = "Name:"
            oSheet.Rows.Cells(Row + 26, 7).Formula = "Status"
            oSheet.Rows.Cells(Row + 28, 1).Formula = "Note: An authorized person alone shall sign each page of this list. A list signed by any person not authorised or an "
            oSheet.Rows.Cells(Row + 29, 1).Formula = "      unsigned list shall be treated as invalid."

        mRs.Close
        Unload Me
        OExcel.Visible = True

End Sub

'for Creditnote
Sub Form201BCN()

            mCount = 0
            SelBook = ""
            Do While mCount <> LstBooktype.ListCount
                If LstBooktype.Selected(mCount) = True Then
                    SelBook = SelBook + "'" + Mid(LstBooktype.List(mCount), 1, 6) + "',"
                End If
                    mCount = mCount + 1
            Loop
            If SelBook <> "" Then SelBook = Mid(SelBook, 1, Len(SelBook) - 1)
            
            mCount = 0
            SelTax = ""
            
            Do While mCount <> LstTaxcode.ListCount
                If LstTaxcode.Selected(mCount) = True Then
                    SelTax = SelTax + "'" + LstTaxcode.List(mCount) + "',"
                End If
                    mCount = mCount + 1
            Loop
            If SelTax <> "" Then SelTax = Mid(SelTax, 1, Len(SelTax) - 1)
            
            Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            Set OExcel = CreateObject("Excel.Application")
            'OExcel.Visible = True
               Set oBook = OExcel.Workbooks.Add
               
            
               'Add data to cells of the first worksheet in the new workbook
               Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            'oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            
            oSheet.Range("A1:J1").Select
            Selection.Merge
            oSheet.Rows.Cells(1, 1).Formula = "FORM 201B (Credit Note)                                                                                     APPENDIX TO FORM 201B"
            
            'oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
            oSheet.Range("A2:J2").Select
            Selection.Merge
            oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
            
            oSheet.Rows.Cells(2, 1).Formula = "(List of Purchase)"
            
            
            oSheet.Range("A3:J3").Select
            Selection.Merge
            oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter
            
            oSheet.Rows.Cells(3, 1).Formula = "(See sub-rule (2) of rule 19)"
            
            oSheet.Rows.Cells(5, 1).Formula = "List of Purchase of goods against tax invoice in the State"
            
            oSheet.Range("A7:J7").Select
            Selection.Merge
            
            oSheet.Rows.Cells(7, 1).Formula = "Registration Certificate" + "        " + findvalue("Select LStNo From " & nTfat & ".Dbo.Tfatcomp Where Code='" & Mid(CmbComp.Text, 1, 3) & "'")
            'oSheet.Rows.Cells(8, 1).Formula = "Name and Style Of Business    :  " & Mid(CmbComp.Text, 5, 60) & ""
            oSheet.Rows.Cells(8, 1).Formula = "Name and Style Of Business    :  SURAJ LIMITED"
            oSheet.Rows.Cells(9, 1).Formula = "Tax Period  :  " & Format(DTPStart.Value, "DD-MMM-YYYY") & " To " & Format(DTPEnd.Value, "DD-MMM-YYYY") & ""
            oSheet.Rows.Cells(11, 1).Formula = "A. List showing sale of goods to registered dealers."
            
            oSheet.Rows.Cells(13, 1).HorizontalAlignment = xlCenter
            oSheet.Range("A13:A14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(13, 1).Formula = "Sr.No."
            oSheet.Rows.Cells(13, 2).Formula = "Tax Invoice No"
            oSheet.Rows.Cells(13, 3).Formula = "Date"
            
            oSheet.Rows.Cells(13, 4).HorizontalAlignment = xlCenter
            oSheet.Range("D13:E13").Select
            Selection.Merge
            oSheet.Columns.Cells(13, 2).ColumnWidth = 11
            
            oSheet.Rows.Cells(13, 4).Formula = "Name with RC No. of the registered dealer From whom goods Purchase"
            oSheet.Columns.Cells(13, 4).ColumnWidth = 32
            oSheet.Rows.Cells(13, 4).RowHeight = 27
            oSheet.Rows.Cells(13, 1).Select
            ActiveCell.RowHeight = 35
            
            oSheet.Rows.Cells(13, 6).HorizontalAlignment = xlCenter
            oSheet.Range("F13:J13").Select
            Selection.Merge
            
            oSheet.Rows.Cells(13, 6).Formula = "Turnover of Purchase of taxable goods"
            
            oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
            oSheet.Range("D14:E14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(14, 4).Formula = "(a)"
            
            oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
            oSheet.Range("F14:I14").Select
            Selection.Merge
            
            oSheet.Rows.Cells(14, 6).Formula = "(b)"
            oSheet.Rows.Cells(15, 4).Formula = "Name"
            oSheet.Rows.Cells(15, 5).Formula = "R.C.No."
            oSheet.Rows.Cells(15, 6).Formula = "Goods with HSN"
            oSheet.Rows.Cells(15, 7).Formula = "Value Of Goods"
            oSheet.Rows.Cells(15, 8).Formula = "Tax"
            oSheet.Rows.Cells(15, 9).Formula = "Add Tax"
            oSheet.Rows.Cells(15, 10).Formula = "Total"
            oSheet.Rows.Cells(15, 1).Select
            ActiveCell.RowHeight = 35
            oSheet.Range("A13:I15").Font.Bold = True
            
            oSheet.Range("A13:J15").WrapText = True
            oSheet.Range("A13:J15").HorizontalAlignment = xlCenter
            oSheet.Range("A13:J15").VerticalAlignment = xlCenter
            oSheet.Range("A13:J15").Borders(xlOutline).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlRight).LineStyle = xlContinuous
            oSheet.Range("A13:J15").Borders(xlTop).LineStyle = xlContinuous
            'oSheet.Rows.Cells(4, 1).HorizontalAlignment = xlLeft
            
            'SqlString = "select '' As Serial,s.srl,convert(Varchar,s.docdate,105),a.name,(Case When a.Vatreg='' Then a.Tinno Else a.Vatreg End),'' as HSN,s.taxable,s.taxamt,s.addtax,s.aMT"
            'SqlString = SqlString + " from sales s,address a,taxmaster t "
            'SqlString = SqlString + " where s.subtype in ('rs','xs','cs','np') and s.code=a.code and s.branch=a.branch and s.altaddress=a.sno"
            'SqlString = SqlString + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            'SqlString = SqlString + " and t.branch=s.branch and t.scope='s' and t.code=s.taxcode and t.vatapp=1 and t.code like '%V%'"
            'SqlString = SqlString + " order by s.docdate,s.srl"
            
            'SqlString = "select '' as Serial,s.srl,s.docdate,a.name,(Case When a.Vatreg='' Then a.Tinno Else a.Vatreg End),'' as HSN,s.taxable,s.taxamt,s.addtax,(s.taxable+s.taxamt+s.addtax) as AMt"
            'SqlString = SqlString + " from Purchase s,address a,taxmaster t "
            'SqlString = SqlString + " where s.subtype in ('rp','xp','cp','np') and s.code=a.code and s.branch=a.branch and s.altaddress=a.sno"
            'SqlString = SqlString + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and S.DocDate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            'SqlString = SqlString + " and t.branch=s.branch and t.Scope='P' and t.code=s.taxcode and t.vatapp=1 and t.code like '%V%'"
            'SqlString = SqlString + " order by s.docdate,s.srl"
            
            
            Dim mTableCheck As New ADODB.Recordset
                mTableCheck.Open "Select Count(*) From Sysobjects Where Name = 'TempCreditNote'", mConnData, adOpenDynamic, adLockReadOnly
            If mTableCheck.Fields(0) = 1 Then
                mConnData.Execute "Drop table TempCreditNote"
            End If
            
            
            sqlstring = "select * into tempCreditNote from"
            sqlstring = sqlstring + " (select ' ' As Serial,s.type+' - '+s.srl as Srl,convert(Varchar,s.docdate,105) as DocDate,(select name from master where code=s.DelyCode) as Name,isnull((case when s.taxcode like 'V%' then left(lstno,case when (patindex('%DT%',lstno)-1) = -1 then len(lstno) else (patindex('%DT%',lstno)-1) end) else left(cstno,case when (patindex('%DT%',cstno)-1) = -1 then len(cstno) else (patindex('%DT%',cstno)-1) end) end),'') as VATCST,isnull((Case When a.Vatreg='' Then a.Tinno Else a.Vatreg End),'') as HSN,(Case when S.Subtype='XS' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.Amt9+S.Amt10) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.Amt9+S.Amt10+S.ExcAmt)end) as Taxable,S.Taxamt,S.Addtax,(S.Amt) as Amt"
            sqlstring = sqlstring + " from sales s  Left outer join Address a on S.Delycode=a.code and S.DelyAltAdd=a.Sno  Left outer join taxmaster t on S.Taxcode=t.Code and t.Scope='S'"
            sqlstring = sqlstring + " where S.subtype in ('NS','XS') And s.type in (" + SelBook + ") and S.branch in (" + gBranch + ") "
            sqlstring = sqlstring + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            sqlstring = sqlstring + " and t.code+'-'+t.name in (" + SelTax + ")"
            sqlstring = sqlstring + " Union All"
            sqlstring = sqlstring + " select ' ' As Serial,s.type+' - '+s.srl as Srl,convert(Varchar,s.docdate,105) as DocDate,(select name from master where code=s.Code) as Name,isnull((case when s.taxcode like 'V%' then left(lstno,case when (patindex('%DT%',lstno)-1) = -1 then len(lstno) else (patindex('%DT%',lstno)-1) end) else left(cstno,case when (patindex('%DT%',cstno)-1) = -1 then len(cstno) else (patindex('%DT%',cstno)-1) end) end),'') as VATCST,isnull((Case When a.Vatreg='' Then a.Tinno Else a.Vatreg End),'') as HSN,(Case when S.Subtype='IM' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.ExcAmt)end) as Taxable,S.Taxamt,S.Addtax,(S.Amt) as Amt"
            sqlstring = sqlstring + " from Purchase s  Left outer join Address a on S.code=a.code and S.AltAddress=a.Sno  Left outer join taxmaster t on S.Taxcode=t.Code and t.Scope='P'"
            sqlstring = sqlstring + " where S.subtype in ('RP','IM') And s.type in (" + SelBook + ") and S.branch in (" + gBranch + ") "
            sqlstring = sqlstring + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            sqlstring = sqlstring + " and t.code+'-'+t.name in (" + SelTax + ")) as a"
            
            mConnData.Execute sqlstring
            
            sqlstring = "select Serial,Srl,DocDate,name,VATCST,HSN,abs(Taxable),abs(taxamt),abs(Addtax),abs(amt) from tempCreditNote Order by DocDate,Srl"
            Set mRs = Nothing
            mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer
            Dim mNetTotal As String, mtax As String, mAddTax As String, mTotal As String, mRows As String
            z = 0
            If mRs.EOF <> True Then
                For Row = 0 To mRs.RecordCount - 1
                    For Col = 0 To mRs.Fields.Count - 1
                        If Col = 0 Then
                            z = z + 1
                            oSheet.Rows.Cells(Row + 16, Col + 1).Formula = z
                        ElseIf Col = 2 Then
                            oSheet.Rows.Cells(Row + 16, Col + 1).Formula = Format(mRs.Fields(Col), "DD-MMM-yyyy")
                        Else
                            oSheet.Rows.Cells(Row + 16, Col + 1).Formula = mRs.Fields(Col)
                        End If
                        
                        If Col = 6 Then
                            mNetTotal = Val(mNetTotal) + mRs.Fields(Col)
                        ElseIf Col = 7 Then
                            mtax = Val(mtax) + mRs.Fields(Col)
                        ElseIf Col = 8 Then
                            mAddTax = Val(mAddTax) + mRs.Fields(Col)
                        ElseIf Col = 9 Then
                            mTotal = Val(mTotal) + mRs.Fields(Col)
                        End If
                        
                    Next
                    mRs.MoveNext
                    mRows = Row + 1
                Next
            End If
                oSheet.Rows.Cells(Row + 16, 1).Formula = "Total"
                oSheet.Rows.Cells(Row + 16, 7).Formula = mNetTotal
                oSheet.Rows.Cells(Row + 16, 8).Formula = mtax
                oSheet.Rows.Cells(Row + 16, 9).Formula = mAddTax
                oSheet.Rows.Cells(Row + 16, 10).Formula = mTotal
                
                oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
                oSheet.Rows.Cells(Row + 19, 10).Formula = "DECLARATION"
                
                'oSheet.Range("A" & Row + 19 & " :J" & Rows + 19 & "").Select
                Dim Temp As String
                Temp = "A" + CStr(Row + 19) + ":J" + CStr(Row + 19)
                oSheet.Range(Temp).Select
                Selection.Merge
                oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
                Temp = "A" + CStr(Row + 20) + ":J" + CStr(Row + 20)
                oSheet.Range(Temp).Select
                Selection.Merge
                oSheet.Rows.Cells(Row + 20, 1).Formula = "                      I,__________________________________(name in CAPITALS), hereby declare that the contents of the"
                oSheet.Rows.Cells(Row + 21, 1).Formula = "above lists and tables are true and correct and nothing has been concealed therein."
                oSheet.Rows.Cells(Row + 24, 1).Formula = "Place: "
                oSheet.Rows.Cells(Row + 24, 7).Formula = "Full signature of the authorised signatory"
                oSheet.Rows.Cells(Row + 25, 1).Formula = "Date:"
                oSheet.Rows.Cells(Row + 25, 7).Formula = "Name:"
                oSheet.Rows.Cells(Row + 26, 7).Formula = "Status"
                oSheet.Rows.Cells(Row + 28, 1).Formula = "Note: An authorized person alone shall sign each page of this list. A list signed by any person not authorised or an "
                oSheet.Rows.Cells(Row + 29, 1).Formula = "      unsigned list shall be treated as invalid."
                
             mRs.Close
        Unload Me
        OExcel.Visible = True
        
    End Sub

Sub AppendixII()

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

oSheet.Range("A1:J1").Select
Selection.Merge
oSheet.Rows.Cells(1, 1).Formula = "APPENDIX - II"
oSheet.Rows.Cells(1, 1).Font.Size = 14
oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter

'oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
oSheet.Range("A2:J2").Select
Selection.Merge
oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter

    oSheet.Rows.Cells(2, 1).Formula = "(List of Purchase)"


oSheet.Range("A3:J3").Select
Selection.Merge
oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter

    oSheet.Rows.Cells(3, 1).Formula = "(See Rule 5)"

oSheet.Range("A5:J5").Select
Selection.Merge
oSheet.Rows.Cells(5, 1).RowHeight = 34

oSheet.Rows.Cells(5, 1).Formula = "LIST OF PURCHASES OF *TAXBLE GOODS UNDER THE GUJARAT VALUE ADDED TAX ACT, 2003  IN THE COURSE OF INTER STATE TRADE OR COMMERCE OR IMPORT OR LIST OF TAXBALE GOODS RECEIVED FROM OUTSIDE THE STATE IN THE COURSE OF BRANCH TRANSFER OF CONSIGNMENT"
oSheet.Rows.Cells(5, 1).Font.Bold = True
ActiveSheet.Range("A5:J5").WrapText = True
oSheet.Range("A7:J7").Select
Selection.Merge

oSheet.Rows.Cells(7, 1).Formula = "Registration Certificate" + "        " + findvalue("Select LStNo From " & nTfat & ".Dbo.Tfatcomp Where Code='" & Mid(CmbComp.Text, 1, 3) & "'")
oSheet.Rows.Cells(8, 1).Formula = "Name and Style Of Business    :  " & Mid(CmbComp.Text, 5, 60) & ""
oSheet.Rows.Cells(9, 1).Formula = "Tax Period  :  " & Format(DTPStart.Value, "DD-MMM-YYYY") & " To " & Format(DTPEnd.Value, "DD-MMM-YYYY") & ""
oSheet.Rows.Cells(11, 1).Formula = "A. List showing Purchase of Taxable goods in the course of inter-state trade or commerce against From C."

oSheet.Rows.Cells(13, 1).HorizontalAlignment = xlCenter
oSheet.Range("A13:A14").Select
Selection.Merge

oSheet.Rows.Cells(13, 1).Formula = "Sr.No."
oSheet.Rows.Cells(13, 2).Formula = "Tax Invoice No"
oSheet.Rows.Cells(13, 3).Formula = "Date"

oSheet.Rows.Cells(13, 4).HorizontalAlignment = xlCenter
oSheet.Range("D13:F13").Select
Selection.Merge
oSheet.Columns.Cells(13, 2).ColumnWidth = 11

oSheet.Rows.Cells(13, 4).Formula = "Name with RC No. of the registered dealer From whom goods Purchase"
oSheet.Columns.Cells(13, 4).ColumnWidth = 32
oSheet.Rows.Cells(13, 4).RowHeight = 27
oSheet.Rows.Cells(13, 1).Select
ActiveCell.RowHeight = 35

oSheet.Rows.Cells(13, 6).HorizontalAlignment = xlCenter
oSheet.Range("G13:J13").Select
Selection.Merge

oSheet.Rows.Cells(13, 7).Formula = "Turnover of Purchase of taxable goods"

oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
oSheet.Range("D14:F14").Select
Selection.Merge

oSheet.Rows.Cells(14, 4).Formula = "(a)"

oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
oSheet.Range("F14:I14").Select
Selection.Merge

oSheet.Rows.Cells(14, 6).Formula = "(b)"
oSheet.Rows.Cells(15, 4).Formula = "Name"
oSheet.Rows.Cells(15, 5).Formula = "State"
oSheet.Rows.Cells(15, 6).Formula = "R.C.No."
oSheet.Rows.Cells(15, 7).Formula = "HSN Code"
oSheet.Rows.Cells(15, 8).Formula = "Value Of Goods"
oSheet.Rows.Cells(15, 9).Formula = "Tax"
oSheet.Rows.Cells(15, 10).Formula = "Total"
oSheet.Rows.Cells(15, 1).Select
ActiveCell.RowHeight = 35
oSheet.Range("A13:I15").Font.Bold = True

oSheet.Range("A13:J15").WrapText = True
oSheet.Range("A13:J15").HorizontalAlignment = xlCenter
oSheet.Range("A13:J15").VerticalAlignment = xlCenter
oSheet.Range("A13:J15").Borders(xlOutline).LineStyle = xlContinuous
oSheet.Range("A13:J15").Borders(xlBottom).LineStyle = xlContinuous
oSheet.Range("A13:J15").Borders(xlRight).LineStyle = xlContinuous
oSheet.Range("A13:J15").Borders(xlTop).LineStyle = xlContinuous
'oSheet.Rows.Cells(4, 1).HorizontalAlignment = xlLeft
'This Query For TFAT
'SqlString = "select '' As Serial,s.BillNumber,s.BillDate,a.name,a.State,a.Cstno,'' as HSN,s.taxable,s.taxamt,(s.taxable+s.taxamt+s.addtax) as Amt "
'SqlString = SqlString + " from Purchase s,address a,taxmaster t "
'SqlString = SqlString + " where s.subtype in ('rP','xP','cp','np') and s.code=a.code and s.branch=a.branch and s.altaddress=a.sno"
'SqlString = SqlString + " and s.billdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and billdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
'SqlString = SqlString + " and t.branch=s.branch and t.scope='P' and t.code=s.taxcode and t.formname like '%C%'"


sqlstring = "select '' As Serial,s.BillNumber,s.BillDate,a.name,(select Name from areamaster where code = a.State) as State,a.Cstno,'' as HSN,s.taxable,s.taxamt,(s.taxable+s.taxamt+s.addtax) as Amt "
sqlstring = sqlstring + " from Purchase s,address a,taxmaster t "
sqlstring = sqlstring + " where s.subtype in ('RP','IP','CP','NP','IM') and s.code=a.code and s.altaddress=a.sno"
sqlstring = sqlstring + " and s.billdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and billdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
sqlstring = sqlstring + " and t.scope='P' and t.code=s.taxcode and t.formname like '%C%' and S.branch in (" + gBranch + ") "
Set mRs = Nothing
mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly

Dim Row As Integer, Col As Integer
Dim mNetTotal As String, mtax As String, mAddTax As String, mTotal As String, mRows As String
For Row = 0 To mRs.RecordCount - 1
    For Col = 0 To mRs.Fields.Count - 1
        If Col = 2 Then
            oSheet.Rows.Cells(Row + 16, Col + 1).Formula = Format(mRs.Fields(Col), "DD-MMM-yyyy")
            
        Else
            oSheet.Rows.Cells(Row + 16, Col + 1).Formula = mRs.Fields(Col)
        End If
        If Col = 7 Then
            mNetTotal = Val(mNetTotal) + mRs.Fields(Col)
        ElseIf Col = 8 Then
            mtax = Val(mtax) + mRs.Fields(Col)
        
        ElseIf Col = 9 Then
            mTotal = Val(mTotal) + mRs.Fields(Col)
        End If
        
    Next
    mRs.MoveNext
    mRows = Row + 1
Next

oSheet.Rows.Cells(Row + 16, 1).Formula = "Total"
oSheet.Rows.Cells(Row + 16, 8).Formula = mNetTotal
oSheet.Rows.Cells(Row + 16, 9).Formula = mtax
oSheet.Rows.Cells(Row + 16, 10).Formula = mTotal

oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
oSheet.Rows.Cells(Row + 19, 10).Formula = "DECLARATION"

'oSheet.Range("A" & Row + 19 & " :J" & Rows + 19 & "").Select
Dim Temp As String
Temp = "A" + CStr(Row + 19) + ":J" + CStr(Row + 19)
oSheet.Range(Temp).Select
Selection.Merge
oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
Temp = "A" + CStr(Row + 20) + ":J" + CStr(Row + 20)
oSheet.Range(Temp).Select
Selection.Merge
oSheet.Rows.Cells(Row + 20, 1).Formula = "                      I,__________________________________(name in CAPITALS), hereby declare that the contents of the"
oSheet.Rows.Cells(Row + 21, 1).Formula = "above lists and tables are true and correct and nothing has been concealed therein."
oSheet.Rows.Cells(Row + 24, 1).Formula = "Place: "
oSheet.Rows.Cells(Row + 24, 7).Formula = "Full signature of the authorised signatory"
oSheet.Rows.Cells(Row + 25, 1).Formula = "Date:"
oSheet.Rows.Cells(Row + 25, 7).Formula = "Name:"
oSheet.Rows.Cells(Row + 26, 7).Formula = "Status"
oSheet.Rows.Cells(Row + 28, 1).Formula = "Note: An authorized person alone shall sign each page of this list. A list signed by any person not authorised or an "
oSheet.Rows.Cells(Row + 29, 1).Formula = "      unsigned list shall be treated as invalid."

mRs.Close
End Sub


Sub CSTSales()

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

oSheet.Range("A1:J1").Select
Selection.Merge
'oSheet.Rows.Cells(1, 1).Formula = "FORM 201B                                                                                      APPENDIX TO FORM 201B"

'oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter
oSheet.Range("A2:J2").Select
Selection.Merge
oSheet.Rows.Cells(2, 1).HorizontalAlignment = xlCenter

    oSheet.Rows.Cells(2, 1).Formula = "(List of Sales)"


oSheet.Range("A3:J3").Select
Selection.Merge
oSheet.Rows.Cells(3, 1).HorizontalAlignment = xlCenter

    oSheet.Rows.Cells(3, 1).Formula = "(See Rule 5)"

oSheet.Range("A5:J5").Select
Selection.Merge
oSheet.Rows.Cells(5, 1).RowHeight = 45

oSheet.Rows.Cells(5, 1).Formula = "LIST OF SALES OF *TAXBLE GOODS UNDER THE GUJARAT VALUE ADDED TAX ACT, 2003  IN THE COURSE OF INTER STATE TRADE OR COMMERCE OR IMPORT OR LIST OF TAXBALE GOODS RECEIVED FROM OUTSIDE THE STATE IN THE COURSE OF BRANCH TRANSFER OF CONSIGNMENT"
oSheet.Rows.Cells(5, 1).Font.Bold = True
ActiveSheet.Range("A5:J5").WrapText = True
oSheet.Rows.Cells(5, 1).HorizontalAlignment = xlLeft

oSheet.Range("A7:J7").Select
Selection.Merge

oSheet.Rows.Cells(7, 1).Formula = "Registration Certificate" + "        " + findvalue("Select LStNo From " & nTfat & ".Dbo.Tfatcomp Where Code='" & Mid(CmbComp.Text, 1, 3) & "'")
oSheet.Rows.Cells(8, 1).Formula = "Name and Style Of Business    :  " & Mid(CmbComp.Text, 5, 60) & ""
oSheet.Rows.Cells(9, 1).Formula = "Tax Period  :  " & Format(DTPStart.Value, "DD-MMM-YYYY") & " To " & Format(DTPEnd.Value, "DD-MMM-YYYY") & ""
oSheet.Rows.Cells(11, 1).Formula = "A. List showing Sales of Taxable goods in the course of inter-state trade or commerce against From C."

oSheet.Rows.Cells(13, 1).HorizontalAlignment = xlCenter
oSheet.Range("A13:A14").Select
Selection.Merge

oSheet.Rows.Cells(13, 1).Formula = "Sr.No."
oSheet.Rows.Cells(13, 2).Formula = "Tax Invoice No"
oSheet.Rows.Cells(13, 3).Formula = "Date"

oSheet.Rows.Cells(13, 4).HorizontalAlignment = xlCenter
oSheet.Range("D13:F13").Select
Selection.Merge
oSheet.Columns.Cells(13, 2).ColumnWidth = 11

oSheet.Rows.Cells(13, 4).Formula = "Name with RC No. of the registered dealer From whom goods Sales"
oSheet.Columns.Cells(13, 4).ColumnWidth = 32
oSheet.Rows.Cells(13, 4).RowHeight = 27
oSheet.Rows.Cells(13, 1).Select
ActiveCell.RowHeight = 35

oSheet.Rows.Cells(13, 6).HorizontalAlignment = xlCenter
oSheet.Range("G13:J13").Select
Selection.Merge

oSheet.Rows.Cells(13, 7).Formula = "Turnover of Sales of taxable goods"

oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
oSheet.Range("D14:F14").Select
Selection.Merge

oSheet.Rows.Cells(14, 4).Formula = "(a)"

oSheet.Rows.Cells(14, 4).HorizontalAlignment = xlCenter
oSheet.Range("F14:I14").Select
Selection.Merge

oSheet.Rows.Cells(14, 6).Formula = "(b)"
oSheet.Rows.Cells(15, 4).Formula = "Name"
oSheet.Rows.Cells(15, 5).Formula = "State"
oSheet.Rows.Cells(15, 6).Formula = "R.C.No."
oSheet.Rows.Cells(15, 7).Formula = "HSN Code"
oSheet.Rows.Cells(15, 8).Formula = "Value Of Goods"
oSheet.Rows.Cells(15, 9).Formula = "Tax"
oSheet.Rows.Cells(15, 10).Formula = "Total"
oSheet.Rows.Cells(15, 1).Select
ActiveCell.RowHeight = 35
oSheet.Range("A13:I15").Font.Bold = True

oSheet.Range("A13:J15").WrapText = True
oSheet.Range("A13:J15").HorizontalAlignment = xlCenter
oSheet.Range("A13:J15").VerticalAlignment = xlCenter
oSheet.Range("A13:J15").Borders(xlOutline).LineStyle = xlContinuous
oSheet.Range("A13:J15").Borders(xlBottom).LineStyle = xlContinuous
oSheet.Range("A13:J15").Borders(xlRight).LineStyle = xlContinuous
oSheet.Range("A13:J15").Borders(xlTop).LineStyle = xlContinuous
'oSheet.Rows.Cells(4, 1).HorizontalAlignment = xlLeft
'For Tfat
'SqlString = "select '' As Serial,s.srl,s.DocDate,a.name,a.State,a.Cstno,'' as HSN,s.taxable,s.taxamt,(s.taxable+s.taxamt+s.addtax) as Amt "
'SqlString = SqlString + " from Sales s,address a,taxmaster t "
'SqlString = SqlString + " where s.subtype in ('rS','xS') and s.code=a.code and s.branch=a.branch and s.altaddress=a.sno"
'SqlString = SqlString + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
'SqlString = SqlString + " and t.branch=s.branch and t.scope='S' and t.code=s.taxcode and t.formname like '%C%'"

sqlstring = "select '' As Serial,s.srl,s.DocDate,a.name,(select Name from Areamaster where code = a.State) as State,a.Cstno,'' as HSN,s.taxable,s.taxamt,(s.taxable+s.taxamt+s.addtax) as Amt "
sqlstring = sqlstring + " from Sales s,address a,taxmaster t "
sqlstring = sqlstring + " where s.subtype in ('RS','XS') and s.Delycode=a.code and s.Delyaltadd=a.sno"
sqlstring = sqlstring + " and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
sqlstring = sqlstring + " and t.scope='S' and t.code=s.taxcode and t.formname like '%C%'"

Set mRs = Nothing
mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly

Dim Row As Integer, Col As Integer
Dim mNetTotal As String, mtax As String, mAddTax As String, mTotal As String, mRows As String
For Row = 0 To mRs.RecordCount - 1
    For Col = 0 To mRs.Fields.Count - 1
        If Col = 2 Then
            oSheet.Rows.Cells(Row + 16, Col + 1).Formula = Format(mRs.Fields(Col), "DD-MMM-yyyy")
            
        Else
            oSheet.Rows.Cells(Row + 16, Col + 1).Formula = mRs.Fields(Col)
        End If
        If Col = 7 Then
            mNetTotal = Val(mNetTotal) + mRs.Fields(Col)
        ElseIf Col = 8 Then
            mtax = Val(mtax) + mRs.Fields(Col)
        
        ElseIf Col = 9 Then
            mTotal = Val(mTotal) + mRs.Fields(Col)
        End If
        
    Next
    mRs.MoveNext
    mRows = Row + 1
Next

oSheet.Rows.Cells(Row + 16, 1).Formula = "Total"
oSheet.Rows.Cells(Row + 16, 8).Formula = mNetTotal
oSheet.Rows.Cells(Row + 16, 9).Formula = mtax
oSheet.Rows.Cells(Row + 16, 10).Formula = mTotal

oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
oSheet.Rows.Cells(Row + 19, 10).Formula = "DECLARATION"

'oSheet.Range("A" & Row + 19 & " :J" & Rows + 19 & "").Select
Dim Temp As String
Temp = "A" + CStr(Row + 19) + ":J" + CStr(Row + 19)
oSheet.Range(Temp).Select
Selection.Merge
oSheet.Rows.Cells(Row + 19, 1).HorizontalAlignment = xlCenter
Temp = "A" + CStr(Row + 20) + ":J" + CStr(Row + 20)
oSheet.Range(Temp).Select
Selection.Merge
oSheet.Rows.Cells(Row + 20, 1).Formula = "                      I,__________________________________(name in CAPITALS), hereby declare that the contents of the"
oSheet.Rows.Cells(Row + 21, 1).Formula = "above lists and tables are true and correct and nothing has been concealed therein."
oSheet.Rows.Cells(Row + 24, 1).Formula = "Place: "
oSheet.Rows.Cells(Row + 24, 7).Formula = "Full signature of the authorised signatory"
oSheet.Rows.Cells(Row + 25, 1).Formula = "Date:"
oSheet.Rows.Cells(Row + 25, 7).Formula = "Name:"
oSheet.Rows.Cells(Row + 26, 7).Formula = "Status"
oSheet.Rows.Cells(Row + 28, 1).Formula = "Note: An authorized person alone shall sign each page of this list. A list signed by any person not authorised or an "
oSheet.Rows.Cells(Row + 29, 1).Formula = "      unsigned list shall be treated as invalid."

mRs.Close
End Sub

Private Sub OBAppendixII_Click()
    CmdGenerate.Enabled = True
End Sub

Private Sub OBCstSales_Click()
    CmdGenerate.Enabled = True
End Sub

Private Sub OBForm201A_Click()
    Call Branch
    If gBranch = "" Then
        MsgBox "Branch Not selected", vbInformation + vbOKCancel, "Vat Forms"
        OBForm201A.Value = False
        XButton691.SetFocus
        Exit Sub
    Else
        Dim sqlstring As String
        mtax.Open "select code,Name from taxmaster where Scope='S' order by Code ", mConnData, adOpenDynamic, adLockReadOnly
        LstTaxcode.Clear
        Do While mtax.EOF <> True
            LstTaxcode.AddItem mtax!code + "-" + mtax!Name
            mtax.MoveNext
        Loop
        mtax.Close
         
        sqlstring = "select Distinct Code from doctypes where SubType in ('RS','XS') and Branch in (" + gBranch + ") and code not in ('SDN','%RS','%XS') order by Code "
        mBookType.Open sqlstring, mConnData, adOpenDynamic, adLockReadOnly
        LstBooktype.Clear
        Do While mBookType.EOF <> True
            LstBooktype.AddItem mBookType!code
            mBookType.MoveNext
        Loop
        lblbooktype.Visible = True
        lbltax.Visible = True
        LstTaxcode.Visible = True
        LstBooktype.Visible = True
        CmdGenerate.Enabled = True
        CmdAllBook.Visible = True
        CmdAllTax.Visible = True
        mBookType.Close
    End If
End Sub

Private Sub OBForm201ADN_Click()
    Call Branch
    If gBranch = "" Then
        MsgBox "Branch Not selected", vbInformation + vbOKCancel, "Vat Forms"
        OBForm201ADN.Value = False
        XButton691.SetFocus
        Exit Sub
    Else
        mtax.Open "select distinct code,Name from taxmaster where Scope in ('P','S') Order by Code ", mConnData, adOpenDynamic, adLockReadOnly
        LstTaxcode.Clear
        Do While mtax.EOF <> True
            LstTaxcode.AddItem mtax!code + "-" + mtax!Name
            mtax.MoveNext
        Loop
        mtax.Close
        
        mBookType.Open "select Distinct Code from doctypes where Branch in (" + gBranch + ") and code in ('PRI','PRT','SDN') order by Code ", mConnData, adOpenDynamic, adLockReadOnly
        LstBooktype.Clear
        Do While mBookType.EOF <> True
            LstBooktype.AddItem mBookType!code
            mBookType.MoveNext
        Loop
        lblbooktype.Visible = True
        lbltax.Visible = True
        LstTaxcode.Visible = True
        LstBooktype.Visible = True
        CmdGenerate.Enabled = True
        CmdAllBook.Visible = True
        CmdAllTax.Visible = True
        mBookType.Close
    End If
End Sub

Private Sub OBForm201B_Click()
    Call Branch
    If gBranch = "" Then
        MsgBox "Branch Not selected", vbInformation + vbOKCancel, "Vat Forms"
        OBForm201B.Value = False
        XButton691.SetFocus
        Exit Sub
    Else
        mtax.Open "select Distinct Taxcode,isnull((Select top 1 Name from taxmaster where Scope='P' and code=Purchase.TaxCode),'') as Name from Purchase where Subtype in ('RP','IM') And taxcode  in ('VAT15','VAT5%','17.5%','2%') order by TaxCode ", mConnData, adOpenDynamic, adLockReadOnly
        LstTaxcode.Clear
        Do While mtax.EOF <> True
            LstTaxcode.AddItem mtax!Taxcode + "-" + mtax!Name
            mtax.MoveNext
        Loop
        mtax.Close
        
        mBookType.Open "select Distinct Code from doctypes where SubType in ('RP','IM') and Branch in (" + gBranch + ") and code not in ('PCN','%RP','%IM') order by Code ", mConnData, adOpenDynamic, adLockReadOnly
        LstBooktype.Clear
        Do While mBookType.EOF <> True
            LstBooktype.AddItem mBookType!code
            mBookType.MoveNext
        Loop
        lblbooktype.Visible = True
        lbltax.Visible = True
        LstTaxcode.Visible = True
        LstBooktype.Visible = True
        CmdGenerate.Enabled = True
        CmdAllBook.Visible = True
        CmdAllTax.Visible = True
        mBookType.Close
    End If
End Sub

Private Sub OBForm201BCN_Click()
    Call Branch
    If gBranch = "" Then
        MsgBox "Branch Not selected", vbInformation + vbOKCancel, "Vat Forms"
        OBForm201BCN.Value = False
        XButton691.SetFocus
        Exit Sub
    Else
        mtax.Open "select distinct code,Name from taxmaster where Scope in ('P','S') Order by Code ", mConnData, adOpenDynamic, adLockReadOnly
        LstTaxcode.Clear
        Do While mtax.EOF <> True
            LstTaxcode.AddItem mtax!code + "-" + mtax!Name
            mtax.MoveNext
        Loop
        mtax.Close
        
        mBookType.Open "select Distinct Code from doctypes where Branch in (" + gBranch + ") and code in ('PCN','SRI','SRT') order by Code ", mConnData, adOpenDynamic, adLockReadOnly
        LstBooktype.Clear
        Do While mBookType.EOF <> True
            LstBooktype.AddItem mBookType!code
            mBookType.MoveNext
        Loop
        lblbooktype.Visible = True
        lbltax.Visible = True
        LstTaxcode.Visible = True
        LstBooktype.Visible = True
        CmdGenerate.Enabled = True
        CmdAllBook.Visible = True
        CmdAllTax.Visible = True
        mBookType.Close
    End If
End Sub

Sub TaxSummary()
            
            Dim OExcel As Excel.Application
            Dim oBook As Workbook
            Dim oSheet As Worksheet
            Dim sqlstring As String
            
            Set OExcel = CreateObject("Excel.Application")
            'OExcel.Visible = True
            Set oBook = OExcel.Workbooks.Add
            'Add data to cells of the first worksheet in the new workbook
            Dim mRow As String
            Set oSheet = oBook.Worksheets(1)
            oSheet.Activate
            oSheet.Rows.Cells(1, 1).Formula = "VAT RETURN SHEET"
            oSheet.Rows.Cells(1, 1).Font.Size = 13
            oSheet.Rows.Cells(1, 1).Font.Bold = True
            oSheet.Rows.Cells(1, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(1, 1).VerticalAlignment = xlCenter
            oSheet.Range("A1:A2").Select
            Selection.Merge
            oSheet.Range("A2:I2").Select
            Selection.Merge
            
            'oSheet.Rows.Cells(2, 1).Formula = ""
            'oSheet.Rows.Cells(3, 1).Formula = "Name and Style Of Business    :  " & Mid(CmbComp.Text, 5, 60) & ""
            'oSheet.Rows.Cells(3, 1).Formula = "Name and Style Of Business    :  SURAJ LIMITED"
            oSheet.Rows.Cells(4, 1).Formula = "File No. 928"
            oSheet.Rows.Cells(4, 1).Font.Bold = True
            oSheet.Rows.Cells(4, 9).Formula = "Dt."
            oSheet.Rows.Cells(4, 9).Font.Bold = True
            
            oSheet.Range("A5:I5").Select
            Selection.Merge
            oSheet.Rows.Cells(5, 1).Formula = "SURAJ LIMITED"
            oSheet.Rows.Cells(5, 1).Font.Size = 13
            oSheet.Rows.Cells(5, 1).Font.Bold = True
            oSheet.Rows.Cells(5, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(5, 1).VerticalAlignment = xlCenter
            
            oSheet.Range("A6:I6").Select
            Selection.Merge
            oSheet.Rows.Cells(6, 1).Formula = "Survey No. 779/A, Thol,"
            oSheet.Rows.Cells(6, 1).Font.Size = 10
            oSheet.Rows.Cells(6, 1).Font.Bold = True
            oSheet.Rows.Cells(6, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(6, 1).VerticalAlignment = xlCenter
            
            oSheet.Range("A7:I7").Select
            Selection.Merge
            oSheet.Rows.Cells(7, 1).Formula = "Kadi- Sanand Highway,"
            oSheet.Rows.Cells(7, 1).Font.Size = 10
            oSheet.Rows.Cells(7, 1).Font.Bold = True
            oSheet.Rows.Cells(7, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(7, 1).VerticalAlignment = xlCenter
            
            oSheet.Range("A8:I8").Select
            Selection.Merge
            oSheet.Rows.Cells(8, 1).Formula = "Tal. Kadi, Dist. Mehsana."
            oSheet.Rows.Cells(8, 1).Font.Size = 10
            oSheet.Rows.Cells(8, 1).Font.Bold = True
            oSheet.Rows.Cells(8, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(8, 1).VerticalAlignment = xlCenter
            
            
            '"Account Period  :  " & Right(Format(DTPStart.Value, "DD-MMM-YYYY"), 4) & " - " & Right(Format(DTPStart.Value, "DD-MMM-YYYY"), 4) + 1
            'oSheet.Rows.Cells(5, 1).Formula = "TAX SUMMARY"
            oSheet.Range("A10:I10").Select
            Selection.Merge
            oSheet.Rows.Cells(10, 1).Formula = "Period  " & Format(DTPStart.Value, "DD-MMM-YYYY") & " To " & Format(DTPEnd.Value, "DD-MMM-YYYY") & ""
            oSheet.Rows.Cells(10, 1).Font.Size = 10
            oSheet.Rows.Cells(10, 1).Font.Bold = True
            oSheet.Rows.Cells(10, 1).HorizontalAlignment = xlCenter
            oSheet.Rows.Cells(10, 1).VerticalAlignment = xlCenter
            
            
            
'            oSheet.Rows.Cells(8, 1).Formula = "Tax Type"
'            oSheet.Columns.Cells(8, 1).ColumnWidth = 22
'
'            oSheet.Rows.Cells(8, 2).Formula = "Input Taxable "
'            oSheet.Columns.Cells(8, 2).ColumnWidth = 15
'
'            oSheet.Rows.Cells(8, 3).Formula = "VAT"
'            oSheet.Columns.Cells(8, 3).ColumnWidth = 15
'
'            oSheet.Rows.Cells(8, 4).Formula = "CST"
'            oSheet.Columns.Cells(8, 4).ColumnWidth = 15
'
'            oSheet.Rows.Cells(8, 5).Formula = "Total Inaput Amt"
'            oSheet.Columns.Cells(8, 5).ColumnWidth = 15
'
'            oSheet.Rows.Cells(8, 6).Formula = "Output Taxable"
'            oSheet.Columns.Cells(8, 6).ColumnWidth = 15
'
'            oSheet.Rows.Cells(8, 7).Formula = "VAT"
'            oSheet.Columns.Cells(8, 7).ColumnWidth = 15
'
'            oSheet.Rows.Cells(8, 8).Formula = "CST"
'            oSheet.Columns.Cells(8, 8).ColumnWidth = 15
'
'            oSheet.Rows.Cells(8, 9).Formula = "Total Output Amt"
'            oSheet.Columns.Cells(8, 9).ColumnWidth = 15
'
'            oSheet.Rows.Cells(9, 1).Formula = "PURCHASE"
'            oSheet.Columns.Cells(9, 1).ColumnWidth = 15
'
'            oSheet.Range("A8:I8").Font.Bold = True
'            oSheet.Range("A9:I9").Font.Bold = True
'
'            'oSheet.Range("A8:I8").Borders(xlOutline).LineStyle = xlContinuous
'            oSheet.Range("A8:I8").Borders(xlBottom).LineStyle = xlContinuous
'            'oSheet.Range("A8:I8").Borders(xlRight).LineStyle = xlContinuous
'            oSheet.Range("A8:i8").Borders(xlTop).LineStyle = xlContinuous
            
            ' For Purchase
            
            mRow = 10
                        
            sqlstring = "select (select top 1 name from taxmaster where code=s.taxcode and Scope='P') as taxname,sum((Case when S.Subtype='IM' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.ExcAmt)end)) as InputTaxable,"
            sqlstring = sqlstring + "(case when s.taxcode like 'V%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as VAT,"
            sqlstring = sqlstring + "(case when s.taxcode like 'C%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as CST,"
            sqlstring = sqlstring + "(sum(s.Amt)) as TotalInputAmt from Purchase s"
            sqlstring = sqlstring + " where s.Branch in (" + gBranch + ") and s.subtype in ('RP','IM') and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            sqlstring = sqlstring + "and s.type Not in ('PRT','PRI','PCN') group by s.taxcode"
            
            Set mRs = Nothing
            mRs.Open sqlstring, mConnData, adOpenStatic, adLockReadOnly
            
            Dim Row As Integer, Col As Integer, z As Integer
            Dim mTotal1 As String, mTotal2 As String, mTotal3 As String, mTotal4 As String, mTotal5 As String, mTotal6 As String
            Dim mTotal7 As String, mTotal8 As String, mTotal9 As String, mTotal10 As String, mTotal11 As String, mTotal12 As String
            
            Dim mRows As String
            z = 0
        
            For Row = 0 To mRs.RecordCount - 1
                For Col = 0 To mRs.Fields.Count - 1
                    'If Col = 0 Then
                     '   z = z + 1
                      '  oSheet.Rows.Cells(Row + 10, Col + 1).Formula = z
                    If Col = 2 Then
                        oSheet.Rows.Cells(Row + 10, Col + 1).Formula = mRs.Fields(Col)
                    Else
                        oSheet.Rows.Cells(Row + 10, Col + 1).Formula = mRs.Fields(Col)
                    End If
                    If Col = 1 Then
                        mTotal1 = Val(mTotal1) + mRs.Fields(Col)
                    ElseIf Col = 2 Then
                        mTotal2 = Val(mTotal2) + mRs.Fields(Col)
                    ElseIf Col = 3 Then
                        mTotal3 = Val(mTotal3) + mRs.Fields(Col)
                    ElseIf Col = 4 Then
                        mTotal4 = Val(mTotal4) + mRs.Fields(Col)
                    ElseIf Col = 5 Then
                        mTotal5 = Val(mTotal5) + mRs.Fields(Col)
                    End If
                    
                Next
                mRs.MoveNext
                Next
            
            oSheet.Rows.Cells(Row + 10, 1).Formula = "TOTAL OF PURCHASE"
            oSheet.Rows.Cells(Row + 10, 2).Formula = mTotal1
            oSheet.Rows.Cells(Row + 10, 3).Formula = mTotal2
            oSheet.Rows.Cells(Row + 10, 4).Formula = mTotal3
            oSheet.Rows.Cells(Row + 10, 5).Formula = mTotal4
            'oSheet.Rows.Cells(Row + 10, 6).Formula = mTotal5
            
            oSheet.Rows.Cells(Row + 10, 1).Font.Bold = True
            oSheet.Rows.Cells(Row + 10, 2).Font.Bold = True
            oSheet.Rows.Cells(Row + 10, 3).Font.Bold = True
            oSheet.Rows.Cells(Row + 10, 4).Font.Bold = True
            oSheet.Rows.Cells(Row + 10, 5).Font.Bold = True
           ' oSheet.Rows.Cells(Row + 10, 6).Font.Bold = True
            
            mRs.Close
        
            
            'For Sales
            
            Row = Row + mRow
            Dim sqlstr As String
            sqlstr = ""
            
            sqlstr = "select (select top 1 name from taxmaster where code=s.taxcode and Scope='S') as taxname,sum((Case when S.Subtype='XS' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.Amt9+S.Amt10) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.Amt9+S.Amt10+S.ExcAmt)end)) as InputTaxable,"
            sqlstr = sqlstr + "(case when s.taxcode like 'V%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as VAT,"
            sqlstr = sqlstr + "(case when s.taxcode like 'C%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as CST,"
            sqlstr = sqlstr + "(sum(s.Amt)) as TotalInputAmt from Sales s"
            sqlstr = sqlstr + " where s.subtype in ('RS','XS') and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "'"
            sqlstr = sqlstr + " and S.Branch in (" + gBranch + ") and s.type Not in ('SRT','SRI','SDN') group by s.taxcode"

            Set mRs1 = Nothing
            mRs1.Open sqlstr, mConnData, adOpenStatic, adLockReadOnly
 
            mRow = Row + 2
            
            oSheet.Rows.Cells(mRow, 1).Formula = "SALES"
            oSheet.Columns.Cells(mRow, 1).ColumnWidth = 15
            oSheet.Columns.Cells(mRow, 1).Font.Bold = True
            
            For Row = 0 To mRs1.RecordCount - 1
                For Col = 0 To mRs1.Fields.Count - 1
                    'If Col = 0 Then
                     '   z = z + 1
                      '  oSheet.Rows.Cells(Row + 10, Col + 1).Formula = z
                    If Col = 1 Then
                        oSheet.Rows.Cells(mRow + 1, Col + 5).Formula = mRs1.Fields(Col)
                    ElseIf Col = 0 Then
                        oSheet.Rows.Cells(mRow + 1, Col + 1).Formula = mRs1.Fields(Col)
                    Else
                        oSheet.Rows.Cells(mRow + 1, Col + 5).Formula = mRs1.Fields(Col)
                    End If
                    If Col + 5 = 6 And Col <> 0 Then
                        mTotal7 = Val(mTotal7) + mRs1.Fields(Col)
                    ElseIf Col + 5 = 7 And Col <> 0 Then
                        mTotal8 = Val(mTotal8) + mRs1.Fields(Col)
                    ElseIf Col + 5 = 8 And Col <> 0 Then
                        mTotal9 = Val(mTotal9) + mRs1.Fields(Col)
                    ElseIf Col + 5 = 9 And Col <> 0 Then
                        mTotal10 = Val(mTotal10) + mRs1.Fields(Col)
                    ElseIf Col + 5 = 10 And Col <> 0 Then
                        mTotal11 = Val(mTotal11) + mRs1.Fields(Col)
                    End If
                    
                Next
                mRs1.MoveNext
                mRow = mRow + 1
            Next
            
            oSheet.Rows.Cells(mRow + 1, 1).Formula = "TOTAL OF SALES"
            oSheet.Rows.Cells(mRow + 1, 6).Formula = mTotal7
            oSheet.Rows.Cells(mRow + 1, 7).Formula = mTotal8
            oSheet.Rows.Cells(mRow + 1, 8).Formula = mTotal9
            oSheet.Rows.Cells(mRow + 1, 9).Formula = mTotal10
            
            oSheet.Rows.Cells(mRow + 1, 1).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 6).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 7).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 8).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 9).Font.Bold = True
            
            mRs1.Close
            
            'For CreditNote
            
            Dim mTableCheck As New ADODB.Recordset
                mTableCheck.Open "Select Count(*) From Sysobjects Where Name = 'TaxCreditNote'", mConnData, adOpenDynamic, adLockReadOnly
            If mTableCheck.Fields(0) = 1 Then
                mConnData.Execute "Drop table TaxCreditNote"
            End If
            
            
            Dim mSqlStr As String
            mSqlStr = ""
            
            mSqlStr = "select * into TaxCreditNote from "
            mSqlStr = mSqlStr + " (select (select top 1 name from taxmaster where code=s.taxcode and Scope='P') as taxname,sum((Case when S.Subtype='IM' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.ExcAmt)end)) as InputTaxable,"
            mSqlStr = mSqlStr + " (case when s.taxcode like 'V%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as VAT,"
            mSqlStr = mSqlStr + " (case when s.taxcode like 'C%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as CST,"
            mSqlStr = mSqlStr + " (sum(s.Amt)) as TotalInputAmt from Purchase s "
            mSqlStr = mSqlStr + " where s.type in ('PCN','SRT','SRI') and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "' and S.branch in (" + gBranch + ")"
            mSqlStr = mSqlStr + " group by s.taxcode"
            mSqlStr = mSqlStr + " Union All "
            mSqlStr = mSqlStr + " select (select top 1 name from taxmaster where code=s.taxcode and Scope='S') as taxname,sum((Case when S.Subtype='XS' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.Amt9+S.Amt10) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.Amt9+S.Amt10+S.ExcAmt)end)) as InputTaxable,"
            mSqlStr = mSqlStr + " (case when s.taxcode like 'V%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as VAT,"
            mSqlStr = mSqlStr + " (case when s.taxcode like 'C%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as CST,"
            mSqlStr = mSqlStr + " (sum(s.Amt)) as TotalInputAmt from Sales s "
            mSqlStr = mSqlStr + " where s.type in ('SRT','SRI','PCN') and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "' and S.branch in (" + gBranch + ")"
            mSqlStr = mSqlStr + " group by s.taxcode) as a"
            
            mConnData.Execute mSqlStr
            
            mSqlStr = "select taxname,Abs(InputTaxable),Abs(VAT),Abs(CST),Abs(TotalInputAmt) from TaxCreditNote order by taxname"
            
            'Set mRs2 = Nothing
            mRs2.Open mSqlStr, mConnData, adOpenStatic, adLockReadOnly
            
            Dim mTot1 As String, mTot2 As String, mTot3 As String, mTot4 As String, mTot5 As String, mTot6 As String
            
            
            
            If mRs2.EOF <> True Then
                Row = Row + mRow
                mRow = mRow + 3
                
                
                oSheet.Rows.Cells(mRow, 1).Formula = "CREDIT NOTE"
                oSheet.Columns.Cells(mRow, 1).ColumnWidth = 15
                oSheet.Columns.Cells(mRow, 1).Font.Bold = True
                
                For Row = 0 To mRs2.RecordCount - 1
                    For Col = 0 To mRs2.Fields.Count - 1
                        'If Col = 0 Then
                         '   z = z + 1
                          '  oSheet.Rows.Cells(Row + 10, Col + 1).Formula = z
                        If Col = 2 Then
                            oSheet.Rows.Cells(mRow + 1, Col + 1).Formula = mRs2.Fields(Col)
                        ElseIf Col = 0 Then
                            oSheet.Rows.Cells(mRow + 1, Col + 1).Formula = mRs2.Fields(Col)
                        Else
                            oSheet.Rows.Cells(mRow + 1, Col + 1).Formula = mRs2.Fields(Col)
                        End If
                        If Col + 1 = 1 And Col <> 0 Then
                            mTot1 = Val(mTot1) + mRs2.Fields(Col)
                        ElseIf Col + 1 = 2 And Col <> 0 Then
                            mTot2 = Val(mTot2) + mRs2.Fields(Col)
                        ElseIf Col + 1 = 3 And Col <> 0 Then
                            mTot3 = Val(mTot3) + mRs2.Fields(Col)
                        ElseIf Col + 1 = 4 And Col <> 0 Then
                            mTot4 = Val(mTot4) + mRs2.Fields(Col)
                        ElseIf Col + 1 = 5 And Col <> 0 Then
                            mTot5 = Val(mTot5) + mRs2.Fields(Col)
                        End If
                        
                    Next
                    mRs2.MoveNext
                    mRow = mRow + 1
                Next
            
                oSheet.Rows.Cells(mRow + 1, 1).Formula = "TOTAL OF CREDIT NOTE"
                oSheet.Rows.Cells(mRow + 1, 2).Formula = mTot2
                oSheet.Rows.Cells(mRow + 1, 3).Formula = mTot3
                oSheet.Rows.Cells(mRow + 1, 4).Formula = mTot4
                oSheet.Rows.Cells(mRow + 1, 5).Formula = mTot5
                                
                oSheet.Rows.Cells(mRow + 1, 1).Font.Bold = True
                oSheet.Rows.Cells(mRow + 1, 2).Font.Bold = True
                oSheet.Rows.Cells(mRow + 1, 3).Font.Bold = True
                oSheet.Rows.Cells(mRow + 1, 4).Font.Bold = True
                oSheet.Rows.Cells(mRow + 1, 5).Font.Bold = True
                
            
            End If
            mRs2.Close
            
            
            'For DebitNote
            
             
            Dim mTableCheck1 As New ADODB.Recordset
                mTableCheck1.Open "Select Count(*) From Sysobjects Where Name = 'TaxDebitNote'", mConnData, adOpenDynamic, adLockReadOnly
            If mTableCheck1.Fields(0) = 1 Then
                mConnData.Execute "Drop table TaxDebitNote"
            End If
           
           
            Dim mSqlStr1 As String
            mSqlStr1 = ""
            
            mSqlStr1 = "select * into TaxDebitNote from "
            mSqlStr1 = mSqlStr1 + "(select (select top 1 name from taxmaster where code=s.taxcode and Scope='P') as taxname,sum((Case when S.Subtype='IM' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.ExcAmt)end)) as InputTaxable,"
            mSqlStr1 = mSqlStr1 + "(case when s.taxcode like 'V%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as VAT,"
            mSqlStr1 = mSqlStr1 + "(case when s.taxcode like 'C%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as CST,"
            mSqlStr1 = mSqlStr1 + "(sum(s.Amt)) as TotalInputAmt from Purchase s "
            mSqlStr1 = mSqlStr1 + "where s.type in ('PRT','PRI','SDN') and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "' and S.branch in (" + gBranch + ") group by s.taxcode"
            mSqlStr1 = mSqlStr1 + " Union All "
            mSqlStr1 = mSqlStr1 + "select (select top 1 name from taxmaster where code=s.taxcode and Scope='S') as taxname,sum((Case when S.Subtype='XS' then (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.Amt9+S.Amt10) else (S.Amt1+S.Amt2+S.Amt3+S.Amt4+S.Amt5+S.Amt6+S.Amt7+S.Amt8+S.Amt9+S.Amt10+S.ExcAmt)end)) as InputTaxable,"
            mSqlStr1 = mSqlStr1 + "(case when s.taxcode like 'V%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as VAT,"
            mSqlStr1 = mSqlStr1 + "(case when s.taxcode like 'C%' then sum(s.taxamt)+sum(s.addtax) else 0 end) as CST,"
            mSqlStr1 = mSqlStr1 + "(sum(s.Amt)) as TotalInputAmt from Sales s "
            mSqlStr1 = mSqlStr1 + " Where s.type in ('PRT','PRI','SDN') and s.docdate>='" + Format(DTPStart.Value, "dd-mmm-yyyy") + "' and docdate<='" + Format(DTPEnd.Value, "dd-mmm-yyyy") + "' and S.branch in (" + gBranch + ") group by s.taxcode) as a"
            
            mConnData.Execute mSqlStr1
            
            mSqlStr1 = "select taxname,Abs(InputTaxable),Abs(VAT),Abs(CST),Abs(TotalInputAmt) from taxDebitNote order by taxname"
            
            'Set mRs3 = Nothing
            mRs3.Open mSqlStr1, mConnData, adOpenStatic, adLockReadOnly
            
            Dim mTot7 As String, mTot8 As String, mTot9 As String, mTot10 As String, mTot11 As String, mTot12 As String
            
            
            
            If mRs3.EOF <> True Then
                Row = Row + mRow
                mRow = mRow + 3
                'mrow = Row
                
                oSheet.Rows.Cells(mRow, 1).Formula = "DEBIT NOTE"
                oSheet.Columns.Cells(mRow, 1).ColumnWidth = 15
                oSheet.Columns.Cells(mRow, 1).Font.Bold = True
                
                For Row = 0 To mRs3.RecordCount - 1
                    For Col = 0 To mRs3.Fields.Count - 1
                        'If Col = 0 Then
                         '   z = z + 1
                          '  oSheet.Rows.Cells(Row + 10, Col + 1).Formula = z
                        If Col = 2 Then
                            oSheet.Rows.Cells(mRow + 1, Col + 5).Formula = mRs3.Fields(Col)
                        ElseIf Col = 0 Then
                            oSheet.Rows.Cells(mRow + 1, Col + 1).Formula = mRs3.Fields(Col)
                        Else
                            oSheet.Rows.Cells(mRow + 1, Col + 5).Formula = mRs3.Fields(Col)
                        End If
                        If Col + 5 = 6 And Col <> 0 Then
                            mTot7 = Val(mTot7) + mRs3.Fields(Col)
                        ElseIf Col + 5 = 7 And Col <> 0 Then
                            mTot8 = Val(mTot8) + mRs3.Fields(Col)
                        ElseIf Col + 5 = 8 And Col <> 0 Then
                            mTot9 = Val(mTot9) + mRs3.Fields(Col)
                        ElseIf Col + 5 = 9 And Col <> 0 Then
                            mTot10 = Val(mTot10) + mRs3.Fields(Col)
                        ElseIf Col + 5 = 10 And Col <> 0 Then
                            mTot11 = Val(mTot11) + mRs3.Fields(Col)
                        End If
                        
                    Next
                    mRs3.MoveNext
                    mRow = mRow + 1
                Next
            
            oSheet.Rows.Cells(mRow + 1, 1).Formula = "TOTAL OF DEBIT NOTE"
            oSheet.Rows.Cells(mRow + 1, 6).Formula = mTot7
            oSheet.Rows.Cells(mRow + 1, 7).Formula = mTot8
            oSheet.Rows.Cells(mRow + 1, 8).Formula = mTot9
            oSheet.Rows.Cells(mRow + 1, 9).Formula = mTot10
                        
            oSheet.Rows.Cells(mRow + 1, 1).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 6).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 7).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 8).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 9).Font.Bold = True
            
            End If
            mRs3.Close
            
            ' For Grand Total
            mRow = mRow + 2
            oSheet.Rows.Cells(mRow + 1, 1).Formula = "GRAND TOTAL"

            oSheet.Rows.Cells(mRow + 1, 2).Formula = Val(mTotal1) + Val(mTot2)
            oSheet.Rows.Cells(mRow + 1, 3).Formula = Val(mTotal2) + Val(mTot3)
            oSheet.Rows.Cells(mRow + 1, 4).Formula = Val(mTotal3) + Val(mTot4)
            oSheet.Rows.Cells(mRow + 1, 5).Formula = Val(mTotal4) + Val(mTot5)
            oSheet.Rows.Cells(mRow + 1, 6).Formula = Val(mTotal7) + Val(mTot7)
            oSheet.Rows.Cells(mRow + 1, 7).Formula = Val(mTotal8) + Val(mTot8)
            oSheet.Rows.Cells(mRow + 1, 8).Formula = Val(mTotal9) + Val(mTot9)
            oSheet.Rows.Cells(mRow + 1, 9).Formula = Val(mTotal10) + Val(mTot10)
            
            'Font Bold
            oSheet.Rows.Cells(mRow + 1, 1).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 2).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 3).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 4).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 5).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 6).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 7).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 8).Font.Bold = True
            oSheet.Rows.Cells(mRow + 1, 9).Font.Bold = True
        
            'Border
            oSheet.Rows.Cells(mRow + 1, 1).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 1).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 2).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 2).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 3).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 3).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 4).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 4).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 5).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 5).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 6).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 6).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 7).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 7).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 8).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 8).Borders(xlTop).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 9).Borders(xlBottom).LineStyle = xlContinuous
            oSheet.Rows.Cells(mRow + 1, 9).Borders(xlTop).LineStyle = xlContinuous
           
           OExcel.Visible = True
End Sub

Private Sub OBTaxSummary_Click()
    Call Branch
    If gBranch = "" Then
        MsgBox "Branch Not selected", vbInformation + vbOKCancel, "Vat Forms"
        OBTaxSummary.Value = False
        XButton691.SetFocus
        Exit Sub
    Else
        If CmdGenerate.Enabled = False Then CmdGenerate.Enabled = True
        If LstBooktype.Visible = True Then LstBooktype.Visible = False
        If LstTaxcode.Visible = True Then LstTaxcode.Visible = False
        If lblbooktype.Visible = True Then lblbooktype.Visible = False
        If lbltax.Visible = True Then lbltax.Visible = False
        If CmdAllBook.Visible = True Then CmdAllBook.Visible = False
        If CmdAllTax.Visible = True Then CmdAllTax.Visible = False
    End If
    
End Sub

Private Sub XButton691_Click()
    If CmbComp.ListCount <> Lcount Then
        Lcount = 0
        Do While CmbComp.ListCount <> Lcount
            CmbComp.Selected(Lcount) = True
            Lcount = Lcount + 1
        Loop
        'CmdSelectAll.Caption = "UnSelect All"
    ElseIf CmbComp.ListCount = Lcount Then
        Lcount = Lcount - 1
        Do While Lcount <> -1
            If Lcount <> -1 Then
                CmbComp.Selected(Lcount) = False
                Lcount = Lcount - 1
            End If
        Loop
        'CmdSelectAll.Caption = "Select All"
    End If
End Sub

Private Sub Branch()
    gBranch = ""
    mCount = 0
    SelBook = ""
    Do While mCount <> CmbComp.ListCount
        If CmbComp.Selected(mCount) = True Then
            nBranch = findvalue("select code from tfatbranch where name='" + CmbComp.List(mCount) + "'")
            gBranch = gBranch + "'" + nBranch + "',"
        End If
            mCount = mCount + 1
    Loop
    If gBranch <> "" Then gBranch = Mid(gBranch, 1, Len(gBranch) - 1)
End Sub
